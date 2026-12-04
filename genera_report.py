#!/usr/bin/env python3
"""Genera un report Excel dei profili di consumo da un'estrazione mensile Enel."""

from __future__ import annotations

import argparse
import csv
import calendar
import math
import os
import sys
import tempfile
from pathlib import Path
from datetime import datetime, date, timedelta

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


INTERVALS_PER_DAY = 96
INTERVAL_HOURS = 0.25
KW_FACTOR = 1.0 / INTERVAL_HOURS  # kWh per 15 min -> potenza media kW
CONTRACT_POWER_KW = 4.5
SEASONS = {
    "Estate": (6, 7, 8),
    "Transitorio": (3, 4, 5, 9, 10),
    "Inverno": (11, 12, 1, 2),
}
MONTH_NAMES = {
    1: "gennaio", 2: "febbraio", 3: "marzo", 4: "aprile",
    5: "maggio", 6: "giugno", 7: "luglio", 8: "agosto",
    9: "settembre", 10: "ottobre", 11: "novembre", 12: "dicembre",
}


def pchip_interpolate(
    x: np.ndarray, values: np.ndarray, subdivisions: int = 4,
) -> list[tuple[np.ndarray, np.ndarray]]:
    """Interpola i tratti finiti con PCHIP, senza alterare o attraversare i NaN."""
    from scipy.interpolate import PchipInterpolator

    x = np.asarray(x, dtype=float)
    values = np.asarray(values, dtype=float)
    if x.ndim != 1 or values.ndim != 1 or len(x) != len(values):
        raise ValueError("x e valori devono essere vettori monodimensionali della stessa lunghezza")
    if subdivisions < 1:
        raise ValueError("subdivisions deve essere almeno 1")
    if np.any(np.diff(x) <= 0):
        raise ValueError("Le coordinate x devono essere strettamente crescenti")

    finite = np.isfinite(values)
    edges = np.diff(np.r_[False, finite, False].astype(int))
    starts = np.flatnonzero(edges == 1)
    ends = np.flatnonzero(edges == -1)
    curves: list[tuple[np.ndarray, np.ndarray]] = []
    for start, end in zip(starts, ends):
        x_run = x[start:end]
        y_run = values[start:end]
        if len(x_run) == 1:
            curves.append((x_run.copy(), y_run.copy()))
            continue
        x_dense = np.concatenate([
            np.linspace(x_run[i], x_run[i + 1], subdivisions, endpoint=False)
            for i in range(len(x_run) - 1)
        ] + [x_run[-1:]])
        y_dense = PchipInterpolator(x_run, y_run)(x_dense)
        # Preserve source samples exactly in the graphic representation.
        for sample_x, sample_y in zip(x_run, y_run):
            y_dense[np.flatnonzero(x_dense == sample_x)[0]] = sample_y
        curves.append((x_dense, y_dense))
    return curves


def parse_number(value: object) -> float:
    """Converte numeri con virgola decimale; celle vuote diventano NaN."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return np.nan
    s = str(value).strip().replace('"', '')
    if not s:
        return np.nan
    s = s.replace(".", "").replace(",", ".") if "," in s else s
    try:
        return float(s)
    except ValueError as exc:
        raise ValueError(f"Valore numerico non riconosciuto: {value!r}") from exc


def read_month_csv(path: Path) -> pd.DataFrame:
    """Legge CSV Enel con separatore ;, date gg/mm/aaaa e decimali con virgola."""
    # L'export Enel termina ogni riga dati con un ;, che crea un campo vuoto
    # extra rispetto all'intestazione. Rimuoviamo solo quel campo terminale;
    # tutte le altre differenze di larghezza sono errori espliciti.
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        reader = csv.reader(handle, delimiter=";", quotechar='"')
        try:
            header = next(reader)
        except StopIteration:
            raise ValueError(f"CSV vuoto o non valido: {path}") from None

        records: list[list[str]] = []
        malformed: list[tuple[int, int]] = []
        for line_number, row in enumerate(reader, start=2):
            if len(row) == len(header) + 1 and row[-1] == "":
                row.pop()
            if len(row) != len(header):
                malformed.append((line_number, len(row)))
            records.append(row)

    if malformed:
        details = ", ".join(f"riga {line}: {count} campi" for line, count in malformed[:10])
        raise ValueError(
            f"Numero di campi diverso dall'intestazione ({len(header)}): {details}"
        )
    df = pd.DataFrame(records, columns=header, dtype=str)
    if df.empty or len(df.columns) < 2:
        raise ValueError(f"CSV vuoto o non valido: {path}")

    first = str(df.columns[0]).strip().lstrip("\ufeff")
    if first.lower() != "giorno":
        raise ValueError(
            f"La prima colonna deve chiamarsi 'Giorno'; trovata {df.columns[0]!r}"
        )

    parsed_dates = pd.to_datetime(df.iloc[:, 0], dayfirst=True, errors="coerce")
    if parsed_dates.isna().any():
        bad = df.loc[parsed_dates.isna(), df.columns[0]].tolist()
        raise ValueError(f"Date non riconosciute nel CSV: {bad[:5]}")

    if df.shape[1] - 1 != INTERVALS_PER_DAY:
        raise ValueError(
            f"Attese 96 colonne di intervallo oltre a Giorno; trovate {df.shape[1]-1}"
        )

    values = np.empty((len(df), INTERVALS_PER_DAY), dtype=float)
    for i in range(len(df)):
        for j, raw in enumerate(df.iloc[i, 1:].tolist()):
            values[i, j] = parse_number(raw)

    result = pd.DataFrame(values, columns=list(df.columns[1:]))
    result.insert(0, "Giorno", parsed_dates.dt.normalize())
    return result


def combine_duplicate_dst_rows(day: pd.DataFrame, date: pd.Timestamp) -> tuple[np.ndarray, str]:
    """
    Ricompone il giorno ripetuto nel ritorno all'ora solare.

    Nell'export osservato le due righe del giorno del cambio ora sono codificate
    come prefisso e suffisso con zeri di riempimento. Gli intervalli sovrapposti
    (l'ora ripetuta) vengono mediati per mantenere 96 fasce orarie confrontabili.
    """
    if len(day) == 1:
        return day.iloc[0, 1:].to_numpy(dtype=float), "normale"

    rows = day.iloc[:, 1:].to_numpy(dtype=float)
    merged = np.full(INTERVALS_PER_DAY, np.nan, dtype=float)
    for j in range(INTERVALS_PER_DAY):
        candidates = rows[:, j]
        # Le righe duplicate dell'ora solare contengono zeri di riempimento.
        # Si preferiscono i valori non nulli; se entrambe le occorrenze esistono,
        # si usa la media dei due consumi della stessa fascia civile.
        valid = candidates[np.isfinite(candidates) & (candidates != 0)]
        if len(valid) == 1:
            merged[j] = valid[0]
        elif len(valid) > 1:
            merged[j] = float(np.mean(valid))
        elif np.any(np.isfinite(candidates)):
            merged[j] = 0.0
    return merged, "ora solare: righe duplicate ricomposte (media delle fasce ripetute)"


def last_sunday(year: int, month: int) -> int:
    """Giorno del mese corrispondente all'ultima domenica."""
    import calendar
    last_day = calendar.monthrange(year, month)[1]
    weekday = datetime(year, month, last_day).weekday()  # lun=0 ... dom=6
    return last_day - ((weekday + 1) % 7)


def build_profiles(raw: pd.DataFrame) -> tuple[pd.DataFrame, list[dict]]:
    """Crea un profilo per giorno, in kW medi per intervallo di 15 minuti."""
    rows: list[dict] = []
    quality: list[dict] = []
    for date, day in raw.groupby("Giorno", sort=True):
        if len(day) > 1:
            energy, note = combine_duplicate_dst_rows(day, date)
        else:
            energy = day.iloc[0, 1:].to_numpy(dtype=float)
            note = "normale"

        # In Italia l'ultima domenica di marzo l'ora 02:00-02:59 non esiste.
        # L'export osservato usa sempre 96 colonne: le quattro celle di quell'ora
        # vengono escluse dal calcolo (NaN), non interpretate come consumo zero.
        if len(day) == 1 and date.month == 3 and date.day == last_sunday(date.year, 3):
            energy = energy.copy()
            energy[8:12] = np.nan
            note = "ora legale: esclusi i quattro intervalli inesistenti 02:00-03:00"

        # Le celle vuote restano NaN; gli zeri reali restano zero.
        power_kw = energy * KW_FACTOR
        rows.append({"Giorno": date, **dict(zip(raw.columns[1:], power_kw))})
        quality.append({
            "Giorno": date,
            "Righe CSV": len(day),
            "Intervalli validi": int(np.isfinite(energy).sum()),
            "Nota": note,
        })

    profiles = pd.DataFrame(rows)
    return profiles, quality


def build_daily_plot_profiles(raw: pd.DataFrame) -> list[dict]:
    """Prepara i campioni originali in kW per i grafici, senza cambiare i dati."""
    result: list[dict] = []
    for date_value, day in raw.groupby("Giorno", sort=True):
        date_value = pd.Timestamp(date_value)
        x_hours = np.arange(INTERVALS_PER_DAY, dtype=float) / 4.0
        rows = day.iloc[:, 1:].to_numpy(dtype=float)
        note = ""
        if (
            len(day) == 2
            and date_value.month == 10
            and date_value.day == last_sunday(date_value.year, 10)
        ):
            # L'export osservato codifica il giorno da 25 ore come prefisso
            # (00:00-03:00) e suffisso (02:00-24:00): sono 100 quarti d'ora.
            energy = np.concatenate((rows[0, :12], rows[1, 8:]))
            x_hours = np.arange(len(energy), dtype=float) / 4.0
            note = "100 intervalli effettivi: ora ripetuta mantenuta in sequenza"
        elif len(day) > 1:
            energy, note = combine_duplicate_dst_rows(day, date_value)
        else:
            energy = rows[0].copy()
            if date_value.month == 3 and date_value.day == last_sunday(date_value.year, 3):
                energy[8:12] = np.nan
                note = "92 intervalli validi: ora inesistente lasciata come interruzione"

        power_kw = np.asarray(energy, dtype=float) * KW_FACTOR
        result.append({
            "Giorno": date_value,
            "Ora (h)": x_hours,
            "Potenza (kW)": power_kw,
            "Intervalli validi": int(np.isfinite(power_kw).sum()),
            "Nota": note,
        })
    return result


def summarize_energy(raw: pd.DataFrame) -> dict:
    """Calcola energia dal CSV originale e stima annuale con limiti espliciti."""
    daily_energy: dict[pd.Timestamp, float] = {}
    for date_value, day in raw.groupby("Giorno", sort=True):
        # Le celle di riempimento del giorno DST sono zeri, quindi la somma
        # conserva l'energia delle due occorrenze senza contare due volte i filler.
        values = day.iloc[:, 1:].to_numpy(dtype=float)
        finite = np.isfinite(values)
        daily_energy[pd.Timestamp(date_value).normalize()] = (
            float(np.sum(values[finite])) if finite.any() else np.nan
        )
    if not daily_energy:
        raise ValueError("Nessun giorno disponibile per il riepilogo energetico")

    recorded_dates = sorted(daily_energy)
    observed_dates = sorted(d for d, energy in daily_energy.items() if np.isfinite(energy))
    if not observed_dates:
        raise ValueError("Nessun intervallo valido disponibile per il riepilogo energetico")
    months = sorted({(d.year, d.month) for d in observed_dates})
    date_set = set(observed_dates)
    if len(months) == 1:
        year, month = months[0]
        first = date(year, month, 1)
        last = date(year, month, calendar.monthrange(year, month)[1])
        expected_dates = {
            pd.Timestamp(first + timedelta(days=i))
            for i in range((last - first).days + 1)
        }
    else:
        first, last = recorded_dates[0].date(), recorded_dates[-1].date()
        expected_dates = {
            pd.Timestamp(first + timedelta(days=i))
            for i in range((last - first).days + 1)
        }
    missing_dates = sorted(expected_dates - date_set)
    total_kwh = float(sum(daily_energy[d] for d in observed_dates))
    observed_days = len(observed_dates)
    seasons_present = {
        season for season, season_months in SEASONS.items()
        if any(month in season_months for _, month in months)
    }

    is_full_year = False
    annual_kwh = None
    annual_label = "NON STIMABILE con affidabilità sufficiente"
    annual_method = (
        "Copertura inferiore a 180 giorni o meno di tre periodi stagionali; "
        "non viene annualizzato."
    )
    if len(months) == 12 and len({year for year, _ in months}) == 1:
        year = months[0][0]
        expected_year = {
            pd.Timestamp(date(year, 1, 1) + timedelta(days=i))
            for i in range((date(year + 1, 1, 1) - date(year, 1, 1)).days)
        }
        is_full_year = date_set == expected_year
    if is_full_year:
        annual_kwh = total_kwh
        annual_label = "EFFETTIVO"
        annual_method = "Somma dei consumi misurati in tutti i giorni dell'anno solare."
    elif observed_days >= 180 and len(seasons_present) == 3:
        annual_kwh = total_kwh / observed_days * 365.2425
        annual_label = "STIMA indicativa"
        annual_method = (
            f"Consumo osservato / {observed_days} giorni osservati x 365,2425; "
            "copertura stagionale incompleta, quindi il valore può essere distorto "
            "dalla stagionalità e non è un dato misurato."
        )

    return {
        "Energia periodo (kWh)": total_kwh,
        "Energia periodo (MWh)": total_kwh / 1000.0,
        "Potenza contrattuale (kW)": CONTRACT_POWER_KW,
        "Consumo annuo (kWh)": annual_kwh,
        "Consumo annuo (MWh)": annual_kwh / 1000.0 if annual_kwh is not None else None,
        "Tipo consumo annuo": annual_label,
        "Metodo stima": annual_method,
        "Dal": observed_dates[0],
        "Al": observed_dates[-1],
        "Giorni osservati": observed_days,
        "Giorni attesi nel periodo": len(expected_dates),
        "Giorni mancanti": missing_dates,
        "Mesi disponibili": months,
        "Periodi stagionali presenti": sorted(seasons_present),
    }


def make_statistics(profiles: pd.DataFrame) -> pd.DataFrame:
    interval_cols = list(profiles.columns[1:])
    data = profiles[interval_cols].to_numpy(dtype=float)
    records = []
    for j, label in enumerate(interval_cols):
        values = data[:, j]
        values = values[np.isfinite(values)]
        if len(values):
            mean = float(np.mean(values))
            q05 = float(np.percentile(values, 5, method="linear"))
            q95 = float(np.percentile(values, 95, method="linear"))
            minimum = float(np.min(values))
            maximum = float(np.max(values))
        else:
            mean = q05 = q95 = minimum = maximum = np.nan
        records.append({
            "Intervallo": label,
            "Media (kW)": mean,
            "Quantile 5% (kW)": q05,
            "Quantile 95% (kW)": q95,
            "Min (kW)": minimum,
            "Max (kW)": maximum,
            "N valori": int(len(values)),
        })
    return pd.DataFrame(records)


def make_seasonal_statistics(
    monthly_profiles: dict[int, list[pd.DataFrame]],
) -> tuple[dict[str, pd.DataFrame | None], list[dict]]:
    """Calcola statistiche stagionali sui profili giornalieri grezzi aggregati."""
    results: dict[str, pd.DataFrame | None] = {}
    checks: list[dict] = []
    for season, months in SEASONS.items():
        present = [month for month in months if monthly_profiles.get(month)]
        missing = [month for month in months if month not in present]
        profiles = [profile for month in present for profile in monthly_profiles[month]]
        if profiles:
            combined = pd.concat(profiles, ignore_index=True)
            results[season] = make_statistics(combined)
        else:
            results[season] = None
        checks.append({
            "Periodo": season,
            "Mesi disponibili": ", ".join(MONTH_NAMES[m] for m in present) or "nessuno",
            "Mesi mancanti": ", ".join(MONTH_NAMES[m] for m in missing) or "nessuno",
            "Giornate aggregate": sum(len(p) for p in profiles),
            "Stato": "completo" if not missing else ("assente" if not present else "incompleto"),
        })
    return results, checks


def style_table(ws, header_row: int = 1) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[header_row]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[header_row].height = 30


def write_dataframe(ws, df: pd.DataFrame, date_columns: set[str] | None = None) -> None:
    date_columns = date_columns or set()
    ws.append(list(df.columns))
    for row in df.itertuples(index=False, name=None):
        output = []
        for col, value in zip(df.columns, row):
            if pd.isna(value):
                output.append(None)
            elif col in date_columns:
                output.append(pd.Timestamp(value).to_pydatetime())
            elif isinstance(value, (np.integer,)):
                output.append(int(value))
            elif isinstance(value, (np.floating, float)):
                output.append(float(value))
            else:
                output.append(value)
        ws.append(output)

    style_table(ws)
    for col_idx, name in enumerate(df.columns, start=1):
        letter = get_column_letter(col_idx)
        if name == "Giorno":
            ws.column_dimensions[letter].width = 14
            for cells in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2):
                for cell in cells:
                    cell.number_format = "dd/mm/yyyy"
        elif name == "Intervallo":
            ws.column_dimensions[letter].width = 18
        elif name == "Nota":
            ws.column_dimensions[letter].width = 64
        else:
            ws.column_dimensions[letter].width = max(13, min(22, len(str(name)) + 3))
            if "kW" in str(name):
                for cells in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2):
                    for cell in cells:
                        cell.number_format = "0.000"


def _write_interpolated_series(
    helper, start_col: int, x_hours: np.ndarray, values: np.ndarray,
    title: str, color: str, contract: bool = False,
) -> int:
    if contract:
        x_parts = [np.array([0.0, 24.0])]
        y_parts = [np.array([CONTRACT_POWER_KW, CONTRACT_POWER_KW])]
    else:
        curves = pchip_interpolate(x_hours, values, subdivisions=4)
        x_parts, y_parts = [], []
        for index, (curve_x, curve_y) in enumerate(curves):
            if index:
                x_parts.append(np.array([np.nan]))
                y_parts.append(np.array([np.nan]))
            x_parts.append(curve_x)
            y_parts.append(curve_y)
    if not x_parts:
        x_parts, y_parts = [np.array([np.nan])], [np.array([np.nan])]
    x_values = np.concatenate(x_parts)
    y_values = np.concatenate(y_parts)
    helper.cell(1, start_col, f"{title} x")
    helper.cell(1, start_col + 1, title)
    for row, (x, y) in enumerate(zip(x_values, y_values), start=2):
        helper.cell(row, start_col, float(x / 24.0) if np.isfinite(x) else None)
        helper.cell(row, start_col + 1, float(y) if np.isfinite(y) else None)
    return len(x_values)


def add_statistics_chart(wb: Workbook, ws, title: str, helper) -> None:
    """Grafica PCHIP di media, quantili, massimo e potenza contrattuale."""
    chart = ScatterChart()
    chart.scatterStyle = "line"
    chart.title = title
    chart.style = 13
    chart.y_axis.title = "Potenza media (kW)"
    chart.x_axis.title = "Ora del giorno (00:00-24:00)"
    chart.height = 11.5
    chart.width = 24
    chart.legend.position = "b"
    chart.y_axis.numFmt = "0.00"
    chart.y_axis.scaling.min = 0
    chart.x_axis.numFmt = "[h]:mm"
    chart.x_axis.scaling.min = 0
    chart.x_axis.scaling.max = 1
    chart.x_axis.majorUnit = 1.0 / 12.0
    chart.x_axis.tickLblPos = "low"
    chart.display_blanks = "gap"
    chart.visible_cells_only = False
    if helper.max_row == 1 and helper.max_column == 1 and helper["A1"].value is None:
        start_col = 1
    else:
        start_col = helper.max_column + 1
    x_hours = np.arange(ws.max_row - 1, dtype=float) / 4.0
    stats_series = [
        (2, "Media (kW)", "4472C4"),
        (3, "Quantile 5% (kW)", "70AD47"),
        (4, "Quantile 95% (kW)", "ED7D31"),
        (6, "Massimo registrato (kW)", "7030A0"),
    ]
    for offset, (source_col, label, color) in enumerate(stats_series):
        values = np.asarray(
            [ws.cell(row, source_col).value for row in range(2, ws.max_row + 1)],
            dtype=float,
        )
        length = _write_interpolated_series(helper, start_col + 2 * offset,
                                            x_hours, values, label, color)
        y_ref = Reference(helper, min_col=start_col + 2 * offset + 1,
                          min_row=2, max_row=length + 1)
        x_ref = Reference(helper, min_col=start_col + 2 * offset,
                          min_row=2, max_row=length + 1)
        series = Series(y_ref, x_ref, title=label)
        series.marker.symbol = "none"
        series.graphicalProperties.line.solidFill = color
        series.graphicalProperties.line.width = 26000
        chart.series.append(series)

    contract_col = start_col + 8
    contract_length = _write_interpolated_series(
        helper, contract_col, np.array([0.0, 24.0]),
        np.array([CONTRACT_POWER_KW, CONTRACT_POWER_KW]),
        "Potenza contrattuale 4,5 kW", "C00000", contract=True,
    )
    contract = Series(
        Reference(helper, min_col=contract_col + 1, min_row=2, max_row=contract_length + 1),
        Reference(helper, min_col=contract_col, min_row=2, max_row=contract_length + 1),
        title="Potenza contrattuale 4,5 kW",
    )
    contract.marker.symbol = "none"
    contract.graphicalProperties.line.solidFill = "C00000"
    contract.graphicalProperties.line.width = 20000
    contract.graphicalProperties.line.prstDash = "sysDash"
    chart.series.append(contract)
    ws.add_chart(chart, "I2")
    ws.column_dimensions["I"].width = 3


PROFILE_COLORS = [
    "4472C4", "ED7D31", "70AD47", "A5A5A5", "FFC000", "5B9BD5",
    "C55A11", "548235", "8064A2", "2F5597", "BF9000", "70AD47",
    "264478", "9E480E", "43682B", "7F6000", "7030A0", "0070C0",
    "C00000", "00A6A6", "8FAADC", "F4B183", "A9D18E", "B4C7E7",
    "D6A5A5", "A6A6A6", "FFD966", "8DD3C7", "BEBADA", "FB8072",
    "80B1D3",
]


def add_daily_profiles_chart(wb: Workbook, ws, daily_profiles: list[dict], title: str) -> None:
    """Aggiunge i profili giornalieri PCHIP; i fogli dati originali restano intatti."""
    if not daily_profiles:
        return
    helper = wb.create_sheet("Dati grafici")
    helper.sheet_state = "hidden"
    chart = ScatterChart()
    chart.scatterStyle = "line"
    chart.title = title
    chart.style = 13
    chart.x_axis.title = "Ora locale / durata trascorsa (hh:mm)"
    chart.y_axis.title = "Potenza media (kW)"
    chart.x_axis.numFmt = "[h]:mm"
    chart.x_axis.scaling.min = 0
    maximum_hours = max(float(profile["Ora (h)"][-1]) + 0.25 for profile in daily_profiles)
    chart.x_axis.scaling.max = maximum_hours / 24.0
    chart.x_axis.majorUnit = 2.0 / 24.0
    chart.y_axis.numFmt = "0.0"
    chart.y_axis.scaling.min = 0
    maximum_power_values = [
        float(np.nanmax(profile["Potenza (kW)"]))
        for profile in daily_profiles if np.isfinite(profile["Potenza (kW)"]).any()
    ]
    maximum_power = max(maximum_power_values, default=0.0)
    chart.y_axis.scaling.max = max(CONTRACT_POWER_KW + 0.5, math.ceil(maximum_power + 0.5))
    chart.height = 15
    chart.width = 31
    chart.legend.position = "b"
    chart.display_blanks = "gap"
    chart.visible_cells_only = False

    for i, profile in enumerate(daily_profiles):
        x_values = profile["Ora (h)"]
        y_values = profile["Potenza (kW)"]
        curves = pchip_interpolate(x_values, y_values, subdivisions=4)
        points: list[tuple[float | None, float | None]] = []
        for segment_index, (x_dense, y_dense) in enumerate(curves):
            if segment_index:
                points.append((None, None))
            points.extend((float(x / 24.0), float(y)) for x, y in zip(x_dense, y_dense))
        if not points:
            points.append((None, None))

        x_col, y_col = 2 * i + 1, 2 * i + 2
        label = profile["Giorno"].strftime("%d/%m")
        helper.cell(1, x_col, f"{label} x")
        helper.cell(1, y_col, label)
        for row_idx, (x_value, y_value) in enumerate(points, start=2):
            helper.cell(row_idx, x_col, x_value)
            helper.cell(row_idx, y_col, y_value)
        series = Series(
            Reference(helper, min_col=y_col, min_row=2, max_row=len(points) + 1),
            Reference(helper, min_col=x_col, min_row=2, max_row=len(points) + 1),
            title=label,
        )
        series.marker.symbol = "circle"
        series.marker.size = 2
        series.graphicalProperties.line.solidFill = PROFILE_COLORS[i % len(PROFILE_COLORS)]
        series.graphicalProperties.line.width = 10500
        chart.series.append(series)

    contract_x_col, contract_y_col = 2 * len(daily_profiles) + 1, 2 * len(daily_profiles) + 2
    helper.cell(1, contract_x_col, "Contratto x")
    helper.cell(1, contract_y_col, "Potenza contrattuale 4,5 kW")
    for row_idx, x in enumerate((0.0, maximum_hours / 24.0), start=2):
        helper.cell(row_idx, contract_x_col, x)
        helper.cell(row_idx, contract_y_col, CONTRACT_POWER_KW)
    contract = Series(
        Reference(helper, min_col=contract_y_col, min_row=2, max_row=3),
        Reference(helper, min_col=contract_x_col, min_row=2, max_row=3),
        title="Potenza contrattuale 4,5 kW",
    )
    contract.marker.symbol = "none"
    contract.graphicalProperties.line.solidFill = "C00000"
    contract.graphicalProperties.line.width = 19000
    contract.graphicalProperties.line.prstDash = "sysDash"
    chart.series.append(contract)
    ws.add_chart(chart, "A35")


def write_energy_summary(ws, summary: dict, start_row: int | None = None,
                         start_col: int = 1) -> None:
    start_row = start_row or ws.max_row + 3
    ws.cell(start_row, start_col, "Riepilogo energetico")
    ws.cell(start_row, start_col).font = Font(bold=True, color="1F1F1F", size=12)
    rows = [
        ("Potenza contrattuale (kW)", summary["Potenza contrattuale (kW)"], "Valore contrattuale"),
        ("Energia consumata nel periodo (kWh)", summary["Energia periodo (kWh)"], "Calcolata dai valori originali CSV"),
        ("Energia consumata nel periodo (MWh)", summary["Energia periodo (MWh)"], "Calcolata dai valori originali CSV"),
        ("Consumo annuo (kWh)", summary["Consumo annuo (kWh)"], summary["Tipo consumo annuo"]),
        ("Consumo annuo (MWh)", summary["Consumo annuo (MWh)"], summary["Tipo consumo annuo"]),
        ("Periodo osservato", f"{summary['Dal']:%d/%m/%Y} - {summary['Al']:%d/%m/%Y}", ""),
        ("Giorni osservati", summary["Giorni osservati"], f"{summary['Giorni attesi nel periodo']} giorni attesi nel periodo"),
        ("Metodo annualizzazione", summary["Metodo stima"], ""),
        ("Giorni mancanti", ", ".join(d.strftime("%d/%m/%Y") for d in summary["Giorni mancanti"]) or "nessuno", ""),
    ]
    headers = ["Indicatore", "Valore", "Nota"]
    for col, value in enumerate(headers, start=start_col):
        cell = ws.cell(start_row + 1, col, value)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.font = Font(bold=True)
    for offset, row in enumerate(rows, start=2):
        for col, value in enumerate(row, start=start_col):
            cell = ws.cell(start_row + offset, col, value)
            if isinstance(value, float):
                cell.number_format = "#,##0.00"
    for col, width in zip(range(start_col, start_col + 3), (40, 70, 55)):
        letter = get_column_letter(col)
        ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, width)


def create_seasonal_workbook(
    seasonal_stats: dict[str, pd.DataFrame | None], checks: list[dict], output: Path,
    energy_summary: dict | None = None,
) -> None:
    """Scrive statistiche e grafici aggregati, indicando i periodi assenti."""
    wb = Workbook()
    wb.remove(wb.active)
    stats_helper = wb.create_sheet("Dati statistici")
    stats_helper.sheet_state = "hidden"
    for season in SEASONS:
        ws = wb.create_sheet(season)
        stats = seasonal_stats[season]
        if stats is None:
            ws.append(["Periodo senza dati disponibili"])
            ws["A1"].font = Font(bold=True)
        else:
            write_dataframe(ws, stats)
            add_statistics_chart(wb, ws, f"Profilo statistico - {season}", stats_helper)
        ws.sheet_view.showGridLines = False

    ws_checks = wb.create_sheet("Controlli")
    write_dataframe(ws_checks, pd.DataFrame(checks))
    ws_checks.sheet_view.showGridLines = False
    if energy_summary is not None:
        ws_summary = wb.create_sheet("Riepilogo")
        write_energy_summary(ws_summary, energy_summary, start_row=1)
        ws_summary.sheet_view.showGridLines = False
    wb.properties.title = "Analisi consumi - profili stagionali"
    wb.properties.subject = "Statistiche aggregate per periodo stagionale"
    wb.properties.creator = "Analisi Consumi"
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def create_workbook(profiles: pd.DataFrame, stats: pd.DataFrame,
                    quality: list[dict], output: Path, source_name: str,
                    daily_plot_profiles: list[dict] | None = None,
                    energy_summary: dict | None = None) -> None:
    wb = Workbook()
    ws_profiles = wb.active
    ws_profiles.title = "Profili kW"
    write_dataframe(ws_profiles, profiles, date_columns={"Giorno"})
    ws_profiles.sheet_view.showGridLines = False

    ws_stats = wb.create_sheet("Statistiche")
    write_dataframe(ws_stats, stats)
    ws_stats.sheet_view.showGridLines = False

    stats_title = f"Profilo statistico - {source_name}"
    profile_title = "Profili giornalieri - campioni originali e PCHIP"
    if energy_summary is not None:
        energy_label = f"Energia periodo: {energy_summary['Energia periodo (kWh)']:.1f} kWh"
        stats_title += f"\n{energy_label} | Potenza contrattuale: 4,5 kW"
        profile_title += f"\n{energy_label} | Potenza contrattuale: 4,5 kW"
    ws_quality = wb.create_sheet("Controlli")
    quality_df = pd.DataFrame(quality)
    write_dataframe(ws_quality, quality_df, date_columns={"Giorno"})
    if energy_summary is not None:
        write_energy_summary(ws_quality, energy_summary, start_col=6)
    ws_quality.sheet_view.showGridLines = False

    stats_helper = wb.create_sheet("Dati statistici")
    stats_helper.sheet_state = "hidden"
    add_statistics_chart(wb, ws_stats, stats_title, stats_helper)
    if daily_plot_profiles is not None:
        add_daily_profiles_chart(wb, ws_profiles, daily_plot_profiles, profile_title)

    wb.properties.title = f"Analisi consumi - {source_name}"
    wb.properties.subject = "Profili giornalieri e statistiche di consumo"
    wb.properties.creator = "Analisi Consumi"
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def _draw_pchip_line(ax, x_hours: np.ndarray, values: np.ndarray, color: str,
                     linewidth: float, label: str) -> list[tuple[np.ndarray, np.ndarray]]:
    segments = pchip_interpolate(x_hours, values, subdivisions=4)
    for index, (curve_x, curve_y) in enumerate(segments):
        ax.plot(curve_x * 4.0, curve_y, color=color, linewidth=linewidth,
                label=label if index == 0 else None)
    return segments


def _plot_statistics(stats: pd.DataFrame, title: str, output: Path, summary: dict | None = None) -> None:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    x_hours = np.arange(len(stats), dtype=float) / 4.0
    mean = stats["Media (kW)"].to_numpy(dtype=float)
    q05 = stats["Quantile 5% (kW)"].to_numpy(dtype=float)
    q95 = stats["Quantile 95% (kW)"].to_numpy(dtype=float)
    maximum = stats["Max (kW)"].to_numpy(dtype=float)
    fig, ax = plt.subplots(figsize=(11.5, 5.6))
    lower_segments = pchip_interpolate(x_hours, q05, subdivisions=4)
    upper_segments = pchip_interpolate(x_hours, q95, subdivisions=4)
    for index, ((lower_x, lower_y), (upper_x, upper_y)) in enumerate(
        zip(lower_segments, upper_segments)
    ):
        if np.array_equal(lower_x, upper_x):
            ax.fill_between(lower_x * 4.0, lower_y, upper_y, color="#AFC8E8",
                            alpha=0.55,
                            label="Intervallo Q5-Q95" if index == 0 else None)
    _draw_pchip_line(ax, x_hours, mean, "#245A8D", 2.0, "Media")
    _draw_pchip_line(ax, x_hours, maximum, "#7030A0", 1.6, "Massimo registrato")
    ax.axhline(CONTRACT_POWER_KW, color="#B33A3A", linewidth=1.5,
               linestyle="--", label="Potenza contrattuale 4,5 kW")
    tick_x = list(range(0, INTERVALS_PER_DAY + 1, 8))
    tick_labels = [f"{hour:02d}:00" for hour in range(0, 25, 2)]
    ax.set_xticks(tick_x, tick_labels)
    ax.set_xlim(0, 96)
    ax.set_xlabel("Ora del giorno")
    ax.set_ylabel("Potenza media (kW)")
    ax.set_title(title, loc="left", weight="bold", pad=18)
    if summary is not None:
        subtitle = (
            f"Energia osservata: {summary['Energia periodo (kWh)']:,.1f} kWh  |  "
            f"{summary['Giorni osservati']} giorni  |  "
            f"{chart_annual_label(summary)}"
        )
        ax.text(0, 1.02, subtitle, transform=ax.transAxes, fontsize=8.5, color="#4B5563")
    ax.grid(True, color="#DCE3EA", linewidth=0.65)
    ax.set_axisbelow(True)
    ax.set_ylim(bottom=0)
    ax.yaxis.set_major_formatter(matplotlib.ticker.StrMethodFormatter("{x:,.1f}"))
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.19), ncol=4,
              frameon=False, fontsize=8.5)
    fig.subplots_adjust(top=0.82, bottom=0.25, left=0.09, right=0.98)
    fig.savefig(output, dpi=220, facecolor="white")
    plt.close(fig)


def chart_annual_label(summary: dict) -> str:
    """Testo breve per le immagini quando non è disponibile una stima annua."""
    if summary["Consumo annuo (kWh)"] is None:
        return "NA"
    return summary["Tipo consumo annuo"]


def _plot_daily_profiles(daily_profiles: list[dict], title: str, output: Path) -> None:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    fig, ax = plt.subplots(figsize=(11.5, 8.4))
    maximum_hours = max(float(profile["Ora (h)"][-1]) + 0.25 for profile in daily_profiles)
    for i, profile in enumerate(daily_profiles):
        x = profile["Ora (h)"]
        values = profile["Potenza (kW)"]
        color = f"#{PROFILE_COLORS[i % len(PROFILE_COLORS)]}"
        segments = pchip_interpolate(x, values, subdivisions=4)
        label = profile["Giorno"].strftime("%d/%m")
        if profile["Nota"].startswith("100 intervalli"):
            label += " (25 h)"
        first_segment = True
        for x_dense, y_dense in segments:
            ax.plot(x_dense, y_dense, color=color, linewidth=1.15, alpha=0.85,
                    label=label if first_segment else None)
            first_segment = False
        if first_segment:
            ax.plot([], [], color=color, linewidth=1.15, label=label)
        valid = np.isfinite(values)
        ax.scatter(x[valid], values[valid], color=color, s=5, alpha=0.65, zorder=3)
    ax.axhline(CONTRACT_POWER_KW, color="#B33A3A", linewidth=1.4,
               linestyle="--", label="Potenza contrattuale 4,5 kW")
    tick_values = list(np.arange(0, 24, 2.0))
    tick_values.append(24.0 if maximum_hours <= 24 else maximum_hours)
    ax.set_xticks(tick_values, [f"{int(round(t)):02d}:00" if float(t).is_integer()
                               else f"{t:04.1f}" for t in tick_values])
    ax.set_xlim(0, maximum_hours)
    ax.set_ylim(bottom=0)
    ax.set_xlabel("Ora locale (00:00-24:00)" if maximum_hours <= 24 else
                   "Tempo trascorso (giornata da 25 ore per il cambio ora)")
    ax.set_ylabel("Potenza media (kW)")
    ax.set_title(title, loc="left", weight="bold", pad=12)
    ax.grid(True, color="#DCE3EA", linewidth=0.65)
    ax.set_axisbelow(True)
    ax.yaxis.set_major_formatter(matplotlib.ticker.StrMethodFormatter("{x:,.1f}"))
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.12), ncol=7,
              frameon=False, fontsize=8.0, handlelength=1.8, columnspacing=0.8)
    fig.subplots_adjust(bottom=0.23, top=0.9, left=0.09, right=0.98)
    fig.savefig(output, dpi=220, facecolor="white", bbox_inches="tight")
    plt.close(fig)


def _summary_text(summary: dict) -> str:
    energy = f"{summary['Energia periodo (kWh)']:,.1f} kWh"
    if summary["Consumo annuo (kWh)"] is None:
        annual = f"NA: {summary['Metodo stima']}"
    else:
        annual = (
            f"{summary['Tipo consumo annuo']}: {summary['Consumo annuo (kWh)']:,.1f} kWh "
            f"({summary['Consumo annuo (MWh)']:,.2f} MWh)"
        )
    return (
        f"Energia nel periodo: {energy}. Periodo: {summary['Dal']:%d/%m/%Y}-"
        f"{summary['Al']:%d/%m/%Y} ({summary['Giorni osservati']} giorni osservati). "
        f"Potenza contrattuale: {CONTRACT_POWER_KW:.1f} kW. {annual}"
    )


def generate_pdf_report(
    monthly_reports: list[dict], seasonal_stats: dict[str, pd.DataFrame | None],
    seasonal_checks: list[dict], seasonal_energy: dict[str, dict],
    overall_summary: dict, output: Path,
) -> Path:
    """Compone il riepilogo A4 con grafici mensili, giornalieri e stagionali."""
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        Image, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle,
    )
    from reportlab.pdfgen import canvas

    output.parent.mkdir(parents=True, exist_ok=True)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="ReportTitle", parent=styles["Title"], fontName="Helvetica-Bold",
                              fontSize=26, leading=31, textColor=colors.HexColor("#17365D"),
                              alignment=TA_LEFT, spaceAfter=12))
    styles.add(ParagraphStyle(name="Section", parent=styles["Heading1"], fontName="Helvetica-Bold",
                              fontSize=17, leading=21, textColor=colors.HexColor("#17365D"),
                              spaceBefore=4, spaceAfter=9))
    styles.add(ParagraphStyle(name="Subsection", parent=styles["Heading2"], fontSize=12,
                              leading=15, textColor=colors.HexColor("#245A8D"), spaceAfter=5))
    styles.add(ParagraphStyle(name="SmallNote", parent=styles["BodyText"], fontSize=8.5,
                              leading=12, textColor=colors.HexColor("#4B5563"), spaceAfter=5))
    styles.add(ParagraphStyle(name="CoverMetric", parent=styles["BodyText"], fontSize=11,
                              leading=16, spaceAfter=4))

    def page_footer(pdf_canvas, doc):
        pdf_canvas.saveState()
        width, _ = A4
        pdf_canvas.setStrokeColor(colors.HexColor("#DCE3EA"))
        pdf_canvas.line(18 * mm, 15 * mm, width - 18 * mm, 15 * mm)
        pdf_canvas.setFont("Helvetica", 8)
        pdf_canvas.setFillColor(colors.HexColor("#687385"))
        pdf_canvas.drawString(18 * mm, 10 * mm, "Analisi Consumi Enel")
        pdf_canvas.drawRightString(width - 18 * mm, 10 * mm, f"Pagina {doc.page}")
        pdf_canvas.restoreState()

    with tempfile.TemporaryDirectory(prefix="analisi_pdf_", dir=output.parent) as temp_dir:
        temp = Path(temp_dir)
        os.environ["MPLCONFIGDIR"] = str(temp / "mplconfig")
        Path(os.environ["MPLCONFIGDIR"]).mkdir(parents=True, exist_ok=True)
        story = [
            Spacer(1, 34 * mm),
            Paragraph("Analisi dei consumi elettrici", styles["ReportTitle"]),
            Paragraph(
                f"Periodo osservato: {overall_summary['Dal']:%d/%m/%Y} - "
                f"{overall_summary['Al']:%d/%m/%Y}", styles["Subsection"]
            ),
            Spacer(1, 8 * mm),
            Paragraph("Riepilogo", styles["Section"]),
        ]
        annual_text = (
            f"{chart_annual_label(overall_summary)}: "
            f"{overall_summary['Consumo annuo (kWh)']:,.1f} kWh "
            f"({overall_summary['Consumo annuo (MWh)']:,.2f} MWh)"
            if overall_summary["Consumo annuo (kWh)"] is not None
            else chart_annual_label(overall_summary)
        )
        metric_rows = [
            ["Potenza contrattuale", f"{CONTRACT_POWER_KW:.1f} kW"],
            ["Energia consumata nel periodo", f"{overall_summary['Energia periodo (kWh)']:,.1f} kWh"],
            ["Consumo annuo", annual_text],
            ["Giorni osservati", str(overall_summary["Giorni osservati"])],
            ["Mesi disponibili", ", ".join(MONTH_NAMES[m] for _, m in overall_summary["Mesi disponibili"])],
        ]
        metric_table = Table(metric_rows, colWidths=[57 * mm, 105 * mm], hAlign="LEFT")
        metric_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF1F8")),
            ("TEXTCOLOR", (0, 0), (0, -1), colors.HexColor("#17365D")),
            ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 10),
            ("LEADING", (0, 0), (-1, -1), 14),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#D1DCE8")),
            ("INNERGRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D1DCE8")),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 7),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ]))
        story += [metric_table, Spacer(1, 7 * mm)]
        if overall_summary["Tipo consumo annuo"] == "STIMA indicativa":
            story.append(Paragraph(
                "<b>STIMA, non dato misurato.</b> " + overall_summary["Metodo stima"],
                styles["SmallNote"],
            ))
        elif overall_summary["Consumo annuo (kWh)"] is None:
            story.append(Paragraph(overall_summary["Metodo stima"], styles["SmallNote"]))
        story.append(Paragraph(
            "Le statistiche stagionali aggregano i profili giornalieri disponibili; "
            "i mesi assenti o parziali sono riportati nelle sezioni successive.",
            styles["SmallNote"],
        ))

        story += [PageBreak(), Paragraph("Completezza e metodo", styles["Section"])]
        monthly_rows = [["Mese", "Periodo", "Giorni", "Energia (kWh)", "Giorni mancanti"]]
        for report in monthly_reports:
            summary = report["energy_summary"]
            missing = len(summary["Giorni mancanti"])
            monthly_rows.append([
                report["name"],
                f"{summary['Dal']:%d/%m/%Y}-{summary['Al']:%d/%m/%Y}",
                str(summary["Giorni osservati"]),
                f"{summary['Energia periodo (kWh)']:,.1f}", str(missing),
            ])
        table = Table(monthly_rows, colWidths=[29 * mm, 42 * mm, 18 * mm, 34 * mm, 28 * mm], repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#17365D")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8.5),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D1DCE8")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F7FA")]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        story += [table, Spacer(1, 7 * mm), Paragraph("Note metodologiche", styles["Subsection"])]
        methods = [
            "Le CSV contengono kWh per intervallo di 15 minuti; la potenza media è kWh x 4.",
            "L'energia del periodo è sommata dai valori originali CSV; i campi NaN sono esclusi e non diventano zero.",
            "Le statistiche per intervallo sono calcolate sui profili giornalieri in kW, ignorando i NaN.",
            "Nel passaggio primaverile sono esclusi i quattro quarti d'ora inesistenti. Nel ritorno all'ora solare le statistiche mantengono la ricomposizione già adottata; per il grafico giornaliero il profilo 100-intervalli è rappresentato in sequenza su 25 ore.",
            "PCHIP è usato esclusivamente per disegnare curve tra campioni consecutivi finiti; attraversa esattamente ogni campione e non collega intervalli separati da NaN. I valori tabellari e i calcoli restano quelli originali.",
            "La stima annuale è mostrata solo con almeno 180 giorni osservati distribuiti sui tre periodi stagionali; resta indicativa se l'anno o alcune stagioni non sono completi.",
        ]
        for item in methods:
            story.append(Paragraph("- " + item, styles["SmallNote"]))
        for check in seasonal_checks:
            story.append(Paragraph(
                f"{check['Periodo']}: {check['Stato']}; mesi disponibili: "
                f"{check['Mesi disponibili']}; mancanti: {check['Mesi mancanti']}.",
                styles["SmallNote"],
            ))

        for i, report in enumerate(monthly_reports):
            stats_png = temp / f"mese_{i}_statistiche.png"
            daily_png = temp / f"mese_{i}_profili.png"
            _plot_statistics(report["stats"], f"Profilo statistico mensile - {report['name']}",
                             stats_png, report["energy_summary"])
            _plot_daily_profiles(report["daily_plot_profiles"],
                                 f"Profili giornalieri - {report['name']}", daily_png)

            story += [PageBreak(), Paragraph(f"Analisi mensile - {report['name']}", styles["Section"]),
                      Paragraph(_summary_text(report["energy_summary"]), styles["SmallNote"])]
            notes = [q for q in report["quality"] if q["Nota"] != "normale"]
            if report["energy_summary"]["Giorni mancanti"]:
                days = ", ".join(d.strftime("%d/%m") for d in report["energy_summary"]["Giorni mancanti"][:20])
                story.append(Paragraph(f"Giorni mancanti nel periodo: {days}.", styles["SmallNote"]))
            if notes:
                text = "; ".join(f"{q['Giorno']:%d/%m}: {q['Nota']}" for q in notes)
                story.append(Paragraph(f"Note DST/qualità: {text}.", styles["SmallNote"]))
            story += [Image(str(stats_png), width=174 * mm, height=85 * mm),
                      PageBreak(), Paragraph(f"Profili giornalieri - {report['name']}", styles["Section"]),
                      Paragraph(
                          "Ogni linea passa per i campioni misurati (marcatori); la linea tra i campioni usa PCHIP. I tratti mancanti restano interrotti.",
                          styles["SmallNote"]),
                      Image(str(daily_png), width=174 * mm, height=127 * mm)]

        for season in SEASONS:
            stats = seasonal_stats[season]
            check = next(c for c in seasonal_checks if c["Periodo"] == season)
            season_summary = seasonal_energy.get(season)
            story += [PageBreak(), Paragraph(f"Analisi stagionale - {season}", styles["Section"])]
            story.append(Paragraph(
                f"Copertura: {check['Stato']}. Mesi disponibili: {check['Mesi disponibili']}. "
                f"Mesi mancanti: {check['Mesi mancanti']}.", styles["SmallNote"]))
            if season_summary:
                story.append(Paragraph(_summary_text(season_summary), styles["SmallNote"]))
            if stats is None:
                story.append(Paragraph("Nessun dato disponibile per questo periodo.", styles["BodyText"]))
            else:
                season_png = temp / f"stagione_{season.lower()}.png"
                _plot_statistics(stats, f"Profilo statistico - {season}", season_png, season_summary)
                story.append(Image(str(season_png), width=174 * mm, height=85 * mm))
                stat_table_rows = [["Indicatore", "Risultato"]]
                stat_table_rows += [
                    ["Giornate aggregate", str(check["Giornate aggregate"])],
                    ["Intervalli giornalieri", "96 (con NaN esclusi dai calcoli)"],
                ]
                season_table = Table(stat_table_rows, colWidths=[62 * mm, 100 * mm])
                season_table.setStyle(TableStyle([
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EAF1F8")),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#D1DCE8")),
                    ("FONTSIZE", (0, 0), (-1, -1), 9),
                ]))
                story.append(season_table)

        def canvas_factory(filename, **kwargs):
            kwargs["pageCompression"] = 0
            return canvas.Canvas(filename, **kwargs)

        doc = SimpleDocTemplate(
            str(output), pagesize=A4, rightMargin=18 * mm, leftMargin=18 * mm,
            topMargin=17 * mm, bottomMargin=20 * mm,
            title="Analisi dei consumi elettrici", author="Analisi Consumi",
        )
        doc.build(story, onFirstPage=page_footer, onLaterPages=page_footer, canvasmaker=canvas_factory)
    return output


def generate_directory_reports(source_dir: Path, output_dir: Path) -> Path:
    """Genera i report mensili e il workbook aggregato stagionale per una cartella."""
    csv_files = sorted(source_dir.glob("*.csv"))
    if not csv_files:
        raise ValueError(f"Nessun CSV trovato in {source_dir}")

    monthly_profiles: dict[int, list[pd.DataFrame]] = {}
    monthly_reports: list[dict] = []
    raw_frames: list[pd.DataFrame] = []
    for source in csv_files:
        raw = read_month_csv(source)
        profiles, quality = build_profiles(raw)
        daily_plot_profiles = build_daily_plot_profiles(raw)
        stats = make_statistics(profiles)
        energy_summary = summarize_energy(raw)
        month = int(profiles["Giorno"].iloc[0].month)
        monthly_profiles.setdefault(month, []).append(profiles)
        output = output_dir / f"{source.stem.removeprefix('ExportData_')}_analisi.xlsx"
        create_workbook(
            profiles, stats, quality, output,
            source_name=source.stem.replace("ExportData_", "").capitalize(),
            daily_plot_profiles=daily_plot_profiles,
            energy_summary=energy_summary,
        )
        print(f"Creato: {output.resolve()} ({len(profiles)} profili)")
        monthly_reports.append({
            "name": source.stem.replace("ExportData_", "").capitalize(),
            "raw": raw,
            "profiles": profiles,
            "quality": quality,
            "daily_plot_profiles": daily_plot_profiles,
            "stats": stats,
            "energy_summary": energy_summary,
        })
        raw_frames.append(raw)

    seasonal_stats, checks = make_seasonal_statistics(monthly_profiles)
    all_raw = pd.concat(raw_frames, ignore_index=True)
    overall_summary = summarize_energy(all_raw)
    seasonal_energy = {
        season: summarize_energy(all_raw.loc[all_raw["Giorno"].dt.month.isin(months)])
        if all_raw["Giorno"].dt.month.isin(months).any() else None
        for season, months in SEASONS.items()
    }
    seasonal_output = output_dir / "stagioni_analisi.xlsx"
    create_seasonal_workbook(seasonal_stats, checks, seasonal_output, overall_summary)
    print(f"Creato: {seasonal_output.resolve()}")
    for check in checks:
        print(
            f"{check['Periodo']}: {check['Stato']}; "
            f"mesi disponibili: {check['Mesi disponibili']}; "
            f"mesi mancanti: {check['Mesi mancanti']}"
        )
    monthly_reports.sort(key=lambda report: report["raw"]["Giorno"].min())
    pdf_output = output_dir / "pdf" / "analisi_consumi.pdf"
    generate_pdf_report(monthly_reports, seasonal_stats, checks, seasonal_energy,
                        overall_summary, pdf_output)
    print(f"Creato: {pdf_output.resolve()}")
    return pdf_output


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Genera Excel con profili kW, statistiche e grafico media/Q5/Q95."
    )
    parser.add_argument("csv", type=Path, nargs="?", help="Percorso del CSV mensile Enel")
    parser.add_argument("-o", "--output", type=Path, help="Percorso XLSX di output")
    parser.add_argument("--directory", type=Path, help="Elabora tutti i CSV di una cartella e crea anche il report stagionale")
    parser.add_argument("--output-dir", type=Path, help="Cartella dei report in modalità --directory (default: output)")
    args = parser.parse_args()

    if args.directory:
        try:
            output_dir = args.output_dir or Path("output")
            generate_directory_reports(args.directory.expanduser().resolve(), output_dir.expanduser().resolve())
            return 0
        except Exception as exc:
            print(f"ERRORE: {exc}", file=sys.stderr)
            return 1
    if args.csv is None:
        parser.error("specificare un CSV oppure --directory")

    source = args.csv.expanduser().resolve()
    if not source.exists():
        parser.error(f"File non trovato: {source}")

    try:
        raw = read_month_csv(source)
        profiles, quality = build_profiles(raw)
        stats = make_statistics(profiles)
        daily_plot_profiles = build_daily_plot_profiles(raw)
        energy_summary = summarize_energy(raw)
        output = args.output or source.with_name(f"{source.stem}_analisi.xlsx")
        create_workbook(
            profiles, stats, quality, output,
            source_name=source.stem.replace("ExportData_", "").capitalize(),
            daily_plot_profiles=daily_plot_profiles,
            energy_summary=energy_summary,
        )
        print(f"Creato: {output.resolve()}")
        print(f"Giorni elaborati: {len(profiles)}")
        print(f"Intervalli statistici: {len(stats)}")
        dst = [q for q in quality if q["Righe CSV"] > 1]
        if dst:
            print("Giorni con righe duplicate ricomposte:")
            for item in dst:
                print(f"  {item['Giorno']:%d/%m/%Y}: {item['Nota']}")
        return 0
    except Exception as exc:
        print(f"ERRORE: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
