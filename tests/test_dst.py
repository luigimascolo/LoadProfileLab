import sys
import tempfile
import unittest
import warnings
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import ScatterChart

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import genera_report as gr


class DaylightSavingTests(unittest.TestCase):
    def test_csv_trailing_separator_does_not_drop_last_interval(self):
        header = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        values = [str(i / 1000).replace(".", ",") for i in range(96)]
        content = ";".join(header) + "\n"
        content += "01/01/2026;" + ";".join(values) + ";\n"
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1]) as temp_dir:
            path = Path(temp_dir) / "enel.csv"
            path.write_text(content, encoding="utf-8-sig", newline="")
            with warnings.catch_warnings(record=True) as caught:
                warnings.simplefilter("always")
                parsed = gr.read_month_csv(path)

        self.assertEqual(parsed.shape, (1, 97))
        self.assertAlmostEqual(parsed.iloc[0, -1], 0.095)
        self.assertEqual(caught, [])

    def test_unexpected_csv_field_count_is_reported(self):
        header = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        row = ["01/01/2026"] + ["0"] * 95
        content = ";".join(header) + "\n" + ";".join(row) + "\n"
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1]) as temp_dir:
            path = Path(temp_dir) / "malformed.csv"
            path.write_text(content, encoding="utf-8-sig", newline="")
            with self.assertRaisesRegex(ValueError, "riga 2: 96 campi"):
                gr.read_month_csv(path)

    def test_seasonal_statistics_pool_daily_profiles_and_mark_missing_periods(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        june = pd.DataFrame(
            [[pd.Timestamp("2026-06-01"), *np.zeros(96)]], columns=columns
        )
        july = pd.DataFrame(
            [[pd.Timestamp(f"2026-07-0{i}"), *np.full(96, 10.0)] for i in range(1, 4)],
            columns=columns,
        )
        seasonal, checks = gr.make_seasonal_statistics({6: [june], 7: [july]})

        summer = seasonal["Estate"]
        self.assertAlmostEqual(summer.iloc[0]["Media (kW)"], 7.5)
        self.assertEqual(summer.iloc[0]["N valori"], 4)
        self.assertEqual(summer.iloc[0]["Min (kW)"], 0.0)
        self.assertEqual(summer.iloc[0]["Max (kW)"], 10.0)
        self.assertEqual(seasonal["Transitorio"], None)
        self.assertEqual(seasonal["Inverno"], None)
        self.assertEqual([check["Stato"] for check in checks], ["incompleto", "assente", "assente"])

    def test_winter_aggregates_months_across_calendar_years(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        samples = {
            11: pd.DataFrame([[pd.Timestamp("2026-11-30"), *np.full(96, 1.0)]], columns=columns),
            12: pd.DataFrame([[pd.Timestamp("2026-12-01"), *np.full(96, 2.0)]], columns=columns),
            1: pd.DataFrame([[pd.Timestamp("2027-01-01"), *np.full(96, 3.0)]], columns=columns),
            2: pd.DataFrame([[pd.Timestamp("2027-02-01"), *np.full(96, 4.0)]], columns=columns),
        }
        seasonal, checks = gr.make_seasonal_statistics(
            {month: [profile] for month, profile in samples.items()}
        )
        winter = seasonal["Inverno"]
        self.assertEqual(winter.iloc[0]["N valori"], 4)
        self.assertEqual(winter.iloc[0]["Media (kW)"], 2.5)
        self.assertEqual(checks[2]["Stato"], "completo")

    def test_missing_values_are_excluded_from_seasonal_counts(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        profiles = pd.DataFrame(
            [
                [pd.Timestamp("2026-06-01"), *([np.nan] + [4.0] * 95)],
                [pd.Timestamp("2026-07-01"), *([8.0] + [4.0] * 95)],
            ],
            columns=columns,
        )
        seasonal, _ = gr.make_seasonal_statistics({6: [profiles.iloc[:1]], 7: [profiles.iloc[1:]]})
        self.assertEqual(seasonal["Estate"].iloc[0]["N valori"], 1)
        self.assertEqual(seasonal["Estate"].iloc[0]["Media (kW)"], 8.0)

    def test_pchip_passes_exactly_through_original_samples_and_splits_nan(self):
        x = np.arange(96, dtype=float) / 4
        values = 2 + np.sin(x / 3)
        values[40:44] = np.nan
        original = values.copy()
        curves = gr.pchip_interpolate(x, values, subdivisions=5)

        self.assertEqual(len(curves), 2)
        np.testing.assert_array_equal(values, original)
        for sample_index, sample in enumerate(original):
            if not np.isfinite(sample):
                continue
            matches = [
                y[np.flatnonzero(curve_x == x[sample_index])[0]]
                for curve_x, y in curves if np.any(curve_x == x[sample_index])
            ]
            self.assertEqual(matches, [sample])
        self.assertLess(curves[0][0][-1], x[40])
        self.assertGreater(curves[1][0][0], x[43])

    def test_plot_profiles_keep_92_spring_and_100_autumn_intervals(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        first = np.zeros(96)
        second = np.zeros(96)
        first[:12] = np.arange(1, 13)
        second[8:] = np.arange(101, 189)
        autumn_raw = pd.DataFrame(
            [[pd.Timestamp("2026-10-25"), *first],
             [pd.Timestamp("2026-10-25"), *second]], columns=columns
        )
        autumn = gr.build_daily_plot_profiles(autumn_raw)[0]
        expected = np.concatenate((first[:12], second[8:])) * 4
        self.assertEqual(len(autumn["Potenza (kW)" ]), 100)
        np.testing.assert_array_equal(autumn["Potenza (kW)"], expected)
        self.assertEqual(autumn["Ora (h)"][-1], 24.75)

        spring_raw = pd.DataFrame(
            [[pd.Timestamp("2026-03-29"), *np.ones(96)]], columns=columns
        )
        spring = gr.build_daily_plot_profiles(spring_raw)[0]
        self.assertEqual(spring["Intervalli validi"], 92)
        self.assertEqual(len(gr.pchip_interpolate(spring["Ora (h)"], spring["Potenza (kW)"])), 2)

    def test_energy_total_and_annual_estimate_are_explicit(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        short_raw = pd.DataFrame(
            [[pd.Timestamp("2026-01-01"), *np.full(96, 0.1)],
             [pd.Timestamp("2026-01-02"), *np.full(96, 0.2)]], columns=columns
        )
        short = gr.summarize_energy(short_raw)
        self.assertAlmostEqual(short["Energia periodo (kWh)"], 28.8)
        self.assertIsNone(short["Consumo annuo (kWh)"])
        self.assertTrue(short["Tipo consumo annuo"].startswith("NON STIMABILE"))
        self.assertEqual(gr.chart_annual_label(short), "NA")
        self.assertIn("NA:", gr._summary_text(short))
        self.assertNotIn("NON STIMABILE con affidabilità sufficiente", gr._summary_text(short))

        dates = pd.date_range("2026-06-01", "2026-12-01", freq="D")
        full_coverage = pd.DataFrame(
            [[day, *np.full(96, 0.01)] for day in dates], columns=columns
        )
        estimate = gr.summarize_energy(full_coverage)
        self.assertEqual(estimate["Tipo consumo annuo"], "STIMA indicativa")
        self.assertEqual(gr.chart_annual_label(estimate), "STIMA indicativa")
        self.assertAlmostEqual(estimate["Consumo annuo (kWh)"], 0.96 * 365.2425)
        self.assertIn("stagionalità", estimate["Metodo stima"])

    def test_complete_leap_year_is_reported_as_measured_not_estimated(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        dates = pd.date_range("2024-01-01", "2024-12-31", freq="D")
        raw = pd.DataFrame(
            [[day, *np.full(96, 0.005)] for day in dates], columns=columns
        )
        summary = gr.summarize_energy(raw)
        self.assertEqual(summary["Tipo consumo annuo"], "EFFETTIVO")
        self.assertAlmostEqual(summary["Consumo annuo (kWh)"], 0.48 * 366)
        self.assertEqual(summary["Giorni mancanti"], [])

    def test_excel_monthly_and_seasonal_charts_are_created(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        raw = pd.DataFrame(
            [[pd.Timestamp("2026-06-01"), *np.full(96, 0.01)],
             [pd.Timestamp("2026-06-02"), *np.full(96, 0.02)]], columns=columns
        )
        profiles, quality = gr.build_profiles(raw)
        original = profiles.copy(deep=True)
        stats = gr.make_statistics(profiles)
        summary = gr.summarize_energy(raw)
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1]) as temp_dir:
            temp = Path(temp_dir)
            monthly_path = temp / "mese.xlsx"
            gr.create_workbook(
                profiles, stats, quality, monthly_path, "Giugno",
                gr.build_daily_plot_profiles(raw), summary,
            )
            monthly = load_workbook(monthly_path, data_only=True)
            self.assertEqual(monthly.sheetnames[:3], ["Profili kW", "Statistiche", "Controlli"])
            self.assertEqual(len(monthly["Profili kW"]._charts), 1)
            self.assertEqual(len(monthly["Statistiche"]._charts), 1)
            stat_chart = monthly["Statistiche"]._charts[0]
            self.assertIsInstance(stat_chart, ScatterChart)
            self.assertEqual(len(stat_chart.series), 5)
            self.assertIn("Dati statistici", stat_chart.series[3].yVal.numRef.f)
            stat_helper = monthly["Dati statistici"]
            self.assertEqual(stat_helper.sheet_state, "hidden")
            for i, expected in enumerate(stats["Max (kW)"].to_numpy(dtype=float)):
                source_x = i / 96.0
                matches = [
                    stat_helper.cell(row, 8).value
                    for row in range(2, stat_helper.max_row + 1)
                    if stat_helper.cell(row, 7).value is not None
                    and abs(stat_helper.cell(row, 7).value - source_x) < 1e-13
                ]
                self.assertIn(expected, matches)
            self.assertEqual(monthly["Dati grafici"].sheet_state, "hidden")
            np.testing.assert_array_equal(profiles.to_numpy(), original.to_numpy())
            self.assertAlmostEqual(monthly["Profili kW"]["B2"].value, 0.04)

            seasonal_stats, checks = gr.make_seasonal_statistics({6: [profiles]})
            seasonal_path = temp / "stagioni.xlsx"
            gr.create_seasonal_workbook(seasonal_stats, checks, seasonal_path, summary)
            seasonal = load_workbook(seasonal_path, data_only=True)
            self.assertEqual(len(seasonal["Estate"]._charts), 1)
            self.assertIsInstance(seasonal["Estate"]._charts[0], ScatterChart)
            self.assertEqual(len(seasonal["Estate"]._charts[0].series), 5)
            self.assertEqual(len(seasonal["Transitorio"]._charts), 0)
            self.assertAlmostEqual(seasonal["Riepilogo"]["B4"].value, 2.88)

    def test_pdf_generation_includes_report_sections(self):
        columns = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        raw = pd.DataFrame(
            [[pd.Timestamp("2026-06-01"), *np.full(96, 0.01)]], columns=columns
        )
        profiles, quality = gr.build_profiles(raw)
        summary = gr.summarize_energy(raw)
        stats = gr.make_statistics(profiles)
        daily = gr.build_daily_plot_profiles(raw)
        seasonal_stats, checks = gr.make_seasonal_statistics({6: [profiles]})
        with tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1]) as temp_dir:
            pdf_path = Path(temp_dir) / "report.pdf"
            gr.generate_pdf_report(
                [{"name": "Giugno", "raw": raw, "profiles": profiles,
                  "quality": quality, "daily_plot_profiles": daily,
                  "stats": stats, "energy_summary": summary}],
                seasonal_stats, checks, {"Estate": summary}, summary, pdf_path,
            )
            content = pdf_path.read_bytes()
        self.assertTrue(content.startswith(b"%PDF-"))
        self.assertIn(b"Riepilogo", content)
        self.assertIn(b"Analisi mensile", content)
        self.assertIn(b"Analisi stagionale", content)
        self.assertGreaterEqual(content.count(b"/Type /Page"), 5)
        self.assertNotIn(b"NON STIMABILE con affidabilit", content)

    def test_autumn_duplicate_rows_are_merged(self):
        cols = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        first = np.zeros(96)
        second = np.zeros(96)
        first[:12] = np.arange(1, 13)
        second[8:] = np.arange(101, 189)
        raw = pd.DataFrame(
            [
                [pd.Timestamp("2026-10-25"), *first],
                [pd.Timestamp("2026-10-25"), *second],
            ],
            columns=cols,
        )
        profiles, checks = gr.build_profiles(raw)
        self.assertEqual(len(profiles), 1)
        self.assertEqual(checks[0]["Righe CSV"], 2)
        # Intervalli ripetuti (indici 8..11): media dei due valori.
        self.assertAlmostEqual(profiles.iloc[0, 9], ((9 + 101) / 2) * 4)

    def test_spring_missing_hour_is_nan(self):
        cols = ["Giorno"] + [f"slot_{i}" for i in range(96)]
        values = np.ones(96)
        raw = pd.DataFrame(
            [[pd.Timestamp("2026-03-29"), *values]],
            columns=cols,
        )
        profiles, checks = gr.build_profiles(raw)
        self.assertTrue(profiles.iloc[0, 9:13].isna().all())
        self.assertEqual(checks[0]["Intervalli validi"], 92)

    def test_last_sunday(self):
        self.assertEqual(gr.last_sunday(2026, 3), 29)
        self.assertEqual(gr.last_sunday(2026, 10), 25)


if __name__ == "__main__":
    unittest.main()
