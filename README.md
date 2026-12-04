# Analisi Consumi Enel

Script per trasformare estrazioni mensili CSV Enel in report Excel e PDF con:

1. **Profili kW** – un profilo per giorno, con potenza media per intervallo di 15 minuti.
2. **Statistiche** – media, quantile 5%, quantile 95%, minimo, massimo e numero di valori per ciascun intervallo.
3. **Grafico statistico** – media, Q5, Q95, massimo registrato e linea di riferimento della potenza contrattuale (4,5 kW).
4. **Controlli** – riepilogo dei giorni elaborati e delle giornate gestite per il cambio dell'ora.
5. **Profili giornalieri** – tutti i profili mensili sovrapposti, con curva PCHIP che attraversa i campioni senza cambiarli.

Le statistiche sono calcolate in Python e salvate come **valori numerici**, non come formule Excel. I campioni originali restano nel foglio `Profili kW`; l'interpolazione PCHIP viene usata solo per disegnare la linea tra campioni consecutivi finiti.

## Requisiti

- Windows 10/11
- Python 3.11 o successivo
- Dipendenze elencate in `requirements.txt` (NumPy, pandas, openpyxl, SciPy, Matplotlib, ReportLab)
- Codex può aprire questa cartella come progetto.

## Ambiente virtuale dedicato

Apri un terminale nella cartella del progetto ed esegui una sola volta:

```bat
setup_venv.bat
```

Lo script crea l'ambiente virtuale esternamente al progetto, in:

```text
C:\PythonEnvs\AnalisiConsumi
```

Le dipendenze vengono installate in quell'ambiente, senza modificare il Python globale e senza creare `.venv` dentro la cartella del progetto.

Per attivarlo manualmente:

```bat
.venv\Scripts\activate
```

## Esecuzione su un singolo mese

Con ambiente virtuale attivo:

```bat
python genera_report.py data/raw/ExportData_ottobre.csv
```

Il file viene creato accanto al CSV, con suffisso `_analisi.xlsx`.

Per scegliere esplicitamente il percorso:

```bat
python genera_report.py data/raw/ExportData_ottobre.csv -o output/ottobre.xlsx
```

È disponibile anche il wrapper Windows:

```bat
run_month.bat data\raw\ExportData_ottobre.csv
```

Ogni CSV mensile viene elaborato indipendentemente; non è necessario concatenare i mesi.
Per generare in un'unica esecuzione tutti i report mensili, il report stagionale e il PDF:

```bat
python genera_report.py --directory data/raw --output-dir output
```

I report mensili conservano i fogli `Profili kW`, `Statistiche` e `Controlli`.
Nel foglio `Profili kW` è aggiunto un grafico sovrapposto di tutti i giorni del mese;
nel foglio `Statistiche` resta il grafico mensile, ora con la soglia contrattuale.
I dati tecnici usati per disegnare le curve sono conservati in un foglio nascosto e
non alterano la tabella originale. Viene inoltre creato `output/stagioni_analisi.xlsx`
con i fogli `Estate`, `Transitorio`, `Inverno`, `Controlli` e `Riepilogo`. I fogli
stagionali riportano statistiche per intervallo e grafici Media/Q5/Q95, massimo e soglia.
Il foglio `Controlli` elenca i mesi disponibili e mancanti e indica se ogni periodo
è completo, incompleto o assente. Se un periodo non ha dati, il suo foglio lo
segnala esplicitamente e non contiene un grafico vuoto.

Le stagioni sono definite così: estate (giugno–agosto), transitorio
(marzo–maggio e settembre–ottobre), inverno (novembre–febbraio). Le statistiche
stagionali sono calcolate concatenando i profili giornalieri dei mesi disponibili
prima di calcolare media, percentili, minimo, massimo e numerosità. L'inverno
raggruppa i mesi in base al loro nome indipendentemente dall'anno, quindi può
includere dicembre e gennaio/febbraio dell'anno successivo. I valori NaN
sono esclusi dai calcoli e non vengono convertiti in zero. Periodi parziali
mantengono il grafico basato sui dati presenti e sono marcati come incompleti.

Il report PDF è creato in `output/pdf/analisi_consumi.pdf`. Include riepilogo
energetico, copertura e metodo, grafici statistici e profili giornalieri per ogni
mese, grafici stagionali e note DST/NaN. È impaginato in A4 con grafici ad alta
risoluzione.

## Grafici e consumi

- La potenza contrattuale è mostrata come riferimento a 4,5 kW.
- Le statistiche mensili e stagionali mostrano la media, il massimo registrato e le
  curve Q5/Q95; nel PDF l'intervallo Q5–Q95 è anche rappresentato come fascia colorata.
  Il massimo è una curva dedicata e non ha shading.
- I profili giornalieri e le curve statistiche (media, Q5, Q95 e massimo) usano
  PCHIP per la sola rappresentazione. Ogni curva passa per i propri campioni
  originali, senza filtri, smoothing o medie mobili; i tratti sono separati in
  corrispondenza dei NaN. I valori misurati nelle tabelle e usati nei calcoli
  non vengono interpolati.
- La primavera conserva i 92 intervalli validi e lascia un'interruzione per l'ora
  inesistente. Il 25 ottobre viene rappresentato con 100 intervalli sequenziali su
  25 ore; le statistiche continuano a usare la ricomposizione già documentata.
- L'energia del periodo è sommata dai valori kWh del CSV originale, includendo
  entrambe le occorrenze dell'ora ripetuta e senza contare i campi zero di riempimento.
- Il consumo annuo è effettivo solo con tutti i giorni di un anno solare completo.
  In caso contrario è mostrata una `STIMA indicativa` solo se vi sono almeno 180
  giorni osservati distribuiti sui tre periodi stagionali; usa il consumo medio
  per giorno osservato moltiplicato per 365,2425. La stima segnala la copertura
  stagionale incompleta e non è un dato misurato. Se la copertura è inferiore,
  il report dichiara che non è stimabile con sufficiente affidabilità.

## Regole di conversione

Il CSV contiene energia in kWh per intervallo di 15 minuti. La potenza media dell'intervallo è:

`kW = kWh / 0,25 h = kWh * 4`

I valori con virgola decimale vengono interpretati correttamente.

L'export Enel può aggiungere un `;` finale a ogni riga dati, producendo un
campo vuoto oltre ai 97 campi dell'intestazione. Il parser rimuove soltanto
questo campo terminale vuoto; qualsiasi altra differenza nel numero di campi
viene segnalata con il numero della riga CSV.

## Gestione dell'ora legale/solare

- **Ritorno all'ora solare (ultima domenica di ottobre):** l'export osservato può contenere due righe con la stessa data, una con il prefisso della giornata e una con il suffisso. Lo script le ricompone in un unico profilo da 96 intervalli. Dove sono presenti entrambe le letture della fascia ripetuta, usa la loro media. In questo modo le statistiche confrontano fasce civili omogenee e il giorno non viene contato due volte.
- **Passaggio all'ora legale (ultima domenica di marzo):** le fasce 02:00–03:00 non esistono. Poiché il formato esportato ha 96 colonne fisse, lo script marca come mancanti (NaN) i quattro intervalli 02:00–02:15, 02:15–02:30, 02:30–02:45 e 02:45–03:00 di quella data. Non vengono trasformati in consumi pari a zero e non entrano nelle statistiche.
- Le celle vuote restano mancanti. Gli zeri presenti nelle giornate normali restano valori validi.
- Il foglio `Controlli` rende visibili i giorni ricomposti o trattati per il cambio dell'ora.

**Nota sull'assunzione DST:** la gestione descritta è basata sulla struttura osservata nell'estrazione di ottobre 2026 (due righe per il 25/10, con prefisso/suffisso e zeri di riempimento). Se il portale cambia il modo in cui codifica il giorno del cambio ora, il parser dovrà essere adattato e verificato sul nuovo CSV.

## File inclusi

I CSV da giugno a dicembre 2026 sono in `data/raw/` e possono essere usati come campione di verifica. Il CSV di dicembre è parziale (dati fino al 2 dicembre nell'estrazione ricevuta).
