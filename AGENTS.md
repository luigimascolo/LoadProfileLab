# Istruzioni progetto per Codex

- Mantieni il progetto compatibile con Windows 11 e Python 3.
- Non introdurre formule Excel: le statistiche devono essere calcolate in Python e scritte come valori numerici.
- Il CSV Enel usa `;`, date `gg/mm/aaaa` e decimali con virgola.
- Non scartare silenziosamente righe o valori anomali: segnala le anomalie nel foglio `Controlli` o con un errore chiaro.
- Mantieni la gestione DST documentata nel README e coperta da test.
- Prima di modificare il parser, verifica il comportamento sui CSV di `data/raw`.

- L'ambiente virtuale deve risiedere in `C:\\PythonEnvs\\AnalisiConsumi`, mai dentro la cartella del progetto.
