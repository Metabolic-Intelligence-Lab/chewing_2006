# Strumenti per i due passi concordati (23 ottobre 2026)

## 1. Ricalcolo dei cicli masticatori sui dati grezzi degli studi precedenti

`recount_cycles.py` legge una cartella (ricorsivamente) di registrazioni del dispositivo in uno dei
due formati, quello della dashboard (`Data,Orario,Dato`) e quello delle catture CoolTerm del 2022
(`HH:MM:SS<TAB>ch1 ch2`), e per ogni file scrive: durata, frequenza di campionamento effettiva,
bout, conteggio legacy (run sopra 1 a.u., algoritmo ufficiale), cicli a picchi, fattore di fusione,
pavimento dell'inviluppo nei bout, frequenza masticatoria e picco spettrale.

```
python3 analysis/tools/recount_cycles.py <cartella_grezzi> --out conteggi.csv          # canale 1 = massetere
python3 analysis/tools/recount_cycles.py <cartella_grezzi> --channel both               # registrazioni bilaterali 2022
```

Cosa cercare per gli studi precedenti:
- **Nutrition 2024 (glucosio, mela 80 g)**: in `2025_Chewing/Assessment of the influence...` c'è solo
  `database.xlsx` con le feature (48 righe: `NUMBER OF CHEWS`, `CYCLE TIME`, ...). I file grezzi
  non sono nella cartella: vanno recuperati dal PC di acquisizione (uno `.txt` per registrazione).
- **JOPM 2025 (nevralgia, mela e carota, 101 soggetti)**: in `2025_Chewing/Articolo Chewing-Nevralgia/analisi`
  c'è `database.xlsx` con le feature per alimento (`Number of chews-mela`, `-carota`, `Frequency (1/s)`),
  non i grezzi. Stessa cosa: recuperare i `.txt` per soggetto e alimento.
- Le 25 catture 2022 del lavoro Biosensors sono spezzoni di 4–19 s con il secondo canale quasi
  sempre a zero: lo strumento le legge, ma non reggono un'analisi.

Una volta ottenuti i grezzi, il confronto fra `legacy_chews` e `peak_cycles` dice, soggetto per
soggetto, quanto i risultati basati sul numero di chew e sul cycle time cambiano con il conteggio
corretto; `work_rate` non cambia.

## 2. Test diretto del crosstalk (clench e apertura senza masticazione)

Protocollo in `Protocollo_test_crosstalk_IT.md`. Analisi con `crosstalk_task.py`:

```
python3 analysis/tools/crosstalk_task.py <registrazione_clench.txt> --task clench
python3 analysis/tools/crosstalk_task.py <registrazione_apertura.txt> --task open
python3 analysis/tools/crosstalk_task.py <cartella> --task clench            # tutti i .txt della cartella
```

Per ogni burst del canale attivo riporta il rapporto passivo/attivo (frazione di crosstalk), il
picco di cross-correlazione e il lag. Il numero da confrontare con il manoscritto è il rapporto
submentale/massetere durante il clench: nelle registrazioni di masticazione è circa 0,8; se nel
clench è molto più basso, la co-attivazione nei bout è in gran parte fisiologica; se è simile, il
canale submentale rispecchia il massetere per conduzione di volume.
