# Protocollo: stima diretta del crosstalk massetere → submentale

Scopo: misurare quanto dell'attività del massetere compare sul canale submentale per conduzione di
volume, in assenza di masticazione, con gli stessi elettrodi e la stessa posizione delle registrazioni
del pasto. È la domanda che un referee farà sul risultato di co-attivazione a lag zero.

## Partecipanti
10–15 adulti, idealmente già registrati nella coorte principale. Nessun criterio clinico oltre a
quelli dello studio principale.

## Montaggio
Identico allo studio principale: canale 1 sul massetere sinistro (ventre e inserzione inferiore),
canale 2 submentale (linea mediana sotto il mento e punto laterale destro), elettrodi di riferimento
sugli archi zigomatici. Annotare: tipo di elettrodo, distanza interelettrodica, preparazione della
pelle, guadagno dei moduli. Lasciare gli elettrodi in sede per tutta la sessione.

## Sequenza di registrazione (un file della dashboard per ogni compito)
1. **Riposo**: 20 s, bocca chiusa, nessun movimento.
2. **Clench (serramento)**: 5 ripetizioni di serramento dei denti posteriori per 3 s a forza
   moderata, con 5 s di riposo tra una e l'altra. Niente deglutizione, lingua ferma.
   Il massetere è attivo, i sovraioidei dovrebbero essere silenti.
3. **Apertura contro resistenza**: 5 ripetizioni di 3 s di apertura della bocca contro la mano
   dell'operatore appoggiata sotto il mento, con 5 s di riposo. I sovraioidei sono attivi, il
   massetere dovrebbe essere silente.
4. **Deglutizioni a secco** (facoltativo): 5 deglutizioni distanziate di 10 s.
5. **Masticazione standard**: un bout del cibo dello studio principale, per avere nella stessa
   sessione il rapporto in masticazione.

Tra un compito e l'altro l'operatore ferma e riavvia la registrazione, così ogni file contiene un
solo compito. Durata totale circa 6 minuti per partecipante.

## Analisi
`python3 analysis/tools/crosstalk_task.py <file> --task clench` e `--task open`.
Per ogni burst del canale attivo lo script calcola il rapporto fra l'inviluppo del canale passivo,
al netto del suo livello di riposo nei 2 s precedenti, e l'inviluppo del canale attivo, con il lag
di cross-correlazione. Il risultato principale è la **frazione di crosstalk** submentale/massetere
nel clench, mediana sui burst e sui partecipanti, da confrontare con il rapporto in masticazione
(circa 0,8 nella coorte). Il rapporto massetere/submentale nell'apertura stima la conduzione inversa.

## Lettura dei risultati
- Frazione nel clench ≤ 0,2: la co-attivazione a lag zero nei bout è per lo più fisiologica
  (co-contrazione del pavimento della bocca e della lingua durante la chiusura).
- Frazione nel clench ≥ 0,5: il canale submentale rispecchia in larga parte il massetere; il
  paragrafo del crosstalk nella Discussione va riscritto di conseguenza e il canale submentale
  perde valore come misura indipendente.
- Valori intermedi: riportare la frazione e trattare la co-attivazione come mista.

In ogni caso il risultato principale del paper, la localizzazione delle deglutizioni terminali dalla
fine dei bout del solo massetere, non dipende da questo test.
