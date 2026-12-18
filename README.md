# prezzari-portale

Prezzari regionali delle opere pubbliche di tutte le regioni e delle province autonome, letti dai file ufficiali e salvati in un formato unico, con un estratto delle voci utili ai lavori in casa.

## File

Formato di tutti i CSV: UTF-8, separatore `;`, prezzi con il punto decimale, in euro IVA esclusa come nei prezzari.

| File | Contenuto |
|---|---|
| `dati/regioni/<regione>/<anno>_voci.csv.gz` | Tutte le voci dell'edizione, compresse: `regione, edizione, codice, descrizione, unita, prezzo, capitolo, categoria_casa, dettaglio, file` (`dettaglio` è la descrizione estesa della voce madre) |
| `dati/regioni/<regione>/<anno>_casa.csv` | Solo le voci utili alla casa, con la categoria |
| `dati/casa_tutte_le_regioni.csv` | Le voci utili alla casa dell'edizione più recente di ogni regione, in un solo file |
| `dati/stato.json` | Ogni file letto: regione, edizione, impronta, voci lette; edizione corrente di ogni regione |
| `fonti.json` | Le pagine ufficiali di ogni regione da cui si cercano i file |

Categorie della casa (`categoria_casa`): demolizioni e smaltimenti, bagno, pavimenti e rivestimenti, tinteggiature e intonaci, cappotto e isolamento, infissi, impianto elettrico, impianto idraulico, riscaldamento e raffrescamento, fotovoltaico e solare, tetto, cartongesso e tramezzi, giardino ed esterni, manodopera. Sono assegnate con parole chiave sulla descrizione: vanno controllate prima di usarle in un preventivo.

## Attenzione

I prezzari valgono per le **opere pubbliche**: comprendono spese generali e utile d'impresa e sono pensati per gare d'appalto. Per i lavori privati sono un riferimento, non il prezzo di mercato.

## Come funziona

1. Per ogni regione lo script apre le pagine di `fonti.json`, cerca i link ai file (Excel, CSV, XML, ZIP, PDF) e segue i link alle pagine dell'edizione. Le pagine con l'anno nell'indirizzo vengono provate anche con l'anno successivo, così la nuova edizione si trova da sola. Delibere, relazioni, analisi prezzi e avvertenze vengono scartate.
2. Scarica solo i file nuovi o cambiati: per gli altri legge solo le intestazioni (ETag, data, dimensione).
3. Legge i file: Excel e CSV cercando l'intestazione delle colonne, XML cercando gli elementi con descrizione e prezzo, PDF con `pdftotext` riconoscendo codice, descrizione, unità di misura e prezzo. I PDF senza testo (scansioni) vengono saltati.
4. Quando un'edizione ha un file nuovo, la rilegge intera e riscrive i suoi CSV. Nella repo non restano i file originali.

I siti che rifiutano i server di GitHub vengono raggiunti tramite proxy pubblici italiani: il traffico resta HTTPS con verifica del certificato.

Se una regione sposta la pagina, basta correggere l'indirizzo in `fonti.json`. In `stato.json` i file con `voci: 0` sono quelli che il lettore non è riuscito a leggere.

## Aggiornamento

Il workflow gira ogni lunedì (o a mano da Actions → *Aggiorna prezzari* → *Run workflow*, indicando le regioni). Fonte: i prezzari pubblicati dalle Regioni e dalle Province autonome, che per legge sono gratuiti e pubblici (art. 41 e allegato I.14 del D.Lgs. 36/2023).
