# prezzari-portale

Prezzari regionali delle opere pubbliche di tutte le regioni e delle province autonome, letti dai file ufficiali e salvati in un formato unico, con un estratto delle voci utili ai lavori in casa.

## File

Si tengono l'edizione in vigore e la precedente di ogni regione. Formato di tutti i CSV (compressi con gzip): UTF-8, separatore `;`, prezzi con il punto decimale, in euro IVA esclusa come nei prezzari.

| File | Contenuto |
|---|---|
| `dati/regioni/<regione>/<anno>_voci.csv.gz` | Tutte le voci dell'edizione, compresse: `regione, edizione, codice, descrizione, unita, prezzo, capitolo, categoria_casa, dettaglio, file` (`dettaglio` è la descrizione estesa della voce madre) |
| `dati/regioni/<regione>/<anno>_casa.csv.gz` | Solo le voci utili alla casa, con la categoria |
| `dati/casa_tutte_le_regioni.csv.gz` | Le voci utili alla casa dell'edizione più recente di ogni regione, in un solo file |
| `dati/stato.json` | Ogni file letto: regione, edizione, impronta, voci lette; edizione corrente di ogni regione |
| `fonti.json` | Le pagine ufficiali di ogni regione da cui si cercano i file |

Categorie della casa (`categoria_casa`): demolizioni e smaltimenti, bagno, pavimenti e rivestimenti, tinteggiature e intonaci, cappotto e isolamento, infissi, impianto elettrico, impianto idraulico, riscaldamento e raffrescamento, fotovoltaico e solare, tetto, cartongesso e tramezzi, giardino ed esterni, manodopera. Sono assegnate con parole chiave sulla descrizione: vanno controllate prima di usarle in un preventivo.

## Attenzione

I prezzari valgono per le **opere pubbliche**: comprendono spese generali e utile d'impresa e sono pensati per gare d'appalto. Per i lavori privati sono un riferimento, non il prezzo di mercato.

## Come funziona

1. Per ogni regione lo script apre le pagine di `fonti.json`, cerca i link ai file (Excel, CSV, XML, ZIP, PDF) e segue i link alle pagine dell'edizione. Le pagine con l'anno nell'indirizzo vengono provate anche con l'anno successivo, così la nuova edizione si trova da sola. Delibere, relazioni, analisi prezzi e avvertenze vengono scartate.
2. Scarica solo i file nuovi o cambiati: per gli altri legge solo le intestazioni (ETag, data, dimensione).
3. Se un'edizione è pubblicata in più formati legge il migliore (Excel, poi XML, CSV, PDF) e passa al successivo solo se il primo dà poche voci. Excel, ODS e CSV: cerca l'intestazione delle colonne (anche dopo pagine di indice). XML: formato SIX (`six.xsd`, usato da molte regioni) o generico. PDF con `pdftotext`: voci a colonne (codice, descrizione, unità, prezzo, anche con altre colonne dopo il prezzo e codici spezzati su più righe) o a schede ("Codice regionale", "Voce", "Articolo", "Prezzo"). I PDF senza testo (scansioni) vengono saltati.
4. Quando un'edizione ha un file nuovo, la rilegge intera e riscrive i suoi CSV. Nella repo non restano i file originali.

Ogni sito si legge tramite proxy pubblici italiani (elenchi di proxifly, proxyscrape, solproxy, ProxyGenerator e xyzs996, in `proxy_it.py`, come in notizie-portale), e direttamente solo se nessun proxy risponde: il traffico resta HTTPS con verifica del certificato. Un rifiuto esplicito del sito (403, 429) non si aggira cambiando proxy.

Se una regione sposta la pagina, basta correggere l'indirizzo in `fonti.json`. In `stato.json` i file con `voci: 0` sono quelli che il lettore non è riuscito a leggere.

## Stato al 19/12/2026

Lette: Abruzzo, Calabria, Emilia-Romagna, Lazio, Liguria, Lombardia, Sardegna, Provincia di Trento, Veneto (circa 176.000 voci nelle edizioni in vigore, oltre 300.000 con le precedenti). Da sistemare in `fonti.json`: Campania e Provincia di Bolzano (pagine fatte in JavaScript, serve l'indirizzo diretto dei file), Basilicata, Piemonte (prezzario su piattaforma online), Sicilia (vale ancora il 2024: servono i file di quell'edizione), Valle d'Aosta; Marche, Toscana, Puglia, Umbria, Friuli Venezia Giulia e Molise non rispondevano dal server di prova e vanno controllate dal primo giro su GitHub.

## Aggiornamento

Il workflow gira ogni lunedì (o a mano da Actions → *Aggiorna prezzari* → *Run workflow*, indicando le regioni). Fonte: i prezzari pubblicati dalle Regioni e dalle Province autonome, che per legge sono gratuiti e pubblici (art. 41 e allegato I.14 del D.Lgs. 36/2023).
