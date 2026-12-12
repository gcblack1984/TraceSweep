# Novità

## 1.3.0 (12/12/2026)

Prima versione pubblica con il nome TraceSweep.

- Finestra di caricamento centrata sullo schermo, con barra di avanzamento e durata minima di 3 secondi.
- Trascinamento di file e cartelle nella finestra, con esplorazione delle sottocartelle.
- Risultati in un albero per file, categoria e posizione, con colori per categoria, riepilogo e riquadro di dettaglio.
- I risultati vengono azzerati prima di ogni nuova elaborazione.
- Pulsanti Apri report, Espandi tutto e Comprimi; doppio clic su un file per aprire la cartella della copia pulita.
- Categoria separata "Indizi deboli" per le librerie di automazione e gli spazi U+202F, che non contano più come firme AI.
- Compilazione a cartella (`--onedir`) con le librerie già decompresse nella sottocartella `librerie`.
- Icona del programma e della finestra.

## 1.2.0

- Ricerca delle firme di contenuti AI: Content Credentials C2PA (generatore, modello, origine, intestatario del certificato), metadati IPTC/XMP, parametri di Stable Diffusion, ComfyUI e InvokeAI.
- Analisi anche di file immagine singoli (PNG, JPEG, WebP).

## 1.1.0

- Ricerca di testo nascosto o invisibile in Word, Excel e PowerPoint, caratteri Unicode invisibili, oggetti nascosti, riferimenti esterni, macro e file incorporati.
- Report della ricerca con impronta SHA-256.

## 1.0.0

- Pulizia dei metadati di Word, Excel e PowerPoint senza riscrivere il documento.
- Copia con suffisso `_pulito` e report con impronta SHA-256 prima e dopo.
