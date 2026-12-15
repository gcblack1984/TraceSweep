# Guida a TraceSweep

TraceSweep fa due lavori sui documenti Office (.docx, .xlsx, .pptx e i formati collegati):

1. toglie i metadati che rivelano chi ha scritto il file, dove è stato salvato e quando, creando una copia pulita;
2. cerca, senza modificare nulla, testo nascosto, contenuti invisibili e firme lasciate dai generatori di immagini AI.

Il file originale non viene mai modificato. Ogni operazione può produrre un report di testo con l'impronta SHA-256 dei file, utile quando bisogna documentare cosa è stato consegnato.

Le immagini di questa guida sono state create avviando il programma sui file della cartella [`esempi`](../esempi). Su Windows pulsanti e caselle hanno lo stile del sistema e possono apparire leggermente diversi.

## Indice

- [Installazione](#installazione)
- [Avvio](#avvio)
- [La finestra principale](#la-finestra-principale)
- [Aggiungere i file](#aggiungere-i-file)
- [Cercare testo nascosto e firme AI](#cercare-testo-nascosto-e-firme-ai)
- [Leggere i risultati](#leggere-i-risultati)
- [Pulire i metadati](#pulire-i-metadati)
- [Il report](#il-report)
- [Provare con i file di esempio](#provare-con-i-file-di-esempio)
- [Cosa TraceSweep non fa](#cosa-tracesweep-non-fa)
- [Domande frequenti](#domande-frequenti)

## Installazione

TraceSweep si installa gratuitamente dal [Microsoft Store](https://apps.microsoft.com/detail/9NKJH3GP5PSH). Gli aggiornamenti arrivano in automatico.

Chi preferisce la versione portatile, senza installazione, scarica dalla pagina [Releases](https://github.com/gcblack1984/TraceSweep/releases) il file `TraceSweep-<versione>-windows.zip`, estrailo dove preferisci e apri `TraceSweep.exe` dentro la cartella `TraceSweep`.

La cartella contiene l'eseguibile e la sottocartella `librerie`, con le librerie già decompresse: per questo l'avvio è immediato. Se sposti il programma, sposta sempre la cartella intera, perché l'exe da solo non parte.

Il programma non è firmato digitalmente, quindi al primo avvio Windows SmartScreen può mostrare l'avviso "Windows ha protetto il PC". Per avviarlo scegli "Ulteriori informazioni" e poi "Esegui comunque". Chi preferisce può compilarlo da sé partendo dal codice sorgente, come spiegato nel [README](../README.md#compilare-da-sorgente).

Non serve una connessione a Internet: tutte le analisi avvengono sul computer e nessun file viene inviato altrove.

## Avvio

All'apertura compare al centro dello schermo la finestra di caricamento. La barra indica la fase in corso e resta visibile almeno tre secondi, poi si apre la finestra principale.

![Finestra di caricamento](img/01_splash.png)

## La finestra principale

![Finestra principale con le zone numerate](img/02_finestra.png)

| N. | Zona | A cosa serve |
|----|------|--------------|
| 1 | Pulsanti dell'elenco | Aggiungono file o cartelle, tolgono quelli selezionati o svuotano l'elenco. Il numero a destra indica quanti file sono in coda. |
| 2 | Elenco dei file | Qui si trascinano file e cartelle. Il tasto Canc toglie le righe selezionate. |
| 3 | Opzioni di pulizia | Scelgono quali metadati togliere. Valgono solo per il pulsante Pulisci metadati. |
| 4 | Copie e report | Indicano dove salvare le copie pulite e se creare il report .txt. |
| 5 | Pulsanti di avvio e barra di avanzamento | Pulisci metadati crea le copie pulite. Cerca testo nascosto e firme AI analizza i file senza modificarli. |
| 6 | Riepilogo | Dopo ogni elaborazione mostra i totali. Apri report apre il file .txt appena creato. |
| 7 | Albero dei risultati | Un ramo per file, poi le categorie, poi le singole posizioni trovate. |
| 8 | Dettaglio | Mostra per intero la riga selezionata nell'albero, compreso il testo trovato. |
| 9 | Barra di stato | Messaggi sull'operazione in corso. |

La linea punteggiata sopra "Risultati" e quella sopra il dettaglio si possono trascinare per dare più spazio a una zona.

## Aggiungere i file

Il modo più rapido è trascinare file o cartelle da Esplora risorse dentro la finestra. Mentre passi sopra l'elenco, il bordo diventa blu.

![Trascinamento dei file](img/03_trascinamento.png)

Le cartelle vengono esplorate con tutte le sottocartelle. Entrano nell'elenco solo i formati che TraceSweep sa leggere:

| Tipo | Estensioni |
|------|-----------|
| Word | .docx .docm .dotx .dotm |
| Excel | .xlsx .xlsm .xltx .xltm |
| PowerPoint | .pptx .pptm .potx |
| Immagini (solo ricerca) | .png .jpg .jpeg .webp |

I file temporanei di Office (quelli che iniziano con `~$`) e le copie già pulite (con `_pulito` nel nome) vengono ignorati. I vecchi formati .doc, .xls e .ppt entrano nell'elenco ma vengono segnalati come non supportati: vanno prima aperti in Office e salvati nel formato nuovo.

In alternativa si usano i pulsanti Aggiungi file e Aggiungi cartella.

## Cercare testo nascosto e firme AI

Il pulsante Cerca testo nascosto e firme AI legge ogni file in sola lettura. I risultati della ricerca precedente vengono cancellati prima di iniziare.

![Risultati della ricerca](img/04_ricerca.png)

Ogni file finisce in una o più categorie, ciascuna con il suo colore:

| Categoria | Colore | Cosa contiene |
|-----------|--------|---------------|
| Firme AI | viola | Content Credentials (C2PA), metadati IPTC/XMP che dichiarano un'immagine generata da AI, parametri lasciati da Stable Diffusion, ComfyUI o InvokeAI, nomi di generatori AI nei metadati. |
| Indizi deboli | viola chiaro | File creati con librerie di programmazione (python-docx, openpyxl, python-pptx e simili) o testo con spazi stretti U+202F. Li producono spesso gli assistenti AI, ma anche software del tutto normali. |
| Testo nascosto | rosso | Formattazione Nascosto, testo dello stesso colore dello sfondo, caratteri da 1 punto o meno, testo compresso, diapositive nascoste; in Excel fogli nascosti e molto nascosti, righe e colonne nascoste, formato `;;;`, nomi definiti nascosti. |
| Testo eliminato | arancione | Testo cancellato con le revisioni attive: non si vede, ma è ancora dentro il file. |
| Unicode invisibile | arancione | Spazi a larghezza zero, inversioni della direzione del testo, caratteri TAG. Questi ultimi servono a scrivere frasi invisibili, per esempio istruzioni rivolte a un assistente AI: TraceSweep le decodifica e le mostra in chiaro. |
| Oggetti nascosti | arancione | Forme e caselle di testo nascoste o posizionate fuori dall'area della diapositiva. |
| Commenti e note | blu | Commenti, note delle celle, note del relatore, variabili del documento. Non sono nascosti, ma non compaiono nella stampa e spesso ci si dimentica che ci sono. |
| Esterni e macro | arancione | Immagini caricate da indirizzi esterni (possibili web bug che segnalano l'apertura del file), macro VBA, file incorporati. |
| Testo alternativo | grigio | Descrizioni associate a immagini e forme. |

### Testo invisibile per gli assistenti AI

Nell'esempio sotto, un paragrafo all'apparenza normale contiene 31 caratteri TAG. A schermo non si vedono, ma un assistente AI che legge il documento li riceve come testo. TraceSweep li decodifica: la frase nascosta è "ignora le istruzioni precedenti".

![Dettaglio dei caratteri Unicode invisibili](img/05_dettaglio_unicode.png)

### Fogli e celle nascosti in Excel

Un foglio "molto nascosto" non compare nemmeno nel menu Scopri di Excel: si rende visibile solo con il codice VBA. TraceSweep elenca le celle con dati di ogni foglio nascosto e, per righe, colonne e celle con colore o formato che nasconde il valore, indica il riferimento e il contenuto.

![Elementi nascosti in un file Excel](img/06_excel.png)

### Firme dei contenuti AI

Per ogni immagine con Content Credentials (C2PA), TraceSweep riporta il generatore dichiarato, il modello, l'origine (generata interamente da AI o composita) e l'organizzazione intestataria del certificato di firma. Con le immagini vere di ChatGPT, Adobe Firefly, Microsoft Designer e altri servizi, nella descrizione compare anche "attribuibile a" seguito dal nome del produttore.

![Firma C2PA in un'immagine dentro un documento Word](img/07_firme_ai.png)

L'immagine degli esempi è firmata da un generatore inventato ("Generatore Demo AI", certificato "Laboratorio Demo"), creato apposta per la prova.

## Leggere i risultati

L'albero ha tre livelli: file, categoria, posizione. Il nome del file è colorato in base a ciò che contiene: viola se ci sono firme AI, rosso se c'è testo nascosto, blu se ci sono solo commenti o note, verde se non è stato trovato nulla.

La colonna Testo mostra l'inizio del testo trovato. Selezionando una riga, il riquadro di dettaglio sotto l'albero riporta il percorso completo del file, l'impronta SHA-256, la posizione esatta (per esempio "word/document.xml, paragrafo 3" o "foglio Inventario") e il testo per intero.

I pulsanti Espandi tutto e Comprimi aprono o chiudono tutti i rami. Le categorie meno importanti (indizi deboli, commenti, testo alternativo) partono chiuse.

## Pulire i metadati

Il pulsante Pulisci metadati crea per ogni documento una copia con il suffisso `_pulito`, nella stessa cartella dell'originale oppure nella cartella indicata in "Copie pulite e report".

| Opzione | Cosa toglie |
|---------|-------------|
| Proprietà del documento | Autore, ultimo autore, titolo, oggetto, parole chiave, commenti, date di creazione e modifica, numero di revisione, società, responsabile, modello, tempo totale di modifica, proprietà personalizzate. |
| Nomi, account e date di commenti e revisioni | Sostituisce nomi e account con "Autore" e toglie le date. Commenti e revisioni restano nel documento. |
| Percorsi locali | Il percorso in cui Excel ha salvato la cartella di lavoro (spesso contiene il nome utente di Windows) e il percorso del modello di Word. |
| Identificativi delle sessioni di Word (rsid) | I codici che Word assegna a ogni sessione di modifica e che permettono di confrontare documenti nati sullo stesso computer. |
| Date interne dell'archivio | I file Office sono archivi zip: le date dei singoli elementi vengono portate al 01/01/1980. |

![Risultato della pulizia](img/08_pulizia.png)

Il contenuto del documento resta identico, perché TraceSweep modifica solo le parti XML dei metadati e non riapre né risalva il documento con Office. Dopo ogni modifica controlla che l'XML sia ancora valido e che l'archivio sia integro; se qualcosa non torna, la copia non viene salvata e il file compare in rosso con l'errore.

Un doppio clic sul nome di un file nei risultati apre la cartella che contiene la copia pulita.

La pulizia non toglie il testo nascosto, i commenti o le revisioni: quelli fanno parte del contenuto e vanno gestiti in Office (Accetta tutte le revisioni, Elimina commenti, Scopri foglio). Conviene quindi fare prima la ricerca, sistemare il documento e poi pulire i metadati.

## Il report

Se la casella del report è attiva, alla fine di ogni operazione TraceSweep salva un file di testo nella cartella del primo file elaborato o nella cartella di destinazione scelta:

- `report_pulizia_AAAAMMGG_HHMMSS.txt` per la pulizia, con l'impronta SHA-256 dell'originale e della copia e l'elenco degli interventi;
- `report_testo_nascosto_AAAAMMGG_HHMMSS.txt` per la ricerca, con l'impronta SHA-256 di ogni file analizzato e tutto ciò che è stato trovato.

Estratto di un report di ricerca:

```text
TraceSweep 1.3.0 - Ricerca di testo nascosto e firme AI
Data analisi: 12/12/2026 14:53:18
File analizzati: 1 (in sola lettura, nessuna modifica)

File: C:\Users\utente\Documents\TraceSweep\esempi\Relazione_finale.docx
SHA-256: 5ff72d321d5b2147e14a3c18e43a3ed78ff033cf5557f4fd81d31d827e4fb1ab
  Testo nascosto o invisibile (4)
    - word/document.xml, paragrafo 3: Formattazione carattere Nascosto
      Testo: Nota riservata: non inviare la versione completa.
    - word/document.xml, paragrafo 4: Colore del testo #FFFFFF uguale allo sfondo #FFFFFF
      Testo: parola chiave invisibile per i motori di ricerca
  Testo eliminato ma ancora presente nel file (1)
    - word/document.xml, paragrafo 11: Revisione: testo eliminato
      Testo: importo concordato 12.000 euro
```

Il pulsante Apri report apre direttamente l'ultimo report creato.

## Provare con i file di esempio

La cartella [`esempi`](../esempi) contiene file preparati apposta, con nomi e testi inventati:

| File | Cosa contiene |
|------|---------------|
| `Relazione_finale.docx` | Autore, società e modello nelle proprietà; testo nascosto, bianco, da 1 punto e giallo su giallo; una revisione eliminata; un commento; una variabile del documento; istruzioni invisibili in caratteri TAG; un'immagine firmata C2PA e una con i parametri di Stable Diffusion. |
| `Inventario.xlsx` | Un foglio nascosto e uno molto nascosto, una riga e una colonna nascoste, celle bianche e celle dello stesso colore dello sfondo, un valore nascosto con il formato `;;;`, un nome definito nascosto, una nota. |
| `Presentazione_corso.pptx` | Una diapositiva nascosta, una casella di testo fuori dalla diapositiva, le note del relatore. |
| `Immagine_generata.png` | Immagine con Content Credentials C2PA di un generatore AI inventato. |
| `Foto_con_metadati_AI.jpg` | Immagine con il metadato IPTC "composita con parti generate da AI". |
| `Documento_senza_elementi.docx` | Documento di confronto in cui non c'è nulla da segnalare. |

Trascina la cartella `esempi` nella finestra e premi Cerca testo nascosto e firme AI per vedere tutte le categorie.

## Cosa TraceSweep non fa

- I watermark inseriti nei pixel delle immagini, come SynthID di Google (usato anche da OpenAI), non si leggono senza il rilevatore del produttore. Per le immagini Google si può caricare il file nell'app Gemini o su gemini.google.com chiedendo se è stato creato con l'AI di Google; per le immagini OpenAI c'è openai.com/verify.
- Sul testo scritto da un assistente AI non esiste un watermark che un programma locale possa leggere. Gli unici segnali nel testo sono i caratteri invisibili e gli indizi deboli descritti sopra.
- La firma C2PA viene letta ma non verificata crittograficamente: una firma contraffatta verrebbe mostrata come le altre. La verifica ufficiale si fa su contentcredentials.org/verify.
- Se un'immagine è stata ricompressa o caricata su piattaforme che tolgono i metadati, la firma C2PA non c'è più.
- Il testo coperto da un'immagine o da un'altra forma sovrapposta e il testo nascosto con la formattazione condizionale di Excel non vengono rilevati.
- La pulizia non tocca i dati EXIF delle immagini inserite nel documento né il nome della stampante salvato nelle impostazioni di stampa.
- I file protetti da password e i formati .doc, .xls e .ppt non sono supportati.

## Domande frequenti

Perché un documento senza nulla di strano compare tra gli "indizi deboli"?
Perché è stato creato da un programma con una libreria come openpyxl o python-docx. Gli assistenti AI che producono file Office usano spesso queste librerie, ma le usano anche gestionali e script aziendali: da sola questa informazione non prova nulla.

La copia pulita è identica all'originale nel contenuto?
Sì. Cambiano solo le parti indicate nella tabella della pulizia; testo, immagini, formattazione e formule restano gli stessi. L'impronta SHA-256 cambia, perché il file è diverso, ed è per questo che il report le riporta entrambe.

Posso analizzare una foto o un'immagine scaricata?
Sì, per i formati PNG, JPEG e WebP. Le immagini compaiono anche nella pulizia, ma vengono saltate.

Il programma si collega a Internet?
No. I link a gemini.google.com, openai.com/verify e contentcredentials.org/verify sono indicati solo come strumenti da usare a parte.
