<p align="center">
  <img src="assets/icona.png" width="96" alt="Icona di TraceSweep">
</p>

<h1 align="center">TraceSweep</h1>

<p align="center">
  Toglie i metadati dai documenti Office e trova testo nascosto e firme di contenuti generati da AI.<br>
  Windows, nessuna connessione a Internet, l'originale non viene mai modificato.
</p>

<p align="center">
  <a href="https://apps.microsoft.com/detail/9NKJH3GP5PSH">Microsoft Store</a> ·
  <a href="https://github.com/gcblack1984/TraceSweep/releases">Versione portatile</a> ·
  <a href="docs/GUIDA.md">Guida</a> ·
  <a href="docs/TraceSweep-guida.pdf">Guida PDF</a> ·
  <a href="CHANGELOG.md">Novità</a>
</p>

![Risultati di una ricerca in TraceSweep](docs/img/04_ricerca.png)

## Cosa fa

### Pulizia dei metadati

Crea una copia del documento senza autore, ultimo autore, società, modello, date, tempo di modifica, proprietà personalizzate, nomi e date di commenti e revisioni, percorsi locali (come `C:\Users\nome\...`), identificativi delle sessioni di Word. Il contenuto resta identico: TraceSweep modifica solo le parti XML dei metadati e controlla la validità del file prima di salvarlo.

### Ricerca di testo nascosto

Senza modificare nulla, segnala:

- in Word il testo con formattazione Nascosto, dello stesso colore dello sfondo, da 1 punto o compresso, il testo eliminato con le revisioni ma ancora presente, commenti e variabili del documento;
- in Excel i fogli nascosti e molto nascosti, righe e colonne nascoste con dati, il formato `;;;`, le celle con il testo del colore dello sfondo, i nomi definiti nascosti;
- in PowerPoint le diapositive nascoste, le caselle di testo fuori dalla diapositiva, le note del relatore;
- in tutti i formati i caratteri Unicode invisibili, compresi i caratteri TAG usati per nascondere istruzioni agli assistenti AI (vengono decodificati e mostrati in chiaro), gli oggetti nascosti, le immagini caricate da indirizzi esterni, le macro e i file incorporati.

### Firme di contenuti AI

Nelle immagini dentro i documenti, o in file PNG, JPEG e WebP singoli, legge le Content Credentials (C2PA) con generatore, modello, origine dichiarata e intestatario del certificato, i metadati IPTC/XMP che dichiarano un contenuto generato da AI e i parametri lasciati da Stable Diffusion, ComfyUI e InvokeAI.

Ogni operazione può salvare un report di testo con l'impronta SHA-256 dei file elaborati.

## Installazione

Il modo più semplice è installarlo dal [Microsoft Store](https://apps.microsoft.com/detail/9NKJH3GP5PSH): si aggiorna da solo e non serve confermare avvisi di sicurezza.

In alternativa c'è la versione portatile, senza installazione:

1. Scarica `TraceSweep-<versione>-windows.zip` dalla pagina [Releases](https://github.com/gcblack1984/TraceSweep/releases).
2. Estrai lo zip e apri `TraceSweep\TraceSweep.exe`.

La cartella contiene l'eseguibile e la sottocartella `librerie`: va tenuta intera. Il programma non è firmato digitalmente, quindi Windows SmartScreen può chiedere conferma al primo avvio ("Ulteriori informazioni", poi "Esegui comunque").

## Uso rapido

1. Trascina file o cartelle nella finestra.
2. Premi Cerca testo nascosto e firme AI per controllarli, oppure Pulisci metadati per creare le copie pulite con il suffisso `_pulito`.
3. Seleziona una riga dei risultati per leggerne il dettaglio completo.

La [guida](docs/GUIDA.md) spiega ogni funzione con le immagini. La cartella [`esempi`](esempi) contiene documenti preparati apposta per provare il programma.

## Limiti

I watermark inseriti nei pixel (come SynthID) non si leggono senza il rilevatore del produttore, e per il testo scritto da un'AI non esiste un watermark leggibile da un programma locale. La firma C2PA viene letta ma non verificata crittograficamente. I formati .doc, .xls, .ppt e i file protetti da password non sono supportati. L'elenco completo è nella [guida](docs/GUIDA.md#cosa-tracesweep-non-fa).

## Compilare da sorgente

Serve Python 3.10 o successivo per Windows, con l'opzione "Add python.exe to PATH".

```bat
git clone https://github.com/gcblack1984/TraceSweep.git
cd TraceSweep
build_exe.bat
```

Lo script crea un ambiente virtuale, installa le dipendenze e PyInstaller e produce `dist\TraceSweep\TraceSweep.exe` con le librerie già decompresse nella cartella `librerie`, più lo zip da distribuire `dist\TraceSweep-windows.zip`.

Per avviarlo senza compilare:

```bat
pip install -r requirements.txt
python tracesweep.py
```

Le release vengono compilate anche in automatico da GitHub Actions quando si pubblica un tag `v*` (vedi [`.github/workflows/build.yml`](.github/workflows/build.yml)).

## Microsoft Store

Il pacchetto MSIX, le immagini e i testi per lo Store sono nella cartella `store`. La procedura completa è in [docs/PUBBLICAZIONE_STORE.md](docs/PUBBLICAZIONE_STORE.md).

## Test

```bat
python -m unittest discover -s tests -v
```

I test usano i file della cartella `esempi`. Per rigenerarli (servono le dipendenze di sviluppo):

```bat
pip install -r requirements-dev.txt
python tools\genera_esempi.py
```

## Struttura

```text
tracesweep.py          programma completo (interfaccia e motore di analisi)
build_exe.bat          compilazione per Windows con PyInstaller
icona.ico              icona dell'eseguibile
assets/                icona in PNG
docs/                  guida e immagini
esempi/                documenti di prova con elementi nascosti e firme AI fittizie
store/                 manifesto MSIX, immagini, script e materiale per il Microsoft Store
build_msix.bat         creazione del pacchetto MSIX
tests/                 test automatici
tools/                 script per rigenerare esempi, icona e immagini dello Store
```

## Licenza

[MIT](LICENSE) © 2026 Giovanni Ciccarese
