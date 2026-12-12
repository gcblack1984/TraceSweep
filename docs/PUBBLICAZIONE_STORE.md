# Pubblicare TraceSweep sul Microsoft Store

Procedura completa, dal nome riservato su Partner Center all'invio per la certificazione. Il materiale da caricare è già nel repository:

| Cosa | Dove |
|------|------|
| Manifesto del pacchetto | `store/AppxManifest.xml` |
| Identità da compilare | `store/identita.json` |
| Immagini del pacchetto (tutte le scale) | `store/Assets/` |
| Script che crea l'MSIX | `store/build_msix.ps1` (avvio rapido: `build_msix.bat`) |
| Testi della scheda | `store/scheda/SCHEDA_STORE.md` |
| Schermate e loghi dello Store | `store/scheda/*.png` |
| Informativa privacy da pubblicare sul sito | `store/privacy/tracesweep.html` |

## 1. Riservare il nome

In Partner Center apri App e giochi, poi Nuovo prodotto, poi App MSIX o PWA, e riserva il nome TraceSweep. Se risulta già preso, scegli una variante (per esempio "TraceSweep Office"): in quel caso va cambiato anche `DisplayName` in `store/AppxManifest.xml`, perché deve coincidere con il nome riservato.

## 2. Copiare l'identità del prodotto

Dentro la pagina di TraceSweep apri Gestione prodotto, poi Identità del prodotto. Ci sono tre valori: copiali in `store/identita.json`.

```json
{
  "nome_pacchetto": "12345GiovanniCiccarese.TraceSweep",
  "editore": "CN=XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX",
  "nome_editore": "CICCARESE Giovanni",
  "versione": "1.3.0.0"
}
```

| Partner Center | identita.json |
|----------------|---------------|
| Package/Identity/Name | `nome_pacchetto` |
| Package/Identity/Publisher | `editore` |
| Package/Properties/PublisherDisplayName | `nome_editore` |

L'editore e il nome editore sono gli stessi delle altre tue app. Il nome editore va copiato esattamente come appare in Partner Center, con maiuscole e ordine di nome e cognome: se non coincide, il caricamento del pacchetto viene rifiutato con l'errore "PublisherDisplayName ... non corrisponde al nome visualizzato dell'editore". La versione ha quattro numeri e l'ultimo deve restare 0: per ogni aggiornamento successivo aumenta uno dei primi tre (1.3.1.0, 1.4.0.0 e così via).

Puoi modificare il file direttamente sul sito di GitHub con la matita in alto a destra.

## 3. Creare il pacchetto MSIX

Ci sono due strade. Il risultato è lo stesso file `TraceSweep_1.3.0.0_x64.msix`.

### Con GitHub Actions (non serve installare niente)

1. Dopo aver salvato `identita.json`, apri la scheda Actions del repository.
2. Scegli Build Windows, poi Run workflow sul ramo main.
3. Quando l'esecuzione è verde, scarica in fondo alla pagina l'artefatto TraceSweep-msix ed estrai lo zip: dentro c'è il file .msix.

Il workflow esegue anche i test, installa il pacchetto sul server di prova e controlla che TraceSweep si avvii. Finché `identita.json` contiene i segnaposto, il file prodotto si chiama `..._PROVA.msix` e non va caricato.

### Sul tuo PC

Serve Python e il [Windows SDK](https://developer.microsoft.com/windows/downloads/windows-sdk/) (contiene makeappx, makepri e signtool). Dalla cartella del progetto:

```bat
build_msix.bat
```

Il pacchetto finisce in `dist\`. Per provarlo prima di inviarlo:

```bat
build_msix.bat -FirmaDiProva
```

Lo script firma una copia con un certificato autofirmato. Se lo avvii da un prompt come amministratore installa anche il certificato e l'app, che compare nel menu Start; altrimenti stampa i due comandi da lanciare come amministratore. Il pacchetto firmato con il certificato di prova serve solo per il PC: allo Store va caricato quello creato senza `-FirmaDiProva`, che Microsoft firma da sé.

Per togliere l'app di prova: Impostazioni, App, App installate, TraceSweep, Disinstalla.

## 4. Pubblicare l'informativa privacy

Le app desktop impacchettate dichiarano la funzionalità runFullTrust, e per questo Partner Center chiede comunque l'indirizzo di un'informativa privacy, anche se TraceSweep non raccoglie dati.

Carica `store/privacy/tracesweep.html` sul sito, nella cartella `privacy`, in modo che risponda a:

```text
https://www.giovanniciccarese.it/privacy/tracesweep.html
```

Prima di caricarla controlla l'indirizzo email nella sezione Contatti.

## 5. Compilare la sottomissione

In Partner Center apri TraceSweep e avvia la sottomissione. I testi da copiare sono tutti in `store/scheda/SCHEDA_STORE.md`.

1. Prezzi e disponibilità: tutti i mercati, visibilità pubblica, gratuito.
2. Proprietà: categoria Produttività, URL dell'informativa privacy, sito web e contatto per il supporto.
3. Classificazioni per età: questionario IARC, rispondendo No a tutte le domande sui contenuti.
4. Pacchetti: trascina il file .msix. Partner Center lo controlla e mostra Windows 10 Desktop come famiglia di dispositivi.
5. Elenchi dello Store, lingua italiano: descrizione, novità, caratteristiche, schermate con didascalie, poster, box art e icona 300 x 300, parole di ricerca, copyright.
6. Opzioni di sottomissione: se compare la richiesta di motivare runFullTrust, incolla il testo in inglese della scheda; nelle note per la certificazione incolla le istruzioni di prova.
7. Invia allo Store.

La certificazione di solito richiede da qualche ora a pochi giorni lavorativi.

## 6. Prima di inviare

- [ ] Il nome riservato coincide con `DisplayName` del manifesto
- [ ] `identita.json` contiene i tre valori di Partner Center e la versione giusta
- [ ] Il pacchetto non ha `_PROVA` nel nome e non è stato creato con `-FirmaDiProva`
- [ ] Hai installato e provato l'app almeno una volta con `-FirmaDiProva`
- [ ] L'informativa privacy risponde all'indirizzo indicato
- [ ] Le sei schermate e i tre loghi sono caricati

Facoltativo: il Windows App Certification Kit, incluso nel Windows SDK, esegue sul PC gli stessi controlli tecnici della certificazione. Si avvia dal menu Start cercando "Windows App Cert Kit" e si sceglie il pacchetto .msix.

## 7. Aggiornamenti

1. Aumenta `APP_VERSIONE` in `tracesweep.py` e `versione` in `store/identita.json`.
2. Crea il nuovo pacchetto (Actions o `build_msix.bat`).
3. In Partner Center apri TraceSweep, Aggiorna, sostituisci il pacchetto e compila le Novità di questa versione.
