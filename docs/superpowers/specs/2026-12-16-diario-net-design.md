# Diario del giorno in .NET: progetto

## Perché

"SAFETIA Diario del giorno" (rev.31, di Giorgio) oggi è uno script PowerShell di 5.146 righe con 205 funzioni.
Lo avvia un piccolo .exe lanciatore, oppure un .bat se l'antivirus blocca il lanciatore. I problemi sono
nel "guscio", non nelle funzioni:

- Kaspersky blocca il lanciatore ("Accesso negato") perché apre PowerShell nascosto, e quindi serve il .bat;
- l'icona sul desktop e l'avvio con Windows falliscono ("operazione non autorizzata", vedi i log);
- gli aggiornamenti si fanno copiando i file nella cartella Dropbox: il programma si riavvia da solo e sposta i vecchi file in "Superati";
- ci sono crash sparsi, ad esempio "metodo su un'espressione con valore null" e "Icon: riferimento a un oggetto non impostato".

## Obiettivi

- Un vero eseguibile .NET, senza PowerShell, che si installa senza diritti di amministratore e si aggiorna da solo.
- **Tutte le funzioni della rev.31 restano**: rilevazione, palette, report, pianificazione, mail, Excel, calendario,
  segnalazioni (riferimento: `originale/istruzioni-rev31.txt` e `originale/diario-rev31.ps1`).
- Sono permessi solo miglioramenti piccoli e giustificati, emersi durante il porting (crash, lentezze), elencati nelle note di rilascio.

## Non obiettivi

- Nessuna versione web e nessun server: i dati restano **solo sul PC** (informativa, DPIA e art. 4 L. 300/1970 si reggono su questo).
- Nessuna grafica nuova: si mantengono WinForms e lo stesso aspetto.
- Nessuna funzione nuova.

## Anti-obiettivi (sarebbe un fallimento anche se funziona)

- Perdere i dati già raccolti sui PC: il nuovo programma legge e scrive la stessa cartella e gli stessi file
  (`%LOCALAPPDATA%\SAFETIA\AssistenteAttivita`, con `giorni\…\segmenti.csv`, `impostazioni.json` ecc.) nello stesso formato.
- Inviare dati fuori dal PC: le uniche connessioni sono il controllo degli aggiornamenti e il login Argo (nessun dato del Diario); le mail restano bozze in Outlook.
- Dare all'antivirus nuovi motivi per segnalarlo (PowerShell, codice generato al volo, avvio nascosto di processi).

## Approcci considerati

- **A. Porting in C#/WinForms (scelto).** È la stessa base grafica dello script e permette un porting funzione per funzione.
  Produce un vero .exe.
- B. Un .exe .NET che esegue lo script PowerShell al suo interno. È veloce, ma restano lo stesso codice e
  gli stessi crash, e alcuni antivirus segnalano anche questo. Scartato.
- C. Riscrittura con un'interfaccia WPF nuova. Cambia l'aspetto e raddoppia il lavoro. Scartato.

## Scelte prese

- **.NET 8, WinForms, `net8.0-windows10.0.19041.0`**: serve l'OCR di Windows (`Windows.Media.Ocr`), già usato dallo script.
  Si pubblica self-contained win-x64, così non serve installare .NET.
- **Installazione e aggiornamenti con Velopack.** L'installazione è per utente in `%LOCALAPPDATA%`, senza amministratore, e crea
  le icone sul desktop e nel menu Start. Gli aggiornamenti arrivano dalle **GitHub Releases** di questa repo:
  all'avvio il programma controlla, scarica e applica alla chiusura.
- **Avvio con Windows**: chiave `HKCU\…\Run` scritta dal programma (oggi lo fa lo script con PowerShell, che viene bloccato).
- **Repo pubblica `mattiamare9/diario`** (scelta di Mattia). La compilazione avviene su GitHub Actions `windows-latest`:
  compila, esegue i test e fa una **prova di avvio con screenshot** della finestra principale, salvati come artifact.
- **Firma del codice**: da decidere (certificato aziendale SAFETIA, vedi "Da decidere"). Velopack la supporta: si aggiunge alla pipeline quando c'è.
- **Outlook** (bozze, calendario, scelta della casella): COM con `dynamic`, senza le librerie di interop di Office. Come oggi, serve Outlook classico.
- **Excel**: si porta lo scrittore .xlsx dello script (`Write-Xlsx`, scritto a mano con ZIP e XML), senza nuove dipendenze.
- **Struttura**: `src/Diario` (l'app) e `tests/Diario.Tests` (xUnit, per la logica pura: calcoli del report, unione
  dei segmenti, regole, lettura e scrittura dei CSV). I test girano anche su Linux; le finestre si provano solo su Windows.
- **Migrazione dal vecchio programma**: al primo avvio si toglie la vecchia voce di avvio automatico e la vecchia icona
  del desktop, se puntano al .exe o al .bat dello script. Non si cancella nient'altro.

## Aggiunte del 16/12 (richieste di Mattia)

- **Login Argo** come Cattura schermate (`ArgoLogin.cs`, client `argo-desktop`, gruppo `app-assistente`):
  passkey nel browser alla prima volta, poi un rinnovo automatico ogni giorno. Il browser si riapre solo se il token
  offline scade (30 giorni senza uso, valore del realm) o se l'accesso viene revocato, quindi al massimo una volta al mese.
- **Download dal portale**: ogni release va anche su assistente.safetia.it (dietro il login Argo), con
  `SafetiaDiario-win-Setup.exe`, come catturapagine.safetia.it.

## Fasi (ognuna rilasciabile)

1. **Guscio**: progetto, icona nell'area di notifica, istanza singola, avvio con Windows, installatore Velopack, CI con release e screenshot.
2. **Dati e logica**: lettura e scrittura degli stessi file, calcoli del report, con test sui file veri anonimizzati.
3. **Rilevazione**: finestra in primo piano, inattività, documenti Office e OCR, regole cliente e tipo di attività.
4. **Interfaccia**: report, palette, pannelli (pausa, telefonata, riga), legenda, impostazioni.
5. **Uscite**: Excel e registro, bozze Outlook, calendario, segnalazioni.

Fino alla fase 5 il vecchio programma resta quello in uso.

## Da decidere (Mattia o il capo)

- Il certificato di firma del codice, a nome SAFETIA. Senza, il primo avvio può ancora mostrare "Windows ha protetto il PC".
- Il testo dell'informativa "non è installato nel pc": con l'installatore diventa impreciso. La proposta è "non invia dati fuori da questo PC".

## Lasciato a chi costruisce

- L'ordine interno del porting delle 205 funzioni.
- Le correzioni di bug evidenti trovati durante il porting, segnalate nelle note di rilascio.
