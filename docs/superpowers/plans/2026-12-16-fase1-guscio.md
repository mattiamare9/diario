# Fase 1: il guscio (piano di realizzazione)

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Obiettivo:** un .exe .NET installabile senza amministratore, che si aggiorna dalle GitHub Releases, sta vicino all'orologio,
gira in una sola copia (anche rispetto allo script vecchio) e viene compilato, provato e fotografato su GitHub Actions.

**Architettura:**
- `Diario.Core` (net8.0, nessuna dipendenza da Windows): logica pura, provata con xUnit anche su Linux.
- `Diario` (WinForms, net8.0-windows10.0.19041.0): finestre, tray, registro di Windows, Velopack.
- CI su `windows-latest`: test, publish self-contained, `vpk pack` e `vpk upload github` come **prerelease** fino alla fase 5.

**Tecnologie:** .NET 8, WinForms, Velopack 1.2.161 (pacchetto NuGet `Velopack` e strumento `vpk`), xUnit, GitHub Actions.

**Spec:** `docs/superpowers/specs/2026-12-16-diario-net-design.md`

## Vincoli globali

- Nome dell'eseguibile: `SAFETIA Diario del giorno.exe`; id del pacchetto Velopack: `SafetiaDiario`; titolo: `SAFETIA Diario del giorno`.
- Cartella dati: `%LOCALAPPDATA%\SAFETIA\AssistenteAttivita` (la stessa dello script).
- Mutex `Local\SAFETIA_AssistenteAttivita` ed evento `Local\SAFETIA_AssistenteAttivita_Mostra`: gli **stessi nomi dello script**, così vecchio e nuovo non girano mai insieme sugli stessi dati.
- Argomento `nascosto` = avvio di Windows (niente finestra, solo un fumetto).
- Chiave di avvio: `HKCU\Software\Microsoft\Windows\CurrentVersion\Run`, valore `SAFETIA Diario del giorno` = `"<exe>" nascosto`.
- Colore arancio `#E94E1B`; icona disegnata come `New-BitmapIcona` dello script (`originale/diario-rev31.ps1:1791`).
- Riga di log: `yyyy-MM-ddTHH:mm:ss v<versione> <messaggio>`, file `<DataDir>\Diario del giorno log <utente>.txt`, UTF-8 con BOM.
- Nessuna connessione di rete oltre al controllo degli aggiornamenti.
- Fino alla fase 5 le release sono **prerelease**: il programma installato aggiorna solo da release normali, quindi nessun PC in uso le riceve per sbaglio.

## Punti di attenzione per la revisione

1. Il vecchio script è già aperto quando parte il nuovo: il nuovo **non deve partire**. Con un avvio normale chiede alla copia attiva di mostrarsi (evento) ed esce; con `nascosto` aspetta fino a 10 s, come lo script. Lo verifica il test `IstanzaUnicaTests`.
2. Manca la rete o GitHub non risponde: l'aggiornamento fallisce in silenzio (una riga di log) e il programma funziona lo stesso.
3. La scrittura della chiave Run viene negata, come nei log di Giorgio: niente crash, una riga di log e un avviso solo se l'utente l'ha chiesta a mano.
4. Disinstallazione: la chiave Run va tolta (hook di Velopack), altrimenti Windows prova ad avviare un .exe che non c'è più.
5. Un'eccezione non gestita in una finestra: va registrata nel log con un messaggio all'utente, senza chiudere il programma (come `Invoke-Sicuro`).

---

### Task 1: Soluzione, log e argomenti

**File:**
- Crea: `Diario.sln`, `src/Diario.Core/Diario.Core.csproj`, `src/Diario.Core/Registro.cs`, `src/Diario.Core/Avvio.cs`
- Crea: `tests/Diario.Core.Tests/Diario.Core.Tests.csproj`, `tests/Diario.Core.Tests/RegistroTests.cs`, `tests/Diario.Core.Tests/AvvioTests.cs`
- Crea: `.gitignore` (bin/, obj/, publish/, Releases/)

**Interfacce:**
- Produce: `static class Registro { static string Riga(DateTime quando, string versione, string msg); static void Scrivi(string file, string versione, string msg); }`. `Scrivi` non lancia mai eccezioni.
- Produce: `record Avvio(bool Nascosto) { static Avvio Da(string[] args); }`, dove `nascosto` è riconosciuto senza distinguere maiuscole e gli altri argomenti vengono ignorati (Velopack ne passa di suoi).

- [ ] **Passo 1: test.** `Riga(new DateTime(2026,12,16,9,5,7), "1.0.3", "Avvio")` deve dare `"2026-12-16T09:05:07 v1.0.3 Avvio"`. `Scrivi` su un file in una cartella che non esiste ancora crea la cartella e il file con BOM e due chiamate producono due righe. `Scrivi` su un percorso non valido (`"\0"`) non lancia eccezioni. `Avvio.Da(["NASCOSTO"]).Nascosto == true`, `Avvio.Da([]).Nascosto == false`, `Avvio.Da(["--veloapp-install","1.0.0"]).Nascosto == false`.
- [ ] **Passo 2:** `dotnet test` deve fallire (tipi mancanti).
- [ ] **Passo 3:** implementare.
- [ ] **Passo 4:** `dotnet test` deve passare.
- [ ] **Passo 5:** commit «Fase 1: soluzione, log, argomenti».

### Task 2: Una sola copia, tray e finestra provvisoria

**File:**
- Crea: `src/Diario/Diario.csproj` (`AssemblyName` = `SAFETIA Diario del giorno`, `OutputType` WinExe, `UseWindowsForms`, `ApplicationIcon` `app.ico`, `Velopack` 1.2.161)
- Crea: `src/Diario/Program.cs`, `src/Diario/IstanzaUnica.cs`, `src/Diario/Icona.cs`, `src/Diario/Contesto.cs`, `src/Diario/FinestraInfo.cs`
- Crea: `tools/icona/genera.py` (Pillow; ridisegna `New-BitmapIcona` a 16, 32, 48 e 256 px) e il suo risultato `src/Diario/app.ico`
- Test: `tests/Diario.Tests/IstanzaUnicaTests.cs` (net8.0-windows, gira solo in CI)

**Interfacce:**
- Consuma: `Registro`, `Avvio` (Task 1).
- Produce: `sealed class IstanzaUnica : IDisposable { static IstanzaUnica? Prendi(bool nascosto, TimeSpan attesa); WaitHandle Mostra { get; } static void ChiediDiMostrare(); }`.
- Produce: `static class Icona { static Bitmap Disegna(int lato, bool fermo); }` (per tray attivo e grigio).
- Produce: `class Contesto : ApplicationContext`, con il tray, il menu (`Apri il report attività`, `SOSPENDI DIARIO` disattivato fino alla fase 4, `Esci e chiudi il programma` con la stessa domanda dello script) e l'evento `Mostra` che apre `FinestraInfo`.
- `FinestraInfo`: il segnaposto del report, con il titolo, la versione installata, la cartella dati e la scritta «Fase 1: il Diario vero arriva con le prossime versioni».

- [ ] **Passo 1: test** (`IstanzaUnicaTests`). Il primo `Prendi(false, 0)` restituisce un oggetto. Il secondo `Prendi(false, 0)` nello stesso processo, ma da un altro thread, restituisce `null` e fa scattare `Mostra` del primo entro 1 s. Dopo `Dispose` del primo, `Prendi` torna a funzionare.
- [ ] **Passo 2:** implementare `IstanzaUnica`, `Icona` e `Contesto`. `Program.Main` deve: `VelopackApp.Build()…Run()` come prima riga, poi `Application.SetHighDpiMode(PerMonitorV2)`, poi le eccezioni non gestite verso `Registro` più una MessageBox, poi l'istanza unica, il tray, il fumetto se nascosto e altrimenti `FinestraInfo`.
- [ ] **Passo 3:** `python3 tools/icona/genera.py src/Diario/app.ico` e controllo a occhio del PNG a 256 px.
- [ ] **Passo 4:** `dotnet build src/Diario -r win-x64 -p:EnableWindowsTargeting=true` deve passare su Linux.
- [ ] **Passo 5:** commit «Fase 1: istanza unica, tray, icona».

### Task 3: Avvio con Windows e aggiornamenti

**File:**
- Crea: `src/Diario/AvvioWindows.cs`, `src/Diario/Aggiornamenti.cs`
- Modifica: `src/Diario/Program.cs` (hook di Velopack), `src/Diario/Contesto.cs` (voce di menu «Avvia con Windows» con spunta)

**Interfacce:**
- Produce: `static class AvvioWindows { const string Nome = "SAFETIA Diario del giorno"; static bool Attivo(); static bool Imposta(bool attivo, string exe); }`. `Imposta` restituisce false e scrive nel log se la scrittura è negata.
- Produce: `static class Aggiornamenti { static Task Controlla(); }`. Usa `UpdateManager(new GithubSource("https://github.com/mattiamare9/diario", null, false))`; se c'è una versione nuova la scarica e la applica alla chiusura con `WaitExitThenApplyUpdates`. Se l'app non è installata (`!mgr.IsInstalled`) non fa niente. Ogni eccezione finisce in una riga di log.
- Hook: `OnAfterInstallFastCallback` chiama `Imposta(true)`; `OnBeforeUninstallFastCallback` chiama `Imposta(false)`.
  **Nessuna migrazione dal vecchio programma in questa fase** (spec: avviene alla fase 5).

- [ ] **Passo 1:** implementare. `Aggiornamenti.Controlla()` va chiamato 30 s dopo l'avvio e poi ogni 6 ore, con un timer WinForms.
- [ ] **Passo 2:** build come nel Task 2, passo 4.
- [ ] **Passo 3:** commit «Fase 1: avvio con Windows, aggiornamenti».

### Task 4: CI su GitHub Actions con release e screenshot

**File:**
- Crea: `.github/workflows/build.yml`
- Crea: `tools/ci/screenshot.ps1` (avvia l'exe installato, aspetta 5 s, salva lo schermo intero in PNG, chiude il processo)

**Flusso** (`on: push main` e `workflow_dispatch`; `permissions: contents: write`):
1. `actions/setup-dotnet` 8.0.x; `dotnet test` (Core e Diario.Tests).
2. Versione `1.0.${{ github.run_number }}`; `dotnet publish src/Diario -c Release -r win-x64 --self-contained -o publish -p:Version=<versione>`.
3. `dotnet tool install -g vpk --version 1.2.161`; `vpk download github --repoUrl https://github.com/mattiamare9/diario --pre` (permette i delta, `continue-on-error`).
4. `vpk pack -u SafetiaDiario -v <versione> -p publish -e "SAFETIA Diario del giorno.exe" --packTitle "SAFETIA Diario del giorno" -i src/Diario/app.ico --shortcuts Desktop,StartMenuRoot`.
5. Prova: lancia `Releases\SafetiaDiario-win-Setup.exe --silent`, poi `tools/ci/screenshot.ps1`. Deve passare se il processo resta vivo 5 s; carica `screenshot.png` e il log come artifact.
6. `vpk upload github --repoUrl … --token ${{ secrets.GITHUB_TOKEN }} --publish --pre --releaseName "Diario <versione>" --tag v<versione>`.

- [ ] **Passo 1:** scrivere i file, fare push e aspettare `gh run watch`.
- [ ] **Passo 2:** scaricare l'artifact e guardare lo screenshot: deve comparire `FinestraInfo` con la versione.
- [ ] **Passo 3:** controllare che la release `v1.0.N` esista come prerelease, con `Setup.exe`, `.nupkg` e `RELEASES`.
- [ ] **Passo 4:** commit dei ritocchi eventuali e aggiornamento del README con il link al Setup.

## Fuori da questa fase

Firma del codice (da decidere), migrazione dal vecchio programma, il Diario vero (fasi 2–5).
