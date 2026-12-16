# SAFETIA Diario del giorno

Programma Windows (.NET 8, WinForms) che sostituisce lo script PowerShell "Diario del giorno" rev.31
(in `originale/`). I dati restano solo sul PC, in `%LOCALAPPDATA%\SAFETIA\AssistenteAttivita`.

- Progetto: `docs/superpowers/specs/2026-12-16-diario-net-design.md`
- Installazione: `SafetiaDiario-win-Setup.exe` dall'ultima [release](https://github.com/mattiamare9/diario/releases)
  (per utente, senza amministratore; si aggiorna da solo dalle release normali, non dalle prerelease).
- Ogni push su `main` compila su GitHub Actions (Windows), esegue i test, installa e apre il programma,
  salva uno screenshot (artifact `prova-avvio`) e pubblica una prerelease.

Stato: **fase 1 (guscio)**. Il Diario vero arriva con le fasi 2-5: fino ad allora non installarlo sui PC che usano lo script.

Su Linux si provano solo i calcoli: `dotnet test tests/Diario.Core.Tests`.
