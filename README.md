# SAFETIA Diario del giorno

Programma Windows (.NET 8, WinForms) che sostituisce lo script PowerShell "Diario del giorno" rev.31
(in `originale/`). I dati restano solo sul PC, in `%LOCALAPPDATA%\SAFETIA\AssistenteAttivita`.

- Progetto: `docs/superpowers/specs/2026-12-16-diario-net-design.md`
- Installazione: dal portale Argo (https://assistente.safetia.it, gruppo `app-assistente`) oppure
  `SafetiaDiario-win-Setup.exe` dall'ultima [release](https://github.com/mattiamare9/diario/releases).
  Per utente, senza amministratore; si aggiorna da solo dalle release.
- Accesso: login Argo (passkey nel browser) al primo avvio, poi al massimo una volta al mese; controllo del permesso ogni 24 ore.
- Al primo avvio chiude il vecchio script, toglie le sue voci di avvio e la sua icona; i dati restano quelli.
- Ogni push su `main` compila su GitHub Actions (Windows), esegue i test (calcoli confrontati con lo script originale),
  installa e apre il programma, salva uno screenshot (artifact `prova-avvio`), pubblica la release
  (restano le ultime 3) e copia il Setup su assistente.safetia.it.

Su Linux si provano solo i calcoli: `dotnet test tests/Diario.Core.Tests`.
