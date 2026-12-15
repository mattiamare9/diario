@echo off
REM SAFETIA
REM Avvia SAFETIA Diario del giorno - Revisione: 28 2026-11-14T00:34
REM Avvio di riserva: da usare se l'antivirus blocca l'eseguibile (Accesso negato).
REM In quel caso icona sul desktop e avvio automatico useranno questo file.
REM Avvia sempre la revisione piu recente presente nella cartella.
chcp 65001 >nul
setlocal EnableDelayedExpansion
set "PS1="
for /f "usebackq delims=" %%F in (`dir /b /o:n "%~dp0SAFETIA Diario del giorno rev.*.ps1" 2^>nul`) do set "PS1=%%F"
if not defined PS1 (
  echo File "SAFETIA Diario del giorno rev.xx ....ps1" non trovato nella cartella del programma.
  pause
  exit /b 1
)
start "" powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "%~dp0!PS1!" %1
exit /b 0
