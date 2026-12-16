# Prova di avvio in CI: installa con il Setup, aspetta, controlla che il Diario sia vivo e fotografa lo schermo.
param([string]$Setup, [string]$Out = 'screenshot.png')
$ErrorActionPreference = 'Stop'
Start-Process -FilePath $Setup -ArgumentList '--silent' -Wait
# con --silent il Setup non apre il programma: lo si apre come farebbe l'utente dall'icona
Start-Process -FilePath "$env:LOCALAPPDATA\SafetiaDiario\current\SAFETIA Diario del giorno.exe"
Start-Sleep -Seconds 8
$p = Get-Process -Name 'SAFETIA Diario del giorno' -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$b = [System.Windows.Forms.SystemInformation]::VirtualScreen
$bmp = New-Object System.Drawing.Bitmap $b.Width, $b.Height
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.CopyFromScreen($b.Left, $b.Top, 0, 0, $bmp.Size)
$bmp.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png)
$run = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run' -Name 'SAFETIA Diario del giorno' -ErrorAction SilentlyContinue
Write-Host ('Avvio con Windows: ' + $(if ($run) { $run.'SAFETIA Diario del giorno' } else { 'NON impostato' }))
Get-ChildItem "$env:LOCALAPPDATA\SAFETIA\AssistenteAttivita" -Filter '*log*' -ErrorAction SilentlyContinue | ForEach-Object { Get-Content $_.FullName }
if (-not $p) { throw 'Il Diario non è in esecuzione dopo l''installazione' }
if (-not $run) { throw 'Avvio con Windows non impostato dall''installazione' }
$p | Stop-Process
