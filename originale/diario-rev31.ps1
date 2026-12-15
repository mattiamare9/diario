# =====================================================================
#  SAFETIA
#  Diario del giorno
#  Revisione: 31 2026-11-14T12:22
#  rev.31: al ritorno al PC una sola domanda per assenza (pezzi vicini uniti); con "Pausa" la scheda si chiude e basta
# =====================================================================
#  Avvio: "SAFETIA Diario del giorno.exe" (avvia la revisione più recente di questo file). Nessuna installazione.
#  Copyright (c) SAFETIA SRL. Tutti i diritti riservati.
#  Dati: SOLO su questo PC (%LOCALAPPDATA%\SAFETIA\AssistenteAttivita). Nessun invio automatico:
#  la mail si apre come bozza in Outlook e la invia l'operatore dopo averla controllata.
#  Riferimenti: art. 4 L. 300/1970, artt. 5, 13, 35 Reg. UE 2016/679.
# =====================================================================
param([string]$Modo = '', [string]$AvvioExe = '')

Set-StrictMode -Off
$ErrorActionPreference = 'Stop'

$Script:AppNome    = 'Diario del giorno'
$Script:FileBase   = 'SAFETIA Diario del giorno'
$Script:Revisione  = '31'
$Script:DataRev    = '2026-11-14T12:22'
$Script:AppDir     = $PSScriptRoot
$Script:BatPath    = Join-Path $Script:AppDir 'Avvia SAFETIA Diario del giorno.bat'
$Script:ExePath    = $(if ($AvvioExe -and (Test-Path -LiteralPath $AvvioExe)) { $AvvioExe } else { Join-Path $Script:AppDir 'SAFETIA Diario del giorno.exe' })
# l'eseguibile si usa per icona e avvio automatico solo se ha avviato davvero il programma (avvio corrente);
# se è bloccato (es. antivirus: "Accesso negato") e si apre con il file .bat, icona e avvio automatico usano il .bat
$Script:UsaExe = [bool]$AvvioExe -and (Test-Path -LiteralPath $Script:ExePath)
$Script:TestoNDA   = 'ACCORDO DI RISERVATEZZA (non disclosure agreement) che si applica dall''apertura di questo software.'
$Script:TestoCopyright = 'Copyright © SAFETIA SRL. Tutti i diritti riservati. È vietata la copia e la riproduzione dei contenuti e immagini in qualsiasi forma.'
$Script:DataDir    = Join-Path $env:LOCALAPPDATA 'SAFETIA\AssistenteAttivita'
$Script:GiorniDir  = Join-Path $Script:DataDir 'giorni'
$Script:FileImp    = Join-Path $Script:DataDir 'impostazioni.json'
$Script:FileRegAtt = Join-Path $Script:DataDir 'regole_attivita.csv'
$Script:FileRegRS  = Join-Path $Script:DataDir 'regole_ragioni_sociali.csv'
$Script:FileApprese = Join-Path $Script:DataDir 'ragioni_sociali_apprese.csv'
$Script:FileConferme = Join-Path $Script:DataDir 'conferme_lettura.csv'
$Script:FilePreventivi = Join-Path $Script:DataDir 'ore_da_preventivo.csv'
$Script:FileAziende = Join-Path $Script:DataDir 'aziende_scritte.csv'
$Script:FileLogInvii = Join-Path $Script:DataDir 'log_invii.csv'
$Script:FileIco    = Join-Path $Script:DataDir 'Assistente attivita.ico'
$Script:LogFile    = Join-Path $Script:AppDir ($Script:FileBase + ' log ' + $env:USERNAME + '.txt')
$Script:Utf8Bom    = New-Object System.Text.UTF8Encoding $true
$Script:CultIt     = [Globalization.CultureInfo]::GetCultureInfo('it-IT')
$Script:CultInv    = [Globalization.CultureInfo]::InvariantCulture
$Script:FmtIso     = 'yyyy-MM-ddTHH:mm:ss'
$Script:ScriptVerificaEplan = 'D:\T1 Dropbox\DOC-SA\Z_AI_AMMINISTRAZ\EDUPLANWEB\eplan_verifica_operatore.ps1'
$Script:ApiKeyPredefinita   = 'D:\T1 Dropbox\DOC-SA\Z_AI_AMMINISTRAZ\EDUPLANWEB\EPLAN apikey.txt'
$Script:TestoInformativa = 'Questo software non è installato nel pc e non comunica alcun dato al di fuori di questo PC. Solo dopo aver verificato il report del lavoro del giorno potrai inviare la mail con il report con ciò che desideri venga inviato. Questo software non è programmato per inviare dati all''esterno a meno che non venga manomesso.'


#region LOGICA
# ---------------------------------------------------------------------
# Funzioni di calcolo pure (nessuna finestra): provabili a parte
# ---------------------------------------------------------------------
function Convert-NumeroIt {
    param([string]$s)
    if ($null -eq $s) { return $null }
    $t = ($s.Trim() -replace '\s', '')
    if ($t -match '^-?\d{1,3}(\.\d{3})+(,\d+)?$') { $t = $t -replace '\.', '' }
    $t = $t -replace ',', '.'
    $n = 0.0
    if ([double]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) { return $n }
    return $null
}

function Get-CondizioneFiltro {
    # Interpreta il testo della casella filtro: elenco, intervallo, operatore o testo libero
    param([string]$filtro)
    if ($null -eq $filtro) { return $null }
    $f = $filtro.Trim()
    if ($f -eq '') { return $null }
    if ($f.StartsWith('=') -and $f.Contains('|')) {
        $vals = @($f.Substring(1).Split('|') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
        return @{ Tipo = 'lista'; Valori = $vals; Originale = $f }
    }
    $l = ($f.ToLower() -replace '\s+', ' ')
    $n = '(-?[\d][\d\.,]*)'
    if ($l -match "^(?:da|tra) $n (?:a|e) $n$") {
        $a = Convert-NumeroIt $Matches[1]; $b = Convert-NumeroIt $Matches[2]
        if ($null -ne $a -and $null -ne $b) { return @{ Tipo = 'range'; Min = [Math]::Min($a, $b); Max = [Math]::Max($a, $b); Originale = $f } }
    }
    if ($l -match "^$n ?- ?$n$") {
        $a = Convert-NumeroIt $Matches[1]; $b = Convert-NumeroIt $Matches[2]
        if ($null -ne $a -and $null -ne $b) { return @{ Tipo = 'range'; Min = [Math]::Min($a, $b); Max = [Math]::Max($a, $b); Originale = $f } }
    }
    $regole = @(
        @{ Re = "^fino (?:a|al|ai) $n$"; Op = '<=' },
        @{ Re = "^al massimo $n$"; Op = '<=' },
        @{ Re = "^almeno $n$"; Op = '>=' },
        @{ Re = "^(?:sotto|meno)(?: (?:i|a|al|ai|di|del|dei))? $n$"; Op = '<' },
        @{ Re = "^(?:sopra|pi[u$([char]0x00F9)])(?: (?:i|a|al|ai|di|del|dei))? $n$"; Op = '>' }
    )
    foreach ($r in $regole) {
        if ($l -match $r.Re) {
            $v = Convert-NumeroIt $Matches[1]
            if ($null -ne $v) { return @{ Tipo = 'op'; Op = $r.Op; Valore = $v; Originale = $f } }
        }
    }
    if ($l -match "^(>=|<=|<>|>|<|=) ?$n$") {
        $v = Convert-NumeroIt $Matches[2]
        if ($null -ne $v) { return @{ Tipo = 'op'; Op = $Matches[1]; Valore = $v; Originale = $f } }
    }
    if ($l -match "^$n$") {
        $v = Convert-NumeroIt $Matches[1]
        if ($null -ne $v) { return @{ Tipo = 'op'; Op = '='; Valore = $v; Originale = $f } }
    }
    return @{ Tipo = 'testo'; Testo = $f; Originale = $f }
}

function Test-Filtro {
    # $testo = valore della cella come appare; $numero = valore numerico (solo colonne numeriche, altrimenti $null)
    param([string]$testo, $numero, $cond)
    if ($null -eq $cond) { return $true }
    if ($null -eq $testo) { $testo = '' }
    switch ($cond.Tipo) {
        'lista' {
            foreach ($v in $cond.Valori) {
                $x = $(if ($v -eq '(vuoto)') { '' } else { $v })
                if ([string]::Equals($x, $testo, [StringComparison]::OrdinalIgnoreCase)) { return $true }
            }
            return $false
        }
        'testo' { return ($testo.IndexOf($cond.Testo, [StringComparison]::OrdinalIgnoreCase) -ge 0) }
        'range' {
            if ($null -eq $numero) { return ($testo.IndexOf($cond.Originale, [StringComparison]::OrdinalIgnoreCase) -ge 0) }
            return ($numero -ge $cond.Min -and $numero -le $cond.Max)
        }
        'op' {
            if ($null -eq $numero) { return ($testo.IndexOf($cond.Originale.TrimStart('=', '<', '>', ' '), [StringComparison]::OrdinalIgnoreCase) -ge 0) }
            switch ($cond.Op) {
                '<'  { return ($numero -lt $cond.Valore) }
                '<=' { return ($numero -le $cond.Valore) }
                '>'  { return ($numero -gt $cond.Valore) }
                '>=' { return ($numero -ge $cond.Valore) }
                '<>' { return ($numero -ne $cond.Valore) }
                default { return ($numero -eq $cond.Valore) }
            }
        }
    }
    return $true
}

function ConvertTo-CampoCsv {
    param($v)
    if ($null -eq $v) { $v = '' }
    return '"' + ([string]$v).Replace('"', '""') + '"'
}

function Split-RigaCsv {
    # Divide una riga CSV con separatore ; e campi tra virgolette
    param([string]$riga)
    $campi = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $inVirg = $false
    $i = 0
    while ($i -lt $riga.Length) {
        $c = $riga[$i]
        if ($inVirg) {
            if ($c -eq '"') {
                if ($i + 1 -lt $riga.Length -and $riga[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ }
                else { $inVirg = $false }
            } else { [void]$sb.Append($c) }
        } else {
            if ($c -eq '"') { $inVirg = $true }
            elseif ($c -eq ';') { $campi.Add($sb.ToString()); [void]$sb.Clear() }
            else { [void]$sb.Append($c) }
        }
        $i++
    }
    $campi.Add($sb.ToString())
    return ,$campi.ToArray()
}

function Get-NumeroRevisione {
    param([string]$nomeFile)
    if ($nomeFile -match 'rev\.(\d+)') { return [int]$Matches[1] }
    return -1
}

function Step-Rilevazione {
    # Decide cosa fare con il campione appena letto rispetto al blocco in corso.
    # $corrente: $null o @{Inizio;Fine;App;Titolo;Pratica}
    # $campione: @{Ora;App;Titolo;Pratica;InattivoSec}
    param($corrente, $campione, [double]$sogliaSec, [double]$tolleranzaSec = 30)
    $ignora = @('LockApp', 'LogonUI', 'ScreenSaver')
    $fermo = ($campione.InattivoSec -ge $sogliaSec) -or [string]::IsNullOrEmpty($campione.App) -or ($ignora -contains $campione.App)
    if ($fermo) {
        if ($null -eq $corrente) { return @{ Azione = 'nulla' } }
        $fine = $campione.Ora.AddSeconds(-[double]$campione.InattivoSec)
        if ($fine -gt $corrente.Fine) { $fine = $corrente.Fine }
        if ($fine -lt $corrente.Inizio) { $fine = $corrente.Inizio }
        return @{ Azione = 'chiudi'; Fine = $fine }
    }
    if ($null -ne $corrente) {
        $gap = ($campione.Ora - $corrente.Fine).TotalSeconds
        $stessoGiorno = ($campione.Ora.Date -eq $corrente.Inizio.Date)
        if ($gap -le $tolleranzaSec -and $stessoGiorno -and $corrente.App -eq $campione.App -and
            $corrente.Titolo -eq $campione.Titolo -and $corrente.Pratica -eq $campione.Pratica) {
            return @{ Azione = 'estendi'; Fine = $campione.Ora }
        }
        $inizio = $campione.Ora
        if ($gap -le $tolleranzaSec -and $gap -ge 0 -and $corrente.Fine.Date -eq $campione.Ora.Date) { $inizio = $corrente.Fine }
        return @{ Azione = 'nuovo'; Inizio = $inizio; Fine = $campione.Ora }
    }
    return @{ Azione = 'nuovo'; Inizio = $campione.Ora; Fine = $campione.Ora }
}



function Format-Durata3 {
    # Secondi -> HH:MM:SS
    param([double]$secondi)
    if ($secondi -lt 0) { $secondi = 0 }
    $s = [int][Math]::Round($secondi)
    return ('{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($s / 3600), [int][Math]::Floor(($s % 3600) / 60), ($s % 60))
}

function Convert-OraTesto {
    # "9", "9:5", "09:05", "09:05:30", "9.05" -> TimeSpan oppure $null
    param([string]$t)
    if ($null -eq $t) { return $null }
    $t = $t.Trim().Replace('.', ':')
    if ($t -notmatch '^(\d{1,2})(?::(\d{1,2}))?(?::(\d{1,2}))?$') { return $null }
    $h = [int]$Matches[1]; $m = 0; $sec = 0
    if ($Matches[2]) { $m = [int]$Matches[2] }
    if ($Matches[3]) { $sec = [int]$Matches[3] }
    if ($h -gt 23 -or $m -gt 59 -or $sec -gt 59) { return $null }
    return New-Object TimeSpan $h, $m, $sec
}

# ---------------------------------------------------------------------
# Interpretazione locale (regole, nessun servizio esterno)
# ---------------------------------------------------------------------
$Script:CategorieApp = [ordered]@{
    'WINWORD' = 'Redazione documento Word'; 'EXCEL' = 'Elaborazione foglio Excel'; 'POWERPNT' = 'Preparazione presentazione'
    'OUTLOOK' = 'Gestione e-mail'; 'olk' = 'Gestione e-mail'; 'Thunderbird' = 'Gestione e-mail'
    'chrome' = 'Consultazione web'; 'msedge' = 'Consultazione web'; 'firefox' = 'Consultazione web'; 'opera' = 'Consultazione web'; 'brave' = 'Consultazione web'
    'AcroRd32' = 'Lettura/revisione PDF'; 'Acrobat' = 'Lettura/revisione PDF'; 'FoxitPDFReader' = 'Lettura/revisione PDF'; 'FoxitPDFEditor' = 'Lettura/revisione PDF'; 'SumatraPDF' = 'Lettura/revisione PDF'; 'PDFXEdit' = 'Lettura/revisione PDF'
    'explorer' = 'Gestione file e cartelle'; 'Dropbox' = 'Gestione file e cartelle'
    'Teams' = 'Teams (chat o riunione)'; 'ms-teams' = 'Teams (chat o riunione)'; 'Zoom' = 'Riunione/corso online'; 'g2mui' = 'Riunione/corso online'; 'GoTo' = 'Riunione/corso online'; 'GoToMeeting' = 'Riunione/corso online'
    'acad' = 'Disegno CAD'; 'DraftSight' = 'Disegno CAD'; 'notepad' = 'Appunti'; 'WhatsApp' = 'Gestione WhatsApp'; 'Telegram' = 'Gestione messaggi'
    'Assistente' = 'Assistente attività (report)'
}

function Get-RegoleAttivitaPredefinite {
    $r = @(
        @('DVR', 'Redazione DVR'), @('POS', 'Redazione POS'), @('PSC', 'Redazione PSC'), @('DUVRI', 'Redazione DUVRI'),
        @('PiMUS', 'Redazione PiMUS'), @('fascicolo', 'Fascicolo tecnico/dell''opera'), @('verbale', 'Verbale'), @('sopralluog', 'Sopralluogo e verbale'),
        @('offert', 'Preparazione offerta'), @('preventiv', 'Preparazione offerta'), @('fattur', 'Amministrazione e fatture'),
        @('attestat', 'Attestati di formazione'), @('registro', 'Registro presenze'), @('corso', 'Formazione/corsi'), @('dispens', 'Materiale didattico'),
        @('slide', 'Materiale didattico'), @('emergenz', 'Piano di emergenza'), @('evacuazion', 'Piano di emergenza'), @('rumore', 'Valutazione rumore'),
        @('vibrazion', 'Valutazione vibrazioni'), @('chimic', 'Valutazione rischio chimico'), @('MMC', 'Valutazione MMC'), @('movimentazion', 'Valutazione MMC'),
        @('stress', 'Valutazione stress lavoro-correlato'), @('incendi', 'Prevenzione incendi'), @('antincendi', 'Prevenzione incendi'), @('ATEX', 'Valutazione ATEX'),
        @('HACCP', 'Piano HACCP'), @('marcatura', 'Sicurezza macchine e marcatura CE'), @('macchin', 'Sicurezza macchine e marcatura CE'),
        @('nomin', 'Nomine e deleghe'), @('procedur', 'Procedura'), @('relazion', 'Relazione tecnica'), @('ISO 45001', 'Sistema di gestione'),
        @('eduplan', 'Gestionale Eduplanweb'), @('eplanweb', 'Gestionale Eduplanweb'), @('odoo', 'Gestionale ODOO'),
        @('voucher', 'Pratiche bandi e voucher'), @('MIMIT', 'Pratiche bandi e voucher'), @('invitalia', 'Pratiche bandi e voucher'), @('bando', 'Pratiche bandi e voucher'),
        @('accreditament', 'Pratiche di accreditamento'), @('anagrafic', 'Gestione anagrafiche'), @('edizion', 'Organizzazione corsi'), @('fabbisogno', 'Analisi fabbisogno formativo'),
        @('planimetri', 'Planimetrie di evacuazione'), @('prova di emergenza', 'Prova di emergenza'), @('RLS', 'Elezione e supporto RLS'), @('docent', 'Gestione docenti'),
        @('scansion', 'Attestati e scansioni'), @('webinar', 'Corso in videoconferenza'), @('social', 'Marketing - social'), @('facebook', 'Marketing - social'),
        @('instagram', 'Marketing - social'), @('linkedin', 'Marketing - social'), @('sofia', 'Portale S.O.F.I.A. formazione docenti'), @('videosorveglianz', 'Istanza videosorveglianza'),
        @('INL', 'Pratica Ispettorato del Lavoro'), @('ISO 42001', 'Sistema di gestione'), @('CIVA', 'Pratiche CIVA INAIL'), @('commess', 'Gestione commesse'),
        @('DI.CO', 'Dichiarazione di conformità impianti'), @('dichiarazione di conformit', 'Dichiarazione di conformità impianti'), @('schem', 'Analisi schemi impianti'),
        @('appunti', 'Preparazione appunti'), @('template', 'Modelli e strumenti interni'), @('riunion', 'Riunione'), @('stima', 'Stima tempi e costi'),
        @('scadut', 'Comunicazione documenti scaduti'), @('consuntiv', 'Consuntivo ore'), @('ricostruzione ore', 'Consuntivo ore'), @('data certa', 'Data certa documenti'),
        @('coordinament', 'Coordinamento interno'), @('punto della situazione', 'Coordinamento interno'), @('quesit', 'Quesiti tecnici'), @('rifiut', 'Gestione rifiuti'),
        @('SPISAL', 'Rapporti con SPISAL'), @('ordine degli ingegneri', 'Ordine degli Ingegneri'), @('ordine ingegneri', 'Ordine degli Ingegneri'), @('CSE', 'Coordinamento sicurezza (CSE)')
    )
    return ,@($r | ForEach-Object { [pscustomobject]@{ Parola = $_[0]; Valore = $_[1] } })
}

# Categorie (tasti con icona): modulo DR-GC15 rev.04 "Diario del giorno" + casi ricorrenti nei report via mail
function Get-Categorie {
    $e = { param($c) [char]::ConvertFromUtf32($c) }
    # icone scelte per essere riconoscibili anche in bianco e nero (modulo DR-GC15 dove chiaro)
    $l = @(
        @('Tecnico e commesse', 0x1F6A8, 'Verifica attività urgenti'), @('Tecnico e commesse', 0x1F50D, 'Sopralluogo dal cliente'),
        @('Tecnico e commesse', 0x1F4DD, 'Stesura documenti e invio per e-mail'), @('Tecnico e commesse', 0x1F4D1, 'Analisi documenti e schemi del cliente'),
        @('Tecnico e commesse', 0x1F4E6, 'Consegna dal cliente'), @('Tecnico e commesse', 0x1F91D, 'Ricevimento clienti'),
        @('Tecnico e commesse', 0x1F4DA, 'Ricerca e studio della normativa'), @('Tecnico e commesse', 0x1F4CA, 'Creazione slide'),
        @('Tecnico e commesse', 0x1F4B6, 'Preventivi e offerte'), @('Tecnico e commesse', 0x1F4CB, 'Gestione commesse e pianificazione'),
        @('Tecnico e commesse', 0x1F525, 'Prova di emergenza'), @('Tecnico e commesse', 0x1F697, 'Trasferta'), @('Tecnico e commesse', 0x26A0, 'Emergenze / problemi / imprevisti'),
        @('Formazione', 0x1F464, 'Ricerca docente'), @('Formazione', 0x1F4C5, 'Organizzazione pre-corso'), @('Formazione', 0x1F393, 'Docenza'),
        @('Formazione', 0x1F465, 'Tutoraggio'), @('Formazione', 0x2705, 'Organizzazione post-corso'), @('Formazione', 0x1F5A8, 'Attestati e scansioni'),
        @('Formazione', 0x1F5C2, 'Gestionale e anagrafiche'), @('Formazione', 0x1F4E3, 'Marketing - social - vendite'),
        @('Formazione', 0x1F4D6, 'Formazione e aggiornamento personale'),
        @('Comunicazione', 0x1F4AC, 'Gestione e-mail / WhatsApp / Teams'), @('Comunicazione', 0x1F4DE, 'Telefonata fatta'),
        @('Comunicazione', 0x1F4F2, 'Telefonata ricevuta'), @('Comunicazione', 0x1F4F9, 'Riunione / call'),
        @('Comunicazione', 0x1F4E5, 'Mail ricevute (lettura)'), @('Comunicazione', 0x1F4E4, 'Mail inviate'), @('Comunicazione', 0x1F5E3, 'Coordinamento interno'),
        @('Altro', 0x1F3DB, 'Pratiche amministrative e bandi'), @('Altro', 0x1F4BB, 'Sviluppo strumenti interni'),
        @('Altro', 0x1F5D3, 'Pianificazione di domani'), @('Altro', 0x23F8, 'Interrotto'), @('Altro', 0x2615, 'Pausa'), @('Altro', 0x1F3D6, 'Assenza / permesso'), @('Altro', 0x1F4CC, 'Varie')
    )
    return ,@($l | ForEach-Object { [pscustomobject]@{ Gruppo = $_[0]; Icona = (& $e $_[1]); Nome = $_[2] } })
}
$Script:Categorie = Get-Categorie

function Test-NonLavoro {
    # Tipi che non sono tempo di lavoro: pausa e assenza/permesso
    param([string]$tipo)
    return (@('Pausa', 'Assenza / permesso') -contains $tipo)
}

function Get-RiepilogoPer {
    # Somma i secondi delle righe di lavoro per la proprietà indicata (Tipo o RS); ordinato per durata
    param($righe, [string]$proprieta, [string]$vuoto = '(non indicata)')
    $h = @{}
    foreach ($r in $righe) {
        if (Test-NonLavoro $r.Tipo) { continue }
        $k = [string]$r.$proprieta; if (-not $k) { $k = $vuoto }
        $h[$k] = [double]$h[$k] + ($r.Fine - $r.Inizio).TotalSeconds
    }
    return ,@($h.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { [pscustomobject]@{ Chiave = $_.Key; Secondi = $_.Value } })
}

function Get-IconaTipo {
    param([string]$nome)
    foreach ($c in $Script:Categorie) { if ($c.Nome -eq $nome) { return $c.Icona } }
    return [char]::ConvertFromUtf32(0x1F9E9)
}

function Get-CategoriaAuto {
    # Classifica il lavoro con uno dei tipi di attività (nomi dei tasti), da etichetta, programma e titolo finestra
    param([string]$app, [string]$cat, [string]$etich, [string]$titolo)
    $t = ([string]$etich) + ' ' + ([string]$titolo)
    $mappa = @(
        @('(?i)preventiv|offert|stima tempi', 'Preventivi e offerte'), @('(?i)eduplan|eplanweb|odoo|anagrafic|gestionale', 'Gestionale e anagrafiche'),
        @('(?i)attestat|scansion', 'Attestati e scansioni'), @('(?i)voucher|mimit|invitalia|bando|accreditament|spisal|ispettorato|\bINL\b|civa|pratica', 'Pratiche amministrative e bandi'),
        @('(?i)social|facebook|instagram|linkedin|marketing', 'Marketing - social - vendite'), @('(?i)coordinament|punto della situazione', 'Coordinamento interno'),
        @('(?i)consuntiv|ricostruzione ore|commess', 'Gestione commesse e pianificazione'), @('(?i)schem|analisi document|documenti ricevut', 'Analisi documenti e schemi del cliente'),
        @('(?i)riunion|\bcall\b', 'Riunione / call'), @('(?i)template|modelli e strumenti', 'Sviluppo strumenti interni'),
        @('(?i)prova di emergenza', 'Prova di emergenza'), @('(?i)sopralluog', 'Sopralluogo dal cliente'),
        @('(?i)gestione docenti|ricerca docent', 'Ricerca docente'), @('(?i)registro presenze|organizzazione corsi|fabbisogno|edizion|iscrizion|convocazion', 'Organizzazione pre-corso'),
        @('(?i)corso in videoconferenza|webinar|tutoraggio', 'Tutoraggio'), @('(?i)materiale didattico|dispens|slide', 'Creazione slide'),
        @('(?i)quesiti|normativ|interpell|circolar', 'Ricerca e studio della normativa'),
        @('(?i)redazione|verbale|relazione|procedura|fascicolo|piano|valutazione|nomine|dichiarazione|planimetri|appunti|DVR|POS|PSC|DUVRI|HACCP|ATEX', 'Stesura documenti e invio per e-mail')
    )
    $documento = @('Redazione documento Word', 'Elaborazione foglio Excel', 'Lettura/revisione PDF', 'Disegno CAD', 'Preparazione presentazione') -contains $cat
    foreach ($m in $mappa) {
        if ($documento -and $m[1] -eq 'Riunione / call') { continue }
        if ($t -match $m[0]) { return $m[1] }
    }
    switch ($cat) {
        'Gestione e-mail' {
            # finestra principale = lettura; risposta, inoltro o nuovo messaggio = mail inviate
            if ($titolo -match '^(?i)(RE|R|FW|FWD|I|INOLTRO|RIF)\s*:|^(?i)Senza titolo|Non titolato|Untitled') { return 'Mail inviate' }
            return 'Mail ricevute (lettura)'
        }
        'Gestione WhatsApp' { return 'Gestione e-mail / WhatsApp / Teams' }
        'Gestione messaggi' { return 'Gestione e-mail / WhatsApp / Teams' }
        'Teams (chat o riunione)' { if ($titolo -match '(?i)riunione|meeting|call|chiamata') { return 'Riunione / call' }; return 'Gestione e-mail / WhatsApp / Teams' }
        'Riunione/corso online' { return 'Riunione / call' }
        'Preparazione presentazione' { return 'Creazione slide' }
        'Consultazione web' {
            if ($titolo -match '(?i)normattiva|gazzetta|eur-lex|inail|vigilfuoco|lavoro\.gov|ispettorato|uni\.com|ceinorme|interpell|circolar|safetynet|puntosicuro|insic') { return 'Ricerca e studio della normativa' }
            if ($titolo -match '(?i)gmail|outlook|posta') { return 'Mail ricevute (lettura)' }
            if ($titolo -match '(?i)zoom|meet|teams|gotomeeting|webex') { return 'Riunione / call' }
            return 'Varie'
        }
        { $_ -in @('Redazione documento Word', 'Elaborazione foglio Excel', 'Lettura/revisione PDF', 'Disegno CAD', 'Appunti') } { return 'Stesura documenti e invio per e-mail' }
        'Gestione file e cartelle' { return 'Stesura documenti e invio per e-mail' }
    }
    return 'Varie'
}

function Get-RagioneSocialeDaTesto {
    # Nome del cliente letto dall'intestazione di un documento o dallo schermo (esclusa SAFETIA, che firma i documenti)
    param([string]$testo)
    if ([string]::IsNullOrWhiteSpace($testo)) { return '' }
    $suff = '(?:S\.?R\.?L\.?S?|S\.?P\.?A\.?|S\.?N\.?C\.?|S\.?A\.?S\.?|S\.?S\.?|SOC\.?\s*COOP\.?(?:\s*A\s*R\.?L\.?)?|COOPERATIVA|ONLUS|SOCIET[AÀ]\s+AGRICOLA|AZ(?:IENDA|\.)\s+AGRICOLA)'
    foreach ($riga in ($testo -split '[\r\n\t\a\v|]+')) {
        $r = $riga.Trim(); if ($r.Length -lt 4) { continue }
        foreach ($m in [regex]::Matches($r, "((?:[\p{L}\p{N}&'.\-]+\s+){0,4}?$suff(?:\s+[\p{L}\p{N}&'.]+){0,3})(?![\p{L}])", 'IgnoreCase')) {
            $v = $m.Groups[1].Value.Trim(' ', '-', '_', ',', ';', ':')
            if (-not (Test-SuffissoValido $v)) { continue }
            $v = ($v -replace "^(?:(?:offerta|preventivo|dvr|pos|psc|duvri|verbale|relazione|corso|re|r|fw|fwd|i|rif\.?|richiesta|per|di|a|cliente|ditta|spett\.?le|committente|azienda|datore di lavoro|ragione sociale|ordine|contratto|fattura|nomina|attestat[oi])[\s:_-]+)+", '').Trim()
            if ($v -match '(?i)safetia') { continue }
            if ($v.Length -ge 5 -and $v -match '\p{L}{2}') { return $v }
        }
    }
    return ''
}

function Get-RipartizioneFatturato {
    # Tempo lavorato, fatturabile al cliente (ragione sociale diversa da SAFETIA e non "in capo a Safetia") e addebitato a SAFETIA
    param($righe)
    $lav = 0.0; $cli = 0.0
    foreach ($r in $righe) {
        if (Test-NonLavoro $r.Tipo) { continue }
        $d = ($r.Fine - $r.Inizio).TotalSeconds
        $lav += $d
        $rs = ([string]$r.RS).Trim()
        if ($rs -and $rs -notmatch '^(?i)safetia' -and $r.Capo -ne 'SI') { $cli += $d }
    }
    $saf = [Math]::Max(0, $lav - $cli)
    $pc = $(if ($lav -gt 0) { [Math]::Round(100.0 * $cli / $lav, 1) } else { 0 })
    return [pscustomobject]@{ Lavoro = $lav; Cliente = $cli; Safetia = $saf; PercCliente = $pc; PercSafetia = $(if ($lav -gt 0) { [Math]::Round(100 - $pc, 1) } else { 0 }) }
}

function Get-LivelloSoglia {
    # rosso sotto la soglia rossa, arancione fino all'obiettivo, verde dall'obiettivo in su
    param([double]$perc, [double]$rossa = 65, [double]$verde = 75)
    if ($perc -lt $rossa) { return 'rosso' }
    if ($perc -lt $verde) { return 'arancione' }
    return 'verde'
}

function Test-ParolaChiave {
    # Corrispondenza a inizio parola; parole fino a 3 lettere solo come parola intera
    param([string]$testo, [string]$parola)
    if ([string]::IsNullOrWhiteSpace($testo) -or [string]::IsNullOrWhiteSpace($parola)) { return $false }
    $p = [regex]::Escape($parola.Trim())
    $re = $(if ($parola.Trim().Length -le 3) { '(?<![\p{L}\p{N}])' + $p + '(?![\p{L}\p{N}])' } else { '(?<![\p{L}\p{N}])' + $p })
    return [regex]::IsMatch($testo, $re, 'IgnoreCase')
}

function Get-NomeFile {
    # Ultima parte del percorso (separatore \), indipendente dal sistema
    param([string]$p)
    if (-not $p) { return '' }
    return (($p.TrimEnd('\') -split '\\')[-1])
}

function Get-SenzaEstensione {
    param([string]$n)
    $s = ($n -replace '\.[A-Za-z0-9]{1,5}$', '')
    if (-not $s) { return $n }
    return $s
}

function Get-NomeDocumento {
    # Nome del documento: dal percorso se noto, altrimenti dal titolo della finestra
    param([string]$app, [string]$titolo, [string]$percorso)
    if ($percorso) {
        $foglia = Get-NomeFile $percorso
        if ($foglia) { return $foglia }
    }
    if (-not $titolo) { return '' }
    $m = [regex]::Match($titolo, '([^\\/:*?"<>|]+?\.(?:docx?|docm|xlsx?|xlsm|xlsb|pptx?|pdf|dwg|dxf|txt|csv|msg|odt|ods|rtf|jpe?g|png|zip))\b', 'IgnoreCase')
    if ($m.Success) { return $m.Groups[1].Value.Trim(' ', '*', '-') }
    if (@('WINWORD', 'EXCEL', 'POWERPNT') -contains $app) {
        $t = $titolo -replace '\s+-\s+(Word|Excel|PowerPoint)$', ''
        $t = ($t -split '\s+-\s+')[0]
        $t = ($t -replace '\[[^\]]*\]', '').Trim(' ', '*')
        if ($t -and $t -notmatch '^(Documento|Document|Cartel+a|Book|Presentazione|Presentation)\d*$') { return $t }
    }
    return ''
}

function Get-TitoloPulito {
    param([string]$app, [string]$titolo)
    $t = $titolo
    $t = $t -replace '\s+[-\u2014]\s+(Google Chrome|Microsoft[\s\u200B]*Edge|Mozilla Firefox|Opera|Brave)$', ''
    $t = $t -replace '\s+e altre \d+ pagine?.*$', ''
    $t = $t -replace '\s+-\s+(Profilo|Personale|Lavoro)\s*\d*$', ''
    if ($t.Length -gt 90) { $t = $t.Substring(0, 90) + '...' }
    return $t.Trim()
}

function Get-RagioneSociale {
    param([string]$titolo, [string]$percorso, $regoleRS, $apprese, $radici)
    $testo = ([string]$percorso) + ' | ' + ([string]$titolo)
    foreach ($r in $regoleRS) { if (Test-ParolaChiave $testo $r.Parola) { return [string]$r.Valore } }
    if ($percorso) {
        $migliore = $null; $lung = -1
        foreach ($a in $apprese) {
            $c = ([string]$a.Parola).TrimEnd('\')
            if ($c -and $percorso.StartsWith($c, [StringComparison]::OrdinalIgnoreCase) -and $c.Length -gt $lung) { $migliore = [string]$a.Valore; $lung = $c.Length }
        }
        if ($migliore) { return $migliore }
        foreach ($rad in $radici) {
            $rr = ([string]$rad).TrimEnd('\') + '\'
            if ($rr.Length -gt 1 -and $percorso.StartsWith($rr, [StringComparison]::OrdinalIgnoreCase)) {
                $resto = $percorso.Substring($rr.Length)
                $seg = ($resto -split '\\')[0]
                if ($seg -and $resto.Contains('\')) { return $seg.Trim() }
            }
        }
    }
    $suff = '(?:S\.?R\.?L\.?S?|S\.?P\.?A\.?|S\.?N\.?C\.?|S\.?A\.?S\.?|S\.?S\.?|SOC\.?\s*COOP\.?(?:\s*A\s*R\.?L\.?)?|COOPERATIVA|ONLUS|SOCIET[AÀ]\s+AGRICOLA|AZ(?:IENDA|\.)\s+AGRICOLA)'
    $parti = New-Object System.Collections.Generic.List[string]
    if ($percorso) { foreach ($p in ($percorso -split '\\')) { if ($p) { $parti.Add($p) } } }
    if ($titolo) { $parti.Add($titolo) }
    foreach ($p in $parti) {
        $m = [regex]::Match($p, "((?:[\p{L}\p{N}&'.]+\s+){0,4}?$suff(?:\s+[\p{L}\p{N}&'.]+){0,3})(?![\p{L}])", 'IgnoreCase')
        if (-not $m.Success) { continue }
        # forma "SOCIETA' AGRICOLA Nome": prende anche il nome dopo
        $v = $m.Groups[1].Value
        if (-not (Test-SuffissoValido $v)) { continue }
        $v = ($v -replace '\.(docx?|xlsx?|xlsm|pptx?|pdf|dwg)$', '')
        $v = ($v -split '\s+-\s+')[0]
        $v = $v.Trim(' ', '-', '_')
        if ($v -match '(?i)safetia') { continue }
        $v = ($v -replace "^(?:(?:offerta|preventivo|dvr|pos|psc|duvri|verbale|relazione|corso|re|r|fw|fwd|i|rif\.?|richiesta|per|di|a|cliente|ditta|spett\.?le|ordine|contratto|fattura|nomina|attestat[oi])[\s:_-]+)+", '')
        $v = $v.Trim(' ', '-', '_')
        if ($v.Length -ge 4 -and -not (Test-NomeGenerico $v)) { return $v }
    }
    return ''
}

function Test-SuffissoValido {
    # "ss", "sas", "spa", "snc" scritti in minuscolo senza punti sono parole qualsiasi (es. "ss caricando"): non sono forme societarie
    param([string]$v)
    $ult = @(($v.Trim() -split '\s+'))
    foreach ($w in $ult) {
        $p = $w.Trim('.', ',', ';', ':', ')', '(')
        if ($p -cmatch '^(ss|sas|spa|snc|SS)$') { return $false }
    }
    return $true
}

function Test-NomeGenerico {
    # nomi che non sono clienti (cartelle o finestre comuni)
    param([string]$v)
    return ([string]$v).Trim() -match '^(?i)(errore|error|personale|nuovo|nuova cartella|documenti|download|downloads|desktop|immagini|screenshot\w*|temp|varie|archivio|cartella)$'
}

function Get-Interpretazione {
    param([string]$app, [string]$titolo, [string]$percorso, $regoleAtt, $regoleRS, $apprese, $radici, [string]$cliente = '')
    $doc = Get-NomeDocumento $app $titolo $percorso
    $rs = Get-RagioneSociale $titolo $percorso $regoleRS $apprese $radici
    if ($rs -match '(?i)safetia' -or (Test-NomeGenerico $rs)) { $rs = '' }
    if (-not $rs -and $cliente) { $rs = $cliente }
    if (-not $rs) { $rs = 'SAFETIA' }
    $testo = ([string]$percorso) + ' | ' + ([string]$titolo)
    $etich = $null
    foreach ($r in $regoleAtt) { if (Test-ParolaChiave $testo $r.Parola) { $etich = [string]$r.Valore; break } }
    $cat = $Script:CategorieApp[$app]
    if (-not $cat) { $cat = $(if ($app) { 'Uso di ' + $app } else { 'Attività al PC' }) }
    if (-not $etich) { $etich = $cat }
    $att = $etich
    if ($doc) {
        $att = $etich + ' - ' + (Get-SenzaEstensione $doc)
    } elseif ($cat -eq 'Consultazione web' -and $titolo) {
        $att = $etich + ' - ' + (Get-TitoloPulito $app $titolo)
    } elseif ($cat -eq 'Gestione e-mail' -and $titolo -match '^(.+?)\s+-\s+Messaggio') {
        $att = 'Gestione e-mail - ' + $Matches[1].Trim()
    }
    $categ = Get-CategoriaAuto $app $cat $etich $titolo
    return [pscustomobject]@{ RS = $rs; Etichetta = $etich; Documento = $doc; Attivita = $att; Chiave = ($rs + '|' + $att); Categoria = $categ }
}

# ---------------------------------------------------------------------
# Costruzione del report del giorno
# ---------------------------------------------------------------------
function Merge-Segmenti {
    # Segmenti interpretati (ordinati) -> attività automatiche.
    # Segmenti brevi (< assorbiSec) e pause brevi (< gapSec) restano nell'attività in corso.
    param($segmenti, [double]$assorbiSec = 20, [double]$gapSec = 60)
    $out = New-Object System.Collections.ArrayList
    $cur = $null
    foreach ($s in ($segmenti | Sort-Object Inizio)) {
        $dur = ($s.Fine - $s.Inizio).TotalSeconds
        $gap = $(if ($cur) { ($s.Inizio - $cur.Fine).TotalSeconds } else { [double]::MaxValue })
        if ($cur -and $gap -le $gapSec -and ($s.Chiave -eq $cur.Chiave -or $dur -lt $assorbiSec)) {
            if ($s.Fine -gt $cur.Fine) { $cur.Fine = $s.Fine }
            if ($s.Chiave -eq $cur.Chiave -and $s.Percorso -and -not $cur.PercorsiSet.ContainsKey($s.Percorso)) { $cur.PercorsiSet[$s.Percorso] = 1 }
            if ($s.Rilevato -and $cur.Rilevati.Count -lt 4 -and -not $cur.Rilevati.Contains($s.Rilevato)) { $cur.Rilevati.Add($s.Rilevato) }
            continue
        }
        $inizio = $s.Inizio
        if ($cur -and $gap -le $gapSec -and $gap -gt 0) { $inizio = $cur.Fine }
        $cur = [pscustomobject]@{ Inizio = $inizio; Fine = $s.Fine; RS = $s.RS; Attivita = $s.Attivita; Chiave = $s.Chiave; PercorsiSet = @{}; Rilevati = (New-Object System.Collections.Generic.List[string]); Categoria = $s.Categoria }
        if ($s.Percorso) { $cur.PercorsiSet[$s.Percorso] = 1 }
        if ($s.Rilevato) { $cur.Rilevati.Add($s.Rilevato) }
        [void]$out.Add($cur)
    }
    # attività rimaste più brevi della soglia: unite alla precedente se contigua
    $fin = New-Object System.Collections.ArrayList
    foreach ($a in $out) {
        $prev = $(if ($fin.Count) { $fin[$fin.Count - 1] } else { $null })
        if ($prev -and ($a.Fine - $a.Inizio).TotalSeconds -lt $assorbiSec -and ($a.Inizio - $prev.Fine).TotalSeconds -le $gapSec) {
            if ($a.Fine -gt $prev.Fine) { $prev.Fine = $a.Fine }
            continue
        }
        if ($prev -and $prev.Chiave -eq $a.Chiave -and ($a.Inizio - $prev.Fine).TotalSeconds -le $gapSec) {
            $prev.Fine = $a.Fine; foreach ($k in $a.PercorsiSet.Keys) { $prev.PercorsiSet[$k] = 1 }
            foreach ($x in $a.Rilevati) { if ($prev.Rilevati.Count -lt 4 -and -not $prev.Rilevati.Contains($x)) { $prev.Rilevati.Add($x) } }
            continue
        }
        [void]$fin.Add($a)
    }
    return ,$fin
}

function Remove-Intervalli {
    # Toglie da [inizio,fine] gli intervalli in $buchi; restituisce i pezzi rimasti
    param([datetime]$inizio, [datetime]$fine, $buchi)
    $pezzi = New-Object System.Collections.ArrayList
    [void]$pezzi.Add(@($inizio, $fine))
    foreach ($b in $buchi) {
        $nuovi = New-Object System.Collections.ArrayList
        foreach ($p in $pezzi) {
            $a = $p[0]; $z = $p[1]
            if ($b.Fine -le $a -or $b.Inizio -ge $z) { [void]$nuovi.Add($p); continue }
            if ($b.Inizio -gt $a) { [void]$nuovi.Add(@($a, $b.Inizio)) }
            if ($b.Fine -lt $z) { [void]$nuovi.Add(@($b.Fine, $z)) }
        }
        $pezzi = $nuovi
    }
    return ,$pezzi
}

function Get-ReportGiorno {
    # $auto: attività automatiche (Merge-Segmenti); $manuali: righe modificate/aggiunte dall'utente;
    # $esclusioni: intervalli tolti dall'utente (diventano pausa); $leggiModifica: { param($percorso) -> [datetime] o $null }
    param($auto, $manuali, $esclusioni, [scriptblock]$leggiModifica)
    $righe = New-Object System.Collections.ArrayList
    $coperti = New-Object System.Collections.ArrayList
    foreach ($m in $manuali) { [void]$coperti.Add($m) }
    foreach ($e in $esclusioni) { [void]$coperti.Add($e) }
    $inizioG = $null; $fineG = $null
    foreach ($a in $auto) {
        if ($null -eq $inizioG -or $a.Inizio -lt $inizioG) { $inizioG = $a.Inizio }
        if ($null -eq $fineG -or $a.Fine -gt $fineG) { $fineG = $a.Fine }
        foreach ($p in (Remove-Intervalli $a.Inizio $a.Fine $coperti)) {
            if (($p[1] - $p[0]).TotalSeconds -lt 1) { continue }
            $finiti = New-Object System.Collections.Generic.List[string]
            $percorsi = @($a.PercorsiSet.Keys)
            foreach ($pp in $percorsi) {
                $mod = $null
                if ($leggiModifica) { $mod = & $leggiModifica $pp }
                if ($mod -and $mod -ge $p[0].AddSeconds(-5) -and $mod -le $p[1].AddSeconds(60)) {
                    $n = Get-NomeFile $pp; if ($n -and -not $finiti.Contains($n)) { $finiti.Add($n) }
                }
            }
            [void]$righe.Add([pscustomobject]@{ Id = ('A' + $p[0].ToString('HHmmss')); Inizio = $p[0]; Fine = $p[1]; RS = $a.RS; Attivita = $a.Attivita
                Documenti = ($finiti -join '; '); Tipo = $(if ($a.Categoria) { $a.Categoria } else { 'Varie' }); Modificato = 'NO'; Percorsi = ($percorsi -join '|'); Rilevato = ($a.Rilevati -join ' / '); Capo = $(if (([string]$a.RS) -match '^(?i)safetia') { 'SI' } else { 'NO' }); Priorita = ''; Piano = '' })
        }
    }
    foreach ($m in $manuali) {
        if ($null -eq $inizioG -or $m.Inizio -lt $inizioG) { $inizioG = $m.Inizio }
        if ($null -eq $fineG -or $m.Fine -gt $fineG) { $fineG = $m.Fine }
        [void]$righe.Add([pscustomobject]@{ Id = $m.Id; Inizio = $m.Inizio; Fine = $m.Fine; RS = $m.RS; Attivita = $m.Attivita
            Documenti = $m.Documenti; Tipo = $m.Tipo; Modificato = 'SI'; Percorsi = $m.Percorsi; Rilevato = 'Inserito o corretto dall''operatore'; Capo = $(if ($m.Capo -eq 'SI') { 'SI' } else { 'NO' }); Priorita = [string]$m.Priorita; Piano = [string]$m.Piano; Approvata = [string]$m.Approvata })
    }
    foreach ($e in $esclusioni) {
        if ($null -eq $inizioG -or $e.Inizio -lt $inizioG) { $inizioG = $e.Inizio }
        if ($null -eq $fineG -or $e.Fine -gt $fineG) { $fineG = $e.Fine }
    }
    $ord = @($righe | Sort-Object Inizio)
    $finale = New-Object System.Collections.ArrayList
    $t = $inizioG
    foreach ($r in $ord) {
        if ($t -and ($r.Inizio - $t).TotalSeconds -ge 1) {
            [void]$finale.Add([pscustomobject]@{ Id = ('P' + $t.ToString('HHmmss')); Inizio = $t; Fine = $r.Inizio; RS = ''; Attivita = 'Pausa'; Documenti = ''; Tipo = 'Pausa'; Modificato = 'NO'; Percorsi = ''; Rilevato = 'Nessun uso di mouse e tastiera'; Capo = 'NO'; Priorita = ''; Piano = '' })
        }
        [void]$finale.Add($r)
        if ($null -eq $t -or $r.Fine -gt $t) { $t = $r.Fine }
    }
    if ($t -and $fineG -and ($fineG - $t).TotalSeconds -ge 1) {
        [void]$finale.Add([pscustomobject]@{ Id = ('P' + $t.ToString('HHmmss')); Inizio = $t; Fine = $fineG; RS = ''; Attivita = 'Pausa'; Documenti = ''; Tipo = 'Pausa'; Modificato = 'NO'; Percorsi = ''; Rilevato = 'Nessun uso di mouse e tastiera'; Capo = 'NO'; Priorita = ''; Piano = '' })
    }
    $lav = 0.0; $tel = 0.0; $nTel = 0
    foreach ($r in $finale) {
        if (-not (Test-NonLavoro $r.Tipo)) { $lav += ($r.Fine - $r.Inizio).TotalSeconds }
        if ($r.Tipo -like 'Telefonata*') { $tel += ($r.Fine - $r.Inizio).TotalSeconds; $nTel++ }
    }
    $tot = $(if ($inizioG) { ($fineG - $inizioG).TotalSeconds } else { 0 })
    return [pscustomobject]@{ Righe = $finale; Inizio = $inizioG; Fine = $fineG; Totale = $tot; Lavoro = $lav; Pausa = [Math]::Max(0, $tot - $lav); Telefonate = $tel; NTelefonate = $nTel }
}

function Test-IntervalloManuale {
    # Verifica una riga manuale: dentro i limiti del giorno, senza sovrapporsi ad altre righe manuali. Restituisce '' se va bene.
    param([datetime]$inizio, [datetime]$fine, $manuali, [string]$idEscluso, $inizioG, $fineG)
    if ($fine -le $inizio) { return 'L''ora di fine deve essere successiva all''ora di inizio.' }
    if ($inizioG -and $inizio -lt $inizioG) { return ('Inizio prima dell''inizio della giornata (' + $inizioG.ToString('HH:mm:ss') + '): il totale del giorno non può cambiare.') }
    if ($fineG -and $fine -gt $fineG) { return ('Fine dopo la fine della giornata (' + $fineG.ToString('HH:mm:ss') + '): il totale del giorno non può cambiare.') }
    foreach ($m in $manuali) {
        if ($m.Id -eq $idEscluso) { continue }
        if ($inizio -lt $m.Fine -and $fine -gt $m.Inizio) { return ('Si sovrappone alla riga ' + $m.Inizio.ToString('HH:mm:ss') + '-' + $m.Fine.ToString('HH:mm:ss') + ' (' + $m.Attivita + ').') }
    }
    return ''
}
# ---------------------------------------------------------------------
# Priorità A-E e attività pianificate (modulo DR-GC15 rev.04)
# A-B urgenti: se non le faccio avrò/creo problemi; C fare ma posso rimandare; D delegabile; E eliminare
# ---------------------------------------------------------------------
function Get-RangoPriorita {
    param([string]$p)
    $i = 'ABCDE'.IndexOf(([string]$p).Trim().ToUpper())
    if ($p -and ([string]$p).Trim().Length -eq 1 -and $i -ge 0) { return $i + 1 }
    return 9
}

function ConvertTo-Priorita {
    # Testo scritto dall'operatore -> 'A'..'E', '' (nessuna) oppure $null (non valida)
    param([string]$t)
    $x = ([string]$t).Trim().ToUpper()
    if ($x -eq '' -or $x -eq '-') { return '' }
    if ($x.Length -eq 1 -and 'ABCDE'.Contains($x)) { return $x }
    return $null
}

function ConvertTo-Minuti {
    # "1:30", "90", "1,5h", "45'" -> minuti oppure $null
    param([string]$t)
    $x = ([string]$t).Trim().ToLower().Replace("'", '').Replace([string][char]0x2019, '').Replace(' ', '')
    if (-not $x) { return 0 }
    if ($x -match '^(\d{1,2}):(\d{1,2})$') { return [int]$Matches[1] * 60 + [int]$Matches[2] }
    if ($x -match '^(\d+(?:[.,]\d+)?)h$') { return [int][Math]::Round([double]($Matches[1].Replace(',', '.')) * 60) }
    if ($x -match '^\d+$') { return [int]$x }
    return $null
}

function Format-OreMinuti { param([double]$sec) $m = [int][Math]::Floor($sec / 60); return ('{0:00}:{1:00}' -f [int][Math]::Floor($m / 60), ($m % 60)) }

function Format-Minuti { param([int]$m) if ($m -le 0) { return '' }; return ('{0:00}:{1:00}' -f [int][Math]::Floor($m / 60), ($m % 60)) }

function ConvertTo-NomeConfronto {
    # nome cliente semplificato per il confronto: minuscolo, senza punteggiatura e forma societaria
    param([string]$t)
    $x = ([string]$t).ToLower() -replace "[^\p{L}\p{N} ]", ' '
    $x = $x -replace '\b(s ?r ?l ?s?|s ?p ?a|s ?n ?c|s ?a ?s|s ?s|soc|societ[aà]|agricola|cooperativa|coop|onlus|di|e)\b', ' '
    return ($x -replace '\s+', ' ').Trim()
}

function Test-StessoCliente {
    param([string]$a, [string]$b)
    $x = ConvertTo-NomeConfronto $a; $y = ConvertTo-NomeConfronto $b
    if ($x.Length -lt 3 -or $y.Length -lt 3) { return $false }
    if ($x -eq $y) { return $true }
    if ($x.Length -ge 4 -and $y.Contains($x)) { return $true }
    if ($y.Length -ge 4 -and $x.Contains($y)) { return $true }
    return $false
}

function Get-CollegamentiAutomatici {
    # Righe rilevate senza collegamento abbinate in automatico all'attività pianificata dello stesso cliente
    # (a parità, quella con priorità più alta); SAFETIA non si abbina in automatico
    param($piani, $righe)
    $map = @{}
    $attivi = @($piani | Where-Object { $_.RS -and ([string]$_.RS) -notmatch '^(?i)safetia$' -and @('Eliminata', 'Rimandata') -notcontains [string]$_.Stato } | Sort-Object { Get-RangoPriorita $_.Priorita })
    if ($attivi.Count -eq 0) { return $map }
    foreach ($r in $righe) {
        if ([string]$r.Piano -or (Test-NonLavoro $r.Tipo) -or -not $r.RS) { continue }
        foreach ($p in $attivi) { if (Test-StessoCliente $r.RS $p.RS) { $map[[string]$r.Id] = [string]$p.Id; break } }
    }
    return $map
}

function Get-PianiCalcolati {
    # Per ogni attività pianificata: tempo consuntivo e orari dalle righe collegate (a mano o in automatico), stato
    param($piani, $righe)
    $auto = Get-CollegamentiAutomatici $piani $righe
    $out = New-Object System.Collections.ArrayList
    foreach ($p in $piani) {
        $sec = 0.0; $ini = $null; $fin = $null; $n = 0
        foreach ($r in $righe) {
            $pid0 = $(if ([string]$r.Piano) { [string]$r.Piano } else { [string]$auto[[string]$r.Id] })
            if ($pid0 -ne [string]$p.Id) { continue }
            $sec += ($r.Fine - $r.Inizio).TotalSeconds; $n++
            if ($null -eq $ini -or $r.Inizio -lt $ini) { $ini = $r.Inizio }
            if ($null -eq $fin -or $r.Fine -gt $fin) { $fin = $r.Fine }
        }
        $stato = [string]$p.Stato
        if (@('Fatta', 'Rimandata', 'Eliminata') -notcontains $stato) { $stato = $(if ($n -gt 0) { 'In corso' } else { 'Da fare' }) }
        [void]$out.Add([pscustomobject]@{ Id = $p.Id; Priorita = [string]$p.Priorita; RS = [string]$p.RS; Attivita = [string]$p.Attivita; Tipo = [string]$p.Tipo
            Presunto = $(if ($p.Presunto) { [int]$p.Presunto } else { 0 }); Consuntivo = $sec; Inizio = $ini; Fine = $fin; Righe = $n; Stato = $stato })
    }
    return ,$out
}

function Get-RigheOrdinate {
    # In alto le attività pianificate (priorità A, B, C, D, E), in basso le attività rilevate durante il lavoro
    # (priorità, poi orario)
    param($righe, $piani)
    $tutte = New-Object System.Collections.ArrayList
    foreach ($p in $piani) { [void]$tutte.Add([pscustomobject]@{ Tipo = 'Piano'; Oggetto = $p; Gruppo = 0; Rango = (Get-RangoPriorita $p.Priorita); Ora = $(if ($p.Inizio) { $p.Inizio } else { [datetime]::MinValue }) }) }
    foreach ($r in $righe) { [void]$tutte.Add([pscustomobject]@{ Tipo = 'Riga'; Oggetto = $r; Gruppo = 1; Rango = (Get-RangoPriorita $r.Priorita); Ora = $r.Inizio }) }
    return ,@($tutte | Sort-Object Gruppo, Rango, Ora)
}
# ---------------------------------------------------------------------
# Legenda dei tasti: icona, tasto, descrizione (unica fonte per finestra, istruzioni ed Excel)
# ---------------------------------------------------------------------
function Get-LegendaTasti {
    $e = { param($c) [char]::ConvertFromUtf32($c) }
    $descrTipi = @{
        'Verifica attività urgenti' = 'Primi 10 minuti: controllo solo delle attività urgenti, senza leggere altre e-mail'
        'Sopralluogo dal cliente' = 'Visita presso il cliente: rilievi, verifiche, verbale'
        'Stesura documenti e invio per e-mail' = 'Redazione di DVR, POS, PSC, relazioni, verbali e invio al cliente'
        'Analisi documenti e schemi del cliente' = 'Lettura di documenti ricevuti, schemi di impianto, richieste del cliente'
        'Consegna dal cliente' = 'Consegna di documenti o materiale presso il cliente'
        'Ricevimento clienti' = 'Cliente ricevuto in ufficio'
        'Ricerca e studio della normativa' = 'Norme, leggi, interpelli, circolari (Normattiva, Gazzetta, INAIL, VVF...)'
        'Creazione slide' = 'Preparazione presentazioni e dispense in PowerPoint'
        'Preventivi e offerte' = 'Preparazione, aggiornamento e invio di preventivi e offerte'
        'Gestione commesse e pianificazione' = 'Organizzazione delle commesse, consuntivi ore, pianificazione sopralluoghi'
        'Prova di emergenza' = 'Organizzazione o assistenza a prove di evacuazione'
        'Trasferta' = 'Viaggio di andata e ritorno dal cliente o dal cantiere'
        'Emergenze / problemi / imprevisti' = 'Attività non prevista che ha interrotto il lavoro pianificato'
        'Ricerca docente' = 'Ricerca e contatto dei docenti per i corsi'
        'Organizzazione pre-corso' = 'Edizioni, iscrizioni, modulistica, convocazioni prima del corso'
        'Docenza' = 'Ore di lezione in aula o in videoconferenza'
        'Tutoraggio' = 'Assistenza ai corsi in svolgimento (aula o webinar Zoom)'
        'Organizzazione post-corso' = 'Verbali, verifiche, chiusura del corso'
        'Attestati e scansioni' = 'Preparazione attestati e scansione della modulistica'
        'Gestionale e anagrafiche' = 'Eduplanweb, ODOO, anagrafiche aziende e lavoratori'
        'Marketing - social - vendite' = 'Social, pubblicazioni, attività commerciali'
        'Formazione e aggiornamento personale' = 'Corsi e lezioni seguiti dall''operatore'
        'Gestione e-mail / WhatsApp / Teams' = 'Lettura e risposta a messaggi su più canali'
        'Telefonata fatta' = 'Chiamata in uscita: scrivere con chi'
        'Telefonata ricevuta' = 'Chiamata in entrata: scrivere chi ha chiamato'
        'Riunione / call' = 'Riunioni in presenza o online con clienti o fornitori'
        'Mail ricevute (lettura)' = 'Lettura delle mail in arrivo (MAIL IN)'
        'Mail inviate' = 'Scrittura e invio di mail (MAIL OUT)'
        'Coordinamento interno' = 'Punto della situazione con colleghi e responsabili'
        'Pratiche amministrative e bandi' = 'Voucher, MIMIT, Invitalia, accreditamenti, pratiche'
        'Sviluppo strumenti interni' = 'Modelli, template e software interni Safetia'
        'Pianificazione di domani' = 'Elenco delle cose da fare il giorno dopo (circa 10 minuti)'
        'Interrotto' = 'Attività interrotta: scrivere per cosa'
        'Pausa' = 'Pausa: non conta nelle ore lavorate'
        'Assenza / permesso' = 'Assenza o permesso: non conta nelle ore lavorate'
        'Varie' = 'Attività non classificata'
    }
    $l = New-Object System.Collections.ArrayList
    $add = { param($g, $i, $t, $d) [void]$l.Add([pscustomobject]@{ Gruppo = $g; Icona = $i; Tasto = $t; Descrizione = $d }) }
    $g = 'Barra comandi'
    & $add $g (& $e 0x1F4C5) 'Cambia giorno' 'Calendario per aprire un altro giorno (giorni con attività in grassetto); se il Diario di quel giorno è già stato inviato lo segnala, ma si può inviare di nuovo'
    & $add $g (& $e 0x1F4C5) 'Oggi' 'Mostra il report del giorno corrente'
    & $add $g (& $e 0x2795) 'Aggiungi / Pianifica' 'Con gli orari: attività svolta (anche a PC spento). Senza orari: attività pianificata, in alto e collegata da sola alle attività dello stesso cliente. Le aziende scritte vengono ricordate e suggerite'
    & $add $g (& $e 0x1F517) 'Collega a pianificata' 'Collega a mano le righe selezionate a un''attività pianificata'
    & $add $g (& $e 0x1F5D1) 'Elimina riga' 'Selezionare la riga e premere Elimina riga (o il tasto Canc): chiede "Sei sicuro di eliminare questa riga?". Il tempo diventa pausa'
    & $add $g (& $e 0x1F3F7) 'Tipo attività' 'Assegna il tipo di attività alle righe selezionate (anche 1 clic sulla cella)'
    & $add $g (& $e 0x1F6AB) 'Seleziona / Deseleziona le attività personali' 'Seleziona le righe rosse (attività che sembrano personali): poi Elimina riga o Approva riga; di nuovo clic = toglie la selezione'
    & $add $g (& $e 0x2714) 'Approva riga' 'Conferma come lavoro una riga rossa segnalata al controllo prima dell''invio'
    & $add $g (& $e 0x1F4BE) 'Salva' 'Salva subito le correzioni del report (salvataggio automatico ogni minuto)'
    & $add $g (& $e 0x23F9) 'SOSPENDI DIARIO' 'Ferma la rilevazione e mostra il report'
    & $add $g (& $e 0x25B6) 'AVVIA DIARIO' 'Tre scelte: ricomincia da dove aveva sospeso (stesso giorno); nuovo giorno - invia le attività non ancora inviate; nuovo giorno - cancella le attività già inviate e riparti da tabella vuota (attivo solo se inviate, con data e ora di invio)'
    & $add $g (& $e 0x1F4CA) 'Esporta in Excel (menu File)' 'Crea il file "Diario del giorno" nella cartella "Diario del giorno" del desktop e aggiorna "Diario - registro.xlsx"'
    & $add $g (& $e 0x1F4BE) 'Salva con nome (menu File)' 'Crea il file Excel nel percorso scelto'
    & $add $g (& $e 0x1F4C2) 'Apri cartella (menu File)' 'Apre la cartella degli export'
    & $add $g (& $e 0x1F4C1) 'Sfoglia cartella' 'Sceglie la cartella degli export'
    & $add $g (& $e 0x2753) 'Legenda tasti (menu ? o F1)' 'Apre questa tabella'
    & $add $g '' 'Spegni Diario' 'In alto: chiude il programma dopo conferma; i dati nella tabella non si azzerano'
    & $add $g (& $e 0x1F5D1) 'Reset dati' 'In alto: cancella le attività del giorno visualizzato dopo due conferme (Excel esportati e registro restano)'
    & $add $g (& $e 0x1F4A1) 'Segnalazione per migliorare' 'Descrizione, immagini dagli appunti, allegati o trascinamento: bozza in Outlook per chi cura il programma'
    $g = 'Priorità (modulo DR-GC15)'
    & $add $g 'A' 'Priorità A' 'URGENTE: se non la faccio avrò/creo problemi'
    & $add $g 'B' 'Priorità B' 'URGENTE: se non la faccio avrò/creo problemi'
    & $add $g 'C' 'Priorità C' 'IMPORTANTE: fare, ma posso rimandare'
    & $add $g 'D' 'Priorità D' 'Non ho tempo e posso delegarla'
    & $add $g 'E' 'Priorità E' 'Eliminare'
    & $add $g '' 'Come si usa' 'Clic sulla lettera = si seleziona (qui, nelle finestre e sulle righe selezionate); di nuovo clic = si deseleziona. Clic sulla cella Priorità = assegna, di nuovo clic con la stessa lettera = toglie. A in alto, poi B, C, D, E. Facoltativa'
    $g = 'Pianificazione'
    & $add $g (& $e 0x23ED) 'Riporta a domani' 'Copia al giorno dopo le attività pianificate selezionate non fatte: si ritrovano in alto aprendo il programma domani'
    $g = 'Invio mail'
    & $add $g (& $e 0x1F4DD) 'Testo mail...' 'Testo della mail con segnaposto {Nome} {Data} {Righe} {Tabella}'
    & $add $g (& $e 0x1F4EE) 'Cambia casella' 'Sceglie la casella di Outlook da cui inviare il report (chiesta al primo avvio)'
    & $add $g '' 'Colonna Scegli' 'Spunta le attività da inviare al gestionale; clic sull''intestazione = tutte o nessuna'
    & $add $g (& $e 0x1F4C5) 'Copia nel calendario Outlook' 'Attività di almeno 1 ora = un appuntamento ciascuna; le più brevi in un appuntamento dalle 18:00 alle 18:30. Nessun doppione'
    & $add $g (& $e 0x1F5C2) 'Invio e-mail solo attività selezionate' 'Mail con le sole attività spuntate. Oggetto: "Invio attività svolte da inserire a gestionale Eduplanweb del AAAA-MM-GG dalle ore HH:MM alle ore HH:MM"'
    & $add $g (& $e 0x1F4DD) 'Modifica testi (controllo prima dell''invio)' 'Torna alla tabella con le righe spuntate selezionate, per correggerne il testo'
    & $add $g (& $e 0x1F5D1) 'Elimina e poi invia (controllo prima dell''invio)' 'Elimina le righe spuntate (il tempo diventa pausa), considera lavoro le altre e prosegue con la bozza'
    & $add $g (& $e 0x2709) 'Vedi bozza e-mail e poi invia' 'Controlla le righe, chiede conferma, salva l''Excel nella cartella del desktop, aggiorna il registro e apre la bozza in Outlook: controllarla e premere Invia'
    & $add $g (& $e 0x2714) 'Registra (pannello pausa)' 'Registra telefonata, riunione o attività svolta lontano dal PC'
    $g = 'Tipi di attività'
    foreach ($c in $Script:Categorie) { & $add ($g + ' - ' + $c.Gruppo) $c.Icona $c.Nome ([string]$descrTipi[$c.Nome]) }
    $g = 'Palette sopra l''orologio (sempre visibile)'
    & $add $g (& $e 0x1F4F2) 'In arrivo' 'Telefonata in arrivo: clic quando inizia e quando finisce, poi nome del cliente, descrizione dell''attività e priorità'
    & $add $g (& $e 0x1F4DE) 'In uscita' 'Telefonata in uscita: clic quando inizia e quando finisce, poi nome del cliente, descrizione dell''attività e priorità'
    & $add $g (& $e 0x1F465) 'Riunione' 'Grigio a riposo, rosso quando è attivo: clic all''inizio e alla fine della riunione, poi nome del cliente (SAFETIA se interna), descrizione e priorità'
    & $add $g (& $e 0x1F4CB) 'Apri app / Chiudi app' 'Apre il Diario del giorno; quando è aperto il tasto diventa "Chiudi app". Tasti verdi con "Diario attivo", grigi con "Diario in pausa", rossi quando premuti. Palette spostabile trascinandola'
    & $add $g '' 'Pausa (automatica)' 'Calcolata dal programma: mouse e tastiera fermi oltre 5 minuti, esclusi i tempi delle telefonate registrate'
    $g = 'Riquadri in alto'
    & $add $g '' 'PER RAGIONE SOCIALE' 'Schema sempre visibile: tempo e % per ragione sociale con barra; clic su un riquadro = mostra solo quelle righe'
    & $add $g '' 'Riga verde IN CORSO' 'Attività che si sta svolgendo adesso: ora di fine e durata aggiornate ogni secondo; il suo riquadro per ragione sociale è verde'
    & $add $g '' 'TEMPO LAVORATO OGGI' 'Ore di lavoro (PC, telefonate, attività registrate), senza pause e assenze'
    & $add $g '' 'TEMPO FATTURATO AL CLIENTE' 'Ore e % su lavorato con ragione sociale di un cliente e non "in capo a Safetia". Obiettivo 75%: rosso sotto 65%, arancione 65-75%, verde da 75% (soglie modificabili)'
    & $add $g '' 'TEMPO ADDEBITATO A SAFETIA' 'Ore e % restanti: lavoro per SAFETIA o "in capo a Safetia"'
    $g = 'Colori della tabella'
    & $add $g '' 'Riga grigia' 'Pausa o assenza: non conta nelle ore lavorate'
    & $add $g '' 'Riga azzurra' 'Telefonata fatta o ricevuta'
    & $add $g '' 'Riga gialla' 'Attività pianificata (verde se fatta, grigia se rimandata o eliminata)'
    & $add $g '' 'Testo in corsivo' 'Riga inserita o corretta dall''operatore'
    & $add $g '' 'Riga rossa "DA VERIFICARE"' 'Attività che sembra personale (posta personale, siti non pertinenti, pratiche personali): sempre in rosso. Approvare, modificare o eliminare'
    & $add $g '' 'Orari e durata' 'Ora inizio e ora fine in HH:MM; durata con HH:MM in grassetto e secondi normali'
    return ,$l
}
function Update-Registro {
    # Registro unico delle esportazioni: le righe del giorno esportato sostituiscono quelle precedenti dello stesso giorno
    param($registro, [string]$giorno, $nuove, [string]$sessione = '')
    # ogni giorno può avere più sessioni (nuovo giorno di lavoro dopo un report già inviato): si sostituisce solo la stessa sessione
    $out = New-Object System.Collections.ArrayList
    foreach ($r in $registro) { if (-not ([string]$r.Data -eq $giorno -and [string]$r.Sessione -eq $sessione)) { [void]$out.Add($r) } }
    foreach ($r in $nuove) { [void]$out.Add($r) }
    return ,@($out | Sort-Object Data, @{ Expression = { Get-RangoPriorita $_.Priorita } }, OraInizio)
}

function Split-OraGrassetto {
    # "09:15:42" -> @('09:15', ':42') per scrivere ore e minuti in grassetto e i secondi normali
    param([string]$t)
    if ($t -match '^(\d{1,3}:\d{2})(:\d{2})$') { return @($Matches[1], $Matches[2]) }
    return @($t, '')
}
# ---------------------------------------------------------------------
# Controllo prima dell'invio: attività che probabilmente non sono lavoro per SAFETIA
# (la riga resta dell'operatore: può approvarla, modificarla o eliminarla)
# ---------------------------------------------------------------------
$Script:RegoleNonPertinenti = @(
    @('(?i)\b(gmail|hotmail|libero\.it|libero mail|virgilio|yahoo|icloud|tiscali|alice\.it|tim\.it|email\.it|outlook\.com|live\.it|live\.com)\b', 'Posta personale'),
    @('(?i)\b(facebook|instagram|tiktok|twitter|threads|snapchat|pinterest|reddit|twitch)\b', 'Social network (verificare se per lavoro)'),
    @('(?i)\b(youtube|netflix|prime video|primevideo|disney\+|disneyplus|raiplay|mediaset infinity|spotify|dazn|now tv)\b', 'Video, musica o streaming'),
    @('(?i)\b(amazon|ebay|zalando|aliexpress|temu|shein|subito\.it|vinted|idealo|trovaprezzi)\b', 'Acquisti online'),
    @('(?i)(gazzetta dello sport|gazzetta\.it|corriere dello sport|tuttosport|calciomercato|sky sport|sportmediaset|fantacalcio)', 'Sport e svago'),
    @('(?i)\b(snai|sisal|lottomatica|bet365|eurobet|goldbet|scommess\w*|poker|casin[oò]|slot|gratta e vinci)\b', 'Giochi e scommesse'),
    @('(?i)\b(booking\.com|airbnb|tripadvisor|expedia|edreams|volagratis|skyscanner)\b', 'Viaggi e vacanze'),
    @('(?i)(home banking|intesa ?sanpaolo|unicredit|bancoposta|poste\.it|fineco|n26|hype|satispay|paypal|banca (mps|bper)|credem|isybank)', 'Banca o pagamenti personali'),
    @('(?i)(certificat\w* medic\w*|fascicolo sanitario|prenotazion\w* (visita|esame|cup)|\bcup\b.{0,20}prenot|referto|ricetta (medica|elettronica)|esenzion\w* ticket|malattia inps)', 'Pratica personale di salute'),
    @('(?i)(\b730\b|modello redditi|cedolino|busta paga|\bspid\b|\bcie\b.{0,10}(id|identit)|carta d.identit|passaporto|patente di guida|bollo auto|multa|pagopa)', 'Pratica personale (documenti, tasse, stipendio)'),
    @('(?i)\b(porn\w*|xxx|onlyfans|tinder|meetic|badoo|incontri)\b', 'Contenuti non consoni'),
    @('(?i)\b(immobiliare\.it|idealista|casa\.it|autoscout|automobile\.it|ricette|giallozafferano|meteo\.it|ilmeteo|oroscopo)\b', 'Navigazione personale')
)

function Test-AttivitaNonPertinente {
    # Restituisce il motivo se la riga sembra estranea al lavoro per SAFETIA, altrimenti ''
    param($r)
    if ($null -eq $r) { return '' }
    if (Test-NonLavoro $r.Tipo) { return '' }
    if ([string]$r.Approvata -eq 'SI') { return '' }
    $testo = @([string]$r.Attivita, [string]$r.RS, [string]$r.Documenti, $(if ($r.Modificato -ne 'SI') { [string]$r.Rilevato } else { '' })) -join ' | '
    if ($null -eq $Script:CachePersonali) { $Script:CachePersonali = @{} }
    if ($Script:CachePersonali.ContainsKey($testo)) { return $Script:CachePersonali[$testo] }
    $m = Test-TestoNonPertinente $testo
    if ($Script:CachePersonali.Count -gt 5000) { $Script:CachePersonali.Clear() }
    $Script:CachePersonali[$testo] = $m
    return $m
}

function Test-TestoNonPertinente {
    param([string]$testo)
    foreach ($re in $Script:RegoleNonPertinenti) { if ($testo -match $re[0]) { return $re[1] } }
    # indirizzi di posta non aziendali nel titolo (es. webmail personale)
    foreach ($m in [regex]::Matches($testo, '[\w.+-]+@([\w-]+\.)+[A-Za-z]{2,}')) { if ($m.Value -notmatch '(?i)safetia') { return 'Posta con indirizzo non aziendale' } }
    return ''
}

function Get-AttivitaDaVerificare {
    param($righe)
    $out = New-Object System.Collections.ArrayList
    foreach ($r in $righe) { $m = Test-AttivitaNonPertinente $r; if ($m) { [void]$out.Add([pscustomobject]@{ Id = $r.Id; Motivo = $m; Inizio = $r.Inizio; Fine = $r.Fine; Attivita = $r.Attivita }) } }
    return ,$out
}
function Get-ManualiSovrapposte {
    param($manuali, [datetime]$inizio, [datetime]$fine)
    return ,@($manuali | Where-Object { $inizio -lt $_.Fine -and $fine -gt $_.Inizio })
}

function Remove-SovrapposizioneManuali {
    # Il nuovo inserimento [inizio, fine] prevale: le righe inserite prima vengono accorciate, divise o tolte nel tratto comune
    param($manuali, [datetime]$inizio, [datetime]$fine)
    $out = New-Object System.Collections.ArrayList
    foreach ($m in $manuali) {
        if (-not ($inizio -lt $m.Fine -and $fine -gt $m.Inizio)) { [void]$out.Add($m); continue }
        $pezzi = Remove-Intervalli $m.Inizio $m.Fine @([pscustomobject]@{ Inizio = $inizio; Fine = $fine })
        $k = 0
        foreach ($p in $pezzi) {
            if (($p[1] - $p[0]).TotalSeconds -lt 1) { continue }
            $c = $m.psobject.Copy()
            $c.Inizio = $p[0]; $c.Fine = $p[1]
            if ($k -gt 0) { $c.Id = ([string]$m.Id + 'b' + $k) }
            [void]$out.Add($c); $k++
        }
    }
    return ,$out
}
# ---------------------------------------------------------------------
# Report compatto: al massimo N righe di attività al giorno (come i diari inviati per mail)
# Le righe rilevate dal PC vicine con lo stesso cliente si uniscono; le righe brevi confluiscono nella vicina.
# Righe inserite o corrette dall'operatore, pause e attività che sembrano personali restano separate.
# ---------------------------------------------------------------------
function Test-RigaUnibile { param($r) return ($r.Modificato -ne 'SI' -and ([string]$r.Id) -like 'A*' -and -not (Test-NonLavoro $r.Tipo) -and -not (Test-AttivitaNonPertinente $r)) }

function Join-DueRighe {
    param($a, $b)
    $da = ($a.Fine - $a.Inizio).TotalSeconds; $db = ($b.Fine - $b.Inizio).TotalSeconds
    $p = $(if ($db -gt $da) { $b } else { $a })
    $n = $p.psobject.Copy()
    $n.Id = $a.Id; $n.Inizio = $a.Inizio; $n.Fine = $b.Fine
    $docs = @(@(([string]$a.Documenti) -split ' / ') + @(([string]$b.Documenti) -split ' / ') | Where-Object { $_ } | Select-Object -Unique)
    $n.Documenti = (($docs | Select-Object -First 6) -join ' / ')
    $ril = @(@(([string]$a.Rilevato) -split ' / ') + @(([string]$b.Rilevato) -split ' / ') | Where-Object { $_ } | Select-Object -Unique)
    $n.Rilevato = (($ril | Select-Object -First 6) -join ' / ')
    $per = @(@(([string]$a.Percorsi) -split '\|') + @(([string]$b.Percorsi) -split '\|') | Where-Object { $_ } | Select-Object -Unique)
    $n.Percorsi = (($per | Select-Object -First 10) -join '|')
    return $n
}

function Compress-Righe {
    # versione lineare (veloce): una passata per unire lo stesso cliente, poi passate con soglia crescente
    param($righe, [int]$max = 20)
    $l = New-Object System.Collections.ArrayList
    $ok = @{}
    foreach ($r in ($righe | Sort-Object Inizio)) { [void]$l.Add($r); $ok[[string]$r.Id] = (Test-RigaUnibile $r) }
    $passata = {
        param($soloStessoCliente, [double]$soglia)
        $out = New-Object System.Collections.ArrayList
        foreach ($b in $l) {
            if ($out.Count -gt 0) {
                $a = $out[$out.Count - 1]
                if ($ok[[string]$a.Id] -and $ok[[string]$b.Id] -and ($b.Inizio - $a.Fine).TotalSeconds -le 120) {
                    $stesso = ([string]$a.RS -eq [string]$b.RS)
                    $breve = ([Math]::Min(($a.Fine - $a.Inizio).TotalMinutes, ($b.Fine - $b.Inizio).TotalMinutes) -lt $soglia)
                    if ($stesso -or (-not $soloStessoCliente -and $breve)) { $out[$out.Count - 1] = Join-DueRighe $a $b; continue }
                }
            }
            [void]$out.Add($b)
        }
        return ,$out
    }
    $l = & $passata $true 0
    $conta = { @($l | Where-Object { -not (Test-NonLavoro $_.Tipo) }).Count }
    $soglia = 5
    while ((& $conta) -gt $max -and $soglia -le 90) {
        $l = & $passata $false $soglia
        $l = & $passata $true 0
        $soglia += 5
    }
    return ,$l
}
function Get-AppuntamentiCalendario {
    # Attività di almeno 1 ora = un appuntamento ciascuna; le più brevi raggruppate in un appuntamento 18:00-18:30
    param($righe, [datetime]$giorno)
    $out = New-Object System.Collections.ArrayList
    $brevi = New-Object System.Collections.ArrayList
    foreach ($r in ($righe | Sort-Object Inizio)) {
        if (Test-NonLavoro $r.Tipo -or [string]$r.Tipo -eq 'Pianificata') { continue }
        $min = ($r.Fine - $r.Inizio).TotalMinutes
        $rs = $(if ($r.RS) { [string]$r.RS } else { 'SAFETIA' })
        if ($min -ge 60) {
            [void]$out.Add([pscustomobject]@{ Inizio = $r.Inizio; Fine = $r.Fine; Oggetto = ('Diario: ' + $rs + ' - ' + $r.Tipo)
                Corpo = ($r.Inizio.ToString('HH:mm') + '-' + $r.Fine.ToString('HH:mm') + '  ' + $rs + ' - ' + $r.Tipo + "`r`n" + [string]$r.Attivita + $(if ($r.Documenti) { "`r`nAppunti: " + $r.Documenti } else { '' })) })
        } elseif ($min -ge 1) { [void]$brevi.Add($r) }
    }
    if ($brevi.Count) {
        $tot = 0.0; $righeTesto = foreach ($r in $brevi) { $tot += ($r.Fine - $r.Inizio).TotalMinutes; $r.Inizio.ToString('HH:mm') + '-' + $r.Fine.ToString('HH:mm') + '  ' + $(if ($r.RS) { $r.RS } else { 'SAFETIA' }) + ' - ' + $r.Tipo + ' (' + [int][Math]::Round(($r.Fine - $r.Inizio).TotalMinutes) + ' min)' }
        [void]$out.Add([pscustomobject]@{ Inizio = $giorno.Date.AddHours(18); Fine = $giorno.Date.AddHours(18).AddMinutes(30)
            Oggetto = ('Diario: attività brevi (' + $brevi.Count + ', totale ' + (Format-Minuti ([int][Math]::Round($tot))) + ')'); Corpo = ($righeTesto -join "`r`n") })
    }
    return ,$out
}
#endregion LOGICA

# ---------------------------------------------------------------------
# Scrittura diretta di file .xlsx (Open XML), senza Excel installato e senza COM
# Celle: @{ V = valore; S = stile }  Stili: vedi $Script:XlsxStili
# ---------------------------------------------------------------------
$Script:XlsxStili = @{
    Normale = 0; Intestazione = 1; Titolo = 2; Ora = 3; Durata = 4; Decimali = 5; Intero = 6; Grigio = 7; Corsivo = 8
    PA = 9; PB = 10; PC = 11; PD = 12; PE = 13; Testo = 14; OraP = 15; DurataP = 16; TestoP = 17; OraT = 18; DurataT = 19; TestoT = 20
    DecRosso = 21; OreMin = 22; Grassetto = 23; TestoG = 24
}

function ConvertTo-XmlTesto {
    param([string]$t)
    if ($null -eq $t) { return '' }
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $t.ToCharArray()) {
        $c = [int]$ch
        if ($c -lt 32 -and $c -ne 9 -and $c -ne 10 -and $c -ne 13) { continue }
        if ($c -eq 0xFFFE -or $c -eq 0xFFFF) { continue }
        switch ($ch) { '&' { [void]$sb.Append('&amp;') } '<' { [void]$sb.Append('&lt;') } '>' { [void]$sb.Append('&gt;') } '"' { [void]$sb.Append('&quot;') } default { [void]$sb.Append($ch) } }
    }
    return $sb.ToString()
}

function Get-LetteraColonna {
    param([int]$n)
    $s = ''
    while ($n -gt 0) { $m = ($n - 1) % 26; $s = [char](65 + $m) + $s; $n = [int][Math]::Floor(($n - 1) / 26) }
    return $s
}

function Write-Xlsx {
    # $fogli: elenco di @{ Nome = 'Foglio'; Righe = elenco di righe (ogni riga elenco di celle @{V;S} o $null); Larghezze = @(..) }
    param([string]$percorso, $fogli)
    Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $utf8 = New-Object System.Text.UTF8Encoding $false
    $tmp = $percorso + '.tmp'
    if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force }
    $fs = [IO.File]::Open($tmp, 'CreateNew')
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    $scrivi = {
        param($nome, $testo)
        $en = $zip.CreateEntry($nome)
        $st = $en.Open(); $b = $utf8.GetBytes($testo); $st.Write($b, 0, $b.Length); $st.Close()
    }
    try {
        $n = @($fogli).Count
        $ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        for ($i = 1; $i -le $n; $i++) { $ct += '<Override PartName="/xl/worksheets/sheet' + $i + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' }
        $ct += '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'
        & $scrivi '[Content_Types].xml' $ct
        & $scrivi '_rels/.rels' '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'
        $ora = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        & $scrivi 'docProps/core.xml' ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>SAFETIA</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + $ora + '</dcterms:created></cp:coreProperties>')
        $wb = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        $i = 0
        foreach ($f in $fogli) {
            $i++
            $nome = ([string]$f.Nome -replace '[\[\]\*\?/\\:]', '-'); if ($nome.Length -gt 31) { $nome = $nome.Substring(0, 31) }
            $wb += '<sheet name="' + (ConvertTo-XmlTesto $nome) + '" sheetId="' + $i + '" r:id="rId' + $i + '"/>'
            $rels += '<Relationship Id="rId' + $i + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + $i + '.xml"/>'
        }
        $wb += '</sheets></workbook>'
        $rels += '<Relationship Id="rId' + ($n + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
        & $scrivi 'xl/workbook.xml' $wb
        & $scrivi 'xl/_rels/workbook.xml.rels' $rels
        $styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
            '<numFmts count="5"><numFmt numFmtId="164" formatCode="hh:mm"/><numFmt numFmtId="165" formatCode="[h]:mm:ss"/><numFmt numFmtId="166" formatCode="#,##0.00"/><numFmt numFmtId="167" formatCode="[h]:mm"/><numFmt numFmtId="168" formatCode="#,##0.00;[Red]-#,##0.00"/></numFmts>' +
            '<fonts count="7"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="14"/><color rgb="FFE94E1B"/><name val="Calibri"/></font>' +
            '<font><sz val="11"/><color rgb="FF808080"/><name val="Calibri"/></font><font><i/><sz val="11"/><color rgb="FF4A4A49"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="12"/><color rgb="FF4A4A49"/><name val="Calibri"/></font></fonts>' +
            '<fills count="11"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        foreach ($c in @('FFE94E1B', 'FFECECEC', 'FFE2EEFB', 'FFC00000', 'FFE94E1B', 'FFF2C200', 'FF2F75B5', 'FF808080', 'FFFFF8E1')) { $styles += '<fill><patternFill patternType="solid"><fgColor rgb="' + $c + '"/><bgColor indexed="64"/></patternFill></fill>' }
        $styles += '</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFD6D6D6"/></left><right style="thin"><color rgb="FFD6D6D6"/></right><top style="thin"><color rgb="FFD6D6D6"/></top><bottom style="thin"><color rgb="FFD6D6D6"/></bottom><diagonal/></border></borders>' +
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="25">'
        # numFmt, font, fill, border, allineamento
        $xf = @(
            @(0, 0, 0, 0, ''), @(0, 1, 2, 1, 'vertical="center" wrapText="1"'), @(0, 2, 0, 0, ''), @(164, 0, 0, 1, 'horizontal="center" vertical="top"'), @(165, 0, 0, 1, 'horizontal="center" vertical="top"'),
            @(166, 0, 0, 1, 'vertical="top"'), @(3, 0, 0, 1, 'vertical="top"'), @(0, 3, 0, 0, ''), @(0, 4, 0, 0, ''),
            @(0, 1, 5, 1, 'horizontal="center" vertical="top"'), @(0, 1, 6, 1, 'horizontal="center" vertical="top"'), @(0, 5, 7, 1, 'horizontal="center" vertical="top"'), @(0, 1, 8, 1, 'horizontal="center" vertical="top"'), @(0, 1, 9, 1, 'horizontal="center" vertical="top"'),
            @(0, 0, 0, 1, 'vertical="top" wrapText="1"'), @(164, 3, 3, 1, 'horizontal="center" vertical="top"'), @(165, 3, 3, 1, 'horizontal="center" vertical="top"'), @(0, 3, 3, 1, 'vertical="top" wrapText="1"'),
            @(164, 0, 4, 1, 'horizontal="center" vertical="top"'), @(165, 0, 4, 1, 'horizontal="center" vertical="top"'), @(0, 0, 4, 1, 'vertical="top" wrapText="1"'),
            @(168, 0, 0, 1, 'vertical="top"'), @(167, 0, 0, 1, 'horizontal="center" vertical="top"'), @(0, 5, 0, 0, ''), @(0, 6, 0, 0, '')
        )
        foreach ($x in $xf) {
            $a = '<xf numFmtId="' + $x[0] + '" fontId="' + $x[1] + '" fillId="' + $x[2] + '" borderId="' + $x[3] + '" xfId="0"'
            if ($x[0]) { $a += ' applyNumberFormat="1"' }; if ($x[1]) { $a += ' applyFont="1"' }; if ($x[2]) { $a += ' applyFill="1"' }; if ($x[3]) { $a += ' applyBorder="1"' }
            if ($x[4]) { $a += ' applyAlignment="1"><alignment ' + $x[4] + '/></xf>' } else { $a += '/>' }
            $styles += $a
        }
        $styles += '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
        & $scrivi 'xl/styles.xml' $styles
        $i = 0
        foreach ($f in $fogli) {
            $i++
            $sb = New-Object System.Text.StringBuilder
            [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
            if ($f.Larghezze) {
                [void]$sb.Append('<cols>')
                $k = 0; foreach ($w in $f.Larghezze) { $k++; [void]$sb.Append('<col min="' + $k + '" max="' + $k + '" width="' + ([double]$w).ToString('0.##', $inv) + '" customWidth="1"/>') }
                [void]$sb.Append('</cols>')
            }
            [void]$sb.Append('<sheetData>')
            $r = 0
            foreach ($riga in $f.Righe) {
                $r++
                if ($null -eq $riga) { continue }
                [void]$sb.Append('<row r="' + $r + '">')
                $c = 0
                foreach ($cella in $riga) {
                    $c++
                    if ($null -eq $cella) { continue }
                    $ref = (Get-LetteraColonna $c) + $r
                    $s = [int]$cella.S
                    $v = $cella.V
                    if ($null -eq $v -or ($v -is [string] -and $v -eq '')) { if ($s) { [void]$sb.Append('<c r="' + $ref + '" s="' + $s + '"/>') }; continue }
                    if ($v -is [string]) { [void]$sb.Append('<c r="' + $ref + '" s="' + $s + '" t="inlineStr"><is><t xml:space="preserve">' + (ConvertTo-XmlTesto $v) + '</t></is></c>') }
                    elseif ($v -is [bool]) { [void]$sb.Append('<c r="' + $ref + '" s="' + $s + '" t="b"><v>' + $(if ($v) { 1 } else { 0 }) + '</v></c>') }
                    else { [void]$sb.Append('<c r="' + $ref + '" s="' + $s + '"><v>' + ([double]$v).ToString('R', $inv) + '</v></c>') }
                }
                [void]$sb.Append('</row>')
            }
            [void]$sb.Append('</sheetData></worksheet>')
            & $scrivi ('xl/worksheets/sheet' + $i + '.xml') $sb.ToString()
        }
    } finally { $zip.Dispose(); $fs.Dispose() }
    if (Test-Path -LiteralPath $percorso) { Remove-Item -LiteralPath $percorso -Force }
    Move-Item -LiteralPath $tmp -Destination $percorso
}

function New-Cella { param($v, [string]$stile = 'Normale') return @{ V = $v; S = $Script:XlsxStili[$stile] } }


# ---------------------------------------------------------------------
# Funzioni di Windows
# ---------------------------------------------------------------------
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName Microsoft.VisualBasic
if (-not ('StlWin2' -as [type])) {
Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Runtime.InteropServices;
public static class StlWin2 {
    [StructLayout(LayoutKind.Sequential)]
    struct LASTINPUTINFO { public uint cbSize; public uint dwTime; }
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern int GetWindowTextLength(IntPtr h);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LASTINPUTINFO l);
    [DllImport("kernel32.dll")] static extern IntPtr GetConsoleWindow();
    [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr h, int c);
    public static uint IdleMs() {
        LASTINPUTINFO l = new LASTINPUTINFO();
        l.cbSize = (uint)Marshal.SizeOf(typeof(LASTINPUTINFO));
        if (!GetLastInputInfo(ref l)) return 0;
        return unchecked((uint)Environment.TickCount - l.dwTime);
    }
    public static long FinestraAttiva() { return GetForegroundWindow().ToInt64(); }
    public static string TitoloAttivo(out uint pid, out long hwnd) {
        pid = 0;
        IntPtr h = GetForegroundWindow();
        hwnd = h.ToInt64();
        if (h == IntPtr.Zero) return "";
        GetWindowThreadProcessId(h, out pid);
        int n = GetWindowTextLength(h);
        StringBuilder sb = new StringBuilder(n + 2);
        GetWindowText(h, sb, sb.Capacity);
        return sb.ToString();
    }
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    public static void DpiNitido() { try { SetProcessDPIAware(); } catch { } }
    public static void NascondiConsole() {
        IntPtr h = GetConsoleWindow();
        if (h != IntPtr.Zero) ShowWindow(h, 0);
    }
}
public class PannelloSenzaFuoco : System.Windows.Forms.Form {
    protected override bool ShowWithoutActivation { get { return true; } }
    protected override System.Windows.Forms.CreateParams CreateParams {
        get {
            System.Windows.Forms.CreateParams cp = base.CreateParams;
            cp.ExStyle |= 0x00000008 | 0x00000080;
            return cp;
        }
    }
}
'@ -ReferencedAssemblies System.Windows.Forms, System.Drawing
}
[StlWin2]::NascondiConsole()
# testo nitido: il programma disegna alla risoluzione reale dello schermo (prima Windows lo ingrandiva e lo sgranava)
[StlWin2]::DpiNitido()
[System.Windows.Forms.Application]::EnableVisualStyles()
try { [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false) } catch { }
$Script:ScalaDpi = 1.0
try { $gg = [Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $Script:ScalaDpi = [Math]::Max(1.0, $gg.DpiX / 96.0); $gg.Dispose() } catch { }
# carattere Segoe UI: è quello di Windows, disegnato per lo schermo (ClearType), quindi nitido e non seghettato
$Script:NomeFont = 'Segoe UI'

$Script:Arancio       = [Drawing.Color]::FromArgb(233, 78, 27)    # #E94E1B
$Script:Grigio        = [Drawing.Color]::FromArgb(74, 74, 73)     # #4A4A49
$Script:ArancioChiaro = [Drawing.Color]::FromArgb(253, 226, 214)
$Script:Verdino       = [Drawing.Color]::FromArgb(218, 242, 218)
$Script:RossoChiaro   = [Drawing.Color]::FromArgb(250, 205, 205)
$Script:GrigioPausa   = [Drawing.Color]::FromArgb(236, 236, 236)
$Script:AzzurroTel    = [Drawing.Color]::FromArgb(226, 238, 251)
$Script:Bianco        = [Drawing.Color]::White

# ---------------------------------------------------------------------
# Log ed errori
# ---------------------------------------------------------------------
function Write-Log {
    param([string]$msg)
    try {
        $riga = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ss') + ' rev.' + $Script:Revisione + ' ' + $msg
        [IO.File]::AppendAllText($Script:LogFile, $riga + [Environment]::NewLine, $Script:Utf8Bom)
    } catch { }
}

function Show-Errore {
    param([string]$cosa, $err)
    $testo = if ($err -is [System.Management.Automation.ErrorRecord]) { $err.Exception.Message } else { [string]$err }
    Write-Log ('ERRORE ' + $cosa + ': ' + $testo)
    if ($err -is [System.Management.Automation.ErrorRecord]) { Write-Log ('  posizione: riga ' + $err.InvocationInfo.ScriptLineNumber + ': ' + ([string]$err.InvocationInfo.Line).Trim() + ' | ' + ([string]$err.ScriptStackTrace -replace '\r?\n', ' <- ')) }
    [void][Windows.Forms.MessageBox]::Show("Operazione: $cosa`n`n$testo`n`nDettaglio nel file di log:`n$($Script:LogFile)", $Script:AppNome, 'OK', 'Error')
}

function Invoke-Sicuro {
    param([scriptblock]$Blocco, [string]$Cosa)
    try { & $Blocco } catch { Show-Errore $Cosa $_ }
}

function Show-Info { param([string]$t, [string]$icona = 'Information') [void][Windows.Forms.MessageBox]::Show($t, $Script:AppNome, 'OK', $icona) }

# ---------------------------------------------------------------------
# File CSV generici (separatore ;, UTF-8 con BOM, date ISO)
# ---------------------------------------------------------------------
function Read-Tabella {
    param([string]$file, [string[]]$colonne, [string[]]$date)
    $out = New-Object System.Collections.ArrayList
    if (-not (Test-Path -LiteralPath $file)) { return ,$out }
    $righe = [IO.File]::ReadAllLines($file, $Script:Utf8Bom)
    for ($i = 1; $i -lt $righe.Count; $i++) {
        if ([string]::IsNullOrWhiteSpace($righe[$i])) { continue }
        try {
            $c = Split-RigaCsv $righe[$i]
            $o = [ordered]@{}
            for ($j = 0; $j -lt $colonne.Count; $j++) {
                $v = $(if ($j -lt $c.Count) { $c[$j] } else { '' })
                if ($date -contains $colonne[$j]) { $v = [datetime]::ParseExact($v, $Script:FmtIso, $Script:CultInv) }
                $o[$colonne[$j]] = $v
            }
            [void]$out.Add([pscustomobject]$o)
        } catch { Write-Log ('Riga non leggibile in ' + $file + ' (riga ' + ($i + 1) + ')') }
    }
    return ,$out
}

function Write-Tabella {
    param([string]$file, [string[]]$colonne, $righe)
    $dir = Split-Path -Parent $file
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $l = New-Object System.Collections.Generic.List[string]
    $l.Add((($colonne | ForEach-Object { ConvertTo-CampoCsv $_ }) -join ';'))
    foreach ($r in $righe) {
        $campi = foreach ($c in $colonne) {
            $v = $r.$c
            if ($v -is [datetime]) { $v = $v.ToString($Script:FmtIso, $Script:CultInv) }
            ConvertTo-CampoCsv $v
        }
        $l.Add(($campi -join ';'))
    }
    $tmp = $file + '.tmp'
    [IO.File]::WriteAllLines($tmp, [string[]]$l.ToArray(), $Script:Utf8Bom)
    if (Test-Path -LiteralPath $file) { [IO.File]::Replace($tmp, $file, [NullString]::Value) } else { [IO.File]::Move($tmp, $file) }
}

# ---------------------------------------------------------------------
# Impostazioni e regole
# ---------------------------------------------------------------------
function Get-Impostazioni {
    $imp = [ordered]@{
        NomeOperatore = ''; CartellaExport = (Join-Path $Script:AppDir 'Risultati'); SogliaMin = 5; OraPromemoria = '18:00'
        UltimoPromemoria = ''; ModoExport = 'file'; Destinatario = ''; TestoMail = "Buonasera,`r`ndi seguito il report delle attività svolte il {Data}.`r`n{Tabella}"
        AllegaExcel = $true; AvvioWindows = $true; PrimoAvvioFatto = $false; UltimoExport = ''; RadiciClienti = ''; VersioneRegole = 0; Pianificazione = $true; CasellaMail = ''; DestSegnalazioni = ''; SogliaRossa = 65; SogliaVerde = 75; LeggiSchermo = $true; UltimoAvvisoEplan = ''; PaletteX = ''; PaletteY = ''; UltimoInvio = ''; UltimoInvioGiorno = ''; MaxRighe = 20
    }
    if (Test-Path -LiteralPath $Script:FileImp) {
        try {
            $j = [IO.File]::ReadAllText($Script:FileImp, $Script:Utf8Bom) | ConvertFrom-Json
            foreach ($k in @($imp.Keys)) { if ($null -ne $j.$k) { $imp[$k] = $j.$k } }
        } catch { Write-Log ('Impostazioni illeggibili, uso i predefiniti: ' + $_.Exception.Message) }
    }
    return $imp
}

function Save-Impostazioni {
    [IO.File]::WriteAllText($Script:FileImp, (([pscustomobject]$Script:Imp) | ConvertTo-Json), $Script:Utf8Bom)
}

function Import-Regole {
    if (-not (Test-Path -LiteralPath $Script:FileRegAtt)) { Write-Tabella $Script:FileRegAtt @('Parola', 'Valore') (Get-RegoleAttivitaPredefinite) }
    $Script:RegoleAtt = Read-Tabella $Script:FileRegAtt @('Parola', 'Valore') @()
    if ([int]$Script:Imp.VersioneRegole -lt 5) {
        # aggiunge le regole nuove della revisione senza toccare quelle dell'operatore
        foreach ($d in (Get-RegoleAttivitaPredefinite)) {
            $c = $false; foreach ($r in $Script:RegoleAtt) { if ([string]::Equals([string]$r.Parola, $d.Parola, [StringComparison]::OrdinalIgnoreCase)) { $c = $true } }
            if (-not $c) { [void]$Script:RegoleAtt.Add($d) }
        }
        Write-Tabella $Script:FileRegAtt @('Parola', 'Valore') $Script:RegoleAtt
        $Script:Imp.VersioneRegole = 5; Save-Impostazioni
    }
    $Script:RegoleRS = Read-Tabella $Script:FileRegRS @('Parola', 'Valore') @()
    $Script:Apprese = Read-Tabella $Script:FileApprese @('Parola', 'Valore') @()
    $Script:Radici = @(([string]$Script:Imp.RadiciClienti).Split(';') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $Script:CacheInterp = @{}
}

function Add-Appresa {
    # Impara: cartella del documento -> ragione sociale scritta dall'operatore
    param([string]$percorsi, [string]$rs)
    if (-not $percorsi -or -not $rs) { return }
    $cambiato = $false
    foreach ($p in $percorsi.Split('|')) {
        if (-not $p) { continue }
        $cart = $p.Substring(0, [Math]::Max(0, $p.LastIndexOf('\')))
        if (-not $cart) { continue }
        $es = $null; foreach ($a in $Script:Apprese) { if ($a.Parola -eq $cart) { $es = $a } }
        if ($es) { $es.Valore = $rs } else { [void]$Script:Apprese.Add([pscustomobject]@{ Parola = $cart; Valore = $rs }) }
        $cambiato = $true
    }
    if ($cambiato) { Write-Tabella $Script:FileApprese @('Parola', 'Valore') $Script:Apprese; $Script:CacheInterp = @{} }
}

# ---------------------------------------------------------------------
# Dati del giorno: segmenti rilevati, righe dell'operatore, tempi tolti
# ---------------------------------------------------------------------
$Script:ColSeg = @('Inizio', 'Fine', 'App', 'Titolo', 'Percorso', 'Cliente')
$Script:ColMan = @('Id', 'Inizio', 'Fine', 'RS', 'Attivita', 'Documenti', 'Tipo', 'Percorsi', 'Capo', 'Priorita', 'Piano', 'Approvata', 'Luogo')
$Script:ColPiano = @('Id', 'Priorita', 'RS', 'Attivita', 'Presunto', 'Stato', 'Tipo')
$Script:ColEsc = @('Inizio', 'Fine')

function Get-CartellaGiorno { param([datetime]$d) return (Join-Path $Script:GiorniDir $d.ToString('yyyy-MM-dd')) }

function Get-DatiGiorno {
    param([datetime]$d)
    $cart = Get-CartellaGiorno $d
    # per oggi si usa l'elenco vivo (senza copiarlo), così il report vede subito le nuove attività
    if ($d.Date -eq $Script:GiornoOggi) { $seg = $Script:Segmenti } else { $seg = Read-Tabella (Join-Path $cart 'segmenti.csv') $Script:ColSeg @('Inizio', 'Fine') }
    return @{
        Data = $d.Date
        Segmenti = $seg
        Manuali = (Read-Tabella (Join-Path $cart 'righe_operatore.csv') $Script:ColMan @('Inizio', 'Fine'))
        Esclusioni = (Read-Tabella (Join-Path $cart 'tempi_tolti.csv') $Script:ColEsc @('Inizio', 'Fine'))
        Piani = (Read-Tabella (Join-Path $cart 'attivita_pianificate.csv') $Script:ColPiano @())
    }
}

function Save-DatiOperatore {
    param($dati)
    $cart = Get-CartellaGiorno $dati.Data
    Write-Tabella (Join-Path $cart 'righe_operatore.csv') $Script:ColMan $dati.Manuali
    Write-Tabella (Join-Path $cart 'tempi_tolti.csv') $Script:ColEsc $dati.Esclusioni
    if ($null -ne $dati.Piani) { Write-Tabella (Join-Path $cart 'attivita_pianificate.csv') $Script:ColPiano $dati.Piani }
}

function Save-Segmenti {
    if ($null -eq $Script:Segmenti) { return }
    Write-Tabella (Join-Path (Get-CartellaGiorno $Script:GiornoOggi) 'segmenti.csv') $Script:ColSeg $Script:Segmenti
}

function Save-RiepilogoRS {
    # Ore per ragione sociale del giorno, conservate per calcolare le ore effettuate nel tempo
    param([datetime]$giorno, $rep)
    $r = Get-RiepilogoPer $rep.Righe 'RS' ''
    $l = @($r | Where-Object { $_.Chiave } | ForEach-Object { [pscustomobject]@{ RS = $_.Chiave; Secondi = [string][int]$_.Secondi } })
    Write-Tabella (Join-Path (Get-CartellaGiorno $giorno) 'riepilogo_ragioni_sociali.csv') @('RS', 'Secondi') $l
}

function Get-OreEffettuate {
    # Secondi per ragione sociale (chiave in minuscolo) di tutti i giorni fino al giorno indicato compreso
    param([datetime]$finoA)
    $h = @{}
    if (-not (Test-Path -LiteralPath $Script:GiorniDir)) { return $h }
    foreach ($d in (Get-ChildItem -LiteralPath $Script:GiorniDir -Directory)) {
        $g = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($d.Name, 'yyyy-MM-dd', $Script:CultInv, 'None', [ref]$g)) { continue }
        if ($g -gt $finoA.Date) { continue }
        $f = Join-Path $d.FullName 'riepilogo_ragioni_sociali.csv'
        if (-not (Test-Path -LiteralPath $f) -and (Test-Path -LiteralPath (Join-Path $d.FullName 'segmenti.csv'))) {
            try { Save-RiepilogoRS $g (Get-ReportDaDati (Get-DatiGiorno $g)) } catch { Write-Log ('Riepilogo ' + $d.Name + ': ' + $_.Exception.Message) }
        }
        $files = @($f) + @(Get-ChildItem -LiteralPath $d.FullName -Directory -Filter 'archiviato_*' | ForEach-Object { Join-Path $_.FullName 'riepilogo_ragioni_sociali.csv' })
        foreach ($ff in $files) {
            if (-not (Test-Path -LiteralPath $ff)) { continue }
            foreach ($r in (Read-Tabella $ff @('RS', 'Secondi') @())) { $k = ([string]$r.RS).ToLower(); $h[$k] = [double]$h[$k] + [double]$r.Secondi }
        }
    }
    return $h
}

function Get-SessioneGiorno {
    # 0 per la prima giornata di lavoro della data, poi 1, 2... dopo ogni "nuovo giorno di lavoro"
    param([datetime]$d)
    $c = Get-CartellaGiorno $d
    if (-not (Test-Path -LiteralPath $c)) { return '' }
    $n = @(Get-ChildItem -LiteralPath $c -Directory -Filter 'archiviato_*').Count
    return $(if ($n) { [string]$n } else { '' })
}

function Test-DatiGiornoPresenti {
    param([datetime]$d)
    if ($d.Date -eq $Script:GiornoOggi -and $Script:Segmenti.Count -gt 0) { return $true }
    $c = Get-CartellaGiorno $d
    foreach ($n in @('segmenti.csv', 'righe_operatore.csv')) { $p = Join-Path $c $n; if ((Test-Path -LiteralPath $p) -and (Get-Item -LiteralPath $p).Length -gt 120) { return $true } }
    return $false
}

function Move-GiornoInviato {
    # "Nuovo giorno di lavoro": le attività passate (già inviate) vengono tolte dal report e conservate in archivio
    $d = $Script:GiornoOggi
    $Script:SegCorrente = $null
    try { Save-Segmenti } catch { }
    try { if ($Script:ReportVista -and $Script:DatiVista -and $Script:DatiVista.Data -eq $d) { Save-RiepilogoRS $d $Script:ReportVista } } catch { }
    $c = Get-CartellaGiorno $d
    $arch = Join-Path $c ('archiviato_' + (Get-Date -Format 'HH-mm-ss'))
    [void](New-Item -ItemType Directory -Path $arch -Force)
    foreach ($n in @('segmenti.csv', 'righe_operatore.csv', 'tempi_tolti.csv', 'riepilogo_ragioni_sociali.csv')) {
        $p = Join-Path $c $n
        if (Test-Path -LiteralPath $p) { Move-Item -LiteralPath $p -Destination (Join-Path $arch $n) }
    }
    $Script:Segmenti = New-Object System.Collections.ArrayList
    $Script:InattivoDa = $null; $Script:CacheInterp = @{}
    Write-Log ('Nuovo giorno di lavoro: attività precedenti archiviate in ' + $arch)
    if ($Script:FR) { $Script:DatiVista = Get-DatiGiorno $d; Update-TabellaReport }
}

function Remove-DatiGiorno {
    # Reset: i file del giorno escono dal programma (copia di sicurezza in una sottocartella "eliminato_", non conteggiata)
    param([datetime]$d)
    if ($d.Date -eq $Script:GiornoOggi) { $Script:SegCorrente = $null; $Script:Segmenti = New-Object System.Collections.ArrayList; $Script:InattivoDa = $null }
    $c = Get-CartellaGiorno $d
    if (Test-Path -LiteralPath $c) {
        $dest = Join-Path $c ('eliminato_' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss'))
        [void](New-Item -ItemType Directory -Path $dest -Force)
        foreach ($n in @('segmenti.csv', 'righe_operatore.csv', 'tempi_tolti.csv', 'attivita_pianificate.csv', 'riepilogo_ragioni_sociali.csv')) {
            $p = Join-Path $c $n
            if (Test-Path -LiteralPath $p) { Move-Item -LiteralPath $p -Destination (Join-Path $dest $n) }
        }
    }
    $Script:CacheInterp = @{}
    Write-Log ('Reset dati del giorno ' + $d.ToString('yyyy-MM-dd') + ' eseguito dall''operatore')
    if ($Script:FR) { $Script:DatiVista = Get-DatiGiorno $d; Update-TabellaReport }
}

function Add-AziendaMemoria {
    # nomi delle aziende scritti dall'operatore: ricordati per suggerirli nelle compilazioni successive
    param([string]$nome)
    $n = ([string]$nome).Trim()
    if ($n.Length -lt 2 -or $n -match '^(?i)safetia$') { return }
    if ($null -eq $Script:AziendeMemoria) { $Script:AziendeMemoria = Read-Tabella $Script:FileAziende @('Nome', 'Ultimo') @() }
    foreach ($x in $Script:AziendeMemoria) { if ([string]$x.Nome -ieq $n) { $x.Ultimo = (Get-Date -Format 'yyyy-MM-dd'); Write-Tabella $Script:FileAziende @('Nome', 'Ultimo') $Script:AziendeMemoria; return } }
    [void]$Script:AziendeMemoria.Add([pscustomobject]@{ Nome = $n; Ultimo = (Get-Date -Format 'yyyy-MM-dd') })
    Write-Tabella $Script:FileAziende @('Nome', 'Ultimo') $Script:AziendeMemoria
}

function Get-AziendeSuggerite {
    if ($null -eq $Script:AziendeMemoria) { $Script:AziendeMemoria = Read-Tabella $Script:FileAziende @('Nome', 'Ultimo') @() }
    $h = New-Object System.Collections.Generic.HashSet[string] ([StringComparer]::OrdinalIgnoreCase)
    foreach ($x in $Script:AziendeMemoria) { [void]$h.Add([string]$x.Nome) }
    foreach ($r in $Script:RegoleRS) { [void]$h.Add([string]$r.Valore) }
    foreach ($r in $Script:Apprese) { [void]$h.Add([string]$r.Valore) }
    if ($Script:ReportVista) { foreach ($r in $Script:ReportVista.Righe) { if ($r.RS -and ([string]$r.RS) -notmatch '^(?i)safetia$') { [void]$h.Add([string]$r.RS) } } }
    $a = New-Object Windows.Forms.AutoCompleteStringCollection
    foreach ($x in $h) { if ($x) { [void]$a.Add($x) } }
    return ,$a
}

function Get-GiornoDaChiudere {
    # Ultimo giorno con attività ancora nel report: oggi se ne ha, altrimenti il giorno precedente più recente
    if (Test-DatiGiornoPresenti $Script:GiornoOggi) { return $Script:GiornoOggi }
    if (-not (Test-Path -LiteralPath $Script:GiorniDir)) { return $null }
    foreach ($d in (Get-ChildItem -LiteralPath $Script:GiorniDir -Directory | Sort-Object Name -Descending)) {
        $g = [datetime]::MinValue
        if (-not [datetime]::TryParseExact($d.Name, 'yyyy-MM-dd', $Script:CultInv, 'None', [ref]$g)) { continue }
        if ($g -ge $Script:GiornoOggi) { continue }
        if (Test-DatiGiornoPresenti $g) { return $g }
        break
    }
    return $null
}

function Confirm-NuovoGiorno {
    # Domanda del nuovo giorno di lavoro: all'avvio (dopo almeno 6 ore dall'invio del report) e ad "Avvia assistenza"
    param([switch]$Avvio)
    if (-not (Test-DatiGiornoPresenti $Script:GiornoOggi)) { return }
    $oggi = $Script:GiornoOggi.ToString('yyyy-MM-dd')
    $inviato = ($Script:Imp.UltimoInvioGiorno -eq $oggi)
    if ($Avvio) {
        if (-not $inviato -or -not $Script:Imp.UltimoInvio) { return }
        $t = [datetime]::MinValue
        if (-not [datetime]::TryParse([string]$Script:Imp.UltimoInvio, [ref]$t) -or ((Get-Date) - $t).TotalHours -lt 6) { return }
    }
    $msg = "E' un nuovo giorno di lavoro?`nSe sì, premi Sì per cancellare le attività passate e già inviate." +
        $(if (-not $inviato) { "`n`nAttenzione: il report di oggi non risulta ancora inviato." } else { '' }) +
        "`n`n(Le attività tolte restano conservate nell'archivio del programma e nel registro delle esportazioni.)"
    if ([Windows.Forms.MessageBox]::Show($msg, $Script:AppNome, 'YesNo', 'Question', 'Button2') -eq 'Yes') { Move-GiornoInviato }
}

function Get-OrePreventivo {
    $h = @{}
    foreach ($r in (Read-Tabella $Script:FilePreventivi @('Parola', 'Valore') @())) {
        $n = Convert-NumeroIt ([string]$r.Valore)
        if ($null -ne $n) { $h[([string]$r.Parola).Trim().ToLower()] = $n }
    }
    return $h
}

function Get-ReportDaDati {
    param($dati)
    $interp = New-Object System.Collections.ArrayList
    foreach ($s in $dati.Segmenti) {
        $cli = [string]$s.Cliente
        if (-not $cli -and $Script:ClientiSchermo) { $cli = [string]$Script:ClientiSchermo[[string]$s.App + '|' + [string]$s.Titolo] }
        $k = [string]$s.App + [char]31 + [string]$s.Titolo + [char]31 + [string]$s.Percorso + [char]31 + $cli
        $i = $Script:CacheInterp[$k]
        if ($null -eq $i) { $i = Get-Interpretazione $s.App $s.Titolo $s.Percorso $Script:RegoleAtt $Script:RegoleRS $Script:Apprese $Script:Radici $cli; $Script:CacheInterp[$k] = $i }
        $ril = [string]$s.App + ': ' + [string]$s.Titolo
        if ($ril.Length -gt 120) { $ril = $ril.Substring(0, 120) + '...' }
        [void]$interp.Add([pscustomobject]@{ Inizio = $s.Inizio; Fine = $s.Fine; RS = $i.RS; Attivita = $i.Attivita; Chiave = $i.Chiave; Percorso = $s.Percorso; Rilevato = $ril; Categoria = $i.Categoria })
    }
    $auto = Merge-Segmenti $interp
    if ($null -eq $Script:CacheModifiche) { $Script:CacheModifiche = @{} }
    $leggi = {
        # data di modifica del file, riletta al massimo ogni 60 secondi (i file in Dropbox sono lenti da interrogare)
        param($p)
        $c = $Script:CacheModifiche[$p]
        if ($c -and ((Get-Date) - $c.Letto).TotalSeconds -lt 60) { return $c.Data }
        $v = $null
        try { if (Test-Path -LiteralPath $p -PathType Leaf) { $v = (Get-Item -LiteralPath $p).LastWriteTime } } catch { }
        $Script:CacheModifiche[$p] = @{ Data = $v; Letto = (Get-Date) }
        return $v
    }
    $rep = Get-ReportGiorno $auto $dati.Manuali $dati.Esclusioni $leggi
    # report compatto come i diari: al massimo N righe di attività al giorno (Impostazioni > Righe al giorno)
    $max = [int]$Script:Imp.MaxRighe; if ($max -lt 5) { $max = 20 }
    $rep.Righe = Compress-Righe $rep.Righe $max
    return $rep
}

# ---------------------------------------------------------------------
# Percorso completo del documento in primo piano (solo lettura, sul PC)
# ---------------------------------------------------------------------
function Get-PercorsoOffice {
    param([string]$progId, [string]$proprieta)
    $app = $null; $doc = $null
    try {
        $app = [Runtime.InteropServices.Marshal]::GetActiveObject($progId)
        $doc = $app.$proprieta
        if ($doc) { $p = [string]$doc.FullName; if ($p -match '^[A-Za-z]:\\|^\\\\') { return $p } }
    } catch { } finally {
        if ($doc) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch { } }
        if ($app) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { } }
    }
    return ''
}

function Get-DocumentoOffice {
    # Percorso e testo dell'intestazione (e inizio) del documento in primo piano, solo lettura
    param([string]$app)
    $ris = @{ Percorso = ''; Testo = '' }
    $o = New-Object System.Collections.ArrayList
    $rel = { foreach ($x in $o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) } catch { } } }
    try {
        switch ($app) {
            'WINWORD' {
                $a = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application'); [void]$o.Add($a)
                $d = $a.ActiveDocument; [void]$o.Add($d)
                $ris.Percorso = [string]$d.FullName
                $t = New-Object System.Text.StringBuilder
                try { $secs = $d.Sections; [void]$o.Add($secs); $sec = $secs.Item(1); [void]$o.Add($sec); $hs = $sec.Headers; [void]$o.Add($hs)
                      foreach ($k in 1..3) { try { $h = $hs.Item($k); [void]$o.Add($h); $hr = $h.Range; [void]$o.Add($hr); [void]$t.AppendLine([string]$hr.Text) } catch { } } } catch { }
                try { $c = $d.Content; [void]$o.Add($c); $fine = [Math]::Min(2500, [int]$c.End); $r = $d.Range(0, $fine); [void]$o.Add($r); [void]$t.AppendLine([string]$r.Text) } catch { }
                $ris.Testo = $t.ToString()
            }
            'EXCEL' {
                $a = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application'); [void]$o.Add($a)
                $w = $a.ActiveWorkbook; [void]$o.Add($w); $ris.Percorso = [string]$w.FullName
                $ws = $a.ActiveSheet; [void]$o.Add($ws)
                $t = New-Object System.Text.StringBuilder
                try { $ps = $ws.PageSetup; [void]$o.Add($ps); foreach ($p in @($ps.LeftHeader, $ps.CenterHeader, $ps.RightHeader)) { [void]$t.AppendLine(([string]$p -replace '&[A-Za-z]|&"[^"]*"|&\d+', ' ')) } } catch { }
                try { $rg = $ws.Range('A1:L20'); [void]$o.Add($rg); $v = $rg.Value2; if ($v -is [Array]) { foreach ($x in $v) { if ($null -ne $x -and $x -is [string]) { [void]$t.AppendLine($x) } } } } catch { }
                $ris.Testo = $t.ToString()
            }
            'POWERPNT' {
                $a = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application'); [void]$o.Add($a)
                $p = $a.ActivePresentation; [void]$o.Add($p); $ris.Percorso = [string]$p.FullName
            }
        }
    } catch { } finally { & $rel }
    if ($ris.Percorso -notmatch '^[A-Za-z]:\\|^\\\\') { $ris.Percorso = '' }
    if ($ris.Testo.Length -gt 6000) { $ris.Testo = $ris.Testo.Substring(0, 6000) }
    return $ris
}

function Get-PercorsoEsplora {
    param([long]$hwnd)
    $sh = $null; $wins = $null
    try {
        $sh = New-Object -ComObject Shell.Application
        $wins = $sh.Windows()
        foreach ($w in $wins) {
            try {
                if ([long]$w.HWND -eq $hwnd) {
                    $p = [string]$w.Document.Folder.Self.Path
                    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w)
                    if ($p -match '^[A-Za-z]:\\|^\\\\') { return $p }
                    return ''
                }
            } catch { }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) } catch { }
        }
    } catch { } finally {
        if ($wins) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wins) } catch { } }
        if ($sh) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sh) } catch { } }
    }
    return ''
}

function Get-PercorsoRecenti {
    # Cerca il file tra i Recenti di Windows (collegamento con lo stesso nome)
    param([string]$nome)
    if (-not $nome -or $nome -notmatch '\.[A-Za-z0-9]{2,5}$') { return '' }
    $lnk = Join-Path ([Environment]::GetFolderPath('Recent')) ($nome + '.lnk')
    if (-not (Test-Path -LiteralPath $lnk)) { return '' }
    $ws = $null; $sc = $null
    try {
        $ws = New-Object -ComObject WScript.Shell
        $sc = $ws.CreateShortcut($lnk)
        $p = [string]$sc.TargetPath
        if ($p -and (Test-Path -LiteralPath $p)) { return $p }
    } catch { } finally {
        if ($sc) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sc) } catch { } }
        if ($ws) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ws) } catch { } }
    }
    return ''
}

function Resolve-Documento {
    # Percorso del documento e cliente letto dalla sua intestazione
    param([string]$app, [string]$titolo, [long]$hwnd)
    $p = ''; $cli = ''
    if (@('WINWORD', 'EXCEL', 'POWERPNT') -contains $app) {
        $d = Get-DocumentoOffice $app
        $p = $d.Percorso
        $cli = Get-RagioneSocialeDaTesto $d.Testo
    } elseif ($app -eq 'explorer') { $p = Get-PercorsoEsplora $hwnd }
    if (-not $p) { $p = Get-PercorsoRecenti (Get-NomeDocumento $app $titolo '') }
    return @{ Percorso = $p; Cliente = $cli }
}

# ---------------------------------------------------------------------
# Lettura del nome del cliente dallo schermo con l'OCR incluso in Windows 10/11.
# L'immagine resta in memoria e non viene salvata; si conserva solo il nome trovato.
# ---------------------------------------------------------------------
$Script:ScriptOcr = {
    param($coda)
    try {
        Add-Type -AssemblyName System.Runtime.WindowsRuntime
        $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
        $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
        $null = [Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics, ContentType = WindowsRuntime]
        $asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]
        $attendi = { param($op, [Type]$t) $task = $asTask.MakeGenericMethod($t).Invoke($null, @($op)); [void]$task.Wait(20000); return $task.Result }
        $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
        if ($null -eq $engine) { $coda.Errore = 'Lingua OCR non disponibile in Windows'; return }
        $coda.Pronto = $true
        while (-not $coda.Stop) {
            $req = $null
            try { if ($coda.Richieste.Count -gt 0) { $req = $coda.Richieste.Dequeue() } } catch { $req = $null }
            if ($null -eq $req) { Start-Sleep -Milliseconds 300; continue }
            try {
                $ms = New-Object System.IO.MemoryStream(, [byte[]]$req.Png)
                $ras = [System.IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($ms)
                $dec = & $attendi ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($ras)) ([Windows.Graphics.Imaging.BitmapDecoder])
                $bmp = & $attendi ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
                $res = & $attendi ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
                $righe = @($res.Lines | ForEach-Object { $_.Text }) -join "`n"
                $coda.Risultati.Enqueue(@{ Chiave = $req.Chiave; Testo = $righe })
                $ms.Dispose()
            } catch { $coda.Risultati.Enqueue(@{ Chiave = $req.Chiave; Testo = ''; Errore = $_.Exception.Message }) }
        }
    } catch { $coda.Errore = $_.Exception.Message }
}

function Start-Ocr {
    $Script:Ocr = [hashtable]::Synchronized(@{ Richieste = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue)); Risultati = [System.Collections.Queue]::Synchronized((New-Object System.Collections.Queue)); Stop = $false; Pronto = $false; Errore = $null })
    $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'MTA'; $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($Script:ScriptOcr).AddArgument($Script:Ocr)
    $Script:OcrLavoro = @{ PS = $ps; RS = $rs; H = $ps.BeginInvoke() }
}

function Stop-Ocr {
    if ($Script:Ocr) { $Script:Ocr.Stop = $true }
    if ($Script:OcrLavoro) { try { [void]$Script:OcrLavoro.H.AsyncWaitHandle.WaitOne(1500); $Script:OcrLavoro.PS.Dispose(); $Script:OcrLavoro.RS.Close() } catch { } }
}

function Request-OcrSchermo {
    # Fotografa in memoria la parte alta dello schermo dove si trova la finestra (intestazione del documento)
    param([string]$chiave, [long]$hwnd)
    if (-not $Script:Imp.LeggiSchermo -or $null -eq $Script:Ocr -or $Script:Ocr.Errore) { return }
    if ($Script:OcrChieste.ContainsKey($chiave)) { return }
    $Script:OcrChieste[$chiave] = 1
    $scr = [Windows.Forms.Screen]::FromHandle([IntPtr]$hwnd).Bounds
    $h = [int][Math]::Max(240, $scr.Height * 0.45)
    $bmp = New-Object Drawing.Bitmap $scr.Width, $h
    $g = [Drawing.Graphics]::FromImage($bmp)
    try { $g.CopyFromScreen($scr.X, $scr.Y, 0, 0, (New-Object Drawing.Size($scr.Width, $h))) } finally { $g.Dispose() }
    if ($bmp.Width -gt 1400) {
        $r = 1400.0 / $bmp.Width; $piccola = New-Object Drawing.Bitmap 1400, ([int]($bmp.Height * $r))
        $gp = [Drawing.Graphics]::FromImage($piccola); $gp.InterpolationMode = 'HighQualityBilinear'; $gp.DrawImage($bmp, 0, 0, $piccola.Width, $piccola.Height); $gp.Dispose()
        $bmp.Dispose(); $bmp = $piccola
    }
    $ms = New-Object IO.MemoryStream
    $bmp.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
    $Script:Ocr.Richieste.Enqueue(@{ Chiave = $chiave; Png = $ms.ToArray() }); $ms.Dispose()
}

function Receive-OcrRisultati {
    if ($null -eq $Script:Ocr) { return }
    if ($Script:Ocr.Errore -and -not $Script:OcrErroreScritto) { $Script:OcrErroreScritto = $true; Write-Log ('Lettura dallo schermo non disponibile: ' + $Script:Ocr.Errore) }
    while ($Script:Ocr.Risultati.Count -gt 0) {
        $r = $null; try { $r = $Script:Ocr.Risultati.Dequeue() } catch { break }
        if ($r.Errore) { Write-Log ('OCR: ' + $r.Errore); continue }
        $cli = Get-RagioneSocialeDaTesto $r.Testo
        if ($cli) {
            $Script:ClientiSchermo[$r.Chiave] = $cli
            foreach ($s in $Script:Segmenti) { if (-not $s.Cliente -and ([string]$s.App + '|' + [string]$s.Titolo) -eq $r.Chiave) { $s.Cliente = $cli } }
        }
    }
}

# ---------------------------------------------------------------------
# Icona, collegamento, avvio automatico, revisioni, passaggio da TempiLavoro
# ---------------------------------------------------------------------
function New-BitmapIcona {
    param([int]$lato, [bool]$fermo = $false)
    $bmp = New-Object Drawing.Bitmap $lato, $lato
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $fondo = $(if ($fermo) { [Drawing.Color]::FromArgb(140, 140, 140) } else { $Script:Arancio })
    $r = [int]($lato * 0.2); $d = 2 * $r
    $path = New-Object Drawing.Drawing2D.GraphicsPath
    $path.AddArc(0, 0, $d, $d, 180, 90); $path.AddArc($lato - $d - 1, 0, $d, $d, 270, 90)
    $path.AddArc($lato - $d - 1, $lato - $d - 1, $d, $d, 0, 90); $path.AddArc(0, $lato - $d - 1, $d, $d, 90, 90)
    $path.CloseFigure()
    $pennello = New-Object Drawing.SolidBrush $fondo
    $g.FillPath($pennello, $path)
    $w = [single]([Math]::Max(1.5, $lato * 0.075))
    $pen = New-Object Drawing.Pen ([Drawing.Color]::White), $w
    $pen.StartCap = 'Round'; $pen.EndCap = 'Round'
    # foglio con righe (attività) e orologio (tempo)
    $x0 = [single]($lato * 0.16); $y0 = [single]($lato * 0.22)
    foreach ($k in 0..2) { $yy = [single]($y0 + $k * $lato * 0.18); $g.DrawLine($pen, $x0, $yy, [single]($x0 + $lato * 0.3), $yy) }
    $m = [single]($lato * 0.42); $dc = [single]($lato * 0.44); $c = [single]($m + $dc / 2)
    $g.DrawEllipse($pen, $m, [single]($lato * 0.4), $dc, $dc)
    $cy = [single]($lato * 0.4 + $dc / 2)
    $g.DrawLine($pen, $c, $cy, $c, [single]($cy - $dc * 0.3))
    $g.DrawLine($pen, $c, $cy, [single]($c + $dc * 0.25), $cy)
    $pen.Dispose(); $pennello.Dispose(); $path.Dispose(); $g.Dispose()
    return $bmp
}

function New-IconaApp { param([int]$lato, [bool]$fermo = $false) $b = New-BitmapIcona $lato $fermo; return [Drawing.Icon]::FromHandle($b.GetHicon()) }

function Save-FileIco {
    $bmp = New-BitmapIcona 256 $false
    $ms = New-Object IO.MemoryStream
    $bmp.Save($ms, [Drawing.Imaging.ImageFormat]::Png)
    $png = $ms.ToArray(); $ms.Dispose(); $bmp.Dispose()
    $fs = [IO.File]::Create($Script:FileIco)
    $bw = New-Object IO.BinaryWriter $fs
    $bw.Write([uint16]0); $bw.Write([uint16]1); $bw.Write([uint16]1)
    $bw.Write([byte]0); $bw.Write([byte]0); $bw.Write([byte]0); $bw.Write([byte]0)
    $bw.Write([uint16]1); $bw.Write([uint16]32); $bw.Write([uint32]$png.Length); $bw.Write([uint32]22)
    $bw.Write($png); $bw.Close(); $fs.Close()
}

function Set-CollegamentoDesktop {
    Save-FileIco
    $lnkPath = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Diario del giorno.lnk'
    $sh = New-Object -ComObject WScript.Shell
    try {
        $lnk = $sh.CreateShortcut($lnkPath)
        if ($Script:UsaExe) {
            # collegamento all'eseguibile: Windows offre "Aggiungi alla barra delle applicazioni"
            $lnk.TargetPath = $Script:ExePath; $lnk.Arguments = ''; $lnk.WindowStyle = 1
            $lnk.IconLocation = $Script:ExePath + ',0'
        } else {
            $lnk.TargetPath = Join-Path $env:SystemRoot 'System32\cmd.exe'
            $lnk.Arguments = '/c ""' + $Script:BatPath + '""'; $lnk.WindowStyle = 7
            $lnk.IconLocation = $Script:FileIco + ',0'
        }
        $lnk.WorkingDirectory = $Script:AppDir
        $lnk.Description = 'SAFETIA - Diario del giorno'
        $lnk.Save()
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($lnk)
    } finally { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sh) }
}

$Script:ChiaveRun = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Run'
function Set-AvvioWindows {
    param([bool]$attivo)
    $nome = 'SAFETIA Diario del giorno'
    try { if (Get-ItemProperty -Path $Script:ChiaveRun -Name 'SAFETIA Assistente attivita del giorno' -ErrorAction SilentlyContinue) { Remove-ItemProperty -Path $Script:ChiaveRun -Name 'SAFETIA Assistente attivita del giorno' } } catch { }
    if ($attivo) {
        $val = $(if ($Script:UsaExe) { '"' + $Script:ExePath + '" nascosto' } else { '"' + (Join-Path $env:SystemRoot 'System32\cmd.exe') + '" /c ""' + $Script:BatPath + '" nascosto"' })
        Set-ItemProperty -Path $Script:ChiaveRun -Name $nome -Value $val
    } elseif (Get-ItemProperty -Path $Script:ChiaveRun -Name $nome -ErrorAction SilentlyContinue) {
        Remove-ItemProperty -Path $Script:ChiaveRun -Name $nome
    }
}

function Move-InSuperati {
    param([string]$percorso)
    $sup = Join-Path $Script:AppDir 'Superati'
    if (-not (Test-Path -LiteralPath $sup)) { [void](New-Item -ItemType Directory -Path $sup -Force) }
    $nome = Split-Path -Leaf $percorso
    $dest = Join-Path $sup $nome
    if (Test-Path -LiteralPath $dest) { $dest = Join-Path $sup ([IO.Path]::GetFileNameWithoutExtension($nome) + ' (' + (Get-Date -Format 'yyyy-MM-dd_HH-mm-ss') + ')' + [IO.Path]::GetExtension($nome)) }
    Move-Item -LiteralPath $percorso -Destination $dest
    Write-Log ('Spostato in Superati: ' + $nome)
}

function Move-RevisioniSuperate {
    # Revisioni precedenti di questa app e file della vecchia SAFETIA TempiLavoro: spostati, mai cancellati (log esclusi)
    foreach ($f in (Get-ChildItem -LiteralPath $Script:AppDir -File)) {
        $sposta = $false
        if ($f.Name -match '^(Istruzioni )?SAFETIA (Assistente attivita|Diario) del giorno rev\.\d+ .*\.(ps1|txt)$' -and (Get-NumeroRevisione $f.Name) -lt [int]$Script:Revisione) { $sposta = $true }
        if (($f.Name -eq 'SAFETIA Assistente attivita del giorno.exe' -or $f.Name -eq 'Avvia SAFETIA Assistente attivita del giorno.bat') -and ((Test-Path -LiteralPath (Join-Path $Script:AppDir 'SAFETIA Diario del giorno.exe')) -or (Test-Path -LiteralPath $Script:BatPath))) { $sposta = $true }
        if ($f.Name -match '^(Istruzioni )?SAFETIA TempiLavoro rev\.\d+ .*\.(ps1|txt)$') { $sposta = $true }
        if ($f.Name -eq 'Avvia SAFETIA TempiLavoro.bat') { $sposta = $true }
        if ($sposta) { try { Move-InSuperati $f.FullName } catch { Write-Log ('Non spostato in Superati: ' + $f.Name + ' - ' + $_.Exception.Message) } }
    }
    foreach ($nl in @('SAFETIA TempiLavoro.lnk', 'Assistente attività del giorno.lnk')) {
        $vecchioLnk = Join-Path ([Environment]::GetFolderPath('Desktop')) $nl
        if (Test-Path -LiteralPath $vecchioLnk) { try { Move-InSuperati $vecchioLnk } catch { } }
    }
    try { if (Get-ItemProperty -Path $Script:ChiaveRun -Name 'SAFETIA TempiLavoro' -ErrorAction SilentlyContinue) { Remove-ItemProperty -Path $Script:ChiaveRun -Name 'SAFETIA TempiLavoro' } } catch { }
    try {
        foreach ($p in (Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue)) {
            if ($p.CommandLine -like '*SAFETIA TempiLavoro rev.*') { Stop-Process -Id $p.ProcessId -Force; Write-Log ('Chiusa la vecchia SAFETIA TempiLavoro (processo ' + $p.ProcessId + ')') }
        }
    } catch { }
}

function Start-NuovaIstanza {
    param([string]$modo)
    if ($Script:UsaExe) { Start-Process -FilePath $Script:ExePath -ArgumentList $modo }
    else { Start-Process -FilePath (Join-Path $env:SystemRoot 'System32\cmd.exe') -ArgumentList ('/c ""' + $Script:BatPath + '" ' + $modo + '"') -WindowStyle Hidden }
}

function Get-RevisioneMassimaSuDisco {
    $max = [int]$Script:Revisione
    foreach ($f in (Get-ChildItem -LiteralPath $Script:AppDir -Filter 'SAFETIA Diario del giorno rev.*.ps1' -File)) {
        $n = Get-NumeroRevisione $f.Name; if ($n -gt $max) { $max = $n }
    }
    return $max
}

function Get-EmailOperatore {
    $f = Join-Path $env:LOCALAPPDATA 'SAFETIA\eplan_operatore.txt'
    if (Test-Path -LiteralPath $f) { $t = ([IO.File]::ReadAllText($f)).Trim(); if ($t) { return $t } }
    return ''
}

function Read-ConfigEplan {
    $cfg = Join-Path $Script:AppDir 'eplan_config.txt'
    $c = @{ ApiKeyPath = ''; ScriptPath = '' }
    if (Test-Path -LiteralPath $cfg) { foreach ($r in [IO.File]::ReadAllLines($cfg)) { if ($r -match '^\s*(ApiKeyPath|ScriptPath)\s*=\s*"(.*)"\s*$') { $c[$Matches[1]] = $Matches[2] } } }
    if (-not $c.ApiKeyPath) { $c.ApiKeyPath = $Script:ApiKeyPredefinita }
    if (-not $c.ScriptPath) { $c.ScriptPath = $Script:ScriptVerificaEplan }
    return $c
}

function Save-ConfigEplan {
    param($c)
    [IO.File]::WriteAllText((Join-Path $Script:AppDir 'eplan_config.txt'), ('ApiKeyPath="' + $c.ApiKeyPath + '"' + [Environment]::NewLine + 'ScriptPath="' + $c.ScriptPath + '"'), $Script:Utf8Bom)
}

function Invoke-VerificaOperatore {
    # Verifica operatore Eduplanweb con lo script condiviso Safetia; se i file non si trovano, il programma parte comunque
    param([string]$modo)
    for ($tentativo = 1; $tentativo -le 2; $tentativo++) {
        $c = Read-ConfigEplan
        $mancano = New-Object System.Collections.Generic.List[string]
        if (-not (Test-Path -LiteralPath $c.ScriptPath)) { $mancano.Add('Script di verifica: ' + $c.ScriptPath) }
        if (-not (Test-Path -LiteralPath $c.ApiKeyPath)) { $mancano.Add('Chiave API Eduplanweb: ' + $c.ApiKeyPath) }
        if ($mancano.Count -eq 0) {
            Save-ConfigEplan $c
            . $c.ScriptPath
            if (-not (Test-OperatoreEplanweb -FileApiKey $c.ApiKeyPath -NomeApp 'Assistente attivita del giorno')) { exit 1 }
            return
        }
        Write-Log ('Verifica operatore Eduplanweb non eseguita, non trovati: ' + ($mancano -join ' | '))
        if ($modo -eq 'nascosto') { return }
        $oggi = (Get-Date).ToString('yyyy-MM-dd')
        if ($tentativo -eq 1 -and $Script:Imp.UltimoAvvisoEplan -eq $oggi) { return }
        $msg = "Verifica operatore Eduplanweb non eseguita.`n`nNon trovati su questo PC:`n- " + ($mancano -join "`n- ") +
            "`n`nCausa probabile: la cartella Z_AI_AMMINISTRAZ\EDUPLANWEB non è sincronizzata in Dropbox su questo PC.`nIl programma parte comunque. Questo avviso compare al massimo una volta al giorno.`n`nIndicare ora dove si trovano i file?"
        $ris = [Windows.Forms.MessageBox]::Show($msg, $Script:AppNome, 'YesNo', 'Warning', 'Button2')
        $Script:Imp.UltimoAvvisoEplan = $oggi; Save-Impostazioni
        if ($ris -ne 'Yes') { return }
        if (-not (Test-Path -LiteralPath $c.ScriptPath)) {
            $d = New-Object Windows.Forms.OpenFileDialog; $d.Title = 'Seleziona lo script di verifica (eplan_verifica_operatore.ps1)'; $d.Filter = 'Script PowerShell (*.ps1)|*.ps1'
            if ($d.ShowDialog() -eq 'OK') { $c.ScriptPath = $d.FileName } else { return }
        }
        if (-not (Test-Path -LiteralPath $c.ApiKeyPath)) {
            $p = Select-FileApiKey; if ($p) { $c.ApiKeyPath = $p } else { return }
        }
        Save-ConfigEplan $c
    }
}

function Get-PercorsoApiKey {
    $cfg = Join-Path $Script:AppDir 'eplan_config.txt'
    $p = $null
    if (Test-Path -LiteralPath $cfg) { foreach ($r in [IO.File]::ReadAllLines($cfg)) { if ($r -match '^\s*ApiKeyPath\s*=\s*"(.*)"\s*$') { $p = $Matches[1] } } }
    if (-not $p) { $p = $Script:ApiKeyPredefinita }
    if (-not (Test-Path -LiteralPath $p)) {
        Show-Info "File della chiave API Eduplanweb non trovato:`n$p`n`nSelezionarlo nella finestra successiva."
        $p = Select-FileApiKey
        if (-not $p) { return $null }
    }
    [IO.File]::WriteAllText($cfg, 'ApiKeyPath="' + $p + '"', $Script:Utf8Bom)
    return $p
}

function Select-FileApiKey {
    $dlg = New-Object Windows.Forms.OpenFileDialog
    $dlg.Title = 'Seleziona il file della chiave API Eduplanweb (EPLAN apikey.txt)'
    $dlg.Filter = 'File di testo (*.txt)|*.txt|Tutti i file (*.*)|*.*'
    if ($dlg.ShowDialog() -eq 'OK') { return $dlg.FileName }
    return $null
}


# ---------------------------------------------------------------------
# Tabelle con caselle filtro sotto l'intestazione, elenco valori, trascinamento a manina
# ---------------------------------------------------------------------
function Format-ValoreCella {
    param($v, [string]$fmt)
    if ($null -eq $v -or $v -is [DBNull]) { return '' }
    if ($v -is [Drawing.Image]) { return '' }
    if ($v -is [datetime]) { if ($fmt) { return $v.ToString($fmt, $Script:CultIt) } else { return $v.ToString('dd/MM/yyyy', $Script:CultIt) } }
    if ($v -is [double]) { return $v.ToString('#,##0.##', $Script:CultIt) }
    if ($v -is [int]) { return $v.ToString('#,##0', $Script:CultIt) }
    return [string]$v
}

function New-GrigliaFiltrata {
    param([string]$nome, [string[]]$numeriche, [hashtable]$formati, [string[]]$nascoste, [string[]]$colonneLarghe, [string[]]$modificabili)
    $dgv = New-Object Windows.Forms.DataGridView
    $dgv.Dock = 'Fill'
    $dgv.ReadOnly = ($modificabili.Count -eq 0)
    $dgv.EditMode = 'EditOnKeystrokeOrF2'
    $dgv.AllowUserToAddRows = $false
    $dgv.AllowUserToDeleteRows = $false
    $dgv.AllowUserToResizeRows = $false
    $dgv.SelectionMode = 'FullRowSelect'
    $dgv.MultiSelect = $true
    $dgv.RowHeadersVisible = $false
    $dgv.BackgroundColor = [Drawing.Color]::White
    $dgv.BorderStyle = 'None'
    $dgv.EnableHeadersVisualStyles = $false
    $dgv.ColumnHeadersDefaultCellStyle.BackColor = $Script:Grigio
    $dgv.ColumnHeadersDefaultCellStyle.ForeColor = [Drawing.Color]::White
    $dgv.ColumnHeadersDefaultCellStyle.Font = New-Object Drawing.Font($Script:NomeFont, 9, [Drawing.FontStyle]::Bold)
    $dgv.ColumnHeadersDefaultCellStyle.Alignment = 'TopCenter'
    $dgv.ColumnHeadersDefaultCellStyle.Padding = New-Object Windows.Forms.Padding(0, 3, 0, 0)
    $dgv.ColumnHeadersHeightSizeMode = 'DisableResizing'
    # intestazione su due righe di testo più la casella del filtro, in pixel reali (testo non più tagliato)
    $dgv.ColumnHeadersHeight = [int](60 * $Script:ScalaDpi)
    $dgv.ColumnHeadersDefaultCellStyle.WrapMode = 'True'
    $dgv.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(246, 246, 246)
    $dgv.DefaultCellStyle.SelectionBackColor = [Drawing.Color]::FromArgb(255, 200, 175)
    $dgv.DefaultCellStyle.SelectionForeColor = [Drawing.Color]::Black
    $dgv.AutoSizeRowsMode = 'None'; $dgv.RowTemplate.Height = [int](26 * $Script:ScalaDpi)
    $dgv.AutoGenerateColumns = $true
    $pr = $dgv.GetType().GetProperty('DoubleBuffered', [Reflection.BindingFlags]'NonPublic,Instance')
    $pr.SetValue($dgv, $true, $null)

    $ctx = @{ Nome = $nome; Dgv = $dgv; Sorgente = $null; Filtrata = $null; Filtri = @{}; Numeriche = $numeriche;
              Formati = $formati; Nascoste = $nascoste; ColonneLarghe = $colonneLarghe; Modificabili = $modificabili; Tab = $null; Pesi = $null; AzzeraOrdine = $false; Intestazioni = $null; SenzaTrascina = $false }
    $dgv.Tag = $ctx

    $dgv.Add_DataBindingComplete({ param($s, $e) Invoke-Sicuro { Set-ColonneGriglia $s.Tag } 'Impaginazione tabella' })
    $dgv.Add_ColumnWidthChanged({ param($s, $e) Set-PosizioneFiltri $s.Tag })
    $dgv.Add_Scroll({ param($s, $e) Set-PosizioneFiltri $s.Tag })
    $dgv.Add_Resize({ param($s, $e) Set-PosizioneFiltri $s.Tag })
    $dgv.Add_KeyDown({ param($s, $e) $Script:UltimaInterazione = Get-Date })
    $dgv.Add_CellDoubleClick({ param($s, $e) if ($e.RowIndex -ge 0 -and $e.ColumnIndex -ge 0 -and -not $s.Columns[$e.ColumnIndex].ReadOnly) { [void]$s.BeginEdit($true) } })

    # Trascinamento con la manina al posto delle barre di scorrimento
    $dgv.Add_MouseDown({
        param($s, $e)
        $Script:UltimaInterazione = Get-Date
        if ($e.Button -ne 'Left') { return }
        $hit = $s.HitTest($e.X, $e.Y)
        if ($hit.Type -ne 'Cell' -or $s.IsCurrentCellInEditMode) { return }
        foreach ($cx in @($Script:CtxRep)) { if ($cx -and $cx.Dgv -eq $s -and $cx.SenzaTrascina) { return } }
        $Script:Trascina = @{ Dgv = $s; X = $e.X; Y = $e.Y; Riga = [Math]::Max(0, $s.FirstDisplayedScrollingRowIndex); H = $s.HorizontalScrollingOffset; Attivo = $false }
        $s.Cursor = [Windows.Forms.Cursors]::Hand
    })
    $dgv.Add_MouseMove({
        param($s, $e)
        $t = $Script:Trascina
        if ($null -eq $t -or $t.Dgv -ne $s -or $e.Button -ne 'Left') { return }
        $dx = $e.X - $t.X; $dy = $e.Y - $t.Y
        if (-not $t.Attivo -and ([Math]::Abs($dx) -gt 8 -or [Math]::Abs($dy) -gt 8)) { $t.Attivo = $true }
        if (-not $t.Attivo) { return }
        try {
            if ($s.RowCount -gt 0) {
                $h = [Math]::Max(1, $s.RowTemplate.Height)
                $nuova = $t.Riga - [int]($dy / $h)
                if ($nuova -lt 0) { $nuova = 0 }
                if ($nuova -gt $s.RowCount - 1) { $nuova = $s.RowCount - 1 }
                $s.FirstDisplayedScrollingRowIndex = $nuova
            }
            $o = $t.H - $dx; if ($o -lt 0) { $o = 0 }
            $s.HorizontalScrollingOffset = $o
        } catch { }
    })
    $dgv.Add_MouseUp({ param($s, $e) if ($Script:Trascina -and $Script:Trascina.Attivo) { $Script:TrascinoFatto = $true }; $Script:Trascina = $null; $s.Cursor = [Windows.Forms.Cursors]::Default })
    return $ctx
}

function Set-ColonneGriglia {
    param($ctx)
    $dgv = $ctx.Dgv
    $tab = $dgv.DataSource
    foreach ($col in $dgv.Columns) {
        $n = $col.Name
        $col.SortMode = 'Automatic'
        if ($ctx.Nascoste -contains $n) { $col.Visible = $false; continue }
        $col.DefaultCellStyle.FormatProvider = $Script:CultIt
        if ($ctx.Formati.ContainsKey($n)) { $col.DefaultCellStyle.Format = $ctx.Formati[$n] }
        if ($ctx.Numeriche -contains $n) {
            $col.DefaultCellStyle.Alignment = 'MiddleRight'
            # 2 decimali solo se presenti, altrimenti nessuno
            $conDecimali = $false
            if ($tab -and $tab.Columns[$n].DataType -eq [double]) {
                foreach ($r in $tab.Rows) { $v = $r[$n]; if ($v -isnot [DBNull] -and [Math]::Round([double]$v, 2) -ne [Math]::Floor([double]$v)) { $conDecimali = $true; break } }
            }
            $col.DefaultCellStyle.Format = $(if ($conDecimali) { '#,##0.00' } else { '#,##0' })
            $col.DefaultCellStyle.FormatProvider = $Script:CultIt
        }
        $col.ReadOnly = -not ($ctx.Modificabili -contains $n)
        if ($col -is [Windows.Forms.DataGridViewImageColumn]) { $col.ImageLayout = 'Zoom'; $col.DefaultCellStyle.NullValue = $null; $col.SortMode = 'NotSortable' }
        if ($ctx.Pesi -and $ctx.Pesi.ContainsKey($n)) {
            $col.AutoSizeMode = 'Fill'; $col.FillWeight = [single]$ctx.Pesi[$n]; $col.MinimumWidth = 28
            $col.DefaultCellStyle.WrapMode = 'False'
        }
        elseif ($ctx.ColonneLarghe -contains $n) {
            $col.AutoSizeMode = 'None'
            $col.DefaultCellStyle.WrapMode = 'True'
            $col.Width = $(if ($n -eq 'Rilevato dal PC') { 300 } else { 360 })
        } else {
            $col.AutoSizeMode = 'DisplayedCells'
            $col.MinimumWidth = 70
        }
        if ($n -eq 'Scegli') { $col.SortMode = 'NotSortable'; $col.HeaderText = 'Scegli' }
        if ($ctx.Intestazioni -and $ctx.Intestazioni.ContainsKey($n)) { $col.HeaderText = $ctx.Intestazioni[$n] }
        if (-not $ctx.Filtri.ContainsKey($n) -and $col -isnot [Windows.Forms.DataGridViewImageColumn] -and $n -ne 'Icona' -and $n -ne 'Scegli') {
            $tb = New-Object Windows.Forms.TextBox
            $tb.BorderStyle = 'FixedSingle'
            $tb.Font = New-Object Drawing.Font($Script:NomeFont, 8.5)
            $tb.Tag = @{ Ctx = $ctx; Col = $n }
            $tt = New-Object Windows.Forms.ToolTip
            $tt.SetToolTip($tb, "Filtro: scrivere testo oppure 'sotto i 100', 'sopra 30', 'da 50 a 100', 'fino a 250000', 'almeno 3', '>=10'.`nDoppio clic o tasto destro: elenco valori come in Excel.")
            $tb.Add_TextChanged({ param($s, $e) $Script:CtxDaFiltrare = $s.Tag.Ctx; $Script:TimerFiltro.Stop(); $Script:TimerFiltro.Start() })
            $tb.Add_DoubleClick({ param($s, $e) Invoke-Sicuro { Show-ElencoValori $s } 'Elenco valori filtro' })
            $tb.Add_MouseUp({ param($s, $e) if ($e.Button -eq 'Right') { Invoke-Sicuro { Show-ElencoValori $s } 'Elenco valori filtro' } })
            $dgv.Controls.Add($tb)
            $ctx.Filtri[$n] = $tb
        }
    }
    Set-PosizioneFiltri $ctx
}

function Set-PosizioneFiltri {
    param($ctx)
    $dgv = $ctx.Dgv
    foreach ($n in @($ctx.Filtri.Keys)) {
        $tb = $ctx.Filtri[$n]
        $col = $null
        if ($dgv.Columns.Contains($n)) { $col = $dgv.Columns[$n] }
        if ($null -eq $col -or -not $col.Visible) { $tb.Visible = $false; continue }
        $rect = $dgv.GetColumnDisplayRectangle($col.Index, $false)
        if ($rect.Width -le 6) { $tb.Visible = $false; continue }
        $hf = [int](21 * $Script:ScalaDpi)
        $tb.SetBounds($rect.X + 2, ($dgv.ColumnHeadersHeight - $hf - 3), $rect.Width - 4, $hf)
        $tb.Visible = $true
        $tb.BringToFront()
    }
}

function Update-Filtri {
    param($ctx)
    if ($null -eq $ctx -or $null -eq $ctx.Sorgente) { return }
    $dgv = $ctx.Dgv
    $cond = New-Object System.Collections.ArrayList
    foreach ($n in @($ctx.Filtri.Keys)) {
        $c = Get-CondizioneFiltro $ctx.Filtri[$n].Text
        if ($c) { [void]$cond.Add(@{ Col = $n; Cond = $c; Num = ($ctx.Numeriche -contains $n); Fmt = $ctx.Formati[$n] }) }
    }
    if ($cond.Count -eq 0) { $dst = $ctx.Sorgente } else { $dst = $ctx.Sorgente.Clone() }
    if ($cond.Count -gt 0) { foreach ($r in $ctx.Sorgente.Rows) {
        $ok = $true
        foreach ($f in $cond) {
            $v = $r[$f.Col]
            $num = $null
            if ($f.Num -and $v -isnot [DBNull]) { $num = [double]$v }
            if (-not (Test-Filtro (Format-ValoreCella $v $f.Fmt) $num $f.Cond)) { $ok = $false; break }
        }
        if ($ok) { [void]$dst.ImportRow($r) }
    } }
    # mantiene ordinamento e posizione di scorrimento
    $prima = $dgv.FirstDisplayedScrollingRowIndex
    $ordCol = $null; $ordDir = $null
    if ($dgv.SortedColumn -and -not $ctx.AzzeraOrdine) { $ordCol = $dgv.SortedColumn.Name; $ordDir = $dgv.SortOrder }
    $ctx.Filtrata = $dst
    $dgv.SuspendLayout()
    $dgv.DataSource = $dst
    $dgv.ResumeLayout()
    if ($ordCol -and $dgv.Columns.Contains($ordCol)) {
        $dir = $(if ($ordDir -eq 'Descending') { [ComponentModel.ListSortDirection]::Descending } else { [ComponentModel.ListSortDirection]::Ascending })
        $dgv.Sort($dgv.Columns[$ordCol], $dir)
    }
    if ($prima -ge 0 -and $prima -lt $dgv.RowCount) { try { $dgv.FirstDisplayedScrollingRowIndex = $prima } catch { } }
    if ($ctx.AzzeraOrdine) { $ctx.AzzeraOrdine = $false }
    if ($ctx.Tab) { $ctx.Tab.Text = $ctx.Nome + ' (' + $dst.Rows.Count.ToString('#,##0', $Script:CultIt) + ')' }
}

function Show-ElencoValori {
    # Finestra elenco valori come il filtro di Excel: clic fuori dalla finestra = conferma
    param($tb)
    $ctx = $tb.Tag.Ctx; $col = $tb.Tag.Col
    if ($null -eq $ctx.Sorgente) { return }
    $valori = New-Object System.Collections.Generic.SortedSet[string]
    foreach ($r in $ctx.Sorgente.Rows) { [void]$valori.Add((Format-ValoreCella $r[$col] $ctx.Formati[$col])) }
    $selez = @{}
    $tutti = $true
    if ($tb.Text.StartsWith('=')) { $tutti = $false; foreach ($v in $tb.Text.Substring(1).Split('|')) { $selez[$v.Trim().ToLower()] = 1 } }

    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.FormBorderStyle = 'FixedToolWindow'
    $f.Text = 'Filtro: ' + $col
    $f.StartPosition = 'Manual'
    $f.ShowInTaskbar = $false
    $f.Size = New-Object Drawing.Size(280, 340)
    $pt = $tb.PointToScreen((New-Object Drawing.Point(0, $tb.Height)))
    $f.Location = $pt
    $clb = New-Object Windows.Forms.CheckedListBox
    $clb.Dock = 'Fill'; $clb.CheckOnClick = $true; $clb.IntegralHeight = $false
    [void]$clb.Items.Add('(Seleziona tutto)', $tutti)
    foreach ($v in $valori) {
        $vis = $(if ($v -eq '') { '(vuoto)' } else { $v })
        [void]$clb.Items.Add($vis, ($tutti -or $selez.ContainsKey($vis.ToLower())))
    }
    $clb.Tag = @{ Blocco = $false }
    $clb.Add_ItemCheck({
        param($s, $e)
        if ($s.Tag.Blocco -or $e.Index -ne 0) { return }
        $s.Tag.Blocco = $true
        for ($i = 1; $i -lt $s.Items.Count; $i++) { $s.SetItemChecked($i, ($e.NewValue -eq 'Checked')) }
        $s.Tag.Blocco = $false
    })
    $lbl = New-Object Windows.Forms.Label
    $lbl.Dock = 'Bottom'; $lbl.Height = 20; $lbl.Text = 'Clic fuori dalla finestra = conferma'
    $lbl.ForeColor = $Script:Grigio
    $f.Controls.Add($clb); $f.Controls.Add($lbl)
    $f.Tag = @{ Tb = $tb; Clb = $clb; Chiuso = $false }
    $f.Add_Deactivate({
        param($s, $e)
        if ($s.Tag.Chiuso) { return }
        $s.Tag.Chiuso = $true
        $clb2 = $s.Tag.Clb
        $scelti = New-Object System.Collections.Generic.List[string]
        for ($i = 1; $i -lt $clb2.Items.Count; $i++) {
            if ($clb2.GetItemChecked($i)) { $scelti.Add([string]$clb2.Items[$i]) }
        }
        $tot = $clb2.Items.Count - 1
        if ($scelti.Count -eq 0 -or $scelti.Count -eq $tot) { $s.Tag.Tb.Text = '' }
        elseif ($scelti.Count -eq 1) { $s.Tag.Tb.Text = '=' + $scelti[0] + '|' }
        else { $s.Tag.Tb.Text = '=' + ($scelti -join '|') }
        $s.Close()
    })
    $f.Show($Script:Form)
}

$Script:CacheIcone = @{}
function Get-ImmagineIcona {
    # Disegna l'icona (emoji) come immagine: nei tasti di Windows le emoji scritte come testo non si vedono
    param([string]$icona, [int]$lato = 22, $colore = $null)
    if (-not $icona) { return $null }
    if ($null -eq $colore) { $colore = $Script:Grigio }
    $lato = [int][Math]::Round($lato * $Script:ScalaDpi)
    $k = $icona + '|' + $lato + '|' + $colore.ToArgb()
    if ($Script:CacheIcone.ContainsKey($k)) { return $Script:CacheIcone[$k] }
    $bmp = New-Object Drawing.Bitmap $lato, $lato
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $font = New-Object Drawing.Font('Segoe UI Emoji', [single]($lato * 0.62), [Drawing.FontStyle]::Regular, [Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $br = New-Object Drawing.SolidBrush $colore
    $g.DrawString($icona, $font, $br, (New-Object Drawing.RectangleF(0, 0, $lato, $lato)), $sf)
    $br.Dispose(); $font.Dispose(); $g.Dispose()
    $Script:CacheIcone[$k] = $bmp
    return $bmp
}

function Set-CellaImmagine {
    # Scrive un'immagine in una colonna Image della tabella togliendo l'involucro di PowerShell
    # (senza questo la tabella rifiuta il valore: "Impossibile archiviare System.Drawing.Bitmap nella colonna")
    param($riga, [string]$colonna, $immagine)
    if ($null -eq $immagine) { return }
    $base = $immagine.psobject.BaseObject
    $riga[$colonna] = [System.Drawing.Image]$base
}

function Get-ImmagineForma {
    # Simboli disegnati: 'play' (triangolo), 'stop' (quadrato), 'spegni' (cerchio con linea)
    param([string]$forma, [int]$lato = 22, $colore = $null)
    if ($null -eq $colore) { $colore = [Drawing.Color]::White }
    $lato = [int][Math]::Round($lato * $Script:ScalaDpi)
    $k = 'F' + $forma + '|' + $lato + '|' + $colore.ToArgb()
    if ($Script:CacheIcone.ContainsKey($k)) { return $Script:CacheIcone[$k] }
    $bmp = New-Object Drawing.Bitmap $lato, $lato
    $g = [Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'
    $br = New-Object Drawing.SolidBrush $colore
    $m = [single]($lato * 0.18)
    switch ($forma) {
        'play' { $pts = [Drawing.PointF[]]@((New-Object Drawing.PointF(($m + 1), $m)), (New-Object Drawing.PointF(($lato - $m), ($lato / 2))), (New-Object Drawing.PointF(($m + 1), ($lato - $m)))); $g.FillPolygon($br, $pts) }
        'stop' { $g.FillRectangle($br, $m, $m, ($lato - 2 * $m), ($lato - 2 * $m)) }
        'spegni' {
            $pen = New-Object Drawing.Pen $colore, ([single]([Math]::Max(2, $lato * 0.11))); $pen.StartCap = 'Round'; $pen.EndCap = 'Round'
            $g.DrawArc($pen, $m, ($m + 1), ($lato - 2 * $m), ($lato - 2 * $m), -60, 300)
            $g.DrawLine($pen, ($lato / 2), ($m - 1), ($lato / 2), ($lato / 2)); $pen.Dispose()
        }
    }
    $br.Dispose(); $g.Dispose()
    $Script:CacheIcone[$k] = $bmp
    return $bmp
}

function Get-ImmagineLettera {
    # Quadrato colorato con la lettera di priorità
    param([string]$lettera, [int]$lato = 22)
    $lato = [int][Math]::Round($lato * $Script:ScalaDpi)
    $k = 'L' + $lettera + '|' + $lato
    if ($Script:CacheIcone.ContainsKey($k)) { return $Script:CacheIcone[$k] }
    $bmp = New-Object Drawing.Bitmap $lato, $lato
    $g = [Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $fondo = $(if ($Script:ColoriPriorita -and $Script:ColoriPriorita.ContainsKey($lettera)) { $Script:ColoriPriorita[$lettera] } else { [Drawing.Color]::Silver })
    $b1 = New-Object Drawing.SolidBrush $fondo; $g.FillRectangle($b1, 0, 0, $lato, $lato)
    $font = New-Object Drawing.Font($Script:NomeFont, [single]($lato * 0.6), [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Pixel)
    $sf = New-Object Drawing.StringFormat; $sf.Alignment = 'Center'; $sf.LineAlignment = 'Center'
    $b2 = New-Object Drawing.SolidBrush $(if ($lettera -eq 'C') { [Drawing.Color]::Black } else { [Drawing.Color]::White })
    $g.DrawString($lettera, $font, $b2, (New-Object Drawing.RectangleF(0, 0, $lato, $lato)), $sf)
    $b1.Dispose(); $b2.Dispose(); $font.Dispose(); $g.Dispose()
    $Script:CacheIcone[$k] = $bmp
    return $bmp
}

function Get-ColoreIcona {
    # Icone colorate: colore del gruppo del tipo di attività, altrimenti arancione Safetia
    param([string]$icona)
    if (-not $Script:ColoriIcone) {
        $Script:ColoriIcone = @{}
        $cg = @{ 'Tecnico e commesse' = [Drawing.Color]::FromArgb(0, 112, 192); 'Formazione' = [Drawing.Color]::FromArgb(0, 140, 60); 'Comunicazione' = [Drawing.Color]::FromArgb(112, 48, 160); 'Altro' = [Drawing.Color]::FromArgb(150, 110, 0) }
        foreach ($c in $Script:Categorie) { if (-not $Script:ColoriIcone.ContainsKey($c.Icona)) { $Script:ColoriIcone[$c.Icona] = $cg[$c.Gruppo] } }
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x1F5D1)] = [Drawing.Color]::FromArgb(192, 0, 0)
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x2795)] = [Drawing.Color]::FromArgb(0, 140, 60)
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x2714)] = [Drawing.Color]::FromArgb(0, 140, 60)
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x1F4BE)] = [Drawing.Color]::FromArgb(0, 112, 192)
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x1F4CA)] = [Drawing.Color]::FromArgb(0, 140, 60)
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x23F9)] = [Drawing.Color]::FromArgb(192, 0, 0)
        $Script:ColoriIcone[[char]::ConvertFromUtf32(0x25B6)] = [Drawing.Color]::FromArgb(0, 140, 60)
    }
    if ($Script:ColoriIcone.ContainsKey($icona)) { return $Script:ColoriIcone[$icona] }
    return $Script:Arancio
}

function Set-LarghezzaTasto {
    # Larghezza calcolata sul testo: il testo dei tasti non viene mai tagliato.
    # Prima della visualizzazione la misura è in unità a 96 dpi (la finestra poi la adatta allo zoom di Windows);
    # su una finestra già visualizzata è in pixel reali.
    param($b, [int]$immagine = 0)
    $fm = $b.FindForm()
    $sc = $(if ($fm -and $fm.Created) { 1.0 } else { $Script:ScalaDpi })
    $wt = [Windows.Forms.TextRenderer]::MeasureText([string]$b.Text, $b.Font).Width / $sc
    $ht = [Windows.Forms.TextRenderer]::MeasureText('Ag', $b.Font).Height / $sc
    $k = $(if ($sc -eq 1.0) { $Script:ScalaDpi } else { 1.0 })
    $w = $wt + $(if ($immagine) { ($immagine + 10) * $k } else { 0 }) + 20 * $k
    $h = [Math]::Max(26 * $k, $ht + 10 * $k)
    $b.AutoSize = $false
    $b.Size = New-Object Drawing.Size([int][Math]::Max(48 * $k, $w), [int]$h)
}

function Split-IconaTesto {
    # "<emoji>  Testo" -> @(emoji, testo); senza emoji -> @('', testo)
    param([string]$t)
    if ($t -and $t.Length -ge 3) {
        $i = $t.IndexOf('  ')
        if ($i -ge 1 -and $i -le 2 -and [int][char]$t[0] -ge 0x2190) { return @($t.Substring(0, $i), $t.Substring($i + 2)) }
    }
    return @('', $t)
}

function New-Pulsante {
    param([string]$testo, [bool]$arancio = $false)
    $b = New-Object Windows.Forms.Button
    $parti = Split-IconaTesto $testo
    $b.Text = $parti[1]
    $b.AutoSize = $true; $b.AutoSizeMode = 'GrowAndShrink'; $b.MinimumSize = New-Object Drawing.Size(0, 30); $b.AutoEllipsis = $false
    $b.FlatStyle = 'Flat'
    $b.Margin = New-Object Windows.Forms.Padding(3, 3, 3, 3)
    if ($arancio) { $b.BackColor = $Script:Arancio; $b.ForeColor = [Drawing.Color]::White; $b.FlatAppearance.BorderColor = $Script:Arancio; $b.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold) }
    else { $b.BackColor = [Drawing.Color]::White; $b.ForeColor = $Script:Grigio; $b.FlatAppearance.BorderColor = [Drawing.Color]::Silver; $b.Font = New-Object Drawing.Font($Script:NomeFont, 10) }
    if ($parti[0]) {
        $b.Image = Get-ImmagineIcona $parti[0] 22 $(if ($arancio) { [Drawing.Color]::White } else { Get-ColoreIcona $parti[0] })
        $b.ImageAlign = 'MiddleLeft'; $b.TextImageRelation = 'ImageBeforeText'; $b.Padding = New-Object Windows.Forms.Padding(4, 2, 6, 2)
    }
    Set-LarghezzaTasto $b $(if ($parti[0]) { 22 } else { 0 })
    return $b
}



# =====================================================================
# RILEVAZIONE (ogni 5 secondi) E PAUSE
# =====================================================================
$Script:CacheProcessi = @{}
function Get-NomeProcesso {
    param([uint32]$procId)
    if ($procId -eq 0) { return '' }
    if ($Script:CacheProcessi.ContainsKey($procId)) { return $Script:CacheProcessi[$procId] }
    $n = ''
    try { $n = (Get-Process -Id $procId -ErrorAction Stop).ProcessName } catch { $n = '' }
    if ($Script:CacheProcessi.Count -gt 500) { $Script:CacheProcessi.Clear() }
    $Script:CacheProcessi[$procId] = $n
    return $n
}

function Close-Giorno {
    # Mezzanotte: chiude il giorno e ne apre uno nuovo
    try { $Script:SegCorrente = $null; Save-Segmenti } catch { Write-Log ('Chiusura giorno: ' + $_.Exception.Message) }
    $Script:GiornoOggi = (Get-Date).Date
    $Script:Segmenti = Read-Tabella (Join-Path (Get-CartellaGiorno $Script:GiornoOggi) 'segmenti.csv') $Script:ColSeg @('Inizio', 'Fine')
    $Script:InattivoDa = $null
}

function Invoke-Campione {
    $ora = Get-Date
    $ora = $ora.AddMilliseconds(-$ora.Millisecond)
    if ($ora.Date -ne $Script:GiornoOggi) { Close-Giorno }
    $soglia = [double]$Script:Imp.SogliaMin * 60
    $idle = [StlWin2]::IdleMs() / 1000.0
    # salto tra due campioni (PC sospeso o in ibernazione): il tempo mancante è assenza
    if ($Script:UltimoCampione -and ($ora - $Script:UltimoCampione).TotalSeconds -gt 60) {
        $Script:SegCorrente = $null
        if (-not $Script:InattivoDa) { $Script:InattivoDa = $Script:UltimoCampione }
    }
    $Script:UltimoCampione = $ora
    if (-not $Script:Monitoraggio) { return }

    $procId = [uint32]0; $hwnd = [long]0
    $titolo = [StlWin2]::TitoloAttivo([ref]$procId, [ref]$hwnd)
    if ($titolo.Length -gt 250) { $titolo = $titolo.Substring(0, 250) }
    $app = Get-NomeProcesso $procId
    if ($app -eq 'powershell' -and ($titolo -like '*Assistente attivit*' -or $titolo -like '*Diario del giorno*' -or $titolo -eq '')) { $app = 'Assistente' }
    $bloccato = @('LockApp', 'LogonUI') -contains $app

    if ($Script:PaletteTipo) {
        $Script:InattivoDa = $null
    } elseif ($idle -ge $soglia -or $bloccato) {
        if (-not $Script:InattivoDa) { $Script:InattivoDa = $ora.AddSeconds(-$idle) }
    } elseif ($Script:InattivoDa) {
        $fineP = $ora.AddSeconds(-$idle)
        $durP = ($fineP - $Script:InattivoDa).TotalSeconds
        if ($durP -ge $soglia -and $durP -le 4 * 3600 -and $Script:InattivoDa.Date -eq $ora.Date) {
            Add-PausaInCoda $Script:InattivoDa $fineP
        }
        $Script:InattivoDa = $null
    }

    $sc = $Script:SegCorrente
    $cor = $null
    if ($sc) { $cor = @{ Inizio = $sc.Inizio; Fine = $sc.Fine; App = $sc.App; Titolo = $sc.Titolo; Pratica = '' } }
    $inatt = $(if ($bloccato) { $soglia } else { $idle })
    $es = Step-Rilevazione $cor @{ Ora = $ora; App = $app; Titolo = $titolo; Pratica = ''; InattivoSec = $inatt } $soglia
    switch ($es.Azione) {
        'estendi' {
            $sc.Fine = $es.Fine
            if (-not $sc.Cliente -and ($sc.Fine - $sc.Inizio).TotalSeconds -ge 15 -and $sc.Titolo -and @('Assistente', 'LockApp', 'LogonUI', 'explorer', 'WINWORD', 'EXCEL', 'POWERPNT', '') -notcontains $sc.App) {
                $ch = $sc.App + '|' + $sc.Titolo
                if ($Script:ClientiSchermo.ContainsKey($ch)) { $sc.Cliente = $Script:ClientiSchermo[$ch] }
                elseif (-not $Script:UltimoOcr -or ((Get-Date) - $Script:UltimoOcr).TotalSeconds -ge 60) {
                    try { Request-OcrSchermo $ch $hwnd; $Script:UltimoOcr = Get-Date } catch { Write-Log ('Lettura schermo: ' + $_.Exception.Message) }
                }
            }
        }
        'chiudi'  { $sc.Fine = $es.Fine; $Script:SegCorrente = $null }
        'nuovo'   {
            $perc = ''; $cli = ''
            $chiave = $app + '|' + $titolo
            # documento letto una sola volta per finestra (le letture da Word/Excel sono lente)
            if ($Script:DocLetti.ContainsKey($chiave)) { $perc = $Script:DocLetti[$chiave] }
            else { try { $doc = Resolve-Documento $app $titolo $hwnd; $perc = $doc.Percorso; $cli = $doc.Cliente } catch { }; $Script:DocLetti[$chiave] = $perc; if ($Script:DocLetti.Count -gt 2000) { $Script:DocLetti.Clear() } }
            if ($cli) { $Script:ClientiSchermo[$chiave] = $cli }
            elseif ($Script:ClientiSchermo.ContainsKey($chiave)) { $cli = $Script:ClientiSchermo[$chiave] }
            $n = [pscustomobject]@{ Inizio = $es.Inizio; Fine = $es.Fine; App = $app; Titolo = $titolo; Percorso = $perc; Cliente = $cli }
            [void]$Script:Segmenti.Add($n)
            $Script:SegCorrente = $n
        }
    }
    $t = $(if ($Script:SegCorrente) { 'Diario del giorno - attivo' } else { 'Diario del giorno - in pausa (nessun uso del PC)' })
    $Script:Tray.Text = $t
}

function Set-Monitoraggio {
    param([bool]$attivo)
    $Script:Monitoraggio = $attivo
    $Script:InattivoDa = $null
    if (-not $attivo) { $Script:SegCorrente = $null; try { Save-Segmenti } catch { Write-Log ('Salvataggio: ' + $_.Exception.Message) } }
    $Script:Tray.Icon = $(if ($attivo) { $Script:IconaApp } else { $Script:IconaFermo })
    $Script:Tray.Text = $(if ($attivo) { 'Diario del giorno - attivo' } else { 'Diario del giorno - in pausa' })
    $Script:MnuTrayStop.Text = $(if ($attivo) { 'SOSPENDI DIARIO' } else { 'AVVIA DIARIO' })
    if ($Script:BtnStop) {
        $Script:BtnStop.Text = $(if ($attivo) { 'SOSPENDI DIARIO' } else { 'AVVIA DIARIO' })
        $Script:BtnStop.Image = Get-ImmagineForma $(if ($attivo) { 'stop' } else { 'play' }) 20 $Script:Bianco
        $Script:BtnStop.BackColor = $(if ($attivo) { [Drawing.Color]::FromArgb(192, 0, 0) } else { [Drawing.Color]::FromArgb(0, 128, 0) })
        Set-LarghezzaTasto $Script:BtnStop 22
    }
    Write-Log ('Diario ' + $(if ($attivo) { 'avviato' } else { 'sospeso' }))
}

# =====================================================================
# PANNELLI SOPRA L'OROLOGIO, MASCHERA A TUTTO SCHERMO
# =====================================================================
function Get-SchermoLavoro {
    # Monitor su cui si sta lavorando: quello della finestra in primo piano (esclusi i pannelli di questo programma)
    try {
        $h = [StlWin2]::FinestraAttiva()
        if ($h -ne 0) {
            $mio = $false
            foreach ($fm in @($Script:Palette, $Script:PannelloPausa)) { if ($fm -and -not $fm.IsDisposed -and [long]$fm.Handle -eq $h) { $mio = $true } }
            if (-not $mio) { $Script:SchermoLavoro = [Windows.Forms.Screen]::FromHandle([IntPtr]$h) }
        }
    } catch { }
    if ($null -eq $Script:SchermoLavoro) { $Script:SchermoLavoro = [Windows.Forms.Screen]::FromPoint([Windows.Forms.Cursor]::Position) }
    return $Script:SchermoLavoro
}

function Set-PosizionePalette {
    if ($null -eq $Script:Palette -or $Script:Palette.IsDisposed -or $Script:PaletteSpostata) { return }
    $wa = (Get-SchermoLavoro).WorkingArea
    $x = $wa.Right - $Script:Palette.Width - 12; $y = $wa.Bottom - $Script:Palette.Height - 8
    if ($Script:Palette.Left -ne $x -or $Script:Palette.Top -ne $y) { $Script:Palette.Location = New-Object Drawing.Point($x, $y) }
}

function New-PannelloOrologio {
    param([string]$titolo, [int]$altezza)
    $f = New-Object PannelloSenzaFuoco
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.TopMost = $true; $f.StartPosition = 'Manual'
    $f.BackColor = $Script:Bianco; $f.Font = New-Object Drawing.Font($Script:NomeFont, 10)
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $wa = (Get-SchermoLavoro).WorkingArea
    $f.Size = New-Object Drawing.Size(440, $altezza)
    $f.Location = New-Object Drawing.Point(($wa.Right - 452), ($wa.Bottom - $altezza - 12 - 74))
    # dopo l'adattamento allo zoom di Windows: sopra la palette, sul monitor di lavoro
    $f.Add_Load({ param($s, $e) $w = (Get-SchermoLavoro).WorkingArea; $ph = $(if ($Script:Palette) { $Script:Palette.Height } else { 66 }); $s.Location = New-Object Drawing.Point(($w.Right - $s.Width - 12), [Math]::Max($w.Top, ($w.Bottom - $s.Height - $ph - 20))) })
    $testa = New-Object Windows.Forms.Panel; $testa.Dock = 'Top'; $testa.Height = 34; $testa.BackColor = $Script:Arancio
    $lt = New-Object Windows.Forms.Label; $lt.Text = $titolo; $lt.ForeColor = $Script:Bianco; $lt.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold)
    $lt.AutoSize = $false; $lt.SetBounds(10, 0, 380, 34); $lt.TextAlign = 'MiddleLeft'
    $x = New-Object Windows.Forms.Label; $x.Text = 'X'; $x.ForeColor = $Script:Bianco; $x.Font = New-Object Drawing.Font($Script:NomeFont, 11, [Drawing.FontStyle]::Bold)
    $x.SetBounds(408, 0, 30, 34); $x.TextAlign = 'MiddleCenter'; $x.Cursor = [Windows.Forms.Cursors]::Hand; $x.Tag = $f
    $testa.Controls.AddRange(@($lt, $x))
    $f.Controls.Add($testa)
    $bordo = New-Object Windows.Forms.Panel; $bordo.Dock = 'Fill'; $bordo.Padding = New-Object Windows.Forms.Padding(12, 10, 12, 10); $bordo.BackColor = $Script:Bianco
    $f.Controls.Add($bordo); $bordo.BringToFront()
    $f.Add_Paint({ param($s, $e) $pn = New-Object Drawing.Pen $Script:Grigio, 2; $e.Graphics.DrawRectangle($pn, 1, 1, $s.Width - 2, $s.Height - 2); $pn.Dispose() })
    return @{ Form = $f; Corpo = $bordo; Chiudi = $x }
}

function Get-Ico { param([int]$c) return [char]::ConvertFromUtf32($c) }

function New-PannelloCategorie {
    # Tasti con icona e descrizione (uno solo selezionabile). $nomi: elenco ristretto oppure tutte le categorie
    param([string[]]$nomi, [string]$scelta, [bool]$gruppi = $true, [int]$larghezza = 860, [switch]$Multipla)
    $pnl = New-Object Windows.Forms.FlowLayoutPanel
    $pnl.AutoSize = $true; $pnl.AutoSizeMode = 'GrowAndShrink'; $pnl.WrapContents = $true; $pnl.MaximumSize = New-Object Drawing.Size($larghezza, 0)
    $ctx = @{ Panel = $pnl; Scelta = $scelta; Tasti = (New-Object System.Collections.ArrayList); AlCambio = $null; Multipla = [bool]$Multipla; Scelte = (New-Object System.Collections.ArrayList) }
    if ($scelta) { [void]$ctx.Scelte.Add($scelta) }
    $ultimo = $null; $gruppo = ''
    foreach ($c in $Script:Categorie) {
        if ($nomi -and $nomi -notcontains $c.Nome) { continue }
        if ($gruppi -and $c.Gruppo -ne $gruppo) {
            if ($ultimo) { $pnl.SetFlowBreak($ultimo, $true) }
            $lg = New-Object Windows.Forms.Label; $lg.Text = $c.Gruppo; $lg.AutoSize = $true; $lg.ForeColor = $Script:Arancio
            $lg.Font = New-Object Drawing.Font($Script:NomeFont, 9, [Drawing.FontStyle]::Bold); $lg.Margin = New-Object Windows.Forms.Padding(3, 8, 3, 2)
            $pnl.Controls.Add($lg); $pnl.SetFlowBreak($lg, $true); $gruppo = $c.Gruppo
        }
        $b = New-Object Windows.Forms.CheckBox
        $b.Appearance = 'Button'; $b.AutoSize = $true; $b.FlatStyle = 'Flat'; $b.TextAlign = 'MiddleLeft'
        $b.Text = $c.Nome; $b.Font = New-Object Drawing.Font($Script:NomeFont, 9)
        $b.Image = Get-ImmagineIcona $c.Icona 18 (Get-ColoreIcona $c.Icona); $b.ImageAlign = 'MiddleLeft'; $b.TextImageRelation = 'ImageBeforeText'
        Set-LarghezzaTasto $b 18
        $b.Margin = New-Object Windows.Forms.Padding(2); $b.Padding = New-Object Windows.Forms.Padding(2, 0, 2, 0)
        $b.FlatAppearance.BorderColor = [Drawing.Color]::Silver; $b.FlatAppearance.CheckedBackColor = $Script:Arancio
        $b.BackColor = $Script:Bianco; $b.Cursor = [Windows.Forms.Cursors]::Hand
        $b.Tag = @{ Nome = $c.Nome; Ctx = $ctx; Icona = $c.Icona }
        $b.Checked = ($c.Nome -eq $scelta)
        if ($b.Checked) { $b.ForeColor = $Script:Bianco; $b.Image = Get-ImmagineIcona $c.Icona 18 $Script:Bianco }
        $b.Add_CheckedChanged({
            param($s, $e)
            $cx = $s.Tag.Ctx
            if ($cx.Blocco) { return }
            $cx.Blocco = $true
            if ($cx.Multipla) {
                # più tasti selezionabili: il primo scelto è il tipo principale
                if ($s.Checked) { [void]$cx.Scelte.Add($s.Tag.Nome); $s.ForeColor = $Script:Bianco; $s.Image = Get-ImmagineIcona $s.Tag.Icona 18 $Script:Bianco }
                else { [void]$cx.Scelte.Remove($s.Tag.Nome); $s.ForeColor = [Drawing.Color]::Black; $s.Image = Get-ImmagineIcona $s.Tag.Icona 18 (Get-ColoreIcona $s.Tag.Icona) }
                $cx.Scelta = $(if ($cx.Scelte.Count) { [string]$cx.Scelte[0] } else { $null })
            }
            elseif ($s.Checked) {
                foreach ($t in $cx.Tasti) { if ($t -ne $s) { $t.Checked = $false; $t.ForeColor = [Drawing.Color]::Black; $t.Image = Get-ImmagineIcona $t.Tag.Icona 18 (Get-ColoreIcona $t.Tag.Icona) } }
                $s.ForeColor = $Script:Bianco; $s.Image = Get-ImmagineIcona $s.Tag.Icona 18 $Script:Bianco; $cx.Scelta = $s.Tag.Nome
            } else { $s.Checked = $true }
            $cx.Blocco = $false
            if ($cx.AlCambio) { & $cx.AlCambio $cx.Scelta $cx }
        })
        [void]$ctx.Tasti.Add($b); $pnl.Controls.Add($b); $ultimo = $b
    }
    return $ctx
}

function Add-PausaInCoda {
    # Una sola domanda per assenza: i pezzi vicini (meno di 5 minuti tra uno e l'altro) si uniscono;
    # se la scheda è già aperta per la stessa assenza viene allungata; un intervallo già chiesto non si richiede
    param([datetime]$inizio, [datetime]$fine)
    $u = $Script:UltimaPausaChiesta
    if ($u -and $inizio -ge $u.Inizio -and $fine -le $u.Fine) { return }
    $aperta = ($Script:PannelloPausa -and -not $Script:PannelloPausa.IsDisposed -and $Script:PannelloPausa.Visible -and $Script:PausaInCorso)
    if ($aperta -and ($inizio - $Script:PausaInCorso.Fine).TotalMinutes -le 5) {
        if ($fine -gt $Script:PausaInCorso.Fine) { $Script:PausaInCorso.Fine = $fine }
        if ($inizio -lt $Script:PausaInCorso.Inizio) { $Script:PausaInCorso.Inizio = $inizio }
        if ($Script:LblPausa) { $Script:LblPausa.Text = 'Dalle ' + $Script:PausaInCorso.Inizio.ToString('HH:mm') + ' alle ' + $Script:PausaInCorso.Fine.ToString('HH:mm') + ' (' + (Format-Durata3 ($Script:PausaInCorso.Fine - $Script:PausaInCorso.Inizio).TotalSeconds) + '). Cosa hai fatto? Clic sul tasto:' }
        return
    }
    $Script:CodaPause.Enqueue(@{ Inizio = $inizio; Fine = $fine })
}

function Get-PausaDaCoda {
    # prende la prima assenza in coda unendo quelle vicine
    $p = $Script:CodaPause.Dequeue()
    $p = @{ Inizio = $p.Inizio; Fine = $p.Fine }
    while ($Script:CodaPause.Count -gt 0) {
        $q = $Script:CodaPause.Peek()
        if (($q.Inizio - $p.Fine).TotalMinutes -le 5) { [void]$Script:CodaPause.Dequeue(); if ($q.Fine -gt $p.Fine) { $p.Fine = $q.Fine }; if ($q.Inizio -lt $p.Inizio) { $p.Inizio = $q.Inizio } } else { break }
    }
    return $p
}

function Show-PannelloPausa {
    param($p)
    $durata = Format-Durata3 ($p.Fine - $p.Inizio).TotalSeconds
    $pn = New-PannelloOrologio 'Bentornato: eri lontano dal PC' 540
    $f = $pn.Form; $c = $pn.Corpo
    $l = New-Object Windows.Forms.Label; $l.AutoSize = $false; $l.SetBounds(12, 6, 410, 40)
    $l.Text = 'Dalle ' + $p.Inizio.ToString('HH:mm') + ' alle ' + $p.Fine.ToString('HH:mm') + ' (' + $durata + '). Cosa hai fatto? Clic sul tasto:'
    $Script:LblPausa = $l; $Script:PausaInCorso = $p
    $cat = New-PannelloCategorie @('Telefonata fatta', 'Telefonata ricevuta', 'Pausa', 'Sopralluogo dal cliente', 'Ricevimento clienti', 'Riunione / call', 'Coordinamento interno', 'Emergenze / problemi / imprevisti', 'Trasferta', 'Varie') 'Pausa' $false 410
    $cat.Panel.Location = New-Object Drawing.Point(8, 48)
    $lc = New-Object Windows.Forms.Label; $lc.Text = 'Nome del cliente (ragione sociale):'; $lc.SetBounds(12, 276, 410, 20)
    $tb = New-Object Windows.Forms.TextBox; $tb.SetBounds(14, 298, 400, 26)
    $ld = New-Object Windows.Forms.Label; $ld.Text = 'Attività svolta (descrizione):'; $ld.SetBounds(12, 330, 410, 20)
    $td = New-Object Windows.Forms.TextBox; $td.SetBounds(14, 352, 400, 26); $c.Controls.AddRange(@($ld, $td))
    $tb.AutoCompleteMode = 'SuggestAppend'; $tb.AutoCompleteSource = 'CustomSource'
    $ac = New-Object Windows.Forms.AutoCompleteStringCollection
    foreach ($r in $Script:RegoleRS) { [void]$ac.Add([string]$r.Valore) }
    foreach ($r in $Script:Apprese) { [void]$ac.Add([string]$r.Valore) }
    $tb.AutoCompleteCustomSource = $ac
    $ok = New-Pulsante ((Get-Ico 0x2714) + '  Registra') $true; $ok.Location = New-Object Drawing.Point(280, 436)
    $lpr = New-Object Windows.Forms.Label; $lpr.Text = 'Priorità:'; $lpr.SetBounds(12, 394, 70, 22); $c.Controls.Add($lpr)
    $spr = New-SceltaPriorita $c 84 388
    $cat.Campi = @($lc, $tb, $ld, $td, $lpr) + @($spr.Tasti) + @($spr.Etichetta)
    $cat.AlCambio = { param($nome, $cx) $vis = ($nome -and $nome -ne 'Pausa'); foreach ($k in $cx.Campi) { if ($k) { $k.Visible = $vis } } }
    foreach ($k in $cat.Campi) { if ($k) { $k.Visible = $false } }
    $ok.Tag = @{ Form = $f; P = $p; Cat = $cat; T = $tb; D = $td; Pr = $spr }
    $ok.Add_Click({
        param($s, $e)
        Invoke-Sicuro {
            $t = $s.Tag; $chi = $t.T.Text.Trim(); $tipo = [string]$t.Cat.Scelta
            if ($tipo -and $tipo -ne 'Pausa') {
                $desc = $t.D.Text.Trim()
                if (-not $chi) { Show-Info 'Scrivere il nome del cliente (oppure SAFETIA per attività interne).' 'Warning'; return }
                if (-not $desc) { Show-Info 'Scrivere la descrizione dell''attività svolta.' 'Warning'; return }
                $att = switch ($tipo) { 'Telefonata fatta' { 'Telefonata fatta: ' + $desc } 'Telefonata ricevuta' { 'Telefonata ricevuta: ' + $desc } default { $tipo + ': ' + $desc } }
                $rs = $chi
                Add-RigaOperatoreGiorno ([pscustomobject]@{ Id = ('T' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Inizio = $t.P.Inizio; Fine = $t.P.Fine; RS = $rs; Attivita = $att; Documenti = ''; Tipo = $tipo; Percorsi = ''; Capo = 'NO'; Priorita = $t.Pr.Valore; Piano = '' })
            }
            $Script:UltimaPausaChiesta = @{ Inizio = $t.P.Inizio; Fine = $t.P.Fine }
            $t.Form.Close()
        } 'Registrazione pausa'
    })
    $pn.Chiudi.Tag = @{ Form = $f; P = $p }
    $pn.Chiudi.Add_Click({ param($s, $e) $Script:UltimaPausaChiesta = @{ Inizio = $s.Tag.P.Inizio; Fine = $s.Tag.P.Fine }; $s.Tag.Form.Close() })
    $c.Controls.AddRange(@($l, $cat.Panel, $lc, $tb, $ok))
    $Script:PannelloPausa = $f
    $f.Show()
}

function Add-RigaOperatoreGiorno {
    param($riga)
    $d = $riga.Inizio.Date
    $dati = $(if ($Script:DatiVista -and $Script:DatiVista.Data -eq $d) { $Script:DatiVista } else { Get-DatiGiorno $d })
    $err = Test-IntervalloManuale $riga.Inizio $riga.Fine $dati.Manuali '' $null $null
    if ($err) { Show-Info ("Riga non registrata: $err") 'Warning'; return }
    [void]$dati.Manuali.Add($riga)
    Save-DatiOperatore $dati
    Write-Log ('Registrata: ' + $riga.Tipo + ' ' + $riga.Inizio.ToString('HH:mm') + '-' + $riga.Fine.ToString('HH:mm'))
    if ($Script:FR -and $Script:FR.Visible -and $Script:DatiVista -and $Script:DatiVista.Data -eq $d) { Update-TabellaReport }
}

# ---------------------------------------------------------------------
# Palette sempre visibile sopra l'orologio: Pausa, Telefonata in arrivo, Telefonata in uscita
# ---------------------------------------------------------------------
# La pausa non ha un tasto: la calcola il programma (nessun uso di mouse e tastiera oltre la soglia, fuori dalle telefonate)
$Script:VociPalette = @(
    @{ Tipo = 'Telefonata ricevuta'; Icona = 0x1F4F2; Testo = 'In arrivo' },
    @{ Tipo = 'Telefonata fatta'; Icona = 0x1F4DE; Testo = 'In uscita' },
    @{ Tipo = 'Riunione / call'; Icona = 0x1F465; Testo = 'Riunione'; Riposo = 'Grigio' },
    @{ Tipo = 'Apri'; Icona = 0; Testo = 'Apri app' }
)

function New-Palette {
    $f = New-Object PannelloSenzaFuoco
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.TopMost = $true; $f.StartPosition = 'Manual'
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $n = @($Script:VociPalette).Count
    $f.BackColor = [Drawing.Color]::FromArgb(50, 50, 50); $f.Size = New-Object Drawing.Size((4 + 56 * $n), 60)
    $Script:LblPalette = New-Object Windows.Forms.Label; $Script:LblPalette.Dock = 'Top'; $Script:LblPalette.Height = 16; $Script:LblPalette.TextAlign = 'MiddleCenter'
    $Script:LblPalette.Font = New-Object Drawing.Font($Script:NomeFont, 7.5, [Drawing.FontStyle]::Bold); $Script:LblPalette.ForeColor = $Script:Bianco; $Script:LblPalette.Text = 'Diario attivo'
    $f.Controls.Add($Script:LblPalette)
    # la palette si sposta tenendo premuta la barra in alto
    $Script:LblPalette.Cursor = [Windows.Forms.Cursors]::SizeAll
    $Script:LblPalette.Add_MouseDown({ param($s, $e) if ($e.Button -eq 'Left') { $Script:PaletteDrag = @{ X = [Windows.Forms.Cursor]::Position.X; Y = [Windows.Forms.Cursor]::Position.Y; L = $Script:Palette.Left; T = $Script:Palette.Top; Mosso = $false } } })
    $Script:LblPalette.Add_MouseMove({
        param($s, $e)
        $d = $Script:PaletteDrag
        if ($null -eq $d -or $e.Button -ne 'Left') { return }
        $dx = [Windows.Forms.Cursor]::Position.X - $d.X; $dy = [Windows.Forms.Cursor]::Position.Y - $d.Y
        if ([Math]::Abs($dx) -gt 2 -or [Math]::Abs($dy) -gt 2) { $d.Mosso = $true; $Script:Palette.Location = New-Object Drawing.Point(($d.L + $dx), ($d.T + $dy)) }
    })
    $Script:LblPalette.Add_MouseUp({
        param($s, $e)
        $d = $Script:PaletteDrag; $Script:PaletteDrag = $null
        if ($d -and $d.Mosso) { $Script:PaletteSpostata = $true; $Script:Imp.PaletteX = $Script:Palette.Left; $Script:Imp.PaletteY = $Script:Palette.Top; Save-Impostazioni }
    })
    $wa = (Get-SchermoLavoro).WorkingArea
    $f.Location = New-Object Drawing.Point(($wa.Right - $f.Width - 12), ($wa.Bottom - $f.Height - 8))
    $f.Add_Load({ param($s, $e) if ($Script:Imp.PaletteX -ne '' -and $null -ne $Script:Imp.PaletteX) { $s.Location = New-Object Drawing.Point([int]$Script:Imp.PaletteX, [int]$Script:Imp.PaletteY); $Script:PaletteSpostata = $true } else { Set-PosizionePalette } })
    $Script:TastiPalette = @{}
    $x = 2
    foreach ($v in $Script:VociPalette) {
        $b = New-Object Windows.Forms.Button; $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 1; $b.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(90, 90, 90)
        $b.BackColor = [Drawing.Color]::FromArgb(128, 128, 128); $b.ForeColor = $Script:Bianco; $b.Font = New-Object Drawing.Font($Script:NomeFont, 6.5, [Drawing.FontStyle]::Bold)
        $b.SetBounds($x, 18, 54, 40); $b.Text = $v.Testo; $b.TextAlign = 'BottomCenter'; $b.ImageAlign = 'TopCenter'; $b.Cursor = [Windows.Forms.Cursors]::Hand
        $b.Padding = New-Object Windows.Forms.Padding(0)
        if ($v.Icona) { $b.Image = Get-ImmagineIcona ([char]::ConvertFromUtf32($v.Icona)) 20 $Script:Arancio } else { $b.Image = New-BitmapIcona 20 $false }
        $b.Tag = $v
        $b.Add_Click({
            param($s, $e)
            $t = $s.Tag
            if ($t.Tipo -eq 'Apri') {
                Invoke-Sicuro { if ($Script:FR -and $Script:FR.Visible) { $Script:FR.Hide() } else { Show-Report (Get-Date) }; Update-Palette } 'Apri app'
            } else { Invoke-Sicuro { Switch-Palette $t.Tipo } 'Palette' }
        })
        $f.Controls.Add($b); $Script:TastiPalette[$v.Tipo] = $b; $x += 56
    }
    $tt = New-Object Windows.Forms.ToolTip
    foreach ($k in $Script:TastiPalette.Keys) { $tt.SetToolTip($Script:TastiPalette[$k], $(if ($k -eq 'Apri') { 'Apre o chiude il report delle attività' } else { 'Clic per iniziare, clic di nuovo per terminare: ' + $k }) + '. Per spostare la palette trascinare la barra in alto.') }
    $Script:Palette = $f
    $f.Show()
}

function Update-Palette {
    # aggiorna solo ciò che cambia (meno ridisegni = meno consumo)
    if ($null -eq $Script:Palette) { return }
    $attiva = [bool]$Script:Monitoraggio
    $base = $(if ($attiva) { [Drawing.Color]::FromArgb(0, 140, 60) } else { [Drawing.Color]::FromArgb(128, 128, 128) })
    $tl = $(if ($attiva) { 'Diario attivo' } else { 'Diario in pausa' })
    if ($Script:LblPalette.Text -ne $tl) { $Script:LblPalette.Text = $tl; $Script:LblPalette.BackColor = $(if ($attiva) { [Drawing.Color]::FromArgb(0, 110, 45) } else { [Drawing.Color]::FromArgb(90, 90, 90) }) }
    foreach ($v in $Script:VociPalette) {
        $b = $Script:TastiPalette[$v.Tipo]
        $col = $base; $tx = $v.Testo
        if ($v.Tipo -eq 'Apri') { $tx = $(if ($Script:FR -and $Script:FR.Visible) { 'Chiudi app' } else { 'Apri app' }) }
        elseif ($Script:PaletteTipo -eq $v.Tipo) { $col = [Drawing.Color]::FromArgb(192, 0, 0); $tx = 'FINE ' + (Format-Durata3 ((Get-Date) - $Script:PaletteInizio).TotalSeconds).Substring(3) }
        if ($b.BackColor.ToArgb() -ne $col.ToArgb()) { $b.BackColor = $col }
        if ($b.Text -ne $tx) { $b.Text = $tx }
    }
    if (-not $Script:Palette.Visible) { $Script:Palette.Show() }
}

function Get-NomeChiChiama {
    # Se è aperto un programma che mostra chi chiama (es. "ChiChiama"), dal titolo della sua finestra si prende il nome
    try {
        foreach ($p in (Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '(?i)chi.?chiama|callerid|caller' -and $_.MainWindowTitle })) {
            $t = [string]$p.MainWindowTitle
            $t = $t -replace '(?i)chi ?chiama', '' -replace '(?i)(chiamata|in arrivo|da|ricevuta|telefonata|numero)\s*[:\-]?', ' ' -replace '[\+\d\s\-\(\)\./]{6,}', ' '
            $t = ($t -replace '\s+', ' ').Trim(' ', '-', ':', '|')
            if ($t.Length -ge 3) { return $t }
        }
    } catch { }
    return ''
}

function Switch-Palette {
    param([string]$tipo)
    $ora = Get-Date; $ora = $ora.AddMilliseconds(-$ora.Millisecond)
    $prec = $Script:PaletteTipo; $ini = $Script:PaletteInizio
    $Script:PaletteTipo = $null; $Script:PaletteInizio = $null
    if ($prec) { Stop-PaletteVoce $prec $ini $ora }
    if ($prec -ne $tipo) {
        $Script:PaletteTipo = $tipo; $Script:PaletteInizio = $ora; Write-Log ('Palette: inizio ' + $tipo)
        $Script:ChiamanteRilevato = $(if ($tipo -like 'Telefonata*') { Get-NomeChiChiama } else { '' })
    }
    Update-Palette
}

function Stop-PaletteVoce {
    param([string]$tipo, [datetime]$inizio, [datetime]$fine)
    if (($fine - $inizio).TotalSeconds -lt 1) { $fine = $inizio.AddSeconds(1) }
    Write-Log ('Palette: fine ' + $tipo + ' ' + $inizio.ToString('HH:mm:ss') + '-' + $fine.ToString('HH:mm:ss'))
    if ($tipo -eq 'Pausa') {
        Add-RigaOperatoreGiorno ([pscustomobject]@{ Id = ('T' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Inizio = $inizio; Fine = $fine; RS = ''; Attivita = 'Pausa'; Documenti = ''; Tipo = 'Pausa'; Percorsi = ''; Capo = 'NO'; Priorita = ''; Piano = '' })
        return
    }
    Show-PannelloTelefonata $tipo $inizio $fine
}

function Show-PannelloTelefonata {
    param([string]$tipo, [datetime]$inizio, [datetime]$fine)
    $titoloP = switch ($tipo) { 'Telefonata ricevuta' { 'Fine telefonata in arrivo' } 'Telefonata fatta' { 'Fine telefonata in uscita' } default { 'Fine riunione' } }
    $pn = New-PannelloOrologio $titoloP 340
    $f = $pn.Form; $c = $pn.Corpo
    $l = New-Object Windows.Forms.Label; $l.AutoSize = $false; $l.SetBounds(12, 6, 410, 22)
    $l.Text = 'Dalle ' + $inizio.ToString('HH:mm:ss') + ' alle ' + $fine.ToString('HH:mm:ss') + ' (' + (Format-Durata3 ($fine - $inizio).TotalSeconds) + ')'
    $lc = New-Object Windows.Forms.Label; $lc.Text = 'Nome del cliente (ragione sociale):'; $lc.SetBounds(12, 32, 410, 20)
    $tb = New-Object Windows.Forms.TextBox; $tb.SetBounds(14, 54, 400, 26)
    $ld = New-Object Windows.Forms.Label; $ld.Text = $(if ($tipo -like 'Telefonata*') { 'Attività svolta (descrizione della telefonata):' } else { 'Attività svolta (descrizione della riunione):' }); $ld.SetBounds(12, 86, 410, 20)
    $td = New-Object Windows.Forms.TextBox; $td.SetBounds(14, 108, 400, 50); $td.Multiline = $true; $td.ScrollBars = 'Vertical'
    $tb.AutoCompleteMode = 'SuggestAppend'; $tb.AutoCompleteSource = 'CustomSource'; $tb.AutoCompleteCustomSource = (Get-AziendeSuggerite)
    if ($Script:ChiamanteRilevato) { $tb.Text = $Script:ChiamanteRilevato } else { $nc = Get-NomeChiChiama; if ($nc) { $tb.Text = $nc } }
    $lp = New-Object Windows.Forms.Label; $lp.Text = 'Priorità:'; $lp.SetBounds(12, 174, 70, 22)
    $c.Controls.AddRange(@($l, $lc, $tb, $ld, $td, $lp))
    $sp = New-SceltaPriorita $c 84 168
    $ok = New-Pulsante ((Get-Ico 0x2714) + '  Registra') $true; $ok.Location = New-Object Drawing.Point(280, 218)
    $ok.Tag = @{ Form = $f; Tipo = $tipo; I = $inizio; F = $fine; T = $tb; D = $td; P = $sp }
    $ok.Add_Click({
        param($s, $e)
        Invoke-Sicuro {
            $t = $s.Tag; $chi = $t.T.Text.Trim(); $desc = ($t.D.Text.Trim() -replace '\s*\r?\n\s*', ' ')
            if (-not $chi) { Show-Info 'Scrivere il nome del cliente (oppure SAFETIA per le riunioni interne).' 'Warning'; return }
            if (-not $desc) { Show-Info 'Scrivere la descrizione dell''attività svolta.' 'Warning'; return }
            $att = $(switch ($t.Tipo) { 'Telefonata ricevuta' { 'Telefonata ricevuta: ' } 'Telefonata fatta' { 'Telefonata fatta: ' } default { 'Riunione: ' } }) + $desc
            Add-RigaOperatoreGiorno ([pscustomobject]@{ Id = ('T' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Inizio = $t.I; Fine = $t.F; RS = $chi; Attivita = $att; Documenti = ''; Tipo = $t.Tipo; Percorsi = ''; Capo = 'NO'; Priorita = $t.P.Valore; Piano = '' })
            $t.Form.Close()
        } 'Registrazione telefonata'
    })
    $c.Controls.Add($ok)
    $np = New-Pulsante 'Non registrare, sarà segnata come pausa'; $np.Location = New-Object Drawing.Point(14, 260)
    $np.Tag = @{ Form = $f; I = $inizio; F = $fine }
    $np.Add_Click({
        param($s, $e)
        $t = $s.Tag
        Invoke-Sicuro { Add-RigaOperatoreGiorno ([pscustomobject]@{ Id = ('T' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Inizio = $t.I; Fine = $t.F; RS = ''; Attivita = 'Pausa'; Documenti = ''; Tipo = 'Pausa'; Percorsi = ''; Capo = 'NO'; Priorita = ''; Piano = '' }) } 'Telefonata come pausa'
        $t.Form.Close()
    })
    $c.Controls.Add($np)
    $pn.Chiudi.Tag = @{ Form = $f; Tipo = $tipo; I = $inizio; F = $fine }
    $pn.Chiudi.Add_Click({ param($s, $e) $t = $s.Tag; Write-Log ('Telefonata non registrata (pannello chiuso): ' + $t.I.ToString('HH:mm:ss')); $t.Form.Close() })
    $f.Show()
}

function Show-Promemoria {
    $pn = New-PannelloOrologio 'Diario del giorno' 150
    $f = $pn.Form
    $b = New-Object Windows.Forms.Label
    $b.Dock = 'Fill'; $b.TextAlign = 'MiddleCenter'; $b.Cursor = [Windows.Forms.Cursors]::Hand
    $b.Text = 'Clicca qui per aprire l''assistente attività svolte'
    $b.Font = New-Object Drawing.Font($Script:NomeFont, 13, [Drawing.FontStyle]::Bold); $b.ForeColor = $Script:Arancio
    $b.Tag = $f
    $b.Add_Click({ param($s, $e) $s.Tag.Close(); Invoke-Sicuro { Show-Report (Get-Date) } 'Apertura report' })
    $pn.Corpo.Controls.Add($b)
    $pn.Chiudi.Add_Click({ param($s, $e) $s.Tag.Close() })
    $f.Show()
    $Script:Imp.UltimoPromemoria = (Get-Date).ToString('yyyy-MM-dd'); Save-Impostazioni
    try { $Script:Tray.ShowBalloonTip(8000, 'Diario del giorno', 'Clicca qui per aprire l''assistente attività svolte', 'Info') } catch { }
}

function Show-Mascherina {
    if ($Script:FM -and -not $Script:FM.IsDisposed -and $Script:FM.Visible) { $Script:FM.Activate(); return }
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.TopMost = $true; $f.StartPosition = 'Manual'
    $f.Bounds = [Windows.Forms.SystemInformation]::VirtualScreen
    $f.BackColor = [Drawing.Color]::Black; $f.Opacity = 0.88; $f.KeyPreview = $true; $f.Cursor = [Windows.Forms.Cursors]::Hand
    $prim = [Windows.Forms.Screen]::PrimaryScreen.Bounds
    $vs = [Windows.Forms.SystemInformation]::VirtualScreen
    $l = New-Object Windows.Forms.Label
    $l.Text = 'Clicca qui per vedere il tuo report attività svolte da questo pc'
    $l.Font = New-Object Drawing.Font($Script:NomeFont, 28, [Drawing.FontStyle]::Bold)
    $l.ForeColor = $Script:Bianco; $l.BackColor = $Script:Arancio; $l.TextAlign = 'MiddleCenter'; $l.AutoSize = $false
    $w = [Math]::Min(1100, $prim.Width - 80)
    $l.SetBounds(($prim.X - $vs.X) + [int](($prim.Width - $w) / 2), ($prim.Y - $vs.Y) + [int](($prim.Height - 200) / 2), $w, 200)
    $l2 = New-Object Windows.Forms.Label
    $l2.Text = 'Esc per chiudere senza aprire'; $l2.ForeColor = [Drawing.Color]::Silver; $l2.BackColor = [Drawing.Color]::Black
    $l2.Font = New-Object Drawing.Font($Script:NomeFont, 11); $l2.AutoSize = $true
    $l2.Location = New-Object Drawing.Point(($l.Left), ($l.Bottom + 14))
    $f.Controls.AddRange(@($l, $l2))
    $apri = { $Script:FM.Close(); Invoke-Sicuro { Show-Report (Get-Date) } 'Apertura report' }
    $l.Add_Click($apri); $f.Add_Click($apri); $l2.Add_Click($apri)
    $f.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Escape') { $s.Close() } })
    $Script:FM = $f
    $f.Show(); $f.Activate()
}


# =====================================================================
# FINESTRA REPORT A PIENO SCHERMO
# =====================================================================
$Script:ColReport = @('Id', 'Scegli', 'Priorità', 'Stato', 'Tempo presunto', 'HH:MM:SS impiegati', 'Ora inizio', 'Ora fine', 'Icona', 'Tipo attività', 'Ragione sociale', 'Attività svolta', 'Miei appunti', 'In capo a Safetia', 'Rilevato dal PC', 'Tipo', 'Modificato', 'Percorsi')
$Script:ColoriPriorita = @{ 'A' = [Drawing.Color]::FromArgb(192, 0, 0); 'B' = [Drawing.Color]::FromArgb(233, 78, 27); 'C' = [Drawing.Color]::FromArgb(242, 194, 0); 'D' = [Drawing.Color]::FromArgb(47, 117, 181); 'E' = [Drawing.Color]::FromArgb(128, 128, 128) }
$Script:TestiPriorita = [ordered]@{ 'A' = 'urgente: se non la faccio avrò/creo problemi'; 'B' = 'urgente: se non la faccio avrò/creo problemi'; 'C' = 'importante: fare, ma posso rimandare'; 'D' = 'non ho tempo e posso delegarla'; 'E' = 'eliminare' }

function Update-TabellaReport {
    if ($null -eq $Script:DatiVista) { return }
    $rep = Get-ReportDaDati $Script:DatiVista
    $Script:ReportVista = $rep
    $Script:PianiVista = Get-PianiCalcolati $Script:DatiVista.Piani $rep.Righe
    $Script:AutoCollegate = Get-CollegamentiAutomatici $Script:DatiVista.Piani $rep.Righe
    $nomiPiani = @{}; foreach ($p in $Script:DatiVista.Piani) { $nomiPiani[[string]$p.Id] = [string]$p.Attivita }
    # attività in corso: la riga che contiene l'attività rilevata adesso (contatore aggiornato ogni secondo)
    $Script:IdInCorso = $null
    if ($Script:DatiVista.Data -eq $Script:GiornoOggi -and $Script:SegCorrente -and $Script:Monitoraggio) {
        foreach ($r in $rep.Righe) { if ($r.Modificato -ne 'SI' -and $r.Id -like 'A*' -and $r.Inizio -le $Script:SegCorrente.Inizio -and $r.Fine -ge $Script:SegCorrente.Inizio) { $Script:IdInCorso = [string]$r.Id; $Script:InizioInCorso = $r.Inizio } }
    }
    # righe da verificare (dopo il primo tentativo di invio del giorno visualizzato)
    $Script:DaVerificare = @{}
    if ($true) { foreach ($x in (Get-AttivitaDaVerificare $rep.Righe)) { $Script:DaVerificare[[string]$x.Id] = $x.Motivo } }
    $piani = $Script:PianiVista
    $t = New-Object System.Data.DataTable 'Report'
    foreach ($c in $Script:ColReport) { if ($c -eq 'Scegli') { [void]$t.Columns.Add($c, [bool]) } else { [void]$t.Columns.Add($c, [string]) } }
    if ($null -eq $Script:Selezionate) { $Script:Selezionate = New-Object System.Collections.Generic.HashSet[string] }
    if ($Script:GiornoSelezioni -ne $Script:DatiVista.Data) { $Script:Selezionate.Clear(); $Script:GiornoSelezioni = $Script:DatiVista.Data }
    foreach ($o in (Get-RigheOrdinate $rep.Righe $piani)) {
        $n = $t.NewRow(); $r = $o.Oggetto
        $n['Scegli'] = $Script:Selezionate.Contains([string]$r.Id)
        if ($o.Tipo -eq 'Piano') {
            $n['Id'] = $r.Id; $n['Priorità'] = $r.Priorita; $n['Stato'] = $r.Stato
            $n['Ora inizio'] = $(if ($r.Inizio) { $r.Inizio.ToString('HH:mm') } else { '' }); $n['Ora fine'] = $(if ($r.Fine) { $r.Fine.ToString('HH:mm') } else { '' })
            $n['HH:MM:SS impiegati'] = $(if ($r.Consuntivo -gt 0) { Format-OreMinuti $r.Consuntivo } else { '' }); $n['Tempo presunto'] = Format-Minuti $r.Presunto
            $n['Icona'] = $(if ($r.Tipo) { Get-IconaTipo $r.Tipo } else { Get-Ico 0x1F5D3 }); $n['Tipo attività'] = $(if ($r.Tipo) { $r.Tipo } else { 'Attività pianificata' }); $n['Ragione sociale'] = $r.RS; $n['Attività svolta'] = $r.Attivita
            $n['Rilevato dal PC'] = $(if ($r.Righe) { [string]$r.Righe + ' righe collegate' } else { 'Da collegare alle righe svolte (tasto Collega)' })
            $n['Tipo'] = 'Pianificata'; $n['Modificato'] = 'SI'; $n['In capo a Safetia'] = ''
        } else {
            $n['Id'] = $r.Id; $n['Priorità'] = $r.Priorita; $n['Stato'] = $(if ($Script:IdInCorso -and [string]$r.Id -eq $Script:IdInCorso) { 'IN CORSO' } elseif ($Script:DaVerificare.ContainsKey([string]$r.Id)) { 'DA VERIFICARE: ' + $Script:DaVerificare[[string]$r.Id] } elseif ([string]$r.Approvata -eq 'SI') { 'Approvata' } elseif ($r.Piano) { 'Collegata: ' + $nomiPiani[[string]$r.Piano] } elseif ($Script:AutoCollegate.ContainsKey([string]$r.Id)) { 'Collegata (auto): ' + $nomiPiani[$Script:AutoCollegate[[string]$r.Id]] } else { '' })
            $n['Ora inizio'] = $r.Inizio.ToString('HH:mm'); $n['Ora fine'] = $r.Fine.ToString('HH:mm')
            $n['HH:MM:SS impiegati'] = Format-OreMinuti ($r.Fine - $r.Inizio).TotalSeconds
            $n['Icona'] = (Get-IconaTipo $r.Tipo); $n['Tipo attività'] = $r.Tipo; $n['In capo a Safetia'] = $(if ($r.Capo -eq 'SI') { 'SI' } else { 'NO' })
            $n['Ragione sociale'] = $r.RS; $n['Attività svolta'] = $r.Attivita; $n['Miei appunti'] = $r.Documenti
            $n['Rilevato dal PC'] = $r.Rilevato; $n['Tipo'] = $r.Tipo; $n['Modificato'] = $r.Modificato; $n['Percorsi'] = $r.Percorsi
        }
        $t.Rows.Add($n)
    }
    $Script:SelezioneSalvata = New-Object System.Collections.Generic.HashSet[string]
    if ($Script:CtxRep.Dgv) { foreach ($row in $Script:CtxRep.Dgv.SelectedRows) { try { [void]$Script:SelezioneSalvata.Add([string]$row.DataBoundItem.Row['Id']) } catch { } } }
    $Script:CtxRep.Sorgente = $t
    Update-Filtri $Script:CtxRep
    if ($Script:LblScelte) { $Script:LblScelte.Text = 'Attività scelte: ' + $Script:Selezionate.Count }
    Update-Statistiche
    $Script:UltimoAggiornamento = Get-Date
    $Script:NumSegmentiVisti = $Script:Segmenti.Count; $Script:SegCorrenteVisto = $Script:SegCorrente
    Update-SchemaRS
}

function Update-Statistiche {
    $rep = $Script:ReportVista
    $d = $Script:DatiVista.Data
    $Script:Tile['Giorno'].Text = $d.ToString('dddd dd/MM/yyyy', $Script:CultIt)
    if ($rep -and $rep.Inizio) {
        $Script:Tile['Inizio'].Text = $rep.Inizio.ToString('HH:mm:ss') + ' - ' + $rep.Fine.ToString('HH:mm:ss')
        $Script:Tile['Lavoro'].Text = Format-Durata3 $rep.Lavoro
        $Script:Tile['Pausa'].Text = Format-Durata3 $rep.Pausa
        $Script:Tile['Telefonate'].Text = [string]$rep.NTelefonate + '  (' + (Format-Durata3 $rep.Telefonate) + ')'
        $Script:Tile['Totale'].Text = Format-Durata3 $rep.Totale
        $rf = Get-RipartizioneFatturato $rep.Righe
        $Script:Tile['Fatturato'].Text = (Format-Durata3 $rf.Cliente) + '  ' + $rf.PercCliente.ToString('0.#', $Script:CultIt) + '%  (obiettivo ' + $Script:Imp.SogliaVerde + '%)'
        $Script:Tile['Safetia'].Text = (Format-Durata3 $rf.Safetia) + '  ' + $rf.PercSafetia.ToString('0.#', $Script:CultIt) + '%'
        $liv = Get-LivelloSoglia $rf.PercCliente ([double]$Script:Imp.SogliaRossa) ([double]$Script:Imp.SogliaVerde)
        $Script:TilePannello['Fatturato'].BackColor = $(switch ($liv) { 'rosso' { [Drawing.Color]::FromArgb(192, 0, 0) } 'arancione' { [Drawing.Color]::FromArgb(230, 140, 0) } default { [Drawing.Color]::FromArgb(0, 140, 60) } })
    } else {
        foreach ($k in @('Inizio', 'Lavoro', 'Pausa', 'Telefonate', 'Totale', 'Fatturato', 'Safetia')) { $Script:Tile[$k].Text = '-' }
        $Script:TilePannello['Fatturato'].BackColor = [Drawing.Color]::FromArgb(95, 95, 94)
    }
    $Script:Tile['Stato'].Text = $(if ($Script:Monitoraggio) { 'ATTIVO' } else { 'IN PAUSA' })
    $Script:Tile['Stato'].ForeColor = $(if ($Script:Monitoraggio) { [Drawing.Color]::FromArgb(150, 255, 150) } else { [Drawing.Color]::FromArgb(255, 160, 160) })
    $nome = $(if ($Script:Imp.NomeOperatore) { $Script:Imp.NomeOperatore } else { $env:USERNAME })
    if (-not $Script:OggettoModificato) { $Script:TxtOggetto.Text = $d.ToString('yyyy-MM-dd') + ' Diario del giorno - ' + $nome }
}

function Show-Report {
    param([datetime]$giorno)
    if ($null -eq $Script:FR) { New-FinestraReport }
    $Script:DatiVista = Get-DatiGiorno $giorno.Date
    $Script:OggettoModificato = $false
    $Script:BloccoData = $true; $Script:DtGiorno.Value = $giorno.Date; $Script:BloccoData = $false
    Update-TabellaReport
    # informativa da confermare a ogni apertura
    $Script:PnlInfo.Visible = $true; $Script:PnlInfo.BringToFront()
    $Script:BtnMail.Enabled = $false
    if (-not $Script:FR.Visible) {
        $wa = (Get-SchermoLavoro).WorkingArea
        $Script:FR.WindowState = 'Normal'; $Script:FR.StartPosition = 'Manual'; $Script:FR.Location = New-Object Drawing.Point(($wa.X + 20), ($wa.Y + 20))
    }
    $Script:FR.WindowState = 'Maximized'
    $Script:FR.Show(); $Script:FR.TopMost = $true; $Script:FR.Activate(); $Script:FR.TopMost = $false
    $Script:UltimaInterazione = (Get-Date).AddMinutes(-5)
}

function Get-RigaReport { param([string]$id) foreach ($r in $Script:ReportVista.Righe) { if ($r.Id -eq $id) { return $r } }; return $null }
function Get-Piano { param([string]$id) foreach ($p in $Script:DatiVista.Piani) { if ($p.Id -eq $id) { return $p } }; return $null }
function Sync-PrioritaPiano {
    # Le righe collegate prendono la priorità dell'attività pianificata
    param($p)
    foreach ($m in $Script:DatiVista.Manuali) { if ([string]$m.Piano -eq [string]$p.Id) { $m.Priorita = $p.Priorita } }
}

function Apply-ModificaPiano {
    param([string]$id, [string]$col, [string]$valore)
    $p = Get-Piano $id; if (-not $p) { return }
    switch ($col) {
        'Priorità' { $v = ConvertTo-Priorita $valore; if ($null -eq $v) { Show-Info 'Priorità: scrivere A, B, C, D oppure E.' 'Warning' } else { $p.Priorita = $v; Sync-PrioritaPiano $p } }
        'Tempo presunto' { $v = ConvertTo-Minuti $valore; if ($null -eq $v) { Show-Info 'Tempo presunto: scrivere HH:MM oppure minuti (es. 01:30 o 90).' 'Warning' } else { $p.Presunto = [string]$v } }
        'Ragione sociale' { $p.RS = $valore.Trim(); Add-AziendaMemoria $p.RS }
        'Tipo' { $p.Tipo = $valore }
        'Attività svolta' { $p.Attivita = $valore.Trim() }
        default { Show-Info 'Per le attività pianificate gli orari e il tempo impiegato si ricavano dalle righe collegate (tasto Collega a pianificata).' }
    }
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
}

function Apply-Modifica {
    param([string]$id, [string]$col, [string]$valore, [switch]$SenzaAggiornare)
    if ($id -like 'Q*') { Apply-ModificaPiano $id $col $valore; return }
    $dati = $Script:DatiVista; $rep = $Script:ReportVista
    $riga = Get-RigaReport $id
    if (-not $riga) { return }
    $attuale = switch ($col) {
        'Ora inizio' { $riga.Inizio.ToString('HH:mm') } 'Ora fine' { $riga.Fine.ToString('HH:mm') } 'Ragione sociale' { [string]$riga.RS }
        'Attività svolta' { [string]$riga.Attivita } 'Miei appunti' { [string]$riga.Documenti } 'Tipo' { [string]$riga.Tipo }
        'In capo a Safetia' { [string]$riga.Capo } 'Priorità' { [string]$riga.Priorita } 'Piano' { [string]$riga.Piano } 'Approvata' { [string]$riga.Approvata } default { $null } }
    if ($col -eq 'Priorità') { $pv = ConvertTo-Priorita $valore; if ($null -eq $pv) { Show-Info 'Priorità: scrivere A, B, C, D oppure E.' 'Warning'; Update-TabellaReport; return }; $valore = $pv }
    if ($col -eq 'In capo a Safetia') { $valore = $(if ($valore.Trim() -match '^(?i)(s|si|sì|x|1|y|yes)$') { 'SI' } else { 'NO' }) }
    if ($null -ne $attuale -and $attuale -ceq $valore) { return }
    $ricavata = ($riga.Modificato -ne 'SI' -and $riga.Id -like 'P*')
    if ($ricavata -and ($col -eq 'Priorità' -or $col -eq 'Piano')) { Show-Info 'Le pause non hanno priorità: scrivere prima l''attività svolta in quella riga.'; Update-TabellaReport; return }
    if ($ricavata -and ($col -eq 'Ora inizio' -or $col -eq 'Ora fine')) {
        Show-Info 'Gli orari della pausa derivano dalle altre righe. Per usare questo tempo scrivere l''attività nella riga di pausa oppure usare "Aggiungi riga".' 'Warning'
        Update-TabellaReport; return
    }
    $m = $null; foreach ($x in $dati.Manuali) { if ($x.Id -eq $id) { $m = $x } }
    $nuovo = $false
    if (-not $m) {
        $m = [pscustomobject]@{ Id = ('M' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Inizio = $riga.Inizio; Fine = $riga.Fine; RS = $riga.RS
            Attivita = $riga.Attivita; Documenti = $riga.Documenti; Tipo = $(if ($ricavata) { 'Varie' } else { $riga.Tipo }); Percorsi = $riga.Percorsi; Capo = $riga.Capo; Priorita = $riga.Priorita; Piano = $riga.Piano; Approvata = [string]$riga.Approvata }
        if ($ricavata -and $col -ne 'Attività svolta') { $m.Attivita = $(if ($col -eq 'Tipo') { $valore } else { '(da descrivere)' }) }
        $nuovo = $true
    }
    $vI = $m.Inizio; $vF = $m.Fine
    switch ($col) {
        'Ora inizio' { $ts = Convert-OraTesto $valore; if ($null -eq $ts) { Show-Info 'Ora non valida: scrivere HH:MM:SS (es. 09:30:00).' 'Warning'; Update-TabellaReport; return }; $m.Inizio = $dati.Data.Add($ts) }
        'Ora fine' { $ts = Convert-OraTesto $valore; if ($null -eq $ts) { Show-Info 'Ora non valida: scrivere HH:MM:SS (es. 09:30:00).' 'Warning'; Update-TabellaReport; return }; $m.Fine = $dati.Data.Add($ts) }
        'Ragione sociale' { $m.RS = $valore.Trim() }
        'Attività svolta' { $m.Attivita = $valore.Trim(); if (-not $m.Attivita) { $m.Attivita = '(da descrivere)' } }
        'Miei appunti' { $m.Documenti = $valore.Trim() }
        'Tipo' { $m.Tipo = $valore }
        'In capo a Safetia' { $m.Capo = $valore }
        'Priorità' { $m.Priorita = $valore }
        'Approvata' { $m | Add-Member -NotePropertyName Approvata -NotePropertyValue $valore -Force }
        'Piano' { $m.Piano = $valore; $pp = Get-Piano $valore; if ($pp -and $pp.Priorita) { $m.Priorita = $pp.Priorita } }
        default { return }
    }
    $err = Test-IntervalloManuale $m.Inizio $m.Fine $dati.Manuali $m.Id $null $null
    if ($err) { if (-not $nuovo) { $m.Inizio = $vI; $m.Fine = $vF }; Show-Info $err 'Warning'; Update-TabellaReport; return }
    if ($nuovo) {
        [void]$dati.Manuali.Add($m)
        if (-not $ricavata) { [void]$dati.Esclusioni.Add([pscustomobject]@{ Inizio = $riga.Inizio; Fine = $riga.Fine }) }
    } elseif ($m.Inizio -ne $vI -or $m.Fine -ne $vF) {
        [void]$dati.Esclusioni.Add([pscustomobject]@{ Inizio = $vI; Fine = $vF })
    }
    if ($col -eq 'Ragione sociale' -and $m.RS) { Add-Appresa $m.Percorsi $m.RS; Add-AziendaMemoria $m.RS }
    if ($SenzaAggiornare) { return }
    Save-DatiOperatore $dati
    Update-TabellaReport
    $Script:StatoLbl.Text = 'Modifica salvata alle ' + (Get-Date -Format 'HH:mm:ss'); $Script:StatoLbl.BackColor = $Script:Verdino
}

function Get-IdSelezionati {
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($row in $Script:CtxRep.Dgv.SelectedRows) { $ids.Add([string]$row.DataBoundItem.Row['Id']) }
    if ($ids.Count -eq 0 -and $Script:CtxRep.Dgv.CurrentRow) { $ids.Add([string]$Script:CtxRep.Dgv.CurrentRow.DataBoundItem.Row['Id']) }
    return ,$ids
}

function Remove-RigheSelezionate {
    param($idsDati = $null, [switch]$SenzaConferma)
    $ids = $(if ($null -ne $idsDati) { @($idsDati) } else { Get-IdSelezionati })
    if ($ids.Count -gt 0) { $Script:CtxRep.Dgv.ClearSelection() }
    $dati = $Script:DatiVista
    $pianiSel = @($ids | Where-Object { $_ -like 'Q*' })
    if ($pianiSel.Count -and [Windows.Forms.MessageBox]::Show($(if ($pianiSel.Count -eq 1) { 'Sei sicuro di eliminare questa riga?' } else { 'Sei sicuro di eliminare queste ' + $pianiSel.Count + ' righe?' }), $Script:AppNome, 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
    if ($pianiSel.Count) {
        foreach ($id in $pianiSel) { $p = Get-Piano $id; if ($p) { $p.Stato = 'Eliminata'; if (-not $p.Priorita) { $p.Priorita = 'E' } } }
        Save-DatiOperatore $dati; Update-TabellaReport
        $ids = @($ids | Where-Object { $_ -notlike 'Q*' })
        if ($ids.Count -eq 0) { return }
    }
    $daTogliere = @(); foreach ($id in $ids) { $r = Get-RigaReport $id; if ($r -and -not ($r.Modificato -ne 'SI' -and $r.Id -like 'P*')) { $daTogliere += $r } }
    if ($daTogliere.Count -eq 0) { Show-Info 'Selezionare una o più righe di attività (le pause non si eliminano).'; return }
    $dom = $(if ($daTogliere.Count -eq 1) { 'Sei sicuro di eliminare questa riga?' } else { 'Sei sicuro di eliminare queste ' + $daTogliere.Count + ' righe?' })
    if (-not $SenzaConferma) {
        $ris = [Windows.Forms.MessageBox]::Show(($dom + "`n`nIl tempo eliminato diventa pausa."), $Script:AppNome, 'YesNo', 'Question', 'Button2')
        if ($ris -ne 'Yes') { return }
    }
    foreach ($r in $daTogliere) {
        $m = $null; foreach ($x in $dati.Manuali) { if ($x.Id -eq $r.Id) { $m = $x } }
        if ($m) { $dati.Manuali.Remove($m) }
        [void]$dati.Esclusioni.Add([pscustomobject]@{ Inizio = $r.Inizio; Fine = $r.Fine })
    }
    Save-DatiOperatore $dati
    if ($Script:PersonaliSelezionate) { $Script:PersonaliSelezionate = $false; $Script:BtnPers.Text = 'Seleziona le attività personali'; Set-LarghezzaTasto $Script:BtnPers 18 }
    Update-TabellaReport
}

function Show-DialogoRiga {
    # Aggiungi / Pianifica: con orari = attività svolta (anche a PC spento); senza orari = attività pianificata (in alto)
    param($Prefill = $null)
    $sel = $null; $ids = Get-IdSelezionati; if ($ids.Count -and $null -eq $Prefill) { $sel = Get-RigaReport $ids[0] }
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Aggiungi / Pianifica attività'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.AutoScroll = $true
    $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(760, 600); $f.Font = New-Object Drawing.Font($Script:NomeFont, 9)
    $nota = New-Object Windows.Forms.Label; $nota.ForeColor = $Script:Grigio; $nota.SetBounds(10, 6, 730, 30)
    $nota.Text = 'Giorno ' + $Script:DatiVista.Data.ToString('dd/MM/yyyy') + '. CON gli orari = attività svolta (anche a PC spento, es. sopralluogo). SENZA orari = attività pianificata: va in alto e si collega da sola alle attività dello stesso cliente. L''attività è il tasto scelto qui sotto.'
    $f.Controls.Add($nota)
    $campi = @{}
    $y = 38
    $riga = { param($etichetta, $chiave, $x, $w, $lx) $l = New-Object Windows.Forms.Label; $l.Text = $etichetta; $l.SetBounds($lx, ($y + 3), ($x - $lx - 4), 20); $t = New-Object Windows.Forms.TextBox; $t.SetBounds($x, $y, $w, 22); $f.Controls.AddRange(@($l, $t)); $campi[$chiave] = $t }
    & $riga 'Ora inizio' 'Inizio' 110 70 10; & $riga 'Ora fine' 'Fine' 270 70 200; & $riga 'Tempo previsto' 'Pres' 450 70 350
    $y += 28; & $riga 'Azienda' 'RS' 110 630 10
    $y += 28; & $riga 'Luogo' 'Luogo' 110 630 10
    $y += 28; & $riga 'Miei appunti' 'Doc' 110 630 10
    $campi.RS.AutoCompleteMode = 'SuggestAppend'; $campi.RS.AutoCompleteSource = 'CustomSource'; $campi.RS.AutoCompleteCustomSource = (Get-AziendeSuggerite)
    if ($sel) { $campi.Inizio.Text = $sel.Inizio.ToString('HH:mm'); $campi.Fine.Text = $sel.Fine.ToString('HH:mm') }
    if ($Prefill) { foreach ($k in @('Inizio', 'Fine', 'Pres', 'RS', 'Luogo', 'Doc')) { if ($Prefill.ContainsKey($k)) { $campi[$k].Text = [string]$Prefill[$k] } } }
    $y += 30
    $lpr = New-Object Windows.Forms.Label; $lpr.Text = 'Priorità'; $lpr.SetBounds(10, $y + 6, 96, 20); $f.Controls.Add($lpr)
    $sceltaR = New-SceltaPriorita $f 110 $y
    foreach ($t in $sceltaR.Tasti) { $t.Size = New-Object Drawing.Size(40, 28); $t.Left = 110 + 44 * $sceltaR.Tasti.IndexOf($t); $t.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold) }
    $sceltaR.Etichetta.Left = 110 + 44 * 5 + 6
    $y += 32
    $lt = New-Object Windows.Forms.Label; $lt.Text = 'Tipo di attività (clic sul tasto):'; $lt.Font = New-Object Drawing.Font($Script:NomeFont, 9, [Drawing.FontStyle]::Bold); $lt.SetBounds(10, $y, 400, 18)
    $f.Controls.Add($lt)
    $cat = New-PannelloCategorie $null '' $true 720 -Multipla
    $cat.Panel.Location = New-Object Drawing.Point(8, ($y + 18))
    $f.Controls.Add($cat.Panel)
    $avv = New-Object Windows.Forms.Label; $avv.AutoSize = $true; $avv.ForeColor = [Drawing.Color]::FromArgb(192, 0, 0); $avv.Font = New-Object Drawing.Font($Script:NomeFont, 9, [Drawing.FontStyle]::Bold)
    $avv.Text = 'Se possibile sarebbe meglio dividere le attività'; $avv.Visible = $false; $avv.Location = New-Object Drawing.Point(300, $y)
    $f.Controls.Add($avv)
    $cat.Avviso = $avv
    $cat.AlCambio = { param($nome, $cx) $cx.Avviso.Visible = ($cx.Scelte.Count -gt 1) }
    if ($Prefill -and $Prefill.Scelte) { foreach ($t in $cat.Tasti) { if (@($Prefill.Scelte) -contains $t.Tag.Nome) { $t.Checked = $true } } }
    $ok = New-Pulsante ((Get-Ico 0x2795) + '  Aggiungi') $true
    $an = New-Pulsante 'Annulla'
    $ok.DialogResult = 'OK'; $an.DialogResult = 'Cancel'
    $f.AcceptButton = $ok; $f.CancelButton = $an
    $f.Controls.AddRange(@($ok, $an))
    $f.Tag = @{ Cat = $cat; Ok = $ok; An = $an }
    $f.Add_Shown({
        param($s, $e)
        $g = $s.Tag
        $yy = $g.Cat.Panel.Bottom + 8
        $g.An.Location = New-Object Drawing.Point(($s.ClientSize.Width - $g.An.Width - 16), $yy)
        $g.Ok.Location = New-Object Drawing.Point(($g.An.Left - $g.Ok.Width - 8), $yy)
        $s.ClientSize = New-Object Drawing.Size($s.ClientSize.Width, [Math]::Min($yy + $g.Ok.Height + 12, [Windows.Forms.Screen]::FromControl($s).WorkingArea.Height - 40))
    })
    if ($f.ShowDialog($Script:FR) -ne 'OK') { return }
    $dati = $Script:DatiVista
    $luogo = $campi.Luogo.Text.Trim()
    if ($cat.Scelte.Count -eq 0) { Show-Info 'Scegliere l''attività con un clic sul tasto del tipo.' 'Warning'; return }
    $desc = (@($cat.Scelte) -join ' + ')
    $rs = $campi.RS.Text.Trim(); if ($rs) { Add-AziendaMemoria $rs }
    $tipo = $(if ($cat.Scelta) { [string]$cat.Scelta } else { 'Varie' })
    $att = $desc + $(if ($luogo) { ' - Luogo: ' + $luogo } else { '' })
    $Script:CtxRep.AzzeraOrdine = $true
    if (-not $campi.Inizio.Text.Trim() -and -not $campi.Fine.Text.Trim()) {
        # attività pianificata
        $min = ConvertTo-Minuti $campi.Pres.Text
        if ($null -eq $min) { Show-Info 'Tempo previsto: scrivere HH:MM oppure minuti (es. 01:30 o 90).' 'Warning'; return }
        [void]$dati.Piani.Add([pscustomobject]@{ Id = ('Q' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Priorita = $sceltaR.Valore; RS = $rs; Attivita = $att; Presunto = [string]$min; Stato = ''; Tipo = $(if ($cat.Scelta) { $tipo } else { '' }) })
        Save-DatiOperatore $dati; Update-TabellaReport
        $Script:StatoLbl.Text = 'Attività pianificata: ' + $att; $Script:StatoLbl.BackColor = $Script:Verdino
        return
    }
    $ti = Convert-OraTesto $campi.Inizio.Text; $tf = Convert-OraTesto $campi.Fine.Text
    if ($null -eq $ti -or $null -eq $tf) { Show-Info 'Orari non validi: scrivere HH:MM (es. 08:30), oppure lasciarli vuoti per pianificare.' 'Warning'; return }
    $i = $dati.Data.Add($ti); $fi = $dati.Data.Add($tf)
    if ($fi -le $i) { Show-Info 'L''ora di fine deve essere successiva all''ora di inizio.' 'Warning'; return }
    $sovr = Get-ManualiSovrapposte $dati.Manuali $i $fi
    if ($sovr.Count) {
        $el = @($sovr | ForEach-Object { '- ' + $_.Inizio.ToString('HH:mm') + '-' + $_.Fine.ToString('HH:mm') + ' ' + $_.Attivita }) -join "`n"
        $scelta = Show-SceltaTre ("Le ore inserite si sovrappongono a righe inserite in precedenza:`n" + $el) @('Aggiungi comunque - vale quello che ho scritto, riduci il tempo delle altre attività', 'Modifica gli orari', 'Annulla')
        if ($scelta -eq 1) {
            Show-DialogoRiga @{ Inizio = $campi.Inizio.Text; Fine = $campi.Fine.Text; Pres = $campi.Pres.Text; RS = $campi.RS.Text; Luogo = $campi.Luogo.Text; Doc = $campi.Doc.Text; Scelte = @($cat.Scelte) }
            return
        }
        if ($scelta -ne 0) { return }
        $dati.Manuali = Remove-SovrapposizioneManuali $dati.Manuali $i $fi
    }
    if (-not $rs) { $rs = 'SAFETIA' }
    [void]$dati.Manuali.Add([pscustomobject]@{ Id = ('M' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Inizio = $i; Fine = $fi; RS = $rs
        Attivita = $att; Documenti = $campi.Doc.Text.Trim(); Tipo = $tipo; Percorsi = ''; Capo = $(if ($rs -match '^(?i)safetia') { 'SI' } else { 'NO' }); Priorita = $sceltaR.Valore; Piano = ''; Approvata = 'SI'; Luogo = $luogo })
    Save-DatiOperatore $dati
    Update-TabellaReport
    $Script:StatoLbl.Text = 'Attività aggiunta: ' + $i.ToString('HH:mm') + '-' + $fi.ToString('HH:mm') + ' ' + $att; $Script:StatoLbl.BackColor = $Script:Verdino
}

function Show-CambiaGiorno {
    # calendario per scegliere il giorno da vedere, modificare o inviare
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Cambia giorno'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.StartPosition = 'CenterParent'
    $f.Font = New-Object Drawing.Font($Script:NomeFont, 10); $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'; $f.Padding = New-Object Windows.Forms.Padding(10)
    $cal = New-Object Windows.Forms.MonthCalendar; $cal.MaxSelectionCount = 1; $cal.SetDate($Script:DatiVista.Data); $cal.MaxDate = (Get-Date).Date.AddDays(30)
    $cal.Location = New-Object Drawing.Point(10, 10)
    # giorni con attività in grassetto
    $giorni = @(); if (Test-Path -LiteralPath $Script:GiorniDir) { foreach ($d in (Get-ChildItem -LiteralPath $Script:GiorniDir -Directory)) { $g = [datetime]::MinValue; if ([datetime]::TryParseExact($d.Name, 'yyyy-MM-dd', $Script:CultInv, 'None', [ref]$g)) { $giorni += $g } } }
    $cal.BoldedDates = [datetime[]]$giorni
    $ok = New-Pulsante 'Apri il giorno' $true; $ok.DialogResult = 'OK'; $an = New-Pulsante 'Annulla'; $an.DialogResult = 'Cancel'
    $pb = New-Object Windows.Forms.FlowLayoutPanel; $pb.AutoSize = $true; $pb.Location = New-Object Drawing.Point(10, 200); $pb.Controls.AddRange(@($ok, $an))
    $f.Controls.AddRange(@($cal, $pb)); $f.AcceptButton = $ok; $f.CancelButton = $an
    $f.Add_Shown({ param($s, $e) $s.Controls[1].Top = $s.Controls[0].Bottom + 8 })
    if ($f.ShowDialog($Script:FR) -ne 'OK') { return }
    $d = $cal.SelectionStart.Date
    Show-Report $d
    $inv = Get-InvioGiorno $d
    if ($inv) { Show-Info ("Il Diario del " + $d.ToString('dd/MM/yyyy') + " è già stato inviato (" + ($inv -replace 'T', ' ore ') + ").`nSi può comunque modificare e inviare di nuovo.") }
}

function Show-SceltaTre {
    # Finestra con un messaggio e un tasto per ogni scelta (restituisce l'indice; -1 se chiusa)
    param([string]$testo, [string[]]$scelte)
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = $Script:AppNome; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false; $f.StartPosition = 'CenterParent'
    $f.Font = New-Object Drawing.Font($Script:NomeFont, 9.5); $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'; $f.Padding = New-Object Windows.Forms.Padding(12)
    $fl = New-Object Windows.Forms.FlowLayoutPanel; $fl.FlowDirection = 'TopDown'; $fl.AutoSize = $true; $fl.WrapContents = $false
    $l = New-Object Windows.Forms.Label; $l.AutoSize = $true; $l.MaximumSize = New-Object Drawing.Size(560, 0); $l.Text = $testo; $l.Margin = New-Object Windows.Forms.Padding(3, 3, 3, 10)
    $fl.Controls.Add($l)
    $f.Tag = @{ N = -1 }
    for ($k = 0; $k -lt $scelte.Count; $k++) {
        $b = New-Pulsante $scelte[$k] ($k -eq 0); $b.MinimumSize = New-Object Drawing.Size(560, 30); $b.Width = [Math]::Max(560, $b.Width); $b.TextAlign = 'MiddleLeft'
        $b.Tag = @{ N = $k; F = $f }; $b.Add_Click({ param($s, $e) $s.Tag.F.Tag.N = $s.Tag.N; $s.Tag.F.Close() })
        $fl.Controls.Add($b)
    }
    $f.Controls.Add($fl)
    [void]$f.ShowDialog($Script:FR)
    return [int]$f.Tag.N
}

function Show-SceltaTipo {
    # Classifica le righe selezionate con un clic sul tasto del tipo di attività
    $ids = Get-IdSelezionati
    if ($ids.Count -eq 0) { Show-Info 'Selezionare prima una o più righe.'; return }
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Tipo di attività per ' + $ids.Count + ' righe'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(760, 480); $f.Font = New-Object Drawing.Font($Script:NomeFont, 9)
    $cat = New-PannelloCategorie $null '' $true 720
    $cat.Panel.Location = New-Object Drawing.Point(12, 8)
    $cat.Form = $f
    $cat.AlCambio = { param($nome, $cx) $cx.Form.DialogResult = 'OK'; $cx.Form.Close() }
    $an = New-Pulsante 'Annulla'; $an.DialogResult = 'Cancel'; $f.CancelButton = $an
    $f.Controls.AddRange(@($cat.Panel, $an))
    $f.Tag = @{ Cat = $cat; An = $an }
    $f.Add_Shown({ param($s, $e) $g = $s.Tag; $g.An.Location = New-Object Drawing.Point(($s.ClientSize.Width - $g.An.Width - 24), ($g.Cat.Panel.Bottom + 12)); $s.ClientSize = New-Object Drawing.Size($s.ClientSize.Width, ($g.Cat.Panel.Bottom + 60)) })
    if ($f.ShowDialog($Script:FR) -ne 'OK' -or -not $cat.Scelta) { return }
    $tipo = [string]$cat.Scelta
    foreach ($id in $ids) { if ($id -like 'Q*') { $p = Get-Piano $id; if ($p) { $p | Add-Member -NotePropertyName Tipo -NotePropertyValue $tipo -Force } } }
    $inizi = @(); foreach ($id in $ids) { $r = Get-RigaReport $id; if ($r) { $inizi += $r.Inizio } }
    foreach ($ini in $inizi) {
        $r = $null; foreach ($x in $Script:ReportVista.Righe) { if ($x.Inizio -eq $ini) { $r = $x } }
        if ($r) { Apply-Modifica $r.Id 'Tipo' $tipo -SenzaAggiornare }
    }
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
}

function Set-PrioritaCopiata {
    # Clic sulla lettera: si seleziona (e va sulle righe selezionate in tabella); di nuovo clic: si deseleziona
    param([string]$lettera, [switch]$SoloTasti)
    $togli = ($Script:PrioritaCopiata -eq $lettera)
    $Script:PrioritaCopiata = $(if ($togli) { '' } else { $lettera })
    Update-TastiPriorita
    if ($SoloTasti) { return }
    $ids = New-Object System.Collections.Generic.List[string]
    foreach ($row in $Script:CtxRep.Dgv.SelectedRows) { $ids.Add([string]$row.DataBoundItem.Row['Id']) }
    if ($ids.Count -gt 0) { Set-PrioritaRighe $ids $Script:PrioritaCopiata; return }
    $Script:StatoLbl.Text = $(if ($Script:PrioritaCopiata) { 'Priorità ' + $lettera + ' selezionata: clic sulle celle Priorità per assegnarla (di nuovo clic sulla lettera per deselezionarla).' } else { 'Priorità deselezionata.' })
    $Script:StatoLbl.BackColor = $Script:ArancioChiaro
}

function Update-TastiPriorita {
    # stessa selezione nel pannello principale e nelle finestre aperte
    foreach ($k in $Script:TastiPriorita.Keys) {
        $b = $Script:TastiPriorita[$k]
        $b.FlatAppearance.BorderSize = $(if ($k -eq $Script:PrioritaCopiata) { 4 } else { 0 }); $b.FlatAppearance.BorderColor = [Drawing.Color]::Black
    }
    foreach ($st in @($Script:SceltePrioritaAperte)) {
        if ($null -eq $st) { continue }
        foreach ($t in $st.Tasti) { if (-not $t.IsDisposed) { $sel = ($t.Tag.K -eq $Script:PrioritaCopiata); $t.Checked = $sel; $t.FlatAppearance.BorderSize = $(if ($sel) { 2 } else { 1 }); $t.Text = $(if ($sel) { [char]0x2713 + $t.Tag.K } else { $t.Tag.K }) } }
        $st.Valore = $Script:PrioritaCopiata
    }
}

function Set-PrioritaRighe {
    param($ids, [string]$lettera)
    $ids = @($ids | Where-Object { $_ })
    if ($ids.Count -eq 0) { return }
    $piani = @($ids | Where-Object { $_ -like 'Q*' })
    foreach ($id in $piani) { $p = Get-Piano $id; if ($p) { $p.Priorita = $lettera; Sync-PrioritaPiano $p } }
    if ($piani.Count) { Save-DatiOperatore $Script:DatiVista }
    $inizi = @(); foreach ($id in $ids) { if ($id -like 'Q*') { continue }; $r = Get-RigaReport $id; if ($r -and -not ($r.Modificato -ne 'SI' -and $r.Id -like 'P*')) { $inizi += $r.Inizio } }
    foreach ($ini in $inizi) {
        $r = $null; foreach ($x in $Script:ReportVista.Righe) { if ($x.Inizio -eq $ini) { $r = $x } }
        if ($r) { Apply-Modifica $r.Id 'Priorità' $lettera -SenzaAggiornare }
    }
    # la riga va subito al suo posto: A in alto, poi B, C, D, E
    $Script:CtxRep.AzzeraOrdine = $true
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
    $Script:StatoLbl.Text = 'Priorità ' + $(if ($lettera) { $lettera } else { 'tolta' }) + ' salvata: righe riordinate A, B, C, D, E.'; $Script:StatoLbl.BackColor = $Script:Verdino
}

function Set-PrioritaSelezionati { param([string]$lettera) Set-PrioritaRighe @(Get-IdSelezionati) $lettera }

function New-SceltaPriorita {
    # Tasti A-E per le finestre (facoltativa): parte dalla lettera selezionata nel pannello principale; di nuovo clic = deseleziona
    param($form, [int]$x, [int]$y)
    $st = @{ Valore = [string]$Script:PrioritaCopiata; Tasti = @() }
    $Script:SceltePrioritaAperte = @(@($Script:SceltePrioritaAperte | Where-Object { $_ -and -not ($_.Tasti | Where-Object { $_.IsDisposed }) }) + $st)
    foreach ($k in @('A', 'B', 'C', 'D', 'E')) {
        $b = New-Object Windows.Forms.CheckBox; $b.Appearance = 'Button'; $b.FlatStyle = 'Flat'; $b.Text = $k; $b.TextAlign = 'MiddleCenter'
        $b.Font = New-Object Drawing.Font($Script:NomeFont, 12, [Drawing.FontStyle]::Bold); $b.SetBounds($x, $y, 44, 34); $b.BackColor = $Script:ColoriPriorita[$k]
        $b.ForeColor = $(if ($k -eq 'C') { [Drawing.Color]::Black } else { $Script:Bianco }); $b.FlatAppearance.CheckedBackColor = $Script:ColoriPriorita[$k]
        $b.FlatAppearance.BorderSize = 1; $b.FlatAppearance.BorderColor = [Drawing.Color]::Black
        $b.Tag = @{ K = $k; S = $st }
        if ($k -eq $st.Valore) { $b.Checked = $true; $b.FlatAppearance.BorderSize = 2 }
        $b.Add_Click({ param($s, $e) Set-PrioritaCopiata $s.Tag.K -SoloTasti; if ($s.Tag.S.Etichetta) { $s.Tag.S.Etichetta.Text = $(if ($Script:PrioritaCopiata) { $Script:TestiPriorita[$Script:PrioritaCopiata] } else { '(facoltativa)' }) } })
        $st.Tasti += $b; $form.Controls.Add($b); $x += 50
    }
    $le = New-Object Windows.Forms.Label; $le.Text = '(facoltativa)'; $le.SetBounds($x + 8, $y + 6, 330, 22); $le.ForeColor = $Script:Grigio; $form.Controls.Add($le); $st.Etichetta = $le
    return $st
}

function Show-DialogoPiano {
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Pianifica attività da fare'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(760, 330); $f.Font = New-Object Drawing.Font($Script:NomeFont, 10)
    $lp = New-Object Windows.Forms.Label; $lp.Text = 'Priorità'; $lp.SetBounds(14, 16, 140, 22)
    $f.Controls.Add($lp)
    $sceltaP = New-SceltaPriorita $f 160 10
    $campi = @{}; $y = 56
    foreach ($c in @(@('Ragione sociale', 'RS'), @('Che cosa', 'Att'), @('Tempo presunto (HH:MM)', 'Pres'))) {
        $l = New-Object Windows.Forms.Label; $l.Text = $c[0]; $l.SetBounds(14, $y + 3, 145, 22)
        $t = New-Object Windows.Forms.TextBox; $t.SetBounds(160, $y, 560, 26)
        $f.Controls.AddRange(@($l, $t)); $campi[$c[1]] = $t; $y += 36
    }
    $nota = New-Object Windows.Forms.Label; $nota.Text = 'Durante la giornata selezionare le righe svolte e premere "Collega a pianificata": il tempo consuntivo si calcola da solo.'
    $nota.SetBounds(14, $y + 2, 710, 40); $nota.ForeColor = $Script:Grigio; $f.Controls.Add($nota)
    $ok = New-Pulsante ((Get-Ico 0x2795) + '  Pianifica') $true; $ok.Location = New-Object Drawing.Point(480, 236); $ok.DialogResult = 'OK'
    $an = New-Pulsante 'Annulla'; $an.Location = New-Object Drawing.Point(626, 236); $an.DialogResult = 'Cancel'
    $f.AcceptButton = $ok; $f.CancelButton = $an; $f.Controls.AddRange(@($ok, $an))
    if ($f.ShowDialog($Script:FR) -ne 'OK') { return }
    if (-not $campi.Att.Text.Trim()) { Show-Info 'Scrivere che cosa c''è da fare.' 'Warning'; return }
    $min = ConvertTo-Minuti $campi.Pres.Text
    if ($null -eq $min) { Show-Info 'Tempo presunto: scrivere HH:MM oppure minuti (es. 01:30 o 90).' 'Warning'; return }
    [void]$Script:DatiVista.Piani.Add([pscustomobject]@{ Id = ('Q' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Priorita = $sceltaP.Valore; RS = $campi.RS.Text.Trim()
        Attivita = $campi.Att.Text.Trim(); Presunto = [string]$min; Stato = '' })
    $Script:CtxRep.AzzeraOrdine = $true
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
}

function Show-CollegaPiano {
    $ids = @(Get-IdSelezionati | Where-Object { $_ -notlike 'Q*' })
    $righe = @(); foreach ($id in $ids) { $r = Get-RigaReport $id; if ($r -and -not ($r.Modificato -ne 'SI' -and $r.Id -like 'P*')) { $righe += $r } }
    if ($righe.Count -eq 0) { Show-Info 'Selezionare le righe svolte (con orario) da collegare a un''attività pianificata.'; return }
    $attivi = @($Script:PianiVista | Where-Object { @('Eliminata', 'Rimandata') -notcontains $_.Stato })
    if ($attivi.Count -eq 0) { Show-Info 'Nessuna attività pianificata per questo giorno: usare prima "Pianifica attività".'; return }
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Collega ' + $righe.Count + ' righe a un''attività pianificata'; $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(760, 460); $f.Font = New-Object Drawing.Font($Script:NomeFont, 10)
    $fl = New-Object Windows.Forms.FlowLayoutPanel; $fl.Dock = 'Fill'; $fl.FlowDirection = 'TopDown'; $fl.WrapContents = $false; $fl.AutoScroll = $true; $fl.Padding = New-Object Windows.Forms.Padding(8)
    $f.Tag = @{ Scelta = $null }
    foreach ($p in ($attivi | Sort-Object { Get-RangoPriorita $_.Priorita })) {
        $b = New-Object Windows.Forms.Button; $b.FlatStyle = 'Flat'; $b.AutoSize = $true; $b.MinimumSize = New-Object Drawing.Size(700, 40); $b.TextAlign = 'MiddleLeft'
        $b.Text = '  ' + $(if ($p.Priorita) { $p.Priorita } else { '-' }) + '   ' + $(if ($p.RS) { $p.RS + ' - ' } else { '' }) + $p.Attivita + '   (presunto ' + (Format-Minuti $p.Presunto) + ')'
        $b.BackColor = $Script:Bianco; if ($p.Priorita) { $b.FlatAppearance.BorderColor = $Script:ColoriPriorita[$p.Priorita]; $b.FlatAppearance.BorderSize = 3 }
        $b.Tag = @{ Id = $p.Id; Form = $f }
        $b.Add_Click({ param($s, $e) $s.Tag.Form.Tag.Scelta = $s.Tag.Id; $s.Tag.Form.DialogResult = 'OK'; $s.Tag.Form.Close() })
        $fl.Controls.Add($b)
    }
    $f.Controls.Add($fl)
    if ($f.ShowDialog($Script:FR) -ne 'OK' -or -not $f.Tag.Scelta) { return }
    $idPiano = [string]$f.Tag.Scelta
    foreach ($ini in @($righe | ForEach-Object { $_.Inizio })) {
        $r = $null; foreach ($x in $Script:ReportVista.Righe) { if ($x.Inizio -eq $ini) { $r = $x } }
        if ($r) { Apply-Modifica $r.Id 'Piano' $idPiano -SenzaAggiornare }
    }
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
}

function Switch-StatoPiano {
    $ids = @(Get-IdSelezionati | Where-Object { $_ -like 'Q*' })
    if ($ids.Count -eq 0) { Show-Info 'Selezionare una o più attività pianificate.'; return }
    foreach ($id in $ids) { $p = Get-Piano $id; if ($p) { $p.Stato = $(if ($p.Stato -eq 'Fatta') { '' } else { 'Fatta' }) } }
    Save-DatiOperatore $Script:DatiVista; Update-TabellaReport
}

function Move-PianiDomani {
    $ids = @(Get-IdSelezionati | Where-Object { $_ -like 'Q*' })
    if ($ids.Count -eq 0) { Show-Info 'Selezionare le attività pianificate da riportare al giorno dopo.'; return }
    $domani = Get-DatiGiorno $Script:DatiVista.Data.AddDays(1)
    $n = 0
    foreach ($id in $ids) {
        $p = Get-Piano $id
        if (-not $p -or $p.Stato -eq 'Fatta') { continue }
        $p.Stato = 'Rimandata'
        [void]$domani.Piani.Add([pscustomobject]@{ Id = ('Q' + [guid]::NewGuid().ToString('N').Substring(0, 8)); Priorita = $p.Priorita; RS = $p.RS; Attivita = $p.Attivita; Presunto = $p.Presunto; Stato = '' })
        $n++
    }
    Save-DatiOperatore $domani; Save-DatiOperatore $Script:DatiVista; Update-TabellaReport
    Show-Info ([string]$n + ' attività riportate a ' + $domani.Data.ToString('dd/MM/yyyy') + '.')
}

function Show-Legenda {
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'SAFETIA - Diario del giorno - Legenda tasti - Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev
    $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(1150, 760); $f.Font = New-Object Drawing.Font($Script:NomeFont, 10); $f.Icon = $Script:IconaApp
    $t = New-Object System.Data.DataTable 'Legenda'
    foreach ($c in @('Gruppo', 'Icona', 'Tasto', 'Descrizione', 'Simbolo')) { [void]$t.Columns.Add($c, [string]) }
    foreach ($r in (Get-LegendaTasti)) {
        $n = $t.NewRow(); $n['Gruppo'] = $r.Gruppo; $n['Tasto'] = $r.Tasto; $n['Descrizione'] = $r.Descrizione; $n['Simbolo'] = $r.Icona
        $n['Icona'] = [string]$r.Icona
        $t.Rows.Add($n)
    }
    $ctx = New-GrigliaFiltrata 'Legenda' @() @{} @('Simbolo') @() @()
    $ctx.Pesi = @{ 'Gruppo' = 18; 'Icona' = 5; 'Tasto' = 22; 'Descrizione' = 55 }; $ctx.Dgv.ScrollBars = 'Vertical'
    $ctx.Dgv.Add_CellPainting({
        param($s, $e)
        if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0 -or $s.Columns[$e.ColumnIndex].Name -ne 'Icona') { return }
        $sel = ($e.State -band [Windows.Forms.DataGridViewElementStates]::Selected) -ne 0
        $e.PaintBackground($e.CellBounds, $sel)
        $ic = [string]$e.Value
        $img = $(if ($ic -match '^[A-E]$') { Get-ImmagineLettera $ic 24 } elseif ($ic -and $ic -ne '-') { Get-ImmagineIcona $ic 24 (Get-ColoreIcona $ic) } else { $null })
        if ($img) { $lw = $img.Width; $e.Graphics.DrawImage($img, ($e.CellBounds.X + [int](($e.CellBounds.Width - $lw) / 2)), ($e.CellBounds.Y + 3), $lw, $lw) }
        $e.Handled = $true
    })
    $ctx.Dgv.Add_CellFormatting({
        param($s, $e)
        if ($e.RowIndex -lt 0) { return }
        $nome = $s.Columns[$e.ColumnIndex].Name
        $row = $s.Rows[$e.RowIndex].DataBoundItem.Row
        if ($nome -eq 'Tasto') {
            $e.CellStyle.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold)
            switch ([string]$row['Tasto']) {
                'Riga grigia' { $e.CellStyle.BackColor = $Script:GrigioPausa }
                'Riga azzurra' { $e.CellStyle.BackColor = $Script:AzzurroTel }
                'Riga gialla' { $e.CellStyle.BackColor = [Drawing.Color]::FromArgb(255, 248, 225) }
                'Testo in corsivo' { $e.CellStyle.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Italic) }
            }
        }
    })
    $pb = New-Object Windows.Forms.FlowLayoutPanel; $pb.Dock = 'Bottom'; $pb.Height = 46; $pb.FlowDirection = 'RightToLeft'; $pb.BackColor = $Script:Grigio
    $bc = New-Pulsante 'Chiudi'; $bc.DialogResult = 'Cancel'
    $bx = New-Pulsante ((Get-Ico 0x1F4CA) + '  Esporta in Excel') $true
    $bx.Tag = $ctx
    $bx.Add_Click({ param($s, $e) Invoke-Sicuro { Export-LegendaExcel $s.Tag.Filtrata } 'Esporta legenda in Excel' })
    $pb.Controls.AddRange(@($bc, $bx))
    $f.Controls.Add($ctx.Dgv); $f.Controls.Add($pb); $f.CancelButton = $bc
    $ctx.Sorgente = $t
    $f.Add_Shown({ param($s, $e) Update-Filtri $s.Tag }); $f.Tag = $ctx
    [void]$f.ShowDialog($Script:FR)
}

function Export-LegendaExcel {
    param($tabella)
    if ($null -eq $tabella -or $tabella.Rows.Count -eq 0) { Show-Info 'Nessuna riga da esportare.'; return }
    $cart = $Script:TxtCartella.Text.Trim()
    if (-not (Test-Path -LiteralPath $cart)) { [void](New-Item -ItemType Directory -Path $cart -Force) }
    $ora = Get-Date
    $perc = Join-Path $cart ('Diario - legenda tasti (' + $ora.ToString('yyyy-MM-dd_HH-mm') + ').xlsx')
    $Fr = New-Object System.Collections.ArrayList
    [void]$Fr.Add(@((New-Cella 'SAFETIA - Diario del giorno - Legenda tasti' 'Titolo')))
    [void]$Fr.Add(@((New-Cella ('Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev) 'Grigio')))
    [void]$Fr.Add(@((New-Cella ('Ultimo export: ' + $ora.ToString('yyyy-MM-ddTHH:mm')) 'Grigio')))
    [void]$Fr.Add($null)
    [void]$Fr.Add(@((New-Cella 'Gruppo' 'Intestazione'), (New-Cella 'Icona' 'Intestazione'), (New-Cella 'Tasto' 'Intestazione'), (New-Cella 'Descrizione' 'Intestazione')))
    foreach ($x in $tabella.Rows) {
        $sim = [string]$x['Simbolo']
        [void]$Fr.Add(@((New-Cella ([string]$x['Gruppo']) 'Testo'), (New-Cella $sim $(if ($sim -match '^[A-E]$') { 'P' + $sim } else { 'Testo' })), (New-Cella ([string]$x['Tasto']) 'Testo'), (New-Cella ([string]$x['Descrizione']) 'Testo')))
    }
    $I = New-Object System.Collections.ArrayList
    [void]$I.Add(@((New-Cella 'Impostazioni' 'Titolo'))); [void]$I.Add($null)
    [void]$I.Add(@((New-Cella 'Cartella di salvataggio' 'Grassetto'), (New-Cella $cart)))
    [void]$I.Add(@((New-Cella 'Ultimo export:' 'Grassetto'), (New-Cella $ora.ToString('yyyy-MM-ddTHH:mm'))))
    Write-Xlsx $perc @(@{ Nome = 'Legenda tasti'; Righe = $Fr; Larghezze = @(30, 8, 34, 90) }, @{ Nome = 'Impostazioni'; Righe = $I; Larghezze = @(26, 70) })
    Write-Log ('Legenda esportata: ' + $perc)
    if ([Windows.Forms.MessageBox]::Show("Legenda esportata:`n$perc`n`nAprire la cartella?", $Script:AppNome, 'YesNo', 'Information') -eq 'Yes') { Start-Process explorer.exe -ArgumentList ('/select,"' + $perc + '"') }
}

function Show-Segnalazione {
    # Segnalazione per migliorare il programma: testo, immagini dagli appunti, allegati, trascinamento
    $ora = Get-Date
    $cart = Join-Path (Join-Path $Script:TxtCartella.Text.Trim() 'Segnalazioni') $ora.ToString('yyyy-MM-dd_HH-mm-ss')
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Segnalazione per migliorare questo software'; $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(900, 680)
    $f.Font = New-Object Drawing.Font($Script:NomeFont, 10); $f.Icon = $Script:IconaApp; $f.AllowDrop = $true; $f.KeyPreview = $true
    $st = @{ Allegati = (New-Object System.Collections.ArrayList); Cartella = $cart; N = 0 }
    $f.Tag = $st
    $l1 = New-Object Windows.Forms.Label; $l1.Text = 'Descrivi il problema o il miglioramento (cosa fai, cosa succede, cosa ti aspetti):'; $l1.SetBounds(14, 10, 860, 22)
    $tx = New-Object Windows.Forms.TextBox; $tx.Multiline = $true; $tx.ScrollBars = 'Vertical'; $tx.SetBounds(14, 34, 856, 200); $tx.AcceptsReturn = $true
    $l2 = New-Object Windows.Forms.Label; $l2.SetBounds(14, 242, 860, 40); $l2.ForeColor = $Script:Grigio
    $l2.Text = 'Immagini e file: Ctrl+V per incollare dagli appunti (es. dopo Win+Maiusc+S), tasto "Carica allegati", oppure trascina qui i file o le immagini.'
    $lst = New-Object Windows.Forms.ListBox; $lst.SetBounds(14, 284, 420, 250)
    $pic = New-Object Windows.Forms.PictureBox; $pic.SetBounds(446, 284, 424, 250); $pic.SizeMode = 'Zoom'; $pic.BorderStyle = 'FixedSingle'
    $bInc = New-Pulsante ((Get-Ico 0x1F4CB) + '  Incolla dagli appunti'); $bInc.Location = New-Object Drawing.Point(14, 542)
    $bCar = New-Pulsante ((Get-Ico 0x1F4CE) + '  Carica allegati'); $bCar.Location = New-Object Drawing.Point(210, 542)
    $bTog = New-Pulsante ((Get-Ico 0x1F5D1) + '  Elimina allegato'); $bTog.Location = New-Object Drawing.Point(380, 542)
    $chkLog = New-Object Windows.Forms.CheckBox; $chkLog.Text = 'Allega il file di log del programma (solo errori tecnici)'; $chkLog.Checked = $true; $chkLog.SetBounds(560, 546, 320, 24)
    $lDa = New-Object Windows.Forms.Label; $lDa.SetBounds(14, 620, 540, 22); $lDa.ForeColor = $Script:Grigio
    $lDa.Text = 'Da: ' + $(if ($Script:Imp.CasellaMail) { $Script:Imp.CasellaMail + ' (casella di invio definita)' } else { 'casella di invio da scegliere al primo invio' })
    $f.Controls.Add($lDa)
    $lA = New-Object Windows.Forms.Label; $lA.Text = 'A:'; $lA.SetBounds(14, 592, 24, 22)
    $tA = New-Object Windows.Forms.TextBox; $tA.SetBounds(40, 588, 300, 26); $tA.Text = [string]$Script:Imp.DestSegnalazioni
    $bInv = New-Pulsante ((Get-Ico 0x2709) + '  Prepara la mail (bozza)') $true; $bInv.Location = New-Object Drawing.Point(560, 584)
    $bAn = New-Pulsante 'Annulla'; $bAn.Location = New-Object Drawing.Point(780, 584); $bAn.DialogResult = 'Cancel'
    $f.Controls.AddRange(@($l1, $tx, $l2, $lst, $pic, $bInc, $bCar, $bTog, $chkLog, $lA, $tA, $bInv, $bAn)); $f.CancelButton = $bAn
    $st.Lista = $lst; $st.Anteprima = $pic; $st.Testo = $tx; $st.Dest = $tA; $st.Log = $chkLog; $st.Form = $f
    $aggiungiFile = {
        param($st, $p)
        if (-not (Test-Path -LiteralPath $p -PathType Leaf)) { return }
        [void]$st.Allegati.Add($p); [void]$st.Lista.Items.Add((Split-Path -Leaf $p)); $st.Lista.SelectedIndex = $st.Lista.Items.Count - 1
    }
    $aggiungiImmagine = {
        param($st, $img)
        if (-not (Test-Path -LiteralPath $st.Cartella)) { [void](New-Item -ItemType Directory -Path $st.Cartella -Force) }
        $st.N++
        $p = Join-Path $st.Cartella ('immagine ' + $st.N + '.png')
        $img.Save($p, [Drawing.Imaging.ImageFormat]::Png)
        [void]$st.Allegati.Add($p); [void]$st.Lista.Items.Add((Split-Path -Leaf $p)); $st.Lista.SelectedIndex = $st.Lista.Items.Count - 1
    }
    $st.AggFile = $aggiungiFile; $st.AggImg = $aggiungiImmagine
    $incolla = {
        param($st)
        if ([Windows.Forms.Clipboard]::ContainsImage()) { & $st.AggImg $st ([Windows.Forms.Clipboard]::GetImage()); return $true }
        if ([Windows.Forms.Clipboard]::ContainsFileDropList()) { foreach ($x in [Windows.Forms.Clipboard]::GetFileDropList()) { & $st.AggFile $st $x }; return $true }
        return $false
    }
    $st.Incolla = $incolla
    $lst.Tag = $st
    $lst.Add_SelectedIndexChanged({
        param($s, $e)
        $t = $s.Tag; $i = $s.SelectedIndex
        if ($t.Anteprima.Image) { $t.Anteprima.Image.Dispose(); $t.Anteprima.Image = $null }
        if ($i -ge 0) { $p = [string]$t.Allegati[$i]; if ($p -match '\.(png|jpe?g|bmp|gif)$') { try { $b = [IO.File]::ReadAllBytes($p); $t.Anteprima.Image = [Drawing.Image]::FromStream((New-Object IO.MemoryStream(, $b))) } catch { } } }
    })
    $f.Add_KeyDown({
        param($s, $e)
        if ($e.Control -and $e.KeyCode -eq 'V') { $t = $s.Tag; if (& $t.Incolla $t) { $e.SuppressKeyPress = $true; $e.Handled = $true } }
    })
    $f.Add_DragEnter({ param($s, $e) if ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop) -or $e.Data.GetDataPresent([Windows.Forms.DataFormats]::Bitmap)) { $e.Effect = 'Copy' } })
    $f.Add_DragDrop({
        param($s, $e)
        $t = $s.Tag
        if ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) { foreach ($x in $e.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) { & $t.AggFile $t $x } }
        elseif ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::Bitmap)) { & $t.AggImg $t ($e.Data.GetData([Windows.Forms.DataFormats]::Bitmap)) }
    })
    foreach ($c in @($tx, $lst, $pic)) { $c.AllowDrop = $true; $c.Tag = $(if ($c -eq $lst) { $st } else { $st }) }
    foreach ($c in @($tx, $pic)) {
        $c.Add_DragEnter({ param($s, $e) if ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop) -or $e.Data.GetDataPresent([Windows.Forms.DataFormats]::Bitmap)) { $e.Effect = 'Copy' } })
        $c.Add_DragDrop({ param($s, $e) $t = $s.Tag; if ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) { foreach ($x in $e.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) { & $t.AggFile $t $x } } elseif ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::Bitmap)) { & $t.AggImg $t ($e.Data.GetData([Windows.Forms.DataFormats]::Bitmap)) } })
    }
    $lst.Add_DragEnter({ param($s, $e) if ($e.Data.GetDataPresent([Windows.Forms.DataFormats]::FileDrop)) { $e.Effect = 'Copy' } })
    $lst.Add_DragDrop({ param($s, $e) $t = $s.Tag; foreach ($x in $e.Data.GetData([Windows.Forms.DataFormats]::FileDrop)) { & $t.AggFile $t $x } })
    $bInc.Tag = $st; $bInc.Add_Click({ param($s, $e) $t = $s.Tag; if (-not (& $t.Incolla $t)) { Show-Info 'Negli appunti non ci sono immagini o file.' } })
    $bCar.Tag = $st; $bCar.Add_Click({ param($s, $e) $t = $s.Tag; $d = New-Object Windows.Forms.OpenFileDialog; $d.Multiselect = $true; $d.Title = 'Allegati della segnalazione'; if ($d.ShowDialog($t.Form) -eq 'OK') { foreach ($x in $d.FileNames) { & $t.AggFile $t $x } } })
    $bTog.Tag = $st; $bTog.Add_Click({ param($s, $e) $t = $s.Tag; $i = $t.Lista.SelectedIndex; if ($i -lt 0) { Show-Info 'Selezionare l''allegato da eliminare.'; return }; if ([Windows.Forms.MessageBox]::Show('Sei sicuro di eliminare questa riga?', $Script:AppNome, 'YesNo', 'Question', 'Button2') -eq 'Yes') { $t.Allegati.RemoveAt($i); $t.Lista.Items.RemoveAt($i) } })
    $bInv.Tag = $st
    $bInv.Add_Click({
        param($s, $e)
        Invoke-Sicuro {
            $t = $s.Tag
            if (-not $t.Testo.Text.Trim()) { Show-Info 'Scrivere la descrizione della segnalazione.' 'Warning'; return }
            $chk = Test-Destinatari $t.Dest.Text
            if ($chk.Validi.Count -eq 0 -or $chk.Scartati.Count) { Show-Info 'Indirizzo del destinatario non valido.' 'Warning'; return }
            $casella = Select-CasellaOutlook $false
            if (-not $casella) { return }
            if (-not (Test-Path -LiteralPath $t.Cartella)) { [void](New-Item -ItemType Directory -Path $t.Cartella -Force) }
            [IO.File]::WriteAllText((Join-Path $t.Cartella 'segnalazione.txt'), $t.Testo.Text, $Script:Utf8Bom)
            $all = @($t.Allegati)
            if ($t.Log.Checked -and (Test-Path -LiteralPath $Script:LogFile)) { $cp = Join-Path $t.Cartella (Split-Path -Leaf $Script:LogFile); Copy-Item -LiteralPath $Script:LogFile -Destination $cp -Force; $all += $cp }
            $Script:Imp.DestSegnalazioni = $t.Dest.Text.Trim(); Save-Impostazioni
            $nome = $(if ($Script:Imp.NomeOperatore) { $Script:Imp.NomeOperatore } else { $env:USERNAME })
            $corpo = '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><p><b>Segnalazione per migliorare Diario del giorno</b></p><p>' + ((ConvertTo-Html $t.Testo.Text) -replace "`r?`n", '<br>') + '</p>' +
                '<p style="color:#777777;font-size:8pt">Operatore: ' + (ConvertTo-Html $nome) + ' - PC: ' + $env:COMPUTERNAME + ' - Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev + ' - Windows ' + [Environment]::OSVersion.Version + ' - Allegati: ' + $all.Count + '</p></div><br>'
            Start-MailOutlook @{ Mittente = $casella; Destinatari = ($chk.Validi -join '; '); Oggetto = ((Get-Date -Format 'yyyy-MM-dd') + ' Segnalazione per migliorare Diario del giorno - ' + $nome); Corpo = $corpo; Allegati = $all; Invia = $false; Righe = '' } 'Segnalazione'
            $t.Form.DialogResult = 'OK'; $t.Form.Close()
        } 'Invia segnalazione'
    })
    [void]$f.ShowDialog($Script:FR)
}

function Show-RiavvioAssistenza {
    # Tre scelte (e basta) per riavviare l'assistenza
    param([switch]$Avvio)
    $g = Get-GiornoDaChiudere
    if ($null -eq $g) { if (-not $Script:Monitoraggio) { Set-Monitoraggio $true }; if ($Script:FR -and $Script:FR.Visible) { Update-TabellaReport }; return }
    $gs = $g.ToString('yyyy-MM-dd')
    $inviato = ($Script:Imp.UltimoInvioGiorno -eq $gs)
    $quando = [datetime]::MinValue; $haQuando = [datetime]::TryParse([string]$Script:Imp.UltimoInvio, [ref]$quando)
    if ($Avvio) {
        # all'avvio la domanda serve solo se c'è un giorno precedente da chiudere o un invio di oggi di almeno 6 ore fa
        $serve = ($g -lt $Script:GiornoOggi -and -not $inviato) -or ($g -eq $Script:GiornoOggi -and $inviato -and $haQuando -and ((Get-Date) - $quando).TotalHours -ge 6)
        if (-not $serve) { return }
    }
    $nome = $(if ($g -eq $Script:GiornoOggi) { 'di oggi' } elseif ($g -eq $Script:GiornoOggi.AddDays(-1)) { 'di ieri' } else { 'del ' + $g.ToString('dd/MM/yyyy') })
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Avvia Diario'; $f.FormBorderStyle = 'FixedDialog'; $f.ControlBox = $false; $f.StartPosition = 'CenterScreen'; $f.TopMost = $true
    $f.Font = New-Object Drawing.Font($Script:NomeFont, 11); $f.AutoSize = $true; $f.AutoSizeMode = 'GrowAndShrink'; $f.Padding = New-Object Windows.Forms.Padding(14)
    $fl = New-Object Windows.Forms.FlowLayoutPanel; $fl.FlowDirection = 'TopDown'; $fl.AutoSize = $true; $fl.WrapContents = $false
    $l = New-Object Windows.Forms.Label; $l.AutoSize = $true; $l.MaximumSize = New-Object Drawing.Size(720, 0); $l.Margin = New-Object Windows.Forms.Padding(3, 3, 3, 12)
    $l.Text = 'Attività ' + $nome + ' (' + $g.ToString('dd/MM/yyyy') + '): ' + $(if ($inviato -and $haQuando) { 'report inviato il ' + $quando.ToString('dd/MM/yyyy') + ' alle ' + $quando.ToString('HH:mm') } else { 'report non ancora inviato' }) + '.'
    $fl.Controls.Add($l)
    $f.Tag = @{ Scelta = 0 }
    $voci = @(
        @(1, (Get-Ico 0x25B6), 'Ricomincia da dove aveva sospeso - stesso giorno di lavoro', $true),
        @(2, (Get-Ico 0x2709), ("E' un nuovo giorno di lavoro - invia le attività " + $nome + ' non ancora inviate'), $true),
        @(3, (Get-Ico 0x1F5D1), ("E' un nuovo giorno di lavoro - cancella le attività " + $nome + ' già inviate e riparti da tabella vuota' + $(if ($inviato -and $haQuando) { ' (inviate il ' + $quando.ToString('dd/MM/yyyy') + ' alle ' + $quando.ToString('HH:mm') + ')' } else { ' (non ancora inviate)' })), $inviato)
    )
    foreach ($v in $voci) {
        $b = New-Pulsante ($v[1] + '  ' + $v[2]) ($v[0] -eq 1)
        $b.Font = New-Object Drawing.Font($Script:NomeFont, 11, $(if ($v[0] -eq 1) { [Drawing.FontStyle]::Bold } else { [Drawing.FontStyle]::Regular })); Set-LarghezzaTasto $b 22
        $b.MinimumSize = New-Object Drawing.Size(720, 48); $b.Height = 48; $b.Width = [Math]::Max(720, $b.Width); $b.TextAlign = 'MiddleLeft'; $b.Margin = New-Object Windows.Forms.Padding(3, 4, 3, 4)
        $b.Enabled = [bool]$v[3]
        $b.Tag = @{ N = $v[0]; F = $f }
        $b.Add_Click({ param($s, $e) $s.Tag.F.Tag.Scelta = $s.Tag.N; $s.Tag.F.Close() })
        $fl.Controls.Add($b)
    }
    $f.Controls.Add($fl)
    [void]$f.ShowDialog()
    $scelta = $f.Tag.Scelta
    Write-Log ('Avvia Diario: scelta ' + $scelta + ' per il giorno ' + $gs)
    switch ($scelta) {
        2 {
            Set-Monitoraggio $true
            Show-Report $g
            # dopo la conferma dell'informativa si apre subito la preparazione della mail
            $Script:InvioDopoConferma = $true
            $Script:StatoLbl.Text = 'Confermare la lettura dell''informativa: poi si prepara la mail con le attività ' + $nome + '.'; $Script:StatoLbl.BackColor = $Script:ArancioChiaro
        }
        3 {
            if ($g -eq $Script:GiornoOggi) { Move-GiornoInviato }
            Set-Monitoraggio $true
            Show-Report (Get-Date)
        }
        default { Set-Monitoraggio $true; if ($Script:FR -and $Script:FR.Visible) { Update-TabellaReport } }
    }
}

function Show-ControlloPersonali {
    # Finestra del controllo prima dell'invio: righe spuntabili (già spuntate), "Modifica testi" o "Elimina e poi invia"
    param($dv)
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Controllo prima dell''invio - attività che sembrano personali'; $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(1000, 560)
    $f.Font = New-Object Drawing.Font($Script:NomeFont, 10); $f.Icon = $Script:IconaApp; $f.MinimizeBox = $false
    $l = New-Object Windows.Forms.Label; $l.Dock = 'Top'; $l.Height = 64; $l.Padding = New-Object Windows.Forms.Padding(10, 8, 10, 0)
    $l.Text = "Queste " + $dv.Count + " attività sembrano non relative al lavoro per SAFETIA. Le righe spuntate:`n" +
        "- con ""Elimina e poi invia"" vengono eliminate (il tempo diventa pausa) e si prosegue con l'invio; le righe non spuntate sono considerate lavoro e inviate;`n" +
        "- con ""Modifica testi"" si torna alla tabella con le righe selezionate per correggerle."
    $g = New-Object Windows.Forms.DataGridView; $g.Dock = 'Fill'; $g.AllowUserToAddRows = $false; $g.AllowUserToDeleteRows = $false; $g.RowHeadersVisible = $false
    $g.SelectionMode = 'FullRowSelect'; $g.AutoSizeColumnsMode = 'Fill'; $g.BackgroundColor = [Drawing.Color]::White; $g.EditMode = 'EditOnEnter'
    $c0 = New-Object Windows.Forms.DataGridViewCheckBoxColumn; $c0.HeaderText = 'Scegli'; $c0.FillWeight = 8; [void]$g.Columns.Add($c0)
    foreach ($h in @(@('Orario', 14), @('Motivo', 26), @('Attività svolta', 52))) { $c = New-Object Windows.Forms.DataGridViewTextBoxColumn; $c.HeaderText = $h[0]; $c.FillWeight = $h[1]; $c.ReadOnly = $true; [void]$g.Columns.Add($c) }
    foreach ($x in $dv) {
        $i = $g.Rows.Add($true, ($x.Inizio.ToString('HH:mm') + ' - ' + $x.Fine.ToString('HH:mm')), [string]$x.Motivo, [string]$x.Attivita)
        $g.Rows[$i].Tag = [string]$x.Id
        $g.Rows[$i].DefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(255, 205, 205)
    }
    $g.Add_CurrentCellDirtyStateChanged({ param($s, $e) if ($s.IsCurrentCellDirty) { [void]$s.CommitEdit('CurrentCellChange') } })
    $pb = New-Object Windows.Forms.FlowLayoutPanel; $pb.Dock = 'Bottom'; $pb.Height = 56; $pb.FlowDirection = 'RightToLeft'; $pb.BackColor = $Script:Grigio; $pb.Padding = New-Object Windows.Forms.Padding(6, 8, 6, 6)
    $bInv = New-Pulsante ((Get-Ico 0x1F5D1) + '  Elimina e poi invia') $true
    $bMod = New-Pulsante ((Get-Ico 0x1F4DD) + '  Modifica testi')
    $bTutte = New-Pulsante 'Spunta / togli tutte'
    $pb.Controls.AddRange(@($bInv, $bMod, $bTutte))
    $f.Tag = @{ Scelta = ''; Scelti = @(); NonScelti = @(); G = $g }
    $leggi = { param($t) $t.Scelti = @(); $t.NonScelti = @(); foreach ($r in $t.G.Rows) { if ([bool]$r.Cells[0].Value) { $t.Scelti += [string]$r.Tag } else { $t.NonScelti += [string]$r.Tag } } }
    $f.Tag.Leggi = $leggi
    $bTutte.Tag = $g; $bTutte.Add_Click({ param($s, $e) $tutte = $true; foreach ($r in $s.Tag.Rows) { if (-not [bool]$r.Cells[0].Value) { $tutte = $false } }; foreach ($r in $s.Tag.Rows) { $r.Cells[0].Value = -not $tutte } })
    $bMod.Tag = $f; $bMod.Add_Click({ param($s, $e) $t = $s.Tag.Tag; & $t.Leggi $t; $t.Scelta = 'modifica'; $s.Tag.Close() })
    $bInv.Tag = $f; $bInv.Add_Click({
        param($s, $e)
        $t = $s.Tag.Tag; & $t.Leggi $t
        $n = $t.Scelti.Count
        $dom = $(if ($n -eq 0) { 'Nessuna riga spuntata: tutte le righe sono considerate lavoro e inviate. Proseguire?' } elseif ($n -eq 1) { 'Sei sicuro di eliminare questa riga e poi inviare?' } else { 'Sei sicuro di eliminare queste ' + $n + ' righe e poi inviare?' })
        if ([Windows.Forms.MessageBox]::Show($dom, $Script:AppNome, 'YesNo', 'Question', 'Button2') -eq 'Yes') { $t.Scelta = 'elimina'; $s.Tag.Close() }
    })
    $f.Controls.Add($g); $f.Controls.Add($l); $f.Controls.Add($pb)
    [void]$f.ShowDialog($Script:FR)
    return $f.Tag
}

function Select-RigheId {
    # Seleziona in tabella le righe indicate e apre la modifica del testo della prima
    param($ids)
    $dgv = $Script:CtxRep.Dgv
    foreach ($tb in $Script:CtxRep.Filtri.Values) { if ($tb.Text) { $tb.Text = '' } }
    $dgv.ClearSelection(); $prima = $null
    foreach ($row in $dgv.Rows) { if (@($ids) -contains [string]$row.DataBoundItem.Row['Id']) { $row.Selected = $true; if ($null -eq $prima) { $prima = $row } } }
    if ($prima) {
        try { $dgv.FirstDisplayedScrollingRowIndex = $prima.Index } catch { }
        $dgv.CurrentCell = $prima.Cells['Attività svolta']; $prima.Selected = $true
        [void]$dgv.BeginEdit($true)
    }
    $Script:FR.Activate()
}

function Select-AttivitaPersonali {
    # Seleziona in tabella le righe rosse (attività che sembrano personali); il tasto diventa "Deseleziona"
    $dgv = $Script:CtxRep.Dgv
    if ($Script:PersonaliSelezionate) {
        $dgv.ClearSelection(); $Script:PersonaliSelezionate = $false
        $Script:BtnPers.Text = 'Seleziona le attività personali'; Set-LarghezzaTasto $Script:BtnPers 18
        $Script:StatoLbl.Text = 'Selezione tolta.'; $Script:StatoLbl.BackColor = $Script:ArancioChiaro
        return
    }
    $dgv.ClearSelection()
    $n = 0; $prima = -1
    foreach ($row in $dgv.Rows) {
        $id = [string]$row.DataBoundItem.Row['Id']
        if ($Script:DaVerificare.ContainsKey($id)) { $row.Selected = $true; $n++; if ($prima -lt 0) { $prima = $row.Index } }
    }
    if ($n -eq 0) { Show-Info 'Nessuna attività personale individuata nel giorno visualizzato.'; return }
    try { $dgv.FirstDisplayedScrollingRowIndex = $prima } catch { }
    $Script:PersonaliSelezionate = $true
    $Script:BtnPers.Text = 'Deseleziona le attività personali'; Set-LarghezzaTasto $Script:BtnPers 18
    $Script:StatoLbl.Text = 'Attività personali selezionate: ' + $n + '. Premere "Elimina riga" per toglierle, oppure "Approva riga" se sono lavoro.'
    $Script:StatoLbl.BackColor = $Script:RossoChiaro
}

function Stop-AppConConferma {
    $msg = "Spegnere il Diario del giorno?`n`nIl Diario si ferma finché non si riapre il programma.`nI dati nella tabella NON si azzerano: alla riapertura si ritrovano."
    if ([Windows.Forms.MessageBox]::Show($msg, $Script:AppNome, 'YesNo', 'Question', 'Button2') -eq 'Yes') { Stop-App }
}

function Reset-DatiGiorno {
    # Reset dei dati del giorno visualizzato, con due conferme
    $d = $Script:DatiVista.Data
    $n = @($Script:ReportVista.Righe).Count
    $m1 = "Reset dati: cancellare tutte le attività del " + $d.ToString('dd/MM/yyyy') + " (" + $n + " righe, comprese pianificazione e correzioni)?"
    if ([Windows.Forms.MessageBox]::Show($m1, $Script:AppNome, 'YesNo', 'Warning', 'Button2') -ne 'Yes') { return }
    $m2 = "CONFERMA DEFINITIVA`n`nI dati del " + $d.ToString('dd/MM/yyyy') + " verranno cancellati dal report e non saranno più visibili.`nGli Excel già esportati e il registro restano invariati.`n`nProcedere con il reset?"
    if ([Windows.Forms.MessageBox]::Show($m2, $Script:AppNome, 'YesNo', 'Warning', 'Button2') -ne 'Yes') { return }
    Remove-DatiGiorno $d
    $Script:StatoLbl.Text = 'Reset eseguito: dati del ' + $d.ToString('dd/MM/yyyy') + ' cancellati.'; $Script:StatoLbl.BackColor = $Script:Verdino
}

function Set-ApprovaSelezionati {
    # L'operatore conferma che la riga segnalata è lavoro per SAFETIA o per un cliente
    $ids = @(Get-IdSelezionati | Where-Object { $_ -notlike 'Q*' })
    $righe = @(); foreach ($id in $ids) { $r = Get-RigaReport $id; if ($r -and -not (Test-NonLavoro $r.Tipo)) { $righe += $r } }
    if ($righe.Count -eq 0) { Show-Info 'Selezionare le righe rosse da approvare.'; return }
    foreach ($ini in @($righe | ForEach-Object { $_.Inizio })) {
        $r = $null; foreach ($x in $Script:ReportVista.Righe) { if ($x.Inizio -eq $ini) { $r = $x } }
        if ($r) { Apply-Modifica $r.Id 'Approvata' 'SI' -SenzaAggiornare }
    }
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
    $n = $Script:DaVerificare.Count
    $Script:StatoLbl.Text = $(if ($n) { 'Righe ancora da verificare: ' + $n } else { 'Tutte le righe sono verificate: si può inviare il report.' })
    $Script:StatoLbl.BackColor = $(if ($n) { $Script:ArancioChiaro } else { $Script:Verdino })
}

function Set-CapoSelezionati {
    $ids = Get-IdSelezionati
    if ($ids.Count -eq 0) { Show-Info 'Selezionare prima una o più righe.'; return }
    $righe = @(); foreach ($id in $ids) { $r = Get-RigaReport $id; if ($r -and -not (Test-NonLavoro $r.Tipo)) { $righe += $r } }
    if ($righe.Count -eq 0) { return }
    $tutteSi = $true; foreach ($r in $righe) { if ($r.Capo -ne 'SI') { $tutteSi = $false } }
    $nuovo = $(if ($tutteSi) { 'NO' } else { 'SI' })
    foreach ($ini in @($righe | ForEach-Object { $_.Inizio })) {
        $r = $null; foreach ($x in $Script:ReportVista.Righe) { if ($x.Inizio -eq $ini) { $r = $x } }
        if ($r) { Apply-Modifica $r.Id 'In capo a Safetia' $nuovo -SenzaAggiornare }
    }
    Save-DatiOperatore $Script:DatiVista
    Update-TabellaReport
}

function Show-EditorRegole {
    param([string]$titolo, [string]$file, [string]$intestazione2, [string]$nota)
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = $titolo; $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(720, 520); $f.Font = New-Object Drawing.Font($Script:NomeFont, 9.5)
    $info = New-Object Windows.Forms.Label; $info.Dock = 'Top'; $info.Height = 48; $info.Text = $nota; $info.Padding = New-Object Windows.Forms.Padding(6)
    $g = New-Object Windows.Forms.DataGridView; $g.Dock = 'Fill'; $g.AllowUserToAddRows = $true; $g.AllowUserToDeleteRows = $true; $g.AutoSizeColumnsMode = 'Fill'
    [void]$g.Columns.Add('Parola', 'Parola chiave (nel nome file, cartella o finestra)'); [void]$g.Columns.Add('Valore', $intestazione2)
    foreach ($r in (Read-Tabella $file @('Parola', 'Valore') @())) { [void]$g.Rows.Add($r.Parola, $r.Valore) }
    $pb = New-Object Windows.Forms.FlowLayoutPanel; $pb.Dock = 'Bottom'; $pb.Height = 44; $pb.FlowDirection = 'RightToLeft'
    $an = New-Pulsante 'Annulla'; $an.DialogResult = 'Cancel'
    $ok = New-Pulsante 'Salva' $true; $ok.DialogResult = 'OK'
    $del = New-Pulsante ((Get-Ico 0x1F5D1) + '  Elimina riga'); $del.Tag = $g
    $del.Add_Click({ param($s, $e) $gg = $s.Tag; $r = $gg.CurrentRow; if ($null -eq $r -or $r.IsNewRow) { Show-Info 'Selezionare la riga da eliminare.'; return }; if ([Windows.Forms.MessageBox]::Show('Sei sicuro di eliminare questa riga?', $Script:AppNome, 'YesNo', 'Question', 'Button2') -eq 'Yes') { $gg.Rows.Remove($r) } })
    $g.Add_UserDeletingRow({ param($s, $e) if ([Windows.Forms.MessageBox]::Show('Sei sicuro di eliminare questa riga?', $Script:AppNome, 'YesNo', 'Question', 'Button2') -ne 'Yes') { $e.Cancel = $true } })
    $pb.Controls.AddRange(@($an, $ok, $del))
    $f.Controls.Add($g); $f.Controls.Add($info); $f.Controls.Add($pb)
    if ($f.ShowDialog($Script:FR) -ne 'OK') { return }
    $nuove = New-Object System.Collections.ArrayList
    foreach ($row in $g.Rows) {
        if ($row.IsNewRow) { continue }
        $p = [string]$row.Cells[0].Value; $v = [string]$row.Cells[1].Value
        if ($p.Trim() -and $v.Trim()) { [void]$nuove.Add([pscustomobject]@{ Parola = $p.Trim(); Valore = $v.Trim() }) }
    }
    Write-Tabella $file @('Parola', 'Valore') $nuove
    Import-Regole
    if ($Script:FR.Visible) { Update-TabellaReport }
}

function Set-StiliRighe {
    $dgv = $Script:CtxRep.Dgv
    if ($null -eq $dgv -or -not $dgv.Columns.Contains('Priorità')) { return }
    $iPr = $dgv.Columns['Priorità'].Index; $iSt = $dgv.Columns['Stato'].Index
    $iRil = $(if ($dgv.Columns.Contains('Rilevato dal PC')) { $dgv.Columns['Rilevato dal PC'].Index } else { -1 })
    foreach ($nc in @('Scegli', 'Priorità', 'Ora inizio', 'Ora fine', 'HH:MM:SS impiegati', 'Tempo presunto', 'In capo a Safetia', 'Icona')) { if ($dgv.Columns.Contains($nc)) { $dgv.Columns[$nc].DefaultCellStyle.Alignment = 'MiddleCenter' } }
    if ($dgv.Columns.Contains('HH:MM:SS impiegati')) { $dgv.Columns['HH:MM:SS impiegati'].DefaultCellStyle.Font = $Script:FontGrassetto }
    if ($iRil -ge 0) { $dgv.Columns[$iRil].DefaultCellStyle.Font = $Script:FontPiccolo }
    foreach ($row in $dgv.Rows) {
        $dr = $row.DataBoundItem; if ($null -eq $dr) { continue }
        $id = [string]$dr.Row['Id']; $tipo = [string]$dr.Row['Tipo']; $stato = [string]$dr.Row['Stato']
        $st = $row.DefaultCellStyle
        $back = [Drawing.Color]::Empty; $fore = [Drawing.Color]::Empty
        if ($Script:DaVerificare -and $Script:DaVerificare.ContainsKey($id)) {
            $back = [Drawing.Color]::FromArgb(255, 160, 160); $fore = [Drawing.Color]::FromArgb(140, 0, 0)
            $st.SelectionBackColor = [Drawing.Color]::FromArgb(220, 60, 60); $st.SelectionForeColor = [Drawing.Color]::White
        } elseif ($Script:IdInCorso -and $id -eq $Script:IdInCorso) { $back = [Drawing.Color]::FromArgb(214, 245, 214) }
        elseif (Test-NonLavoro $tipo) { $back = $Script:GrigioPausa; $fore = [Drawing.Color]::DimGray }
        elseif ($tipo -like 'Telefonata*') { $back = $Script:AzzurroTel }
        elseif ($tipo -eq 'Pianificata') {
            $back = [Drawing.Color]::FromArgb(255, 248, 225)
            if (@('Eliminata', 'Rimandata') -contains $stato) { $fore = [Drawing.Color]::Gray } elseif ($stato -eq 'Fatta') { $fore = [Drawing.Color]::FromArgb(0, 110, 0) }
        }
        if (-not $back.IsEmpty) { $st.BackColor = $back }
        if (-not $fore.IsEmpty) { $st.ForeColor = $fore }
        if ([string]$dr.Row['Modificato'] -eq 'SI') { $st.Font = $Script:FontCorsivo }
        if ($stato -eq 'IN CORSO' -or $stato -like 'DA VERIFICARE*') { $row.Cells[$iSt].Style.Font = $Script:FontGrassetto }
        $pv = [string]$dr.Row['Priorità']
        if ($Script:ColoriPriorita.ContainsKey($pv)) {
            $cs = $row.Cells[$iPr].Style
            $cs.BackColor = $Script:ColoriPriorita[$pv]; $cs.ForeColor = $(if ($pv -eq 'C') { [Drawing.Color]::Black } else { $Script:Bianco })
            $cs.SelectionBackColor = $Script:ColoriPriorita[$pv]; $cs.SelectionForeColor = $cs.ForeColor
            $cs.Alignment = 'MiddleCenter'; $cs.Font = $Script:FontPriorita
        }
    }
}

function Update-SchemaRS {
    # Schema in alto: tempo per ragione sociale con barra proporzionale; clic = filtra la tabella su quella ragione sociale
    if ($null -eq $Script:PnlSchema -or $null -eq $Script:ReportVista) { return }
    $p = $Script:PnlSchema
    $t = New-Object Windows.Forms.Label; $t.Text = 'PER RAGIONE SOCIALE'; $t.AutoSize = $true; $t.Font = New-Object Drawing.Font($Script:NomeFont, 9.5, [Drawing.FontStyle]::Bold); $t.Margin = New-Object Windows.Forms.Padding(4, 12, 8, 0)
    $p.Controls.Add($t)
    $gr = Get-RiepilogoPer $Script:ReportVista.Righe 'RS' 'SAFETIA'
    $firma = (($gr | ForEach-Object { $_.Chiave + '=' + [int]($_.Secondi / 60) }) -join ';') + '|' + $Script:IdInCorso
    if ($firma -eq $Script:FirmaSchema) { return }
    $Script:FirmaSchema = $firma
    $p.SuspendLayout()
    foreach ($c in @($p.Controls)) { $c.Dispose() }
    $p.Controls.Clear()
    $rsInCorso = $null
    if ($Script:IdInCorso) { foreach ($r in $Script:ReportVista.Righe) { if ([string]$r.Id -eq $Script:IdInCorso) { $rsInCorso = $(if ($r.RS) { [string]$r.RS } else { 'SAFETIA' }) } } }
    $tot = 0.0; foreach ($x in $gr) { $tot += $x.Secondi }
    foreach ($x in $gr) {
        $perc = $(if ($tot -gt 0) { 100.0 * $x.Secondi / $tot } else { 0 })
        $k = $Script:ScalaDpi
        $chip = New-Object Windows.Forms.Panel; $chip.Size = New-Object Drawing.Size([int](210 * $k), [int](36 * $k)); $chip.Margin = New-Object Windows.Forms.Padding(4); $chip.Cursor = [Windows.Forms.Cursors]::Hand
        $chip.BackColor = $(if ($rsInCorso -and [string]$x.Chiave -eq $rsInCorso) { [Drawing.Color]::FromArgb(214, 245, 214) } else { [Drawing.Color]::White }); $chip.BorderStyle = 'FixedSingle'
        $saf = ([string]$x.Chiave) -match '^(?i)safetia'
        $bar = New-Object Windows.Forms.Panel; $bar.BackColor = $(if ($saf) { [Drawing.Color]::FromArgb(160, 160, 160) } else { $Script:Arancio })
        $bar.SetBounds(0, [int](31 * $k), [int][Math]::Max(3, 208 * $k * $perc / 100), [int](4 * $k))
        $ln = New-Object Windows.Forms.Label; $ln.AutoSize = $false; $ln.SetBounds([int](4 * $k), [int](1 * $k), [int](202 * $k), [int](15 * $k)); $ln.AutoEllipsis = $true; $ln.Text = [string]$x.Chiave; $ln.Font = New-Object Drawing.Font($Script:NomeFont, 8.5, [Drawing.FontStyle]::Bold)
        $lv = New-Object Windows.Forms.Label; $lv.AutoSize = $false; $lv.SetBounds([int](4 * $k), [int](16 * $k), [int](202 * $k), [int](15 * $k)); $lv.Text = (Format-Durata3 $x.Secondi) + '   ' + $perc.ToString('0', $Script:CultIt) + '%'; $lv.ForeColor = $Script:Grigio
        $chip.Controls.AddRange(@($ln, $lv, $bar))
        $tt = New-Object Windows.Forms.ToolTip; $tt.SetToolTip($chip, 'Clic: mostra solo le righe di ' + $x.Chiave + ' (di nuovo clic: tutte)')
        foreach ($c in @($chip, $ln, $lv, $bar)) { $c.Tag = [string]$x.Chiave; $c.Add_Click({ param($s, $e) Invoke-Sicuro { Set-FiltroRS ([string]$s.Tag) } 'Filtro ragione sociale' }) }
        $p.Controls.Add($chip)
    }
    $p.ResumeLayout()
}

function Set-FiltroRS {
    param([string]$rs)
    $tb = $Script:CtxRep.Filtri['Ragione sociale']
    if ($null -eq $tb) { return }
    $nuovo = '=' + $rs + '|'
    $tb.Text = $(if ($tb.Text -eq $nuovo) { '' } else { $nuovo })
}

function Update-InCorso {
    # Contatore dell'attività in corso: aggiorna ogni secondo la riga senza ricostruire la tabella
    if ($null -eq $Script:FR -or -not $Script:FR.Visible -or -not $Script:IdInCorso -or $null -eq $Script:CtxRep.Filtrata) { return }
    if ($Script:CtxRep.Dgv.IsCurrentCellInEditMode) { return }
    $ora = Get-Date
    foreach ($r in $Script:CtxRep.Filtrata.Rows) {
        if ([string]$r['Id'] -ne $Script:IdInCorso) { continue }
        $r['Ora fine'] = $ora.ToString('HH:mm')
        $r['HH:MM:SS impiegati'] = Format-OreMinuti ($ora - $Script:InizioInCorso).TotalSeconds
        $r['Stato'] = 'IN CORSO'
        break
    }
    if ($Script:ReportVista -and $Script:UltimoAggiornamento) {
        $extra = [Math]::Max(0, ($ora - $Script:UltimoAggiornamento).TotalSeconds)
        $Script:Tile['Lavoro'].Text = Format-Durata3 ($Script:ReportVista.Lavoro + $extra)
    }
}

function New-Tile {
    param([string]$chiave, [string]$titolo, [int]$larghezza = 160)
    $p = New-Object Windows.Forms.Panel; $p.Size = New-Object Drawing.Size($larghezza, 50); $p.Margin = New-Object Windows.Forms.Padding(6, 4, 6, 4); $p.BackColor = [Drawing.Color]::FromArgb(95, 95, 94)
    $t = New-Object Windows.Forms.Label; $t.Text = $titolo; $t.ForeColor = [Drawing.Color]::Gainsboro; $t.Font = New-Object Drawing.Font($Script:NomeFont, 8.5, [Drawing.FontStyle]::Bold); $t.SetBounds(8, 4, ($larghezza - 12), 16)
    $v = New-Object Windows.Forms.Label; $v.Text = '-'; $v.ForeColor = $Script:Bianco; $v.Font = New-Object Drawing.Font($Script:NomeFont, 11.5, [Drawing.FontStyle]::Bold); $v.SetBounds(8, 21, ($larghezza - 10), 26)
    $p.Controls.AddRange(@($t, $v))
    $Script:Tile[$chiave] = $v
    $Script:TilePannello[$chiave] = $p
    return $p
}

function New-FinestraReport {
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $Script:FR = $f
    $f.Text = 'SAFETIA - Diario del giorno - Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev
    $f.Size = New-Object Drawing.Size(1300, 800); $f.MinimumSize = New-Object Drawing.Size(1000, 600)
    $f.StartPosition = 'CenterScreen'; $f.Font = New-Object Drawing.Font($Script:NomeFont, 9.5); $f.Icon = $Script:IconaApp; $f.BackColor = $Script:Bianco
    $f.KeyPreview = $true

    # Testata con ora attuale
    $head = New-Object Windows.Forms.Panel; $head.Dock = 'Fill'; $head.BackColor = $Script:Arancio; $head.Margin = New-Object Windows.Forms.Padding(0)
    $l1 = New-Object Windows.Forms.Label; $l1.Text = 'SAFETIA'; $l1.ForeColor = $Script:Bianco; $l1.Font = New-Object Drawing.Font($Script:NomeFont, 20, [Drawing.FontStyle]::Bold); $l1.AutoSize = $true; $l1.Location = New-Object Drawing.Point(14, 10)
    $l2 = New-Object Windows.Forms.Label; $l2.Text = 'Diario del giorno  |  rev.' + $Script:Revisione; $l2.ForeColor = $Script:Bianco; $l2.Font = New-Object Drawing.Font($Script:NomeFont, 13); $l2.AutoSize = $true; $l2.Location = New-Object Drawing.Point(160, 18)
    $Script:LblOra = New-Object Windows.Forms.Label; $Script:LblOra.ForeColor = $Script:Bianco; $Script:LblOra.Font = New-Object Drawing.Font($Script:NomeFont, 26, [Drawing.FontStyle]::Bold)
    $Script:LblOra.AutoSize = $true; $Script:LblOra.Text = (Get-Date).ToString('HH:mm:ss'); $Script:LblOra.Margin = New-Object Windows.Forms.Padding(10, 6, 14, 0)
    $Script:Tile = @{}; $Script:TilePannello = @{}
    $hr = New-Object Windows.Forms.FlowLayoutPanel; $hr.Dock = 'Right'; $hr.AutoSize = $true; $hr.WrapContents = $false; $hr.BackColor = $Script:Arancio; $hr.Padding = New-Object Windows.Forms.Padding(0, 2, 0, 0)
    foreach ($tt in @(@('Giorno', 'Giorno', 210), @('Inizio', 'Inizio - fine giornata', 190))) {
        $pt = New-Object Windows.Forms.Panel; $pt.Size = New-Object Drawing.Size($tt[2], 56); $pt.Margin = New-Object Windows.Forms.Padding(4, 2, 4, 2); $pt.BackColor = [Drawing.Color]::FromArgb(200, 60, 15)
        $a1 = New-Object Windows.Forms.Label; $a1.Text = $tt[1]; $a1.ForeColor = [Drawing.Color]::FromArgb(255, 225, 210); $a1.Font = New-Object Drawing.Font($Script:NomeFont, 8.5, [Drawing.FontStyle]::Bold); $a1.SetBounds(8, 3, ($tt[2] - 12), 16)
        $a2 = New-Object Windows.Forms.Label; $a2.Text = '-'; $a2.ForeColor = $Script:Bianco; $a2.Font = New-Object Drawing.Font($Script:NomeFont, 12, [Drawing.FontStyle]::Bold); $a2.SetBounds(8, 21, ($tt[2] - 10), 28)
        $pt.Controls.AddRange(@($a1, $a2)); $Script:Tile[$tt[0]] = $a2; $Script:TilePannello[$tt[0]] = $pt
        $hr.Controls.Add($pt)
    }
    $hr.Controls.Add($Script:LblOra)
    $hb = New-Object Windows.Forms.FlowLayoutPanel; $hb.Dock = 'Right'; $hb.AutoSize = $true; $hb.WrapContents = $false; $hb.BackColor = $Script:Arancio; $hb.Padding = New-Object Windows.Forms.Padding(0, 12, 6, 0)
    $bSpegni = New-Pulsante 'Spegni Diario'; $bSpegni.Image = Get-ImmagineForma 'spegni' 20 ([Drawing.Color]::FromArgb(192, 0, 0)); $bSpegni.ImageAlign = 'MiddleLeft'; $bSpegni.TextImageRelation = 'ImageBeforeText'; Set-LarghezzaTasto $bSpegni 20
    $bReset = New-Pulsante ((Get-Ico 0x1F5D1) + '  Reset dati')
    $hb.Controls.AddRange(@($bReset, $bSpegni))
    $bSpegni.Add_Click({ Invoke-Sicuro { Stop-AppConConferma } 'Spegni Diario' })
    $bReset.Add_Click({ Invoke-Sicuro { Reset-DatiGiorno } 'Reset dati' })
    $head.Controls.AddRange(@($l1, $l2, $hr, $hb))

    # Statistiche
    $st = New-Object Windows.Forms.FlowLayoutPanel; $st.Dock = 'Fill'; $st.AutoSize = $true; $st.BackColor = $Script:Grigio; $st.Padding = New-Object Windows.Forms.Padding(8, 4, 8, 4); $st.Margin = New-Object Windows.Forms.Padding(0)
    $st.Controls.AddRange(@((New-Tile 'Lavoro' 'TEMPO LAVORATO OGGI' 190), (New-Tile 'Fatturato' 'TEMPO FATTURATO AL CLIENTE' 270), (New-Tile 'Safetia' 'TEMPO ADDEBITATO A SAFETIA' 215),
        (New-Tile 'Pausa' 'Pausa'), (New-Tile 'Telefonate' 'Telefonate (numero e durata)'), (New-Tile 'Totale' 'Totale giornata (costante)'), (New-Tile 'Stato' 'Diario' 130)))
    # schema delle attività raggruppate per ragione sociale (clic = filtra la tabella)
    $Script:PnlSchema = New-Object Windows.Forms.FlowLayoutPanel; $Script:PnlSchema.Dock = 'Fill'; $Script:PnlSchema.AutoSize = $true; $Script:PnlSchema.WrapContents = $true
    $Script:PnlSchema.BackColor = [Drawing.Color]::FromArgb(250, 244, 240); $Script:PnlSchema.Padding = New-Object Windows.Forms.Padding(6, 3, 6, 3); $Script:PnlSchema.Margin = New-Object Windows.Forms.Padding(0)

    # Barra comandi
    $bar = New-Object Windows.Forms.FlowLayoutPanel; $bar.Dock = 'Fill'; $bar.AutoSize = $true; $bar.BackColor = [Drawing.Color]::FromArgb(110, 110, 109); $bar.Padding = New-Object Windows.Forms.Padding(6, 3, 6, 3); $bar.Margin = New-Object Windows.Forms.Padding(0)
    $lg = New-Object Windows.Forms.Label; $lg.Text = 'Giorno:'; $lg.ForeColor = $Script:Bianco; $lg.AutoSize = $true; $lg.Margin = New-Object Windows.Forms.Padding(4, 10, 2, 0)
    $Script:DtGiorno = New-Object Windows.Forms.DateTimePicker; $Script:DtGiorno.Format = 'Custom'; $Script:DtGiorno.CustomFormat = 'dd/MM/yyyy'; $Script:DtGiorno.Width = 110; $Script:DtGiorno.Margin = New-Object Windows.Forms.Padding(3, 6, 3, 3)
    $bOggi = New-Pulsante ((Get-Ico 0x1F4C5) + '  Oggi')
    $bAgg = New-Pulsante ((Get-Ico 0x2795) + '  Aggiungi / Pianifica')
    $bColl = New-Pulsante ((Get-Ico 0x1F517) + '  Collega a pianificata')
    $bDel = New-Pulsante ((Get-Ico 0x1F5D1) + '  Elimina riga')
    $bTipo = New-Pulsante ((Get-Ico 0x1F3F7) + '  Tipo attività')
    $bAppr = New-Pulsante ((Get-Ico 0x2714) + '  Approva riga')
    $bSalva = New-Pulsante ((Get-Ico 0x1F4BE) + '  Salva') $true
    $Script:BtnStop = New-Pulsante 'SOSPENDI DIARIO' $true
    $Script:BtnStop.Font = New-Object Drawing.Font($Script:NomeFont, 11, [Drawing.FontStyle]::Bold)
    $Script:BtnStop.BackColor = [Drawing.Color]::FromArgb(192, 0, 0); $Script:BtnStop.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(192, 0, 0)
    $Script:BtnStop.Image = Get-ImmagineForma 'stop' 20 $Script:Bianco; $Script:BtnStop.ImageAlign = 'MiddleLeft'; $Script:BtnStop.TextImageRelation = 'ImageBeforeText'
    Set-LarghezzaTasto $Script:BtnStop 20
    $bPers = New-Pulsante ((Get-Ico 0x1F6AB) + '  Seleziona le attività personali'); $Script:BtnPers = $bPers
    $Script:BtnExcel = New-Pulsante ((Get-Ico 0x1F4CA) + '  Esporta in Excel')
    $bSalvaCome = New-Pulsante ((Get-Ico 0x1F4BE) + '  Salva con nome')
    $bApri = New-Pulsante ((Get-Ico 0x1F4C2) + '  Apri cartella')
    $lc = New-Object Windows.Forms.Label; $lc.Text = 'Cartella:'; $lc.ForeColor = $Script:Bianco; $lc.AutoSize = $true; $lc.Margin = New-Object Windows.Forms.Padding(10, 10, 2, 0)
    $Script:TxtCartella = New-Object Windows.Forms.TextBox; $Script:TxtCartella.Width = 300; $Script:TxtCartella.Margin = New-Object Windows.Forms.Padding(3, 7, 3, 3); $Script:TxtCartella.Text = $Script:Imp.CartellaExport
    $bSfoglia = New-Pulsante ((Get-Ico 0x1F4C1) + '  Sfoglia cartella')
    $bLeg = New-Pulsante ((Get-Ico 0x2753) + '  Legenda tasti')
    $bSegn = New-Pulsante ((Get-Ico 0x1F4A1) + '  Segnalazione per migliorare')
    $bCambia = New-Pulsante ((Get-Ico 0x1F4C5) + '  Cambia giorno')
    $bCambia.Add_Click({ Invoke-Sicuro { Show-CambiaGiorno } 'Cambia giorno' })
    $bar.Controls.AddRange(@($lg, $Script:DtGiorno, $bCambia, $bOggi, $bAgg, $bColl, $bDel, $bPers, $bAppr, $bTipo, $bSalva, $Script:BtnStop, $lc, $Script:TxtCartella, $bSfoglia, $bSegn))
    # tasti più piccoli, tutti su una riga
    foreach ($c in $bar.Controls) { if ($c -is [Windows.Forms.Button] -and $c -ne $Script:BtnStop) { $c.Font = New-Object Drawing.Font($Script:NomeFont, 8.5, $c.Font.Style); $c.Margin = New-Object Windows.Forms.Padding(2, 3, 2, 3); Set-LarghezzaTasto $c $(if ($c.Image) { 18 } else { 0 }); $c.Height = 28 } }
    $Script:TxtCartella.Width = 220

    # Legenda priorità DR-GC15 con tasti A-B-C-D-E e pianificazione
    $leg = New-Object Windows.Forms.FlowLayoutPanel; $leg.Dock = 'Fill'; $leg.AutoSize = $true; $leg.BackColor = [Drawing.Color]::FromArgb(250, 244, 240)
    $leg.Padding = New-Object Windows.Forms.Padding(6, 3, 6, 3); $leg.Margin = New-Object Windows.Forms.Padding(0)
    $lt = New-Object Windows.Forms.Label; $lt.Text = 'PRIORITÀ'; $lt.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold); $lt.AutoSize = $true; $lt.Margin = New-Object Windows.Forms.Padding(4, 10, 6, 0)
    $leg.Controls.Add($lt)
    $Script:TastiPriorita = @{}
    $descr = [ordered]@{ 'A' = ''; 'B' = 'URGENTI: se non le faccio avrò/creo problemi'; 'C' = 'IMPORTANTI: fare ma posso rimandare'; 'D' = 'non ho tempo e posso delegarla'; 'E' = 'eliminare' }
    foreach ($k in $descr.Keys) {
        $b = New-Object Windows.Forms.Button; $b.Text = $k; $b.FlatStyle = 'Flat'; $b.Size = New-Object Drawing.Size(36, 32); $b.Margin = New-Object Windows.Forms.Padding(3, 4, 2, 3)
        $b.Font = New-Object Drawing.Font($Script:NomeFont, 12, [Drawing.FontStyle]::Bold); $b.BackColor = $Script:ColoriPriorita[$k]; $b.FlatAppearance.BorderSize = 0
        $b.ForeColor = $(if ($k -eq 'C') { [Drawing.Color]::Black } else { $Script:Bianco }); $b.Cursor = [Windows.Forms.Cursors]::Hand; $b.Tag = $k
        $b.Add_Click({ param($s, $e) $l = [string]$s.Tag; Invoke-Sicuro { Set-PrioritaCopiata $l } 'Priorità' })
        $Script:TastiPriorita[$k] = $b
        $leg.Controls.Add($b)
        if ($descr[$k]) { $d = New-Object Windows.Forms.Label; $d.Text = $descr[$k]; $d.AutoSize = $true; $d.ForeColor = $Script:Grigio; $d.Margin = New-Object Windows.Forms.Padding(2, 11, 12, 0); $leg.Controls.Add($d) }
    }
    $bDom = New-Pulsante ((Get-Ico 0x23ED) + '  Riporta a domani')
    $Script:TastiPiano = @($bDom)
    foreach ($t in $Script:TastiPiano) { $t.Margin = New-Object Windows.Forms.Padding(2, 4, 2, 2); $t.Font = New-Object Drawing.Font($Script:NomeFont, 8.5, $t.Font.Style); Set-LarghezzaTasto $t 18; $t.Height = 28 }
    $sep = New-Object Windows.Forms.Label; $sep.Text = '|  PIANIFICAZIONE'; $sep.AutoSize = $true; $sep.Font = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold); $sep.Margin = New-Object Windows.Forms.Padding(8, 10, 4, 0)
    $leg.Controls.Add($sep); $leg.Controls.AddRange($Script:TastiPiano)
    $lh = New-Object Windows.Forms.Label; $lh.Text = 'Clic sulla lettera = seleziona (va sulle righe selezionate); clic sulla cella Priorità = assegna; di nuovo clic = toglie. A in alto.'; $lh.AutoSize = $true; $lh.ForeColor = [Drawing.Color]::Gray; $lh.Margin = New-Object Windows.Forms.Padding(10, 11, 3, 0)
    $leg.Controls.Add($lh)
    $bColl.Add_Click({ Invoke-Sicuro { Show-CollegaPiano } 'Collega a pianificata' })
    $bDom.Add_Click({ Invoke-Sicuro { Move-PianiDomani } 'Riporta a domani' })

    # Tabella + informativa
    $area = New-Object Windows.Forms.Panel; $area.Dock = 'Fill'; $area.Margin = New-Object Windows.Forms.Padding(0)
    $mod = @('Ora inizio', 'Ora fine', 'Tempo presunto', 'Ragione sociale', 'Attività svolta', 'Miei appunti', 'In capo a Safetia')
    $Script:CtxRep = New-GrigliaFiltrata 'Attività' @() @{} @('Id', 'Tipo', 'Modificato', 'Percorsi', 'Attività svolta') @() $mod
    $Script:CtxRep.Intestazioni = @{ 'Tempo presunto' = 'Tempo previsto HH:MM'; 'HH:MM:SS impiegati' = 'Tempo consuntivo HH:MM'; 'Ora inizio' = 'Orario inizio HH:MM'; 'Ora fine' = 'Orario fine HH:MM'; 'In capo a Safetia' = 'Safetia' }
    $Script:CtxRep.SenzaTrascina = $true
    $Script:CtxRep.Pesi = @{ 'Scegli' = 2.5; 'Priorità' = 4; 'Stato' = 6; 'Ora inizio' = 5; 'Ora fine' = 5; 'HH:MM:SS impiegati' = 5.5; 'Tempo presunto' = 5.5; 'Icona' = 3; 'Tipo attività' = 11
        'Ragione sociale' = 13; 'Attività svolta' = 22; 'Miei appunti' = 11; 'In capo a Safetia' = 5; 'Rilevato dal PC' = 20 }
    $Script:CtxRep.Dgv.ScrollBars = 'Vertical'
    $Script:CtxRep.Dgv.Add_CellClick({
        param($s, $e)
        if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
        if ($Script:TrascinoFatto) { $Script:TrascinoFatto = $false; return }
        $nome = $s.Columns[$e.ColumnIndex].Name
        $id = [string]$s.Rows[$e.RowIndex].DataBoundItem.Row['Id']
        if ($nome -eq 'Scegli') {
            # spunta per l'invio delle attività scelte al gestionale
            $dr = $s.Rows[$e.RowIndex].DataBoundItem.Row
            if ($Script:Selezionate.Contains($id)) { [void]$Script:Selezionate.Remove($id); $dr['Scegli'] = $false } else { [void]$Script:Selezionate.Add($id); $dr['Scegli'] = $true }
            $Script:LblScelte.Text = 'Attività scelte: ' + $Script:Selezionate.Count
            return
        }
        if ($nome -eq 'Priorità') {
            if ($Script:PrioritaCopiata) {
                $att = [string]$s.Rows[$e.RowIndex].DataBoundItem.Row['Priorità']
                $l = $(if ($att -eq $Script:PrioritaCopiata) { '' } else { $Script:PrioritaCopiata })
                Invoke-Sicuro { Set-PrioritaRighe @($id) $l } 'Priorità'
            }
            else { $Script:StatoLbl.Text = 'Clic prima su una lettera A-E (si seleziona), poi sulla cella Priorità. Oppure scrivere la lettera.'; $Script:StatoLbl.BackColor = $Script:ArancioChiaro }
            return
        }
        if ($nome -eq 'Icona' -or $nome -eq 'Tipo attività') {
            $s.ClearSelection(); $s.Rows[$e.RowIndex].Selected = $true
            Invoke-Sicuro { Show-SceltaTipo } 'Tipo attività'; return
        }
        $mod = [Windows.Forms.Control]::ModifierKeys
        if (-not $s.Columns[$e.ColumnIndex].ReadOnly -and $mod -eq 'None') { $s.CurrentCell = $s.Rows[$e.RowIndex].Cells[$e.ColumnIndex]; [void]$s.BeginEdit($true) }
    })
    $Script:CtxRep.Dgv.Add_ColumnHeaderMouseClick({
        param($s, $e)
        if ($s.Columns[$e.ColumnIndex].Name -ne 'Scegli') { return }
        # clic sull'intestazione Scegli: tutte le attività visibili (escluse pause e pianificate) oppure nessuna
        $ids = @(); foreach ($row in $s.Rows) { $dr = $row.DataBoundItem.Row; if (-not (Test-NonLavoro ([string]$dr['Tipo'])) -and [string]$dr['Tipo'] -ne 'Pianificata') { $ids += [string]$dr['Id'] } }
        $tutte = $true; foreach ($i in $ids) { if (-not $Script:Selezionate.Contains($i)) { $tutte = $false } }
        foreach ($row in $s.Rows) {
            $dr = $row.DataBoundItem.Row; $i = [string]$dr['Id']
            if ($ids -notcontains $i) { continue }
            if ($tutte) { [void]$Script:Selezionate.Remove($i); $dr['Scegli'] = $false } else { [void]$Script:Selezionate.Add($i); $dr['Scegli'] = $true }
        }
        $Script:LblScelte.Text = 'Attività scelte: ' + $Script:Selezionate.Count
    })
    $Script:CtxRep.Dgv.Add_EditingControlShowing({
        param($s, $e)
        $tb = $e.Control -as [Windows.Forms.TextBox]
        if ($null -eq $tb) { return }
        if ($s.CurrentCell.OwningColumn.Name -eq 'Ragione sociale') { $tb.AutoCompleteMode = 'SuggestAppend'; $tb.AutoCompleteSource = 'CustomSource'; $tb.AutoCompleteCustomSource = (Get-AziendeSuggerite) }
        else { $tb.AutoCompleteMode = 'None' }
    })
    $Script:CtxRep.Dgv.Add_KeyDown({
        param($s, $e)
        if ($e.KeyCode -eq 'Delete' -and -not $s.IsCurrentCellInEditMode) { $e.Handled = $true; Invoke-Sicuro { Remove-RigheSelezionate } 'Elimina riga' }
    })
    $Script:CtxRep.Dgv.Add_KeyPress({
        param($s, $e)
        if ($null -eq $s.CurrentCell -or $s.IsCurrentCellInEditMode) { return }
        if ($s.Columns[$s.CurrentCell.ColumnIndex].Name -ne 'Priorità') { return }
        $k = ([string]$e.KeyChar).ToUpper()
        if ('ABCDE'.Contains($k) -and $k.Length -eq 1) {
            $e.Handled = $true
            $ids = @(Get-IdSelezionati)
            Invoke-Sicuro { Set-PrioritaRighe $ids $k } 'Priorità'
        }
    })
    $Script:FontGrassetto = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Bold)
    $Script:FontNormale = New-Object Drawing.Font($Script:NomeFont, 10)
    $Script:FontCorsivo = New-Object Drawing.Font($Script:NomeFont, 10, [Drawing.FontStyle]::Italic)
    $Script:FontPiccolo = New-Object Drawing.Font($Script:NomeFont, 8)
    $Script:FontPriorita = New-Object Drawing.Font($Script:NomeFont, 11, [Drawing.FontStyle]::Bold)
    $Script:CtxRep.Dgv.Add_CellPainting({
        param($s, $e)
        if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
        $nome = $s.Columns[$e.ColumnIndex].Name
        if ($nome -eq 'Icona') {
            # icona colorata disegnata (le emoji come testo non si vedono)
            $sel = ($e.State -band [Windows.Forms.DataGridViewElementStates]::Selected) -ne 0
            $e.PaintBackground($e.CellBounds, $sel)
            $ic = [string]$e.Value
            if ($ic) {
                $img = Get-ImmagineIcona $ic 22 (Get-ColoreIcona $ic)
                $lw = $img.Width
                $x = $e.CellBounds.X + [int](($e.CellBounds.Width - $lw) / 2); $y = $e.CellBounds.Y + [int][Math]::Max(1, ($e.CellBounds.Height - $lw) / 2)
                $e.Graphics.DrawImage($img, $x, $y, $lw, $lw)
            }
            $e.Handled = $true; return
        }
        return
        # durata: ore e minuti in grassetto, secondi normali
        $p = Split-OraGrassetto ([string]$e.Value)
        if (-not $p[1]) { return }
        $sel = ($e.State -band [Windows.Forms.DataGridViewElementStates]::Selected) -ne 0
        $e.PaintBackground($e.CellBounds, $sel)
        $col = $(if ($sel) { $e.CellStyle.SelectionForeColor } else { $e.CellStyle.ForeColor })
        $flag = [Windows.Forms.TextFormatFlags]'NoPadding, Left, Top'
        $w1 = [Windows.Forms.TextRenderer]::MeasureText($e.Graphics, $p[0], $Script:FontGrassetto, (New-Object Drawing.Size(1000, 100)), $flag).Width
        $w2 = [Windows.Forms.TextRenderer]::MeasureText($e.Graphics, $p[1], $Script:FontNormale, (New-Object Drawing.Size(1000, 100)), $flag).Width
        $hTxt = [Windows.Forms.TextRenderer]::MeasureText($e.Graphics, $p[0], $Script:FontGrassetto, (New-Object Drawing.Size(1000, 100)), $flag).Height
        $x = $e.CellBounds.X + [Math]::Max(2, [int](($e.CellBounds.Width - $w1 - $w2) / 2)); $y = $e.CellBounds.Y + [Math]::Max(0, [int](($e.CellBounds.Height - $hTxt) / 2))
        [Windows.Forms.TextRenderer]::DrawText($e.Graphics, $p[0], $Script:FontGrassetto, (New-Object Drawing.Point($x, $y)), $col, $flag)
        [Windows.Forms.TextRenderer]::DrawText($e.Graphics, $p[1], $Script:FontNormale, (New-Object Drawing.Point(($x + $w1), $y)), $col, $flag)
        $e.Handled = $true
    })
    $Script:CtxRep.Dgv.Font = New-Object Drawing.Font($Script:NomeFont, 10)
    # colori e caratteri calcolati una volta per riga dopo ogni aggiornamento (molto più veloce che a ogni ridisegno)
    $Script:CtxRep.Dgv.Add_DataBindingComplete({
        param($s, $e)
        try {
            Set-StiliRighe
            $s.ClearSelection()
            if ($Script:SelezioneSalvata -and $Script:SelezioneSalvata.Count) {
                foreach ($row in $s.Rows) { if ($Script:SelezioneSalvata.Contains([string]$row.DataBoundItem.Row['Id'])) { $row.Selected = $true } }
            }
        } catch { Write-Log ('Stili righe: ' + $_.Exception.Message) }
    })
    $Script:CtxRep.Dgv.Add_CellEndEdit({
        param($s, $e)
        $row = $s.Rows[$e.RowIndex]
        $Script:ModificaInAttesa = @{ Id = [string]$row.DataBoundItem.Row['Id']; Col = $s.Columns[$e.ColumnIndex].Name; Valore = [string]$row.Cells[$e.ColumnIndex].Value }
        $Script:TimerApplica.Start()
    })
    # tendina sopra la tabella: un clic la toglie (conferma la lettura dell'informativa) e mostra le righe
    $Script:PnlInfo = New-Object Windows.Forms.Panel; $Script:PnlInfo.Dock = 'Fill'; $Script:PnlInfo.BackColor = [Drawing.Color]::FromArgb(74, 74, 73); $Script:PnlInfo.Cursor = [Windows.Forms.Cursors]::Hand
    $lt1 = New-Object Windows.Forms.Label; $lt1.Dock = 'Fill'; $lt1.TextAlign = 'MiddleCenter'; $lt1.ForeColor = $Script:Bianco; $lt1.Cursor = [Windows.Forms.Cursors]::Hand
    $lt1.Font = New-Object Drawing.Font($Script:NomeFont, 20, [Drawing.FontStyle]::Bold); $lt1.Text = 'Clicca qui per vedere la tabella delle attività'
    $li = New-Object Windows.Forms.Label; $li.Dock = 'Bottom'; $li.Height = 70; $li.Text = $Script:TestoInformativa; $li.Font = New-Object Drawing.Font($Script:NomeFont, 9)
    $li.ForeColor = [Drawing.Color]::Gainsboro; $li.TextAlign = 'MiddleCenter'; $li.Padding = New-Object Windows.Forms.Padding(20, 0, 20, 8); $li.Cursor = [Windows.Forms.Cursors]::Hand
    $bi = New-Pulsante 'Ho letto - mostra la tabella' $true; $bi.Visible = $false
    $Script:PnlInfo.Controls.AddRange(@($lt1, $li, $bi))
    foreach ($c in @($Script:PnlInfo, $lt1, $li)) { $c.Add_Click({ & $Script:AzConfermaInfo }) }
    $area.Controls.Add($Script:CtxRep.Dgv); $area.Controls.Add($Script:PnlInfo); $Script:PnlInfo.BringToFront()

    # Invio mail
    $pm = New-Object Windows.Forms.FlowLayoutPanel; $pm.Dock = 'Fill'; $pm.AutoSize = $true; $pm.BackColor = [Drawing.Color]::FromArgb(245, 245, 245); $pm.Padding = New-Object Windows.Forms.Padding(6, 3, 6, 3); $pm.Margin = New-Object Windows.Forms.Padding(0)
    $lm = New-Object Windows.Forms.Label; $lm.Text = 'Invio mail - Mittente (Outlook):'; $lm.Font = New-Object Drawing.Font($Script:NomeFont, 9.5, [Drawing.FontStyle]::Bold); $lm.AutoSize = $true; $lm.Margin = New-Object Windows.Forms.Padding(4, 9, 2, 0)
    $grp = New-Object Windows.Forms.FlowLayoutPanel; $grp.AutoSize = $true; $grp.Margin = New-Object Windows.Forms.Padding(0)
    $Script:LblCasella = New-Object Windows.Forms.Label; $Script:LblCasella.AutoSize = $true; $Script:LblCasella.Margin = New-Object Windows.Forms.Padding(3, 9, 3, 3)
    $Script:LblCasella.Font = New-Object Drawing.Font($Script:NomeFont, 9.5, [Drawing.FontStyle]::Bold); $Script:LblCasella.ForeColor = $Script:Arancio
    $Script:LblCasella.Text = $(if ($Script:Imp.CasellaMail) { $Script:Imp.CasellaMail } else { '(da scegliere)' })
    $bCas = New-Pulsante ((Get-Ico 0x1F4EE) + '  Cambia casella')
    $bCas.Add_Click({ Invoke-Sicuro { [void](Select-CasellaOutlook $true) } 'Casella mail' })
    $grp.Controls.AddRange(@($Script:LblCasella, $bCas))
    $la = New-Object Windows.Forms.Label; $la.Text = 'A:'; $la.AutoSize = $true; $la.Margin = New-Object Windows.Forms.Padding(10, 9, 2, 0)
    $Script:TxtDest = New-Object Windows.Forms.TextBox; $Script:TxtDest.Width = 250; $Script:TxtDest.Margin = New-Object Windows.Forms.Padding(3, 6, 3, 3); $Script:TxtDest.Text = $Script:Imp.Destinatario
    $lo = New-Object Windows.Forms.Label; $lo.Text = 'Oggetto:'; $lo.AutoSize = $true; $lo.Margin = New-Object Windows.Forms.Padding(10, 9, 2, 0)
    $Script:TxtOggetto = New-Object Windows.Forms.TextBox; $Script:TxtOggetto.Width = 380; $Script:TxtOggetto.Margin = New-Object Windows.Forms.Padding(3, 6, 3, 3)
    $Script:TxtOggetto.Add_KeyPress({ $Script:OggettoModificato = $true })
    $Script:ChkAllega = New-Object Windows.Forms.CheckBox; $Script:ChkAllega.Text = 'Allega Excel'; $Script:ChkAllega.AutoSize = $true; $Script:ChkAllega.Checked = [bool]$Script:Imp.AllegaExcel; $Script:ChkAllega.Margin = New-Object Windows.Forms.Padding(10, 8, 3, 3)
    $bTesto = New-Pulsante ((Get-Ico 0x1F4DD) + '  Testo mail...')
    $Script:BtnMail = New-Pulsante ((Get-Ico 0x2709) + '  Vedi bozza e-mail e poi invia') $true
    $Script:BtnScelte = New-Pulsante ((Get-Ico 0x1F5C2) + '  Invio e-mail solo attività selezionate')
    $Script:LblScelte = New-Object Windows.Forms.Label; $Script:LblScelte.AutoSize = $true; $Script:LblScelte.Margin = New-Object Windows.Forms.Padding(10, 10, 3, 0); $Script:LblScelte.Text = 'Attività scelte: 0'
    $Script:BtnScelte.Add_Click({ Invoke-Sicuro { Start-MailScelte } 'Invia attività scelte' })
    $bCal = New-Pulsante ((Get-Ico 0x1F4C5) + '  Copia nel calendario Outlook')
    $bCal.Add_Click({ Invoke-Sicuro { Start-CalendarioOutlook } 'Calendario Outlook' })
    $pm.Controls.AddRange(@($lm, $grp, $la, $Script:TxtDest, $lo, $Script:TxtOggetto, $Script:ChkAllega, $bTesto, $Script:BtnMail, $Script:LblScelte, $Script:BtnScelte, $bCal))

    # Barra di stato
    $status = New-Object Windows.Forms.StatusStrip
    $Script:StatoLbl = New-Object Windows.Forms.ToolStripStatusLabel; $Script:StatoLbl.Spring = $true; $Script:StatoLbl.TextAlign = 'MiddleLeft'; $Script:StatoLbl.Text = 'Pronto. Doppio clic su una cella per modificarla.'
    $Script:Progress = New-Object Windows.Forms.ToolStripProgressBar; $Script:Progress.Width = 220
    $Script:TempoLbl = New-Object Windows.Forms.ToolStripStatusLabel
    [void]$status.Items.AddRange(@($Script:StatoLbl, $Script:Progress, $Script:TempoLbl))

    # Menu
    $menu = New-Object Windows.Forms.MenuStrip; $menu.BackColor = $Script:Grigio
    function Add-Voce($padre, [string]$testo, [scriptblock]$azione, [string]$tasti) {
        $v = New-Object Windows.Forms.ToolStripMenuItem $testo
        if ($tasti) { $v.ShortcutKeys = [Windows.Forms.Keys]$tasti }
        $v.Tag = $azione
        $v.Add_Click({ param($s, $e) Invoke-Sicuro $s.Tag ($s.Text.Replace('&', '')) })
        [void]$padre.DropDownItems.Add($v); return $v
    }
    function New-MenuTop([string]$t) { $m = New-Object Windows.Forms.ToolStripMenuItem $t; $m.ForeColor = $Script:Bianco; [void]$menu.Items.Add($m); return $m }
    $mF = New-MenuTop '&File'
    [void](Add-Voce $mF 'Esporta in Excel' { Start-Export $null $false } 'Control, E')
    [void](Add-Voce $mF 'Salva con nome...' { & $Script:AzSalvaCome } 'Control, Shift, S')
    [void](Add-Voce $mF 'Apri cartella' { & $Script:AzApri } '')
    [void]$mF.DropDownItems.Add((New-Object Windows.Forms.ToolStripSeparator))
    [void](Add-Voce $mF 'Chiudi finestra (il Diario continua)' { $Script:FR.Hide() } '')
    [void](Add-Voce $mF 'Esci e chiudi il programma' { & $Script:AzEsci } '')
    $mR = New-MenuTop '&Report'
    [void](Add-Voce $mR 'Oggi' { Show-Report (Get-Date) } '')
    [void](Add-Voce $mR 'Giorno precedente' { Show-Report ($Script:DatiVista.Data.AddDays(-1)) } '')
    [void](Add-Voce $mR 'Giorno successivo' { Show-Report ($Script:DatiVista.Data.AddDays(1)) } '')
    [void](Add-Voce $mR 'Cambia giorno (calendario)...' { Show-CambiaGiorno } '')
    [void](Add-Voce $mR 'Copia nel calendario Outlook' { Start-CalendarioOutlook } '')
    [void](Add-Voce $mR 'Aggiorna' { Update-TabellaReport } 'F5')
    [void](Add-Voce $mR 'Pulisci filtri' { foreach ($tb in $Script:CtxRep.Filtri.Values) { $tb.Text = '' } } '')
    $mM = New-MenuTop 'D&iario'
    [void](Add-Voce $mM 'SOSPENDI / AVVIA DIARIO' { & $Script:AzStop } '')
    [void](Add-Voce $mM 'Soglie del tempo fatturato al cliente...' {
        $v = [Microsoft.VisualBasic.Interaction]::InputBox("Soglie in % sulle ore lavorate, separate da ;`nrosso sotto la prima, arancione fino alla seconda (obiettivo), verde dalla seconda in su.`nEsempio: 65;75", $Script:AppNome, ([string]$Script:Imp.SogliaRossa + ';' + [string]$Script:Imp.SogliaVerde))
        if ($v -match '^\s*(\d{1,3})\s*;\s*(\d{1,3})\s*$' -and [int]$Matches[1] -lt [int]$Matches[2] -and [int]$Matches[2] -le 100) { $Script:Imp.SogliaRossa = [int]$Matches[1]; $Script:Imp.SogliaVerde = [int]$Matches[2]; Save-Impostazioni; Update-Statistiche }
        elseif ($v) { Show-Info 'Scrivere due numeri crescenti separati da ; (es. 65;75).' 'Warning' }
    } '')
    $Script:MnuSchermo = Add-Voce $mM 'Leggi il nome del cliente dallo schermo (OCR di Windows)' { $n = -not $Script:MnuSchermo.Checked; $Script:MnuSchermo.Checked = $n; $Script:Imp.LeggiSchermo = $n; Save-Impostazioni } ''
    $Script:MnuSchermo.Checked = [bool]$Script:Imp.LeggiSchermo
    [void](Add-Voce $mM 'Minuti di inattività per la pausa...' {
        $v = [Microsoft.VisualBasic.Interaction]::InputBox('Minuti senza mouse/tastiera oltre i quali il tempo è pausa (1-60):', $Script:AppNome, [string]$Script:Imp.SogliaMin)
        $n = 0; if ([int]::TryParse($v, [ref]$n) -and $n -ge 1 -and $n -le 60) { $Script:Imp.SogliaMin = $n; Save-Impostazioni }
    } '')
    [void](Add-Voce $mM 'Orario del promemoria serale...' {
        $v = [Microsoft.VisualBasic.Interaction]::InputBox('Orario del promemoria (HH:MM, ora del PC):', $Script:AppNome, [string]$Script:Imp.OraPromemoria)
        if ($v -and (Convert-OraTesto $v)) { $Script:Imp.OraPromemoria = (Convert-OraTesto $v).ToString('hh\:mm'); $Script:Imp.UltimoPromemoria = ''; Save-Impostazioni }
    } '')
    $mI = New-MenuTop '&Impostazioni'
    [void](Add-Voce $mI 'Cognome e Nome operatore (oggetto mail)...' { Set-NomeOperatore $true } '')
    [void](Add-Voce $mI 'Casella mail di invio (Outlook)...' { [void](Select-CasellaOutlook $true) } '')
    [void](Add-Voce $mI 'Destinatari delle mail (report e segnalazioni)...' { Show-Destinatari } '')
    [void](Add-Voce $mI 'Righe di attività al giorno (massimo)...' {
        $v = [Microsoft.VisualBasic.Interaction]::InputBox("Numero massimo di righe di attività nel report del giorno (le attività brevi vicine vengono unite). Consigliato: 15-20.", $Script:AppNome, [string]$Script:Imp.MaxRighe)
        if ($v -match '^\s*(\d{1,3})\s*$' -and [int]$Matches[1] -ge 5) { $Script:Imp.MaxRighe = [int]$Matches[1]; Save-Impostazioni; Update-TabellaReport } elseif ($v) { Show-Info 'Scrivere un numero da 5 in su.' 'Warning' }
    } '')
    [void](Add-Voce $mI 'Regole attività...' { Show-EditorRegole 'Regole attività' $Script:FileRegAtt 'Attività svolta' 'Parola chiave -> descrizione dell''attività. Vale la prima regola che corrisponde. Senza regola: tipo di programma usato.' } '')
    [void](Add-Voce $mI 'Regole ragioni sociali...' { Show-EditorRegole 'Regole ragioni sociali' $Script:FileRegRS 'Ragione sociale' 'Parola chiave -> ragione sociale del cliente. Le correzioni fatte nella tabella vengono imparate in automatico per cartella.' } '')
    [void](Add-Voce $mI 'Ore da preventivo per ragione sociale...' { Show-EditorRegole 'Ore da preventivo' $Script:FilePreventivi 'Ore da preventivo [h]' 'Ragione sociale (scritta come nella tabella) -> ore da preventivo. Nel riepilogo: ore di oggi, effettuate finora, da preventivo e residue.' } '')
    [void](Add-Voce $mI 'Cartelle clienti...' {
        $v = [Microsoft.VisualBasic.Interaction]::InputBox("Cartelle che contengono una sottocartella per cliente (separate da ;).`nEs. D:\T1 Dropbox\DOC-SA\CLIENTI", $Script:AppNome, [string]$Script:Imp.RadiciClienti)
        if ($null -ne $v) { $Script:Imp.RadiciClienti = $v.Trim(); Save-Impostazioni; Import-Regole; if ($Script:FR.Visible) { Update-TabellaReport } }
    } '')
    $Script:MnuAvvio = Add-Voce $mI 'Avvia con Windows' { $n = -not $Script:MnuAvvio.Checked; Set-AvvioWindows $n; $Script:MnuAvvio.Checked = $n; $Script:Imp.AvvioWindows = $n; Save-Impostazioni } ''
    $Script:MnuAvvio.Checked = [bool]$Script:Imp.AvvioWindows
    [void](Add-Voce $mI 'Ricrea icona sul desktop' { Set-CollegamentoDesktop; Show-Info 'Icona creata. Tasto destro sull''icona > Aggiungi alla barra delle applicazioni.' } '')
    [void](Add-Voce $mI 'Apri cartella dati locali' { Start-Process explorer.exe -ArgumentList ('"' + $Script:DataDir + '"') } '')
    $mE = New-MenuTop '&Modifica'
    [void](Add-Voce $mE 'Aggiungi riga...' { Show-DialogoRiga } 'Control, N')
    [void](Add-Voce $mE 'Elimina righe selezionate (diventano pausa)' { Remove-RigheSelezionate } '')
    [void](Add-Voce $mE 'Tipo attività delle righe selezionate...' { Show-SceltaTipo } '')
    [void](Add-Voce $mE 'Incolla la priorità copiata nelle righe selezionate' { if ($Script:PrioritaCopiata) { Set-PrioritaRighe @(Get-IdSelezionati) $(if ($Script:PrioritaCopiata -eq '-') { '' } else { $Script:PrioritaCopiata }) } else { Show-Info 'Clic prima su una lettera A-E.' } } 'Control, Shift, V')
    [void](Add-Voce $mE 'Approva le righe rosse selezionate (attività di lavoro)' { Set-ApprovaSelezionati } '')
    [void]$mE.DropDownItems.Add((New-Object Windows.Forms.ToolStripSeparator))
    [void](Add-Voce $mE 'Pianifica attività...' { Show-DialogoPiano } '')
    [void](Add-Voce $mE 'Collega righe a un''attività pianificata...' { Show-CollegaPiano } '')
    [void](Add-Voce $mE 'Attività pianificata: fatta / da fare' { Switch-StatoPiano } '')
    [void](Add-Voce $mE 'Riporta a domani le attività pianificate selezionate' { Move-PianiDomani } '')
    [void](Add-Voce $mE 'Seleziona tutto' { $Script:CtxRep.Dgv.SelectAll() } '')
    $mH = New-MenuTop '&?'
    [void](Add-Voce $mH 'Legenda tasti (icone e descrizioni)' { Show-Legenda } 'F1')
    [void](Add-Voce $mH 'Segnalazione per migliorare questo software...' { Show-Segnalazione } '')
    [void](Add-Voce $mH 'Informativa' { Show-Info $Script:TestoInformativa } '')
    [void](Add-Voce $mH 'Informazioni' { Show-Info ("Diario del giorno`nRevisione: " + $Script:Revisione + ' ' + $Script:DataRev + "`n`n" + $Script:TestoNDA + "`n" + $Script:TestoCopyright + "`n`nDati: " + $Script:DataDir + "`nLog: " + $Script:LogFile + "`n`nInterpretazione: regole locali su programma, finestra e cartella del documento. Nessun servizio esterno.") } '')

    # Composizione
    $tl = New-Object Windows.Forms.TableLayoutPanel; $tl.Dock = 'Fill'; $tl.ColumnCount = 1; $tl.RowCount = 7; $tl.Margin = New-Object Windows.Forms.Padding(0)
    [void]$tl.ColumnStyles.Add((New-Object Windows.Forms.ColumnStyle('Percent', 100)))
    [void]$tl.RowStyles.Add((New-Object Windows.Forms.RowStyle('Absolute', 64)))
    foreach ($k in 1..4) { [void]$tl.RowStyles.Add((New-Object Windows.Forms.RowStyle('AutoSize'))) }
    [void]$tl.RowStyles.Add((New-Object Windows.Forms.RowStyle('Percent', 100)))
    [void]$tl.RowStyles.Add((New-Object Windows.Forms.RowStyle('AutoSize')))
    $tl.Controls.Add($head, 0, 0); $tl.Controls.Add($st, 0, 1); $tl.Controls.Add($Script:PnlSchema, 0, 2); $tl.Controls.Add($bar, 0, 3); $tl.Controls.Add($leg, 0, 4); $tl.Controls.Add($area, 0, 5); $tl.Controls.Add($pm, 0, 6)
    $f.Controls.Add($tl); $f.Controls.Add($status); $f.Controls.Add($menu); $f.MainMenuStrip = $menu

    # Azioni
    $Script:AzSalvaCome = {
        $dlg = New-Object Windows.Forms.SaveFileDialog; $dlg.Filter = 'Cartella di lavoro Excel (*.xlsx)|*.xlsx'; $dlg.InitialDirectory = $Script:TxtCartella.Text
        $dlg.FileName = $Script:FileBase + ' Risultati ' + (Get-NomeFileOperatore) + ' ' + (Get-Date -Format 'yyyy-MM-dd_HH-mm') + '.xlsx'
        if ($dlg.ShowDialog($Script:FR) -eq 'OK') { Start-Export $dlg.FileName $false }
    }
    $Script:AzApri = { $c = $Script:TxtCartella.Text.Trim(); if (-not (Test-Path -LiteralPath $c)) { [void](New-Item -ItemType Directory -Path $c -Force) }; Start-Process explorer.exe -ArgumentList ('"' + $c + '"') }
    $Script:AzStop = {
        if ($Script:Monitoraggio) { Set-Monitoraggio $false; Update-TabellaReport }
        else { Show-RiavvioAssistenza }
    }
    $bOggi.Add_Click({ Invoke-Sicuro { Show-Report (Get-Date) } 'Oggi' })
    $bAgg.Add_Click({ Invoke-Sicuro { Show-DialogoRiga } 'Aggiungi riga' })
    $bDel.Add_Click({ Invoke-Sicuro { Remove-RigheSelezionate } 'Elimina riga' })
    $bTipo.Add_Click({ Invoke-Sicuro { Show-SceltaTipo } 'Tipo attività' })
    $bAppr.Add_Click({ Invoke-Sicuro { Set-ApprovaSelezionati } 'Approva riga' })
    $bPers.Add_Click({ Invoke-Sicuro { Select-AttivitaPersonali } 'Seleziona attività personali' })
    $bSalva.Add_Click({ Invoke-Sicuro { Save-DatiOperatore $Script:DatiVista; Save-Segmenti; $Script:StatoLbl.Text = 'Report salvato alle ' + (Get-Date -Format 'HH:mm:ss'); $Script:StatoLbl.BackColor = $Script:Verdino } 'Salva' })
    $Script:BtnStop.Add_Click({ Invoke-Sicuro { & $Script:AzStop } 'Sospendi Diario' })
    $Script:BtnExcel.Add_Click({ Invoke-Sicuro { Start-Export $null $false } 'Esporta in Excel' })
    $bSalvaCome.Add_Click({ Invoke-Sicuro { & $Script:AzSalvaCome } 'Salva con nome' })
    $bApri.Add_Click({ Invoke-Sicuro { & $Script:AzApri } 'Apri cartella' })
    $bLeg.Add_Click({ Invoke-Sicuro { Show-Legenda } 'Legenda tasti' })
    $bSegn.Add_Click({ Invoke-Sicuro { Show-Segnalazione } 'Segnalazione' })
    $bSfoglia.Add_Click({
        Invoke-Sicuro {
            $d = New-Object Windows.Forms.FolderBrowserDialog; $d.Description = 'Cartella degli export Excel'; $d.SelectedPath = $Script:TxtCartella.Text
            if ($d.ShowDialog($Script:FR) -eq 'OK') { $Script:TxtCartella.Text = $d.SelectedPath; $Script:Imp.CartellaExport = $d.SelectedPath; Save-Impostazioni }
        } 'Sfoglia'
    })
    $bTesto.Add_Click({
        Invoke-Sicuro {
            $v = Show-TestoMail $Script:Imp.TestoMail
            if ($null -ne $v) { $Script:Imp.TestoMail = $v; Save-Impostazioni }
        } 'Testo mail'
    })
    $Script:BtnMail.Add_Click({ Invoke-Sicuro { Start-Export $null $true } 'Salva e prepara mail' })
    $Script:AzConfermaInfo = {
        Invoke-Sicuro {
            $Script:PnlInfo.Visible = $false; $Script:BtnMail.Enabled = $true
            if ($Script:InvioDopoConferma) { $Script:InvioDopoConferma = $false; Start-Export $null $true }
            $nuova = [pscustomobject]@{ DataOra = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ss'); Utente = $env:USERNAME; Operatore = ([string]$Script:Imp.NomeOperatore + ' - accordo di riservatezza e informativa accettati, rev.' + $Script:Revisione) }
            $l = Read-Tabella $Script:FileConferme @('DataOra', 'Utente', 'Operatore') @(); [void]$l.Add($nuova)
            Write-Tabella $Script:FileConferme @('DataOra', 'Utente', 'Operatore') $l
        } 'Conferma lettura'
    }
    $bi.Add_Click({ & $Script:AzConfermaInfo })
    $Script:DtGiorno.Add_ValueChanged({ if (-not $Script:BloccoData) { Invoke-Sicuro { Show-Report $Script:DtGiorno.Value } 'Cambio giorno' } })
    $f.Add_FormClosing({ param($s, $e) if (-not $Script:UscitaVera -and $e.CloseReason -eq 'UserClosing') { $e.Cancel = $true; $s.Hide() } })
}

function Show-TestoMail {
    param([string]$testo)
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Testo della mail'; $f.StartPosition = 'CenterParent'; $f.Size = New-Object Drawing.Size(640, 380); $f.Font = New-Object Drawing.Font($Script:NomeFont, 10)
    $t = New-Object Windows.Forms.TextBox; $t.Multiline = $true; $t.ScrollBars = 'Vertical'; $t.Dock = 'Fill'; $t.Text = $testo
    $l = New-Object Windows.Forms.Label; $l.Dock = 'Bottom'; $l.Height = 22; $l.ForeColor = $Script:Grigio; $l.Text = 'Segnaposto ammessi: {Nome} {Data} {Righe} {Tabella}. Senza {Tabella} la tabella va in fondo al testo.'
    $pb = New-Object Windows.Forms.FlowLayoutPanel; $pb.Dock = 'Bottom'; $pb.Height = 44; $pb.FlowDirection = 'RightToLeft'
    $an = New-Pulsante 'Annulla'; $an.DialogResult = 'Cancel'; $ok = New-Pulsante 'OK' $true; $ok.DialogResult = 'OK'
    $pb.Controls.AddRange(@($an, $ok))
    $f.Controls.Add($t); $f.Controls.Add($l); $f.Controls.Add($pb)
    if ($f.ShowDialog($Script:FR) -eq 'OK') { return $t.Text }
    return $null
}

function Set-NomeOperatore {
    param([bool]$chiediSempre)
    if ($Script:Imp.NomeOperatore -and -not $chiediSempre) { return }
    $pred = $Script:Imp.NomeOperatore
    if (-not $pred) {
        $em = Get-EmailOperatore
        if ($em) {
            $parti = @(($em -split '@')[0] -split '[._]' | Where-Object { $_ } | ForEach-Object { $_.Substring(0, 1).ToUpper() + $_.Substring(1) })
            [array]::Reverse($parti); $pred = $parti -join ' '
        }
    }
    $v = [Microsoft.VisualBasic.Interaction]::InputBox('Inserisci Cognome e Nome', $Script:AppNome, $pred)
    if ($v.Trim()) { $Script:Imp.NomeOperatore = $v.Trim(); Save-Impostazioni }
}

function Get-CaselleOutlook {
    # Caselle configurate nell'Outlook classico di questo PC (solo lettura)
    $l = New-Object System.Collections.Generic.List[string]
    $ol = $null; $ses = $null; $acc = $null
    try {
        try { $ol = New-Object -ComObject Outlook.Application } catch { throw 'Outlook classico non risponde su questo PC: impossibile leggere le caselle di posta.' }
        $ses = $ol.Session; $acc = $ses.Accounts
        foreach ($a in $acc) {
            try { $m = [string]$a.SmtpAddress; if ($m -and -not $l.Contains($m)) { $l.Add($m) } } catch { }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($a) } catch { }
        }
    } finally {
        foreach ($o in @($acc, $ses, $ol)) { if ($o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { } } }
    }
    return ,$l
}

function Select-CasellaOutlook {
    # Chiede quale casella di Outlook usare come mittente; la scelta resta memorizzata su questo PC
    param([bool]$chiediSempre = $false)
    if ($Script:Imp.CasellaMail -and -not $chiediSempre) { return $Script:Imp.CasellaMail }
    $caselle = Get-CaselleOutlook
    if ($caselle.Count -eq 0) { Show-Info 'In Outlook non risulta nessuna casella di posta configurata.' 'Warning'; return '' }
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Casella di posta per l''invio del report'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.StartPosition = 'CenterScreen'; $f.Font = New-Object Drawing.Font($Script:NomeFont, 10); $f.TopMost = $true
    $f.Size = New-Object Drawing.Size(560, [Math]::Min(600, 150 + 46 * $caselle.Count))
    $l = New-Object Windows.Forms.Label; $l.Text = 'Scegliere la casella di Outlook da cui inviare il report:'; $l.SetBounds(14, 12, 520, 22)
    $f.Controls.Add($l)
    $f.Tag = @{ Scelta = $null }
    $y = 42
    foreach ($c in $caselle) {
        $b = New-Pulsante ((Get-Ico 0x2709) + '  ' + $c) ($c -eq $Script:Imp.CasellaMail); $b.TextAlign = 'MiddleLeft'; $b.Location = New-Object Drawing.Point(14, $y); $b.MinimumSize = New-Object Drawing.Size(516, 38)
        $b.Tag = @{ M = $c; F = $f }
        $b.Add_Click({ param($s, $e) $s.Tag.F.Tag.Scelta = $s.Tag.M; $s.Tag.F.DialogResult = 'OK'; $s.Tag.F.Close() })
        $f.Controls.Add($b); $y += 46
    }
    $an = New-Pulsante 'Annulla'; $an.DialogResult = 'Cancel'; $an.Location = New-Object Drawing.Point(440, ($y + 4)); $f.CancelButton = $an; $f.Controls.Add($an)
    $own = $(if ($Script:FR -and $Script:FR.Visible) { $Script:FR } else { $null })
    if ($f.ShowDialog($own) -eq 'OK' -and $f.Tag.Scelta) {
        $Script:Imp.CasellaMail = [string]$f.Tag.Scelta; Save-Impostazioni
        if ($Script:LblCasella) { $Script:LblCasella.Text = $Script:Imp.CasellaMail }
        Write-Log ('Casella mail di invio: ' + $Script:Imp.CasellaMail)
    }
    return $Script:Imp.CasellaMail
}

function Show-Destinatari {
    # Destinatari chiesti alla prima installazione: report giornaliero e segnalazioni per migliorare il programma
    $f = New-Object Windows.Forms.Form
    $f.AutoScaleDimensions = New-Object Drawing.SizeF(96, 96); $f.AutoScaleMode = 'Dpi'
    $f.Text = 'Destinatari delle mail'; $f.FormBorderStyle = 'FixedDialog'; $f.MaximizeBox = $false; $f.MinimizeBox = $false
    $f.StartPosition = 'CenterScreen'; $f.TopMost = $true; $f.Size = New-Object Drawing.Size(640, 300); $f.Font = New-Object Drawing.Font($Script:NomeFont, 10)
    $l0 = New-Object Windows.Forms.Label; $l0.Text = 'Indirizzi a cui inviare le mail (più indirizzi separati da ;). Si possono cambiare in Impostazioni.'; $l0.SetBounds(14, 12, 600, 40)
    $l1 = New-Object Windows.Forms.Label; $l1.Text = 'Report attività del giorno (es. il proprio responsabile):'; $l1.SetBounds(14, 58, 600, 22)
    $t1 = New-Object Windows.Forms.TextBox; $t1.SetBounds(14, 82, 596, 26); $t1.Text = [string]$Script:Imp.Destinatario
    $l2 = New-Object Windows.Forms.Label; $l2.Text = 'Segnalazioni per migliorare questo software (chi cura il programma):'; $l2.SetBounds(14, 118, 600, 22)
    $t2 = New-Object Windows.Forms.TextBox; $t2.SetBounds(14, 142, 596, 26); $t2.Text = [string]$Script:Imp.DestSegnalazioni
    $ok = New-Pulsante ((Get-Ico 0x2714) + '  Salva') $true; $ok.Location = New-Object Drawing.Point(400, 196); $ok.DialogResult = 'OK'
    $an = New-Pulsante 'Più tardi'; $an.Location = New-Object Drawing.Point(520, 196); $an.DialogResult = 'Cancel'
    $f.AcceptButton = $ok; $f.CancelButton = $an
    $f.Controls.AddRange(@($l0, $l1, $t1, $l2, $t2, $ok, $an))
    $own = $(if ($Script:FR -and $Script:FR.Visible) { $Script:FR } else { $null })
    while ($f.ShowDialog($own) -eq 'OK') {
        $c1 = Test-Destinatari $t1.Text; $c2 = Test-Destinatari $t2.Text
        $err = @(); $err += $c1.Scartati; $err += $c2.Scartati
        if ($err.Count) { Show-Info ("Indirizzi non validi:`n" + ($err -join "`n")) 'Warning'; continue }
        $Script:Imp.Destinatario = ($c1.Validi -join '; '); $Script:Imp.DestSegnalazioni = ($c2.Validi -join '; '); Save-Impostazioni
        if ($Script:TxtDest) { $Script:TxtDest.Text = $Script:Imp.Destinatario }
        Write-Log 'Destinatari delle mail aggiornati'
        break
    }
}

function Get-NomeFileOperatore {
    $n = $(if ($Script:Imp.NomeOperatore) { $Script:Imp.NomeOperatore } else { $env:USERNAME })
    return ($n -replace '[\\/:*?"<>|]', '_')
}


# =====================================================================
# ESPORTAZIONE EXCEL E BOZZA MAIL (fuori dal thread della finestra)
# =====================================================================
function ConvertTo-Html { param([string]$t) return [System.Net.WebUtility]::HtmlEncode([string]$t) }

function Get-RigheVisibili {
    # Righe del report come appaiono in tabella (con i filtri applicati)
    $out = New-Object System.Collections.ArrayList
    $tb = $Script:CtxRep.Filtrata
    if ($null -eq $tb) { return ,$out }
    foreach ($r in $tb.Rows) { $x = Get-RigaReport ([string]$r['Id']); if ($x) { [void]$out.Add($x) } }
    return ,$out
}

function Get-Riepiloghi {
    # Per ragione sociale: oggi, effettuate finora, da preventivo, residue. Per tipo: durata e minuti.
    param($righe, [datetime]$giorno)
    $eff = Get-OreEffettuate $giorno
    $prev = Get-OrePreventivo
    $rs = foreach ($x in (Get-RiepilogoPer $righe 'RS')) {
        $k = $x.Chiave.ToLower()
        $e = $(if ($eff.ContainsKey($k)) { $eff[$k] / 3600.0 } else { $x.Secondi / 3600.0 })
        $p = $(if ($prev.ContainsKey($k)) { [double]$prev[$k] } else { $null })
        [pscustomobject]@{ RS = $x.Chiave; Secondi = $x.Secondi; Oggi = [Math]::Round($x.Secondi / 3600.0, 2); Effettuato = [Math]::Round($e, 2)
            Preventivo = $p; Residuo = $(if ($null -ne $p) { [Math]::Round($p - $e, 2) } else { $null }) }
    }
    $tp = foreach ($x in (Get-RiepilogoPer $righe 'Tipo' 'Varie')) { [pscustomobject]@{ Tipo = $x.Chiave; Secondi = $x.Secondi; Minuti = [int][Math]::Round($x.Secondi / 60.0) } }
    return @{ RS = @($rs); Tipo = @($tp) }
}

$Script:ColLogInvii = @('DataOra', 'Mittente', 'Destinatario', 'Oggetto', 'Righe', 'Allegato', 'Esito', 'Giorno')

function Get-InvioGiorno {
    # data e ora dell'ultimo invio del Diario di un giorno (dal registro invii); '' se mai inviato
    param([datetime]$d)
    $g = $d.ToString('yyyy-MM-dd'); $ult = ''
    foreach ($x in (Read-Tabella $Script:FileLogInvii $Script:ColLogInvii @())) {
        if ([string]$x.Esito -like 'Errore*') { continue }
        if ([string]$x.Giorno -eq $g -or ([string]$x.Oggetto -like ($g + '*Diario*') -or [string]$x.Oggetto -like ($g + '*Report*'))) { $ult = [string]$x.DataOra }
    }
    if (-not $ult -and $Script:Imp.UltimoInvioGiorno -eq $g) { $ult = [string]$Script:Imp.UltimoInvio }
    return $ult
}

function Get-HtmlTabellaAttivita {
    # Tabella semplice e regolare (una riga per attività, nessuna cella unita, niente simboli), più lo stesso
    # contenuto come testo con campi separati da ; : leggibile da una persona e rileggibile da un programma
    param($righe)
    $th = '<th style="background:#E94E1B;color:#FFFFFF;padding:5px 8px;border:1px solid #C8401A;text-align:left">'
    $td = '<td style="padding:4px 8px;border:1px solid #D6D6D6;vertical-align:top">'
    $col = @('Data', 'Ora inizio', 'Ora fine', 'Durata minuti', 'Durata HH:MM:SS', 'Priorita', 'Tipo attivita', 'Ragione sociale', 'Attivita svolta', 'Miei appunti', 'In capo a Safetia')
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><tr>')
    foreach ($h in $col) { [void]$sb.Append($th + $h + '</th>') }
    [void]$sb.Append('</tr>')
    $txt = New-Object System.Text.StringBuilder
    [void]$txt.AppendLine(($col -join ';'))
    foreach ($r in ($righe | Sort-Object Inizio)) {
        $sec = ($r.Fine - $r.Inizio).TotalSeconds
        $v = @($r.Inizio.ToString('yyyy-MM-dd'), $r.Inizio.ToString('HH:mm'), $r.Fine.ToString('HH:mm'), [string][int][Math]::Round($sec / 60.0), (Format-Durata3 $sec),
               [string]$r.Priorita, [string]$r.Tipo, [string]$r.RS, [string]$r.Attivita, [string]$r.Documenti, $(if ($r.Capo -eq 'SI') { 'SI' } else { 'NO' }))
        [void]$sb.Append('<tr>')
        foreach ($x in $v) { [void]$sb.Append($td + (ConvertTo-Html $x) + '</td>') }
        [void]$sb.Append('</tr>')
        [void]$txt.AppendLine((($v | ForEach-Object { ([string]$_ -replace '[;\r\n]+', ' ').Trim() }) -join ';'))
    }
    [void]$sb.Append('</table>')
    $pre = '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:9pt;color:#555555;margin:12px 0 2px 0">Dati in formato testo (una riga per attività, campi separati da ;):</p>' +
        '<pre style="font-family:Consolas,Courier New,monospace;font-size:9pt;background:#F5F5F5;border:1px solid #D6D6D6;padding:6px">' + (ConvertTo-Html $txt.ToString()) + '</pre>'
    return $sb.ToString() + $pre
}

function Start-MailScelte {
    # Mail con le sole attività spuntate nella colonna Scegli, da inserire nel gestionale Eduplanweb
    if ($Script:Export) { Show-Info 'Operazione già in corso.'; return }
    $righe = @($Script:ReportVista.Righe | Where-Object { $Script:Selezionate.Contains([string]$_.Id) -and -not (Test-NonLavoro $_.Tipo) })
    if ($righe.Count -eq 0) { Show-Info 'Spuntare nella colonna "Scegli" le attività da inviare (clic sull''intestazione = tutte).'; return }
    $chk = Test-Destinatari $Script:TxtDest.Text
    if ($chk.Scartati.Count) { Show-Info ("Indirizzi non validi, da correggere:`n" + ($chk.Scartati -join "`n")) 'Warning'; return }
    if ($chk.Validi.Count -eq 0) { Show-Info 'Scrivere l''indirizzo del destinatario nel campo A:.' 'Warning'; return }
    $casella = Select-CasellaOutlook $false
    if (-not $casella) { Show-Info 'Scegliere la casella di Outlook da cui inviare (tasto Cambia casella).' 'Warning'; return }
    $ini = ($righe | Measure-Object -Property Inizio -Minimum).Minimum; $fin = ($righe | Measure-Object -Property Fine -Maximum).Maximum
    $oggetto = 'Invio attività svolte da inserire a gestionale Eduplanweb del ' + $ini.ToString('yyyy-MM-dd') + ' dalle ore ' + $ini.ToString('HH:mm') + ' alle ore ' + $fin.ToString('HH:mm')
    $nome = $(if ($Script:Imp.NomeOperatore) { $Script:Imp.NomeOperatore } else { $env:USERNAME })
    $corpo = '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><p>Attività svolte da inserire nel gestionale Eduplanweb.<br>Operatore: ' + (ConvertTo-Html $nome) + ' - Attività: ' + $righe.Count + '</p>' +
        (Get-HtmlTabellaAttivita $righe) + '<p style="font-size:8pt;color:#777777">SAFETIA - Diario del giorno - Revisione: ' + $Script:Revisione + '</p></div><br>'
    Start-MailOutlook @{ Mittente = $casella; Destinatari = ($chk.Validi -join '; '); Oggetto = $oggetto; Corpo = $corpo; Allegati = @(); Invia = $false; Righe = $righe.Count; Report = $false } 'Attività per Eduplanweb'
}

function Get-CorpoMail {
    param($righe, $rep, [datetime]$giorno, [string]$nome, $riepTab)
    $testo = [string]$Script:Imp.TestoMail
    foreach ($m in [regex]::Matches($testo, '\{(\w+)\}')) {
        if (@('Nome', 'Data', 'Righe', 'Tabella') -notcontains $m.Groups[1].Value) { throw ("Nel testo della mail c'è il segnaposto {" + $m.Groups[1].Value + "} che il programma non conosce. Correggerlo con il pulsante Testo mail.") }
    }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt">')
    [void]$sb.Append('<tr>')
    $coloriP = @{ 'A' = '#C00000'; 'B' = '#E94E1B'; 'C' = '#F2C200'; 'D' = '#2F75B5'; 'E' = '#808080' }
    foreach ($h in @('Priorità', 'Ora inizio', 'Ora fine', 'HH:MM:SS impiegati', 'Tipo attività', 'Ragione sociale', 'Attività svolta', 'Miei appunti', 'In capo a Safetia')) {
        [void]$sb.Append('<th style="background:#E94E1B;color:#FFFFFF;padding:6px 8px;border:1px solid #C8401A;text-align:left">' + (ConvertTo-Html $h) + '</th>')
    }
    [void]$sb.Append('</tr>')
    $i = 0
    foreach ($r in $righe) {
        $fondo = $(if (Test-NonLavoro $r.Tipo) { '#ECECEC' } elseif ($r.Tipo -like 'Telefonata*') { '#E2EEFB' } elseif ($i % 2) { '#F7F7F7' } else { '#FFFFFF' })
        $col = $(if (Test-NonLavoro $r.Tipo) { '#777777' } else { '#222222' })
        $td = '<td style="padding:5px 8px;border:1px solid #D6D6D6;background:' + $fondo + ';color:' + $col + '">'
        $tdp = $(if ($coloriP.ContainsKey([string]$r.Priorita)) { '<td style="padding:5px 8px;border:1px solid #D6D6D6;text-align:center;font-weight:bold;background:' + $coloriP[[string]$r.Priorita] + ';color:' + $(if ($r.Priorita -eq 'C') { '#000000' } else { '#FFFFFF' }) + '">' } else { $td })
        $hb = { param($t) $x = Split-OraGrassetto $t; '<b>' + $x[0] + '</b>' + $x[1] }
        [void]$sb.Append('<tr>' + $tdp + [string]$r.Priorita + '</td>' + $td + $r.Inizio.ToString('HH:mm') + '</td>' + $td + $r.Fine.ToString('HH:mm') + '</td>' + $td + (& $hb (Format-Durata3 ($r.Fine - $r.Inizio).TotalSeconds)) + '</td>' +
            $td + (ConvertTo-Html ((Get-IconaTipo $r.Tipo) + ' ' + $r.Tipo)) + '</td>' + $td + (ConvertTo-Html $r.RS) + '</td>' + $td + (ConvertTo-Html $r.Attivita) + '</td>' +
            $td + (ConvertTo-Html $r.Documenti) + '</td>' + $td + $(if ($r.Capo -eq 'SI') { 'SI' } else { 'NO' }) + '</td></tr>')
        $i++
    }
    [void]$sb.Append('</table>')
    $riep = '<table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:8px 0 12px 0"><tr>'
    $rf = Get-RipartizioneFatturato $righe
    $liv = Get-LivelloSoglia $rf.PercCliente ([double]$Script:Imp.SogliaRossa) ([double]$Script:Imp.SogliaVerde)
    $colF = $(switch ($liv) { 'rosso' { '#C00000' } 'arancione' { '#E68C00' } default { '#008C3C' } })
    foreach ($c in @(@('TEMPO LAVORATO OGGI', (Format-Durata3 $rf.Lavoro), '#4A4A49'), @('TEMPO FATTURATO AL CLIENTE', ((Format-Durata3 $rf.Cliente) + ' - ' + $rf.PercCliente.ToString('0.#', $Script:CultIt) + '% (obiettivo ' + $Script:Imp.SogliaVerde + '%)'), $colF),
                     @('TEMPO ADDEBITATO A SAFETIA', ((Format-Durata3 $rf.Safetia) + ' - ' + $rf.PercSafetia.ToString('0.#', $Script:CultIt) + '%'), '#4A4A49'),
                     @('Pausa', (Format-Durata3 $rep.Pausa), '#4A4A49'), @('Telefonate', ([string]$rep.NTelefonate + ' (' + (Format-Durata3 $rep.Telefonate) + ')'), '#4A4A49'), @('Totale giornata', (Format-Durata3 $rep.Totale), '#4A4A49'))) {
        $riep += '<td style="background:' + $c[2] + ';color:#FFFFFF;padding:6px 12px;border:2px solid #FFFFFF"><span style="font-size:8pt">' + $c[0] + '</span><br><b style="font-size:12pt">' + $c[1] + '</b></td>'
    }
    $riep += '</tr></table>'
    $th = '<th style="background:#4A4A49;color:#FFFFFF;padding:5px 8px;border:1px solid #333333;text-align:left">'
    $tdx = '<td style="padding:4px 8px;border:1px solid #D6D6D6">'
    $num = { param($v) if ($null -eq $v) { '-' } else { ([double]$v).ToString('#,##0.00', $Script:CultIt) } }
    $t1 = '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0"><b>Ore per ragione sociale</b></p><table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><tr>' +
        $th + 'Ragione sociale</th>' + $th + 'Oggi [h]</th>' + $th + 'Effettuato [h]</th>' + $th + 'Da preventivo [h]</th>' + $th + 'Residuo [h]</th></tr>'
    foreach ($x in $riepTab.RS) {
        $res = $(if ($null -ne $x.Residuo -and $x.Residuo -lt 0) { '<td style="padding:4px 8px;border:1px solid #D6D6D6;background:#FACDCD">' } else { $tdx })
        $t1 += '<tr>' + $tdx + (ConvertTo-Html $x.RS) + '</td>' + $tdx + (& $num $x.Oggi) + '</td>' + $tdx + (& $num $x.Effettuato) + '</td>' + $tdx + (& $num $x.Preventivo) + '</td>' + $res + (& $num $x.Residuo) + '</td></tr>'
    }
    $t1 += '</table>'
    $t2 = '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0"><b>Riepilogo per tipo di attività</b></p><table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><tr>' +
        $th + 'Tipo di attività</th>' + $th + 'HH:MM:SS</th>' + $th + 'Minuti</th></tr>'
    foreach ($x in $riepTab.Tipo) { $t2 += '<tr>' + $tdx + (ConvertTo-Html ((Get-IconaTipo $x.Tipo) + ' ' + $x.Tipo)) + '</td>' + $tdx + (Format-Durata3 $x.Secondi) + '</td>' + $tdx + $x.Minuti + '</td></tr>' }
    $t2 += '</table>'
    $t3 = ''
    $piani = @($Script:PianiVista)
    if ($piani.Count) {
        $t3 = '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0"><b>Attività pianificate: previsto e consuntivo</b></p><table style="border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt"><tr>' +
            $th + 'Priorità</th>' + $th + 'Ragione sociale</th>' + $th + 'Che cosa</th>' + $th + 'Tempo presunto</th>' + $th + 'Tempo consuntivo</th>' + $th + 'Orario</th>' + $th + 'Stato</th></tr>'
        foreach ($p in ($piani | Sort-Object { Get-RangoPriorita $_.Priorita })) {
            $tp = $(if ($coloriP.ContainsKey([string]$p.Priorita)) { '<td style="padding:4px 8px;border:1px solid #D6D6D6;text-align:center;font-weight:bold;background:' + $coloriP[[string]$p.Priorita] + ';color:' + $(if ($p.Priorita -eq 'C') { '#000000' } else { '#FFFFFF' }) + '">' } else { $tdx })
            $ora = $(if ($p.Inizio) { $p.Inizio.ToString('HH:mm') + ' - ' + $p.Fine.ToString('HH:mm') } else { '-' })
            $t3 += '<tr>' + $tp + [string]$p.Priorita + '</td>' + $tdx + (ConvertTo-Html $p.RS) + '</td>' + $tdx + (ConvertTo-Html $p.Attivita) + '</td>' + $tdx + (Format-Minuti $p.Presunto) + '</td>' + $tdx +
                $(if ($p.Consuntivo -gt 0) { Format-Durata3 $p.Consuntivo } else { '-' }) + '</td>' + $tdx + $ora + '</td>' + $tdx + (ConvertTo-Html $p.Stato) + '</td></tr>'
        }
        $t3 += '</table>'
    }
    $det = '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0"><b>Dettaglio attività</b></p>'
    $tabella = $riep + $t3 + $t1 + $t2 + $det + (Get-HtmlTabellaAttivita @($righe | Where-Object { $_.Tipo -ne 'Pianificata' }))
    $t = ConvertTo-Html $testo
    $t = $t.Replace('{Nome}', (ConvertTo-Html $nome)).Replace('{Data}', $giorno.ToString('dd/MM/yyyy')).Replace('{Righe}', [string]@($righe).Count)
    $t = $t -replace "`r?`n", '<br>'
    if ($t.Contains('{Tabella}')) { $t = $t.Replace('{Tabella}', $tabella) } else { $t = $t + '<br>' + $tabella }
    $piede = '<p style="font-family:Segoe UI,Arial,sans-serif;font-size:8pt;color:#777777">SAFETIA - Diario del giorno - Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev + '. Report verificato dall''operatore prima dell''invio.</p>'
    return '<div style="font-family:Segoe UI,Arial,sans-serif;font-size:10pt">' + $t + '</div>' + $piede + '<br>'
}

function Get-TestoCella {
    # Evita che Excel scambi un testo per una formula
    param([string]$t)
    if ($t -and $t -match '^[=+\-@]') { return "'" + $t }
    return $t
}

function Test-Destinatari {
    param([string]$testo)
    $ok = New-Object System.Collections.Generic.List[string]; $scarti = New-Object System.Collections.Generic.List[string]
    foreach ($x in ($testo -split '[;,]')) {
        $a = $x.Trim(); if (-not $a) { continue }
        if ($a -match '^[^@\s]+@[^@\s]+\.[^@\s]+$') { if (-not ($ok | Where-Object { $_ -ieq $a })) { $ok.Add($a) } } else { $scarti.Add($a) }
    }
    return @{ Validi = $ok; Scartati = $scarti }
}

# ---------------------------------------------------------------------
# File Excel scritto direttamente (nessun uso di Excel installato: niente errori di conversione)
# ---------------------------------------------------------------------
function Get-StileRiga {
    param([string]$tipo, [string]$base)
    if (Test-NonLavoro $tipo) { if ($base -eq 'Ora') { return 'OraP' } elseif ($base -eq 'Durata') { return 'DurataP' } else { return 'TestoP' } }
    if ($tipo -like 'Telefonata*') { if ($base -eq 'Ora') { return 'OraT' } elseif ($base -eq 'Durata') { return 'DurataT' } else { return 'TestoT' } }
    return $base
}

function New-FogliReport {
    param($righe, $rep, $rp, [datetime]$giorno, [string]$nome, [string]$iso, [string]$cartella)
    $Fr = New-Object System.Collections.ArrayList
    $add = { param($celle) [void]$Fr.Add($celle) }
    & $add @((New-Cella 'SAFETIA - Diario del giorno' 'Titolo'))
    & $add @((New-Cella ('Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev) 'Grigio'))
    & $add @((New-Cella ('Ultimo export: ' + $iso) 'Grigio'))
    & $add @((New-Cella ('Operatore: ' + $nome + '  -  Giorno: ' + $giorno.ToString('dd/MM/yyyy')) 'Grassetto'))
    $rf = Get-RipartizioneFatturato $righe
    & $add @((New-Cella ('TEMPO LAVORATO OGGI ' + (Format-Durata3 $rf.Lavoro) + '  -  TEMPO FATTURATO AL CLIENTE ' + (Format-Durata3 $rf.Cliente) + ' (' + $rf.PercCliente.ToString('0.#', $Script:CultIt) + '%, obiettivo ' + $Script:Imp.SogliaVerde + '%)  -  TEMPO ADDEBITATO A SAFETIA ' + (Format-Durata3 $rf.Safetia) + ' (' + $rf.PercSafetia.ToString('0.#', $Script:CultIt) + '%)') 'Grassetto'))
    & $add @((New-Cella ('Pausa ' + (Format-Durata3 $rep.Pausa) + '  -  Telefonate ' + $rep.NTelefonate + ' (' + (Format-Durata3 $rep.Telefonate) + ')  -  Totale giornata ' + (Format-Durata3 $rep.Totale)) 'Grigio'))
    & $add $null
    & $add @(foreach ($h in @('Priorità', 'Ora inizio', 'Ora fine', 'HH:MM:SS impiegati', 'Tipo attività', 'Ragione sociale', 'Attività svolta', 'Miei appunti', 'In capo a Safetia')) { New-Cella $h 'Intestazione' })
    foreach ($r in $righe) {
        $pr = [string]$r.Priorita
        $sp = $(if ($pr -match '^[A-E]$') { 'P' + $pr } else { Get-StileRiga $r.Tipo 'Testo' })
        & $add @((New-Cella $pr $sp), (New-Cella ([double]$r.Inizio.TimeOfDay.TotalDays) (Get-StileRiga $r.Tipo 'Ora')), (New-Cella ([double]$r.Fine.TimeOfDay.TotalDays) (Get-StileRiga $r.Tipo 'Ora')),
            (New-Cella ([double](($r.Fine - $r.Inizio).TotalSeconds / 86400.0)) (Get-StileRiga $r.Tipo 'Durata')), (New-Cella ((Get-IconaTipo $r.Tipo) + ' ' + $r.Tipo) (Get-StileRiga $r.Tipo 'Testo')),
            (New-Cella ([string]$r.RS) (Get-StileRiga $r.Tipo 'Testo')), (New-Cella ([string]$r.Attivita) (Get-StileRiga $r.Tipo 'Testo')), (New-Cella ([string]$r.Documenti) (Get-StileRiga $r.Tipo 'Testo')),
            (New-Cella $(if ($r.Capo -eq 'SI') { 'SI' } else { 'NO' }) (Get-StileRiga $r.Tipo 'Testo')))
    }
    $piani = @($Script:PianiVista | Sort-Object { Get-RangoPriorita $_.Priorita })
    if ($piani.Count) {
        & $add $null; & $add @((New-Cella 'Attività pianificate: previsto e consuntivo' 'TestoG'))
        & $add @(foreach ($h in @('Priorità', 'Ragione sociale', 'Che cosa', 'Tempo presunto', 'Tempo consuntivo', 'Orario', 'Stato')) { New-Cella $h 'Intestazione' })
        foreach ($p in $piani) {
            $pr = [string]$p.Priorita
            & $add @((New-Cella $pr $(if ($pr -match '^[A-E]$') { 'P' + $pr } else { 'Testo' })), (New-Cella ([string]$p.RS) 'Testo'), (New-Cella ([string]$p.Attivita) 'Testo'),
                (New-Cella ([double]([double]$p.Presunto / 1440.0)) 'OreMin'), (New-Cella ([double]($p.Consuntivo / 86400.0)) 'Durata'),
                (New-Cella $(if ($p.Inizio) { $p.Inizio.ToString('HH:mm') + ' - ' + $p.Fine.ToString('HH:mm') } else { '' }) 'Testo'), (New-Cella ([string]$p.Stato) 'Testo'))
        }
    }
    & $add $null; & $add @((New-Cella 'Ore per ragione sociale' 'TestoG'))
    & $add @(foreach ($h in @('Ragione sociale', 'HH:MM:SS oggi', 'Oggi [h]', 'Effettuato [h]', 'Da preventivo [h]', 'Residuo [h]')) { New-Cella $h 'Intestazione' })
    foreach ($x in $rp.RS) {
        & $add @((New-Cella ([string]$x.RS) 'Testo'), (New-Cella ([double]($x.Secondi / 86400.0)) 'Durata'), (New-Cella ([double]$x.Oggi) 'Decimali'), (New-Cella ([double]$x.Effettuato) 'Decimali'),
            (New-Cella $(if ($null -ne $x.Preventivo) { [double]$x.Preventivo } else { $null }) 'Decimali'), (New-Cella $(if ($null -ne $x.Residuo) { [double]$x.Residuo } else { $null }) 'DecRosso'))
    }
    & $add $null; & $add @((New-Cella 'Riepilogo per tipo di attività' 'TestoG'))
    & $add @((New-Cella 'Tipo di attività' 'Intestazione'), (New-Cella 'HH:MM:SS' 'Intestazione'), (New-Cella 'Minuti' 'Intestazione'))
    foreach ($x in $rp.Tipo) { & $add @((New-Cella ((Get-IconaTipo $x.Tipo) + ' ' + $x.Tipo) 'Testo'), (New-Cella ([double]($x.Secondi / 86400.0)) 'Durata'), (New-Cella ([double]$x.Minuti) 'Intero')) }

    $I = New-Object System.Collections.ArrayList
    [void]$I.Add(@((New-Cella 'SAFETIA - Diario del giorno - Impostazioni' 'Titolo')))
    [void]$I.Add(@((New-Cella ('Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev) 'Grigio')))
    [void]$I.Add(@((New-Cella 'Cartella di salvataggio' 'Grassetto'), (New-Cella $cartella)))
    [void]$I.Add(@((New-Cella 'Ultimo export:' 'Grassetto'), (New-Cella $iso)))
    [void]$I.Add(@((New-Cella $Script:TestoCopyright 'Grigio')))
    [void]$I.Add(@((New-Cella 'Oggetto mail predefinito' 'Grassetto'), (New-Cella ([string]$Script:TxtOggetto.Text))))
    [void]$I.Add(@((New-Cella 'Testo mail predefinito' 'Grassetto'), (New-Cella ([string]$Script:Imp.TestoMail) 'Testo')))
    $fogli = New-Object System.Collections.ArrayList
    [void]$fogli.Add(@{ Nome = ('Report ' + $giorno.ToString('dd-MM-yyyy')); Righe = $Fr; Larghezze = @(10, 11, 11, 12, 30, 28, 55, 30, 11) })
    [void]$fogli.Add(@{ Nome = 'Impostazioni'; Righe = $I; Larghezze = @(28, 70) })
    $log = Read-Tabella $Script:FileLogInvii @('DataOra', 'Mittente', 'Destinatario', 'Oggetto', 'Righe', 'Allegato', 'Esito') @()
    if ($log.Count) {
        $L = New-Object System.Collections.ArrayList
        [void]$L.Add(@(foreach ($h in @('Data e ora', 'Mittente', 'Destinatario', 'Oggetto', 'Righe', 'Allegato', 'Esito')) { New-Cella $h 'Intestazione' }))
        foreach ($x in $log) { [void]$L.Add(@(foreach ($c in @('DataOra', 'Mittente', 'Destinatario', 'Oggetto', 'Righe', 'Allegato', 'Esito')) { New-Cella ([string]$x.$c) 'Testo' })) }
        [void]$fogli.Add(@{ Nome = 'Log invii'; Righe = $L; Larghezze = @(18, 26, 30, 45, 8, 40, 40) })
    }
    return ,$fogli
}

$Script:ColRegistro = @('Data', 'Priorita', 'OraInizio', 'OraFine', 'Secondi', 'Tipo', 'RS', 'Attivita', 'Documenti', 'Capo', 'Operatore', 'Esportato', 'Sessione')
$Script:FileRegistro = Join-Path $Script:DataDir 'registro_esportazioni.csv'

function Update-RegistroEsportazioni {
    # Registro unico: il giorno esportato sostituisce le sue righe precedenti; il file Excel unico viene rigenerato
    param($righe, [datetime]$giorno, [string]$nome, [string]$iso, [string]$cartella)
    $g = $giorno.ToString('yyyy-MM-dd')
    $nuove = foreach ($r in $righe) {
        [pscustomobject]@{ Data = $g; Priorita = [string]$r.Priorita; OraInizio = $r.Inizio.ToString('HH:mm:ss'); OraFine = $r.Fine.ToString('HH:mm:ss')
            Secondi = [string][int]($r.Fine - $r.Inizio).TotalSeconds; Tipo = [string]$r.Tipo; RS = [string]$r.RS; Attivita = [string]$r.Attivita; Documenti = [string]$r.Documenti
            Capo = $(if ($r.Capo -eq 'SI') { 'SI' } else { 'NO' }); Operatore = $nome; Esportato = $iso }
    }
    $ses = Get-SessioneGiorno $giorno
    foreach ($x in $nuove) { $x | Add-Member -NotePropertyName Sessione -NotePropertyValue $ses -Force }
    $reg = Update-Registro (Read-Tabella $Script:FileRegistro $Script:ColRegistro @()) $g @($nuove) $ses
    Write-Tabella $Script:FileRegistro $Script:ColRegistro $reg
    $Fr = New-Object System.Collections.ArrayList
    [void]$Fr.Add(@((New-Cella 'SAFETIA - Diario del giorno - Registro delle esportazioni' 'Titolo')))
    [void]$Fr.Add(@((New-Cella ('Revisione: ' + $Script:Revisione + ' ' + $Script:DataRev) 'Grigio')))
    [void]$Fr.Add(@((New-Cella ('Ultimo export: ' + $iso + '  -  Operatore: ' + $nome) 'Grigio')))
    [void]$Fr.Add($null)
    [void]$Fr.Add(@(foreach ($h in @('Data', 'Priorità', 'Ora inizio', 'Ora fine', 'HH:MM:SS impiegati', 'Tipo attività', 'Ragione sociale', 'Attività svolta', 'Miei appunti', 'In capo a Safetia', 'Operatore', 'Esportato il')) { New-Cella $h 'Intestazione' }))
    foreach ($x in $reg) {
        $d = [datetime]::ParseExact([string]$x.Data, 'yyyy-MM-dd', $Script:CultInv)
        $ti = Convert-OraTesto ([string]$x.OraInizio); $tf = Convert-OraTesto ([string]$x.OraFine)
        $pr = [string]$x.Priorita
        [void]$Fr.Add(@((New-Cella $d.ToString('dd/MM/yyyy') 'Testo'), (New-Cella $pr $(if ($pr -match '^[A-E]$') { 'P' + $pr } else { Get-StileRiga $x.Tipo 'Testo' })),
            (New-Cella $(if ($ti) { [double]$ti.TotalDays } else { $null }) (Get-StileRiga $x.Tipo 'Ora')), (New-Cella $(if ($tf) { [double]$tf.TotalDays } else { $null }) (Get-StileRiga $x.Tipo 'Ora')),
            (New-Cella ([double]([double]$x.Secondi / 86400.0)) (Get-StileRiga $x.Tipo 'Durata')), (New-Cella ((Get-IconaTipo $x.Tipo) + ' ' + $x.Tipo) (Get-StileRiga $x.Tipo 'Testo')),
            (New-Cella ([string]$x.RS) (Get-StileRiga $x.Tipo 'Testo')), (New-Cella ([string]$x.Attivita) (Get-StileRiga $x.Tipo 'Testo')), (New-Cella ([string]$x.Documenti) (Get-StileRiga $x.Tipo 'Testo')),
            (New-Cella ([string]$x.Capo) (Get-StileRiga $x.Tipo 'Testo')), (New-Cella ([string]$x.Operatore) (Get-StileRiga $x.Tipo 'Testo')), (New-Cella ([string]$x.Esportato) (Get-StileRiga $x.Tipo 'Testo'))))
    }
    $I = New-Object System.Collections.ArrayList
    [void]$I.Add(@((New-Cella 'Impostazioni' 'Titolo')))
    [void]$I.Add($null)
    [void]$I.Add(@((New-Cella 'Cartella di salvataggio' 'Grassetto'), (New-Cella $cartella)))
    [void]$I.Add(@((New-Cella 'Ultimo export:' 'Grassetto'), (New-Cella $iso)))
    $file = Join-Path $cartella 'Diario - registro.xlsx'
    if (Test-Path -LiteralPath (Join-Path $cartella '~$Diario - registro.xlsx')) { return ('Registro non aggiornato: il file è aperto in Excel. Chiuderlo: si aggiornerà alla prossima esportazione.') }
    try { Write-Xlsx $file @(@{ Nome = 'Registro'; Righe = $Fr; Larghezze = @(11, 9, 10, 10, 11, 28, 28, 55, 30, 10, 22, 17) }, @{ Nome = 'Impostazioni'; Righe = $I; Larghezze = @(26, 70) }) }
    catch { return ('Registro non aggiornato: ' + $_.Exception.Message) }
    return ''
}

# ---------------------------------------------------------------------
# Invio con Outlook classico (fuori dal thread della finestra)
# ---------------------------------------------------------------------
$Script:ScriptMail = {
    param($p, $stato)
    $ErrorActionPreference = 'Stop'
    $com = New-Object System.Collections.ArrayList
    function T($o) { [void]$com.Add($o); return ,$o }
    try {
        $stato.Testo = 'Preparazione della mail in Outlook (può richiedere qualche secondo)...'; $stato.Perc = 30
        $ol = $null
        try { $ol = New-Object -ComObject Outlook.Application } catch { throw 'Outlook non risponde: serve Outlook classico installato sul PC (il nuovo Outlook e Outlook web non sono pilotabili).' }
        [void]$com.Add($ol)
        $mail = T $ol.CreateItem(0)
        $ses = T $ol.Session; $accs = T $ses.Accounts; $acc = $null
        foreach ($a in $accs) { [void]$com.Add($a); if ([string]$a.SmtpAddress -ieq [string]$p.Mittente) { $acc = $a } }
        if ($null -eq $acc) { throw ('La casella ' + $p.Mittente + ' non risulta in Outlook: sceglierne un''altra con il tasto Cambia casella.') }
        try { [void][System.__ComObject].InvokeMember('SendUsingAccount', [Reflection.BindingFlags]::SetProperty, $null, $mail, @($acc)) }
        catch { $mail.SendUsingAccount = $acc }
        $mail.To = [string]$p.Destinatari
        $mail.Subject = [string]$p.Oggetto
        $insp = T $mail.GetInspector
        $firma = [string]$mail.HTMLBody
        $mail.HTMLBody = [string]$p.Corpo + $firma
        $stato.Perc = 60
        foreach ($al in @($p.Allegati)) { if ($al) { $atts = T $mail.Attachments; [void](T $atts.Add([string]$al)) } }
        $mail.Save()
        if ($p.Invia) { $stato.Testo = 'Invio...'; $mail.Send(); $stato.Mail = 'Inviata' } else { $mail.Display(); $stato.Mail = 'Bozza aperta' }
        $stato.Perc = 100; $stato.Testo = 'Completato'
    } catch {
        $stato.Errore = $_.Exception.Message
        $stato.Dettaglio = 'riga ' + $_.InvocationInfo.ScriptLineNumber + ': ' + ([string]$_.InvocationInfo.Line).Trim()
    } finally {
        for ($i = $com.Count - 1; $i -ge 0; $i--) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($com[$i]) } catch { } }
        $com.Clear(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $stato.Fatto = $true
    }
}

$Script:ScriptCalendario = {
    # Copia delle attività nel calendario di Outlook della casella scelta (gli appuntamenti già copiati non si duplicano)
    param($p, $stato)
    $ErrorActionPreference = 'Stop'
    $com = New-Object System.Collections.ArrayList
    function T($o) { [void]$com.Add($o); return ,$o }
    try {
        $stato.Testo = 'Apertura del calendario di Outlook...'; $stato.Perc = 20
        $ol = $null
        try { $ol = New-Object -ComObject Outlook.Application } catch { throw 'Outlook non risponde: serve Outlook classico installato sul PC.' }
        [void]$com.Add($ol)
        $ses = T $ol.Session
        $cal = $null
        try { $accs = T $ses.Accounts; foreach ($a in $accs) { [void]$com.Add($a); if ([string]$a.SmtpAddress -ieq [string]$p.Mittente) { $st = T $a.DeliveryStore; $cal = T $st.GetDefaultFolder(9) } } } catch { }
        if ($null -eq $cal) { $cal = T $ses.GetDefaultFolder(9) }
        $items = T $cal.Items
        $da = ([datetime]$p.Giorno).ToString('g'); $a2 = ([datetime]$p.Giorno).AddDays(1).ToString('g')
        $esistenti = @{}
        try { $filtrati = T $items.Restrict("[Start] >= '" + $da + "' AND [Start] < '" + $a2 + "'"); foreach ($it in $filtrati) { [void]$com.Add($it); $esistenti[[string]$it.Subject + '|' + ([datetime]$it.Start).ToString('HH:mm')] = 1 } } catch { }
        $n = 0; $saltati = 0; $k = 0
        foreach ($x in $p.Appuntamenti) {
            $k++; $stato.Perc = 20 + [int](75 * $k / [Math]::Max(1, $p.Appuntamenti.Count))
            if ($esistenti.ContainsKey([string]$x.Oggetto + '|' + ([datetime]$x.Inizio).ToString('HH:mm'))) { $saltati++; continue }
            $ap = T $items.Add(1)
            $ap.Subject = [string]$x.Oggetto; $ap.Start = [datetime]$x.Inizio; $ap.End = [datetime]$x.Fine
            $ap.Body = [string]$x.Corpo; $ap.ReminderSet = $false; $ap.Categories = 'Diario del giorno'; $ap.BusyStatus = 2
            $ap.Save(); $n++
        }
        $stato.Mail = ([string]$n + ' appuntamenti copiati' + $(if ($saltati) { ', ' + $saltati + ' già presenti' } else { '' }))
        $stato.Perc = 100; $stato.Testo = 'Completato'
    } catch {
        $stato.Errore = $_.Exception.Message
        $stato.Dettaglio = 'riga ' + $_.InvocationInfo.ScriptLineNumber + ': ' + ([string]$_.InvocationInfo.Line).Trim()
    } finally {
        for ($i = $com.Count - 1; $i -ge 0; $i--) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($com[$i]) } catch { } }
        $com.Clear(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $stato.Fatto = $true
    }
}

function Start-CalendarioOutlook {
    if ($Script:Export) { Show-Info 'Operazione già in corso.'; return }
    $giorno = $Script:DatiVista.Data
    $ap = Get-AppuntamentiCalendario $Script:ReportVista.Righe $giorno
    if ($ap.Count -eq 0) { Show-Info 'Nessuna attività da copiare nel calendario.'; return }
    $casella = Select-CasellaOutlook $false
    if (-not $casella) { Show-Info 'Scegliere la casella di Outlook (tasto Cambia casella).' 'Warning'; return }
    $lunghi = @($ap | Where-Object { $_.Oggetto -notlike 'Diario: attività brevi*' }).Count
    $msg = "Copiare nel calendario di Outlook (" + $casella + ") le attività del " + $giorno.ToString('dd/MM/yyyy') + "?`n`n- " + $lunghi + " appuntamenti per le attività di almeno 1 ora`n" +
        $(if ($ap.Count -gt $lunghi) { "- 1 appuntamento dalle 18:00 alle 18:30 con le attività più brevi`n" } else { '' }) + "`nGli appuntamenti già copiati non vengono duplicati."
    if ([Windows.Forms.MessageBox]::Show($msg, $Script:AppNome, 'YesNo', 'Question') -ne 'Yes') { return }
    $stato = [hashtable]::Synchronized(@{ Perc = 0; Testo = 'Preparazione...'; Fatto = $false; Errore = $null; Dettaglio = $null; Mail = $null })
    $p = @{ Mittente = $casella; Giorno = $giorno; Appuntamenti = @($ap); Oggetto = ('Calendario ' + $giorno.ToString('yyyy-MM-dd')); Destinatari = 'calendario Outlook'; Righe = $ap.Count; Allegati = @(); Invia = $false; Calendario = $true }
    $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'STA'; $rs.ThreadOptions = 'ReuseThread'; $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($Script:ScriptCalendario).AddArgument($p).AddArgument($stato)
    $Script:Export = @{ PS = $ps; RS = $rs; H = $ps.BeginInvoke(); Stato = $stato; Inizio = Get-Date; P = $p; Cosa = 'Calendario Outlook' }
    if ($Script:StatoLbl) { $Script:StatoLbl.BackColor = $Script:ArancioChiaro; $Script:Progress.Value = 0 }
    $Script:TimerExport.Start()
}

function Start-MailOutlook {
    param($p, [string]$cosa)
    $stato = [hashtable]::Synchronized(@{ Perc = 0; Testo = 'Preparazione...'; Fatto = $false; Errore = $null; Dettaglio = $null; Mail = $null })
    $rs = [runspacefactory]::CreateRunspace(); $rs.ApartmentState = 'STA'; $rs.ThreadOptions = 'ReuseThread'; $rs.Open()
    $ps = [powershell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript($Script:ScriptMail).AddArgument($p).AddArgument($stato)
    $Script:Export = @{ PS = $ps; RS = $rs; H = $ps.BeginInvoke(); Stato = $stato; Inizio = Get-Date; P = $p; Cosa = $cosa }
    if ($Script:BtnMail) { $Script:BtnMail.Enabled = $false }
    if ($Script:StatoLbl) { $Script:StatoLbl.BackColor = $Script:ArancioChiaro; $Script:Progress.Value = 0 }
    $Script:TimerExport.Start()
}

function Start-Export {
    param([string]$percorsoScelto, [bool]$conMail)
    if ($Script:Export) { Show-Info 'Operazione già in corso.'; return }
    Save-DatiOperatore $Script:DatiVista
    if ($Script:DatiVista.Data -eq $Script:GiornoOggi) { Save-Segmenti }
    $righe = Get-RigheVisibili
    $rep = $Script:ReportVista
    if ($righe.Count -eq 0) { Show-Info 'Nessuna attività registrata per il giorno scelto.'; return }
    $nome = $(if ($Script:Imp.NomeOperatore) { $Script:Imp.NomeOperatore } else { $env:USERNAME })
    $giorno = $Script:DatiVista.Data
    $dest = $null; $corpo = $null; $casella = $null
    if ($conMail) {
        # 1) attività estranee al lavoro per SAFETIA: righe rosse da approvare, modificare o eliminare
        $Script:ControlloGiorno = $giorno
        $dv = Get-AttivitaDaVerificare $rep.Righe
        if ($dv.Count) {
            Update-TabellaReport
            foreach ($tb in $Script:CtxRep.Filtri.Values) { if ($tb.Text) { $tb.Text = '' } }
            $esito = Show-ControlloPersonali $dv
            if ($esito.Scelta -eq 'elimina') {
                # righe spuntate eliminate, righe non spuntate approvate come lavoro, poi si prosegue con l'invio
                foreach ($id in $esito.NonScelti) {
                    $r = Get-RigaReport $id
                    if ($r) { $ini = $r.Inizio; $x = $null; foreach ($y in $Script:ReportVista.Righe) { if ($y.Inizio -eq $ini) { $x = $y } }; if ($x) { Apply-Modifica $x.Id 'Approvata' 'SI' -SenzaAggiornare } }
                }
                if ($esito.NonScelti.Count) { Save-DatiOperatore $Script:DatiVista; Update-TabellaReport }
                if ($esito.Scelti.Count) { Remove-RigheSelezionate $esito.Scelti -SenzaConferma }
                Write-Log ('Controllo prima dell''invio: eliminate ' + $esito.Scelti.Count + ', approvate ' + $esito.NonScelti.Count)
                Start-Export $percorsoScelto $conMail
                return
            }
            if ($esito.Scelta -eq 'modifica') {
                Select-RigheId $esito.Scelti
                $Script:StatoLbl.Text = 'Modificare i testi delle righe selezionate (un clic sulla cella), poi premere di nuovo "Vedi bozza e-mail e poi invia".'
            } else { $Script:StatoLbl.Text = 'Invio annullato: righe da verificare ' + $dv.Count + ' (in rosso).' }
            $Script:StatoLbl.BackColor = $Script:RossoChiaro
            return
        }
        $chk = Test-Destinatari $Script:TxtDest.Text
        if ($chk.Scartati.Count) { Show-Info ("Indirizzi non validi, da correggere:`n" + ($chk.Scartati -join "`n")) 'Warning'; return }
        if ($chk.Validi.Count -eq 0) { Show-Info 'Scrivere l''indirizzo del destinatario nel campo A: (es. il proprio responsabile).' 'Warning'; return }
        $dest = $chk.Validi -join '; '
        $casella = Select-CasellaOutlook $false
        if (-not $casella) { Show-Info 'Scegliere la casella di Outlook da cui inviare (tasto Cambia casella).' 'Warning'; return }
        # 2) domanda finale all'operatore
        $rf = Get-RipartizioneFatturato $righe
        $giaInv = Get-InvioGiorno $giorno
        $dom = $(if ($giaInv) { "ATTENZIONE: il Diario del " + $giorno.ToString('dd/MM/yyyy') + " è già stato inviato (" + ($giaInv -replace 'T', ' ore ') + "). Si può inviare di nuovo.`n`n" } else { '' }) +
            "Hai controllato il report e eliminato le righe che non vuoi inviare?`n`n" +
            "Giorno: " + $giorno.ToString('dd/MM/yyyy') + "`nTempo lavorato: " + (Format-Durata3 $rf.Lavoro) + "`nTempo fatturato al cliente: " + (Format-Durata3 $rf.Cliente) + ' (' + $rf.PercCliente.ToString('0.#', $Script:CultIt) + "%)`nTempo addebitato a SAFETIA: " + (Format-Durata3 $rf.Safetia) + "`n`nDa: $casella`nA: $dest"
        if ([Windows.Forms.MessageBox]::Show($dom, $Script:AppNome, 'YesNo', 'Question', 'Button2') -ne 'Yes') { $Script:StatoLbl.Text = 'Invio annullato: il report non è stato inviato.'; return }
        Write-Log ('Report confermato dall''operatore per l''invio: ' + $giorno.ToString('yyyy-MM-dd'))
        $corpo = Get-CorpoMail $righe $rep $giorno $nome (Get-Riepiloghi $righe $giorno)
        $Script:Imp.Destinatario = $Script:TxtDest.Text.Trim(); $Script:Imp.AllegaExcel = $Script:ChkAllega.Checked
    }
    $cartella = $Script:TxtCartella.Text.Trim()
    if (-not $cartella) { Show-Info 'Indicare la cartella di salvataggio.' 'Warning'; return }
    if (-not (Test-Path -LiteralPath $cartella)) { [void](New-Item -ItemType Directory -Path $cartella -Force) }
    $Script:Imp.CartellaExport = $cartella; Save-Impostazioni
    $ora = Get-Date; $ts = $ora.ToString('yyyy-MM-dd_HH-mm'); $iso = $ora.ToString('yyyy-MM-ddTHH:mm')
    $percorso = $(if ($percorsoScelto) { $percorsoScelto } else { Join-Path $cartella ('Diario del giorno ' + $giorno.ToString('yyyy-MM-dd') + ' ' + (Get-NomeFileOperatore) + ' (esportato ' + $ts + ').xlsx') })
    $Script:StatoLbl.Text = 'Scrittura del file Excel...'; $Script:StatoLbl.BackColor = $Script:ArancioChiaro; $Script:Progress.Value = 20; [Windows.Forms.Application]::DoEvents()
    try { Save-RiepilogoRS $giorno $rep } catch { }
    $rp = Get-Riepiloghi $righe $giorno
    Write-Xlsx $percorso (New-FogliReport $righe $rep $rp $giorno $nome $iso $cartella)
    $Script:Progress.Value = 50
    $avvisoReg = Update-RegistroEsportazioni $righe $giorno $nome $iso $cartella
    if ($avvisoReg) { Write-Log $avvisoReg }
    $Script:Imp.UltimoExport = $iso; Save-Impostazioni
    Write-Log ('Export: ' + $percorso)
    if (-not $conMail) {
        $Script:Progress.Value = 100; $Script:StatoLbl.BackColor = $Script:Verdino; $Script:StatoLbl.Text = 'Export completato: ' + $percorso
        $msg = "Export completato:`n$percorso`n`nRegistro unico aggiornato: Diario - registro.xlsx" + $(if ($avvisoReg) { "`n`nATTENZIONE: $avvisoReg" } else { '' }) + "`n`nAprire la cartella?"
        if ([Windows.Forms.MessageBox]::Show($msg, $Script:AppNome, 'YesNo', 'Information') -eq 'Yes') { Start-Process explorer.exe -ArgumentList ('/select,"' + $percorso + '"') }
        return
    }
    $allegati = @(); if ($Script:ChkAllega.Checked) { $allegati = @($percorso) }
    # la mail si apre come bozza in Outlook: l'operatore la controlla e preme Invia
    Start-MailOutlook @{ Mittente = $casella; Destinatari = $dest; Oggetto = $Script:TxtOggetto.Text; Corpo = $corpo; Allegati = $allegati; Invia = $false; Righe = $righe.Count; Iso = $iso; Report = $true; Giorno = $giorno.ToString('yyyy-MM-dd') } 'Report attività'
}

function Update-Export {
    $e = $Script:Export
    if ($null -eq $e) { $Script:TimerExport.Stop(); return }
    $s = $e.Stato
    if ($Script:Progress) { $Script:Progress.Value = [Math]::Min(100, [int]$s.Perc); $Script:StatoLbl.Text = $s.Testo; $Script:TempoLbl.Text = ((Get-Date) - $e.Inizio).TotalSeconds.ToString('0.0', $Script:CultIt) + ' s' }
    if (-not $s.Fatto) { return }
    $Script:TimerExport.Stop()
    try { [void]$e.PS.EndInvoke($e.H) } catch { if (-not $s.Errore) { $s.Errore = $_.Exception.Message } }
    try { $e.PS.Dispose(); $e.RS.Close(); $e.RS.Dispose() } catch { }
    $Script:Export = $null
    if ($Script:BtnMail) { $Script:BtnMail.Enabled = -not $Script:PnlInfo.Visible }
    $p = $e.P
    $esito = $(if ($s.Errore) { 'Errore: ' + $s.Errore } else { [string]$s.Mail })
    $l = Read-Tabella $Script:FileLogInvii $Script:ColLogInvii @()
    [void]$l.Add([pscustomobject]@{ DataOra = (Get-Date -Format 'yyyy-MM-ddTHH:mm'); Mittente = [string]$p.Mittente; Destinatario = [string]$p.Destinatari; Oggetto = [string]$p.Oggetto
        Righe = [string]$p.Righe; Allegato = ((@($p.Allegati) | Where-Object { $_ } | ForEach-Object { Split-Path -Leaf $_ }) -join '; '); Esito = $esito; Giorno = $(if ($p.Report) { [string]$p.Giorno } else { '' }) })
    Write-Tabella $Script:FileLogInvii $Script:ColLogInvii $l
    if ($s.Errore) {
        if ($s.Dettaglio) { Write-Log ('Dettaglio invio: ' + $s.Dettaglio) }
        if ($Script:StatoLbl) { $Script:StatoLbl.BackColor = $Script:RossoChiaro; $Script:StatoLbl.Text = 'Errore' }
        Show-Errore $e.Cosa ($s.Errore + "`n`nSe la mail era già stata creata è nelle Bozze di Outlook.")
    } else {
        if ($Script:StatoLbl) { $Script:StatoLbl.BackColor = $Script:Verdino; $Script:StatoLbl.Text = $e.Cosa + ': ' + $s.Mail + ' da ' + $p.Mittente + ' a ' + $p.Destinatari }
        Write-Log ($e.Cosa + ': ' + $s.Mail + ' - ' + $p.Oggetto)
        if ($p.Report) { $Script:Imp.UltimoInvio = (Get-Date -Format 'yyyy-MM-ddTHH:mm:ss'); $Script:Imp.UltimoInvioGiorno = [string]$p.Giorno; Save-Impostazioni }
        if ($p.Calendario) { Show-Info ('Calendario Outlook: ' + $s.Mail + '.') }
        elseif ($p.Invia) { Show-Info ($e.Cosa + ": mail inviata.`nDa: " + $p.Mittente + "`nA: " + $p.Destinatari) }
        else { Show-Info ($e.Cosa + ": bozza aperta in Outlook.`nControllarla e premere Invia in Outlook.`nDa: " + $p.Mittente + "`nA: " + $p.Destinatari) }
    }
}


# =====================================================================
# AVVIO
# =====================================================================
try {
    foreach ($d in @($Script:DataDir, $Script:GiorniDir)) { if (-not (Test-Path -LiteralPath $d)) { [void](New-Item -ItemType Directory -Path $d -Force) } }

    try {
        foreach ($p in (Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue)) {
            if ($p.CommandLine -like '*SAFETIA Assistente attivita del giorno rev.*') { Stop-Process -Id $p.ProcessId -Force; Start-Sleep -Milliseconds 800 }
        }
    } catch { }
    # Una sola copia: se è già attiva le si chiede di mostrare la maschera e si esce
    $Script:Mutex = New-Object Threading.Mutex($false, 'Local\SAFETIA_AssistenteAttivita')
    $preso = $false
    try { $preso = $Script:Mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $preso = $true }
    if (-not $preso -and $Modo -eq 'nascosto') {
        # riavvio dopo aggiornamento o avvio di Windows: si attende la chiusura della copia precedente
        try { $preso = $Script:Mutex.WaitOne(10000) } catch [Threading.AbandonedMutexException] { $preso = $true }
    }
    if (-not $preso) {
        if ($Modo -ne 'nascosto') {
            try { $ev = [Threading.EventWaitHandle]::OpenExisting('Local\SAFETIA_AssistenteAttivita_Mostra'); [void]$ev.Set(); $ev.Dispose() } catch { }
        }
        exit 0
    }
    $Script:EvMostra = New-Object Threading.EventWaitHandle($false, [Threading.EventResetMode]::AutoReset, 'Local\SAFETIA_AssistenteAttivita_Mostra')

    if ((Get-RevisioneMassimaSuDisco) -gt [int]$Script:Revisione) {
        $Script:Mutex.ReleaseMutex()
        Start-NuovaIstanza $Modo
        exit 0
    }
    try { Move-RevisioniSuperate } catch { Write-Log ('Superati: ' + $_.Exception.Message) }

    # Nessuna verifica operatore Eduplanweb: il programma lavora solo sui dati di questo PC e non usa il gestionale
    $Script:Imp = Get-Impostazioni
    # cartella "Diario del giorno" sul desktop per le esportazioni ufficiali e il registro unico
    $Script:CartellaDesktop = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Diario del giorno'
    $vecchiaCart = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Assistente attività'
    try { if ((Test-Path -LiteralPath $vecchiaCart) -and -not (Test-Path -LiteralPath $Script:CartellaDesktop)) { Move-Item -LiteralPath $vecchiaCart -Destination $Script:CartellaDesktop; Write-Log 'Cartella sul desktop rinominata in "Diario del giorno"' } } catch { }
    if ($Script:Imp.CartellaExport -eq $vecchiaCart) { $Script:Imp.CartellaExport = $Script:CartellaDesktop }
    try { if (-not (Test-Path -LiteralPath $Script:CartellaDesktop)) { [void](New-Item -ItemType Directory -Path $Script:CartellaDesktop -Force) } } catch { Write-Log ('Cartella sul desktop non creata: ' + $_.Exception.Message) }
    if (-not $Script:Imp.CartellaExport -or $Script:Imp.CartellaExport -eq (Join-Path $Script:AppDir 'Risultati') -or -not (Test-Path -LiteralPath $Script:Imp.CartellaExport)) { $Script:Imp.CartellaExport = $Script:CartellaDesktop; Save-Impostazioni }
    Import-Regole
    $Script:GiornoOggi = (Get-Date).Date
    $Script:Segmenti = Read-Tabella (Join-Path (Get-CartellaGiorno $Script:GiornoOggi) 'segmenti.csv') $Script:ColSeg @('Inizio', 'Fine')
    $Script:SegCorrente = $null; $Script:InattivoDa = $null; $Script:UltimoCampione = $null
    $Script:CodaPause = New-Object System.Collections.Queue
    $Script:ClientiSchermo = @{}; $Script:OcrChieste = @{}; $Script:DocLetti = @{}; $Script:Selezionate = New-Object System.Collections.Generic.HashSet[string]; $Script:PaletteTipo = $null; $Script:PaletteInizio = $null
    try { Start-Ocr } catch { Write-Log ('Lettura dallo schermo non avviata: ' + $_.Exception.Message) }
    $Script:Monitoraggio = $true; $Script:UscitaVera = $false; $Script:Export = $null; $Script:FR = $null; $Script:FM = $null
    $Script:UltimaInterazione = (Get-Date).AddMinutes(-5)

    $Script:IconaApp = New-IconaApp 32 $false
    $Script:IconaFermo = New-IconaApp 32 $true
    try { Set-CollegamentoDesktop } catch { Write-Log ('Icona desktop non creata: ' + $_.Exception.Message) }
    if ($Script:Imp.PrimoAvvioFatto -and $Script:Imp.AvvioWindows) { try { Set-AvvioWindows $true } catch { Write-Log ('Avvio automatico: ' + $_.Exception.Message) } }
    if (-not $Script:Imp.PrimoAvvioFatto) {
        try { Set-AvvioWindows ([bool]$Script:Imp.AvvioWindows) } catch { Write-Log ('Avvio automatico non impostato: ' + $_.Exception.Message) }
        Set-NomeOperatore $false
        $Script:Imp.PrimoAvvioFatto = $true; Save-Impostazioni
    }
    if ($Modo -ne 'nascosto' -and (-not $Script:Imp.Destinatario -or -not $Script:Imp.DestSegnalazioni)) {
        try { Show-Destinatari } catch { Write-Log ('Destinatari: ' + $_.Exception.Message) }
    }
    if (-not $Script:Imp.CasellaMail -and $Modo -ne 'nascosto') {
        try { [void](Select-CasellaOutlook $false) } catch { Write-Log ('Scelta casella mail: ' + $_.Exception.Message); Show-Info ($_.Exception.Message + "`nLa casella si potrà scegliere dopo con il tasto Cambia casella.") 'Warning' }
    }

    # Icona vicino all'orologio
    $Script:Tray = New-Object Windows.Forms.NotifyIcon
    $Script:Tray.Icon = $Script:IconaApp; $Script:Tray.Text = 'Diario del giorno - attivo'
    $cm = New-Object Windows.Forms.ContextMenuStrip
    $miApri = New-Object Windows.Forms.ToolStripMenuItem 'Apri il report attività'; $miApri.Font = New-Object Drawing.Font($Script:NomeFont, 9, [Drawing.FontStyle]::Bold)
    $Script:MnuTrayStop = New-Object Windows.Forms.ToolStripMenuItem 'SOSPENDI DIARIO'
    $miEsci = New-Object Windows.Forms.ToolStripMenuItem 'Esci e chiudi il programma'
    [void]$cm.Items.AddRange(@($miApri, $Script:MnuTrayStop, (New-Object Windows.Forms.ToolStripSeparator), $miEsci))
    $Script:Tray.ContextMenuStrip = $cm
    $Script:Tray.Visible = $true
    $Script:Tray.Add_MouseClick({ param($s, $e) if ($e.Button -eq 'Left') { Invoke-Sicuro { Show-Report (Get-Date) } 'Apertura report' } })
    $Script:Tray.Add_BalloonTipClicked({ Invoke-Sicuro { Show-Report (Get-Date) } 'Apertura report' })
    $miApri.Add_Click({ Invoke-Sicuro { Show-Report (Get-Date) } 'Apertura report' })
    $Script:MnuTrayStop.Add_Click({
        Invoke-Sicuro {
            if ($Script:Monitoraggio) { Set-Monitoraggio $false; Show-Report (Get-Date) } else { Show-RiavvioAssistenza }
        } 'Sospendi Diario'
    })
    $Script:AzEsci = {
        $r = [Windows.Forms.MessageBox]::Show("Chiudere il programma?`nIl Diario si ferma fino al prossimo avvio di Windows.", $Script:AppNome, 'YesNo', 'Question')
        if ($r -eq 'Yes') { Stop-App }
    }
    $miEsci.Add_Click({ Invoke-Sicuro { & $Script:AzEsci } 'Esci' })

    # Timer
    $Script:ErroriCampione = 0
    $Script:TimerCampione = New-Object Windows.Forms.Timer; $Script:TimerCampione.Interval = 10000
    $Script:TimerCampione.Add_Tick({ try { Invoke-Campione; $Script:ErroriCampione = 0 } catch { $Script:ErroriCampione++; if ($Script:ErroriCampione -le 3) { Write-Log ('Rilevazione: ' + $_.Exception.Message) } } })
    $Script:TimerSalva = New-Object Windows.Forms.Timer; $Script:TimerSalva.Interval = 60000
    $Script:TimerSalva.Add_Tick({
        try { Save-Segmenti } catch { Write-Log ('Salvataggio automatico: ' + $_.Exception.Message) }
        try { if ($Script:ReportVista -and $Script:DatiVista -and $Script:DatiVista.Data -eq $Script:GiornoOggi) { Save-RiepilogoRS $Script:GiornoOggi $Script:ReportVista } } catch { }
    })
    $Script:TimerVarie = New-Object Windows.Forms.Timer; $Script:TimerVarie.Interval = 1000
    $Script:Secondi = 0
    $Script:TimerVarie.Add_Tick({
        try {
            $Script:Secondi++
            if ($Script:EvMostra.WaitOne(0)) { Show-Report (Get-Date) }
            Update-Palette
            if ($Script:Secondi % 5 -eq 0) { Set-PosizionePalette }
            if ($Script:Secondi % 3 -eq 0) { Receive-OcrRisultati }
            if ($Script:FR -and $Script:FR.Visible -and $Script:FR.WindowState -ne 'Minimized') {
                $Script:LblOra.Text = (Get-Date).ToString('HH:mm:ss')
                $oggiVista = ($Script:DatiVista.Data -eq $Script:GiornoOggi)
                $libero = ($Script:CtxRep.Dgv.SelectedRows.Count -le 1 -and -not $Script:PnlInfo.Visible -and -not $Script:CtxRep.Dgv.IsCurrentCellInEditMode -and ((Get-Date) - $Script:UltimaInterazione).TotalSeconds -gt 4 -and $null -eq $Script:Trascina -and $null -eq $Script:Export)
                $nuova = ($Script:Segmenti.Count -ne $Script:NumSegmentiVisti) -or ([bool]$Script:SegCorrente -ne [bool]$Script:SegCorrenteVisto)
                # ricostruzione completa al massimo ogni 15 secondi (prima a ogni cambio di finestra: PC a scatti)
                $daUltimo = $(if ($Script:UltimoAggiornamento) { ((Get-Date) - $Script:UltimoAggiornamento).TotalSeconds } else { 999 })
                if ($oggiVista -and $libero -and (($nuova -and $daUltimo -ge 15) -or $daUltimo -ge 60)) { Update-TabellaReport }
                elseif ($oggiVista -and $Script:Secondi % 5 -eq 0) { Update-InCorso }
            }
            if ($Script:Secondi % 2 -eq 0 -and $Script:CodaPause.Count -gt 0 -and ($null -eq $Script:PannelloPausa -or $Script:PannelloPausa.IsDisposed -or -not $Script:PannelloPausa.Visible)) {
                Show-PannelloPausa (Get-PausaDaCoda)
            }
            if ($Script:Secondi % 30 -eq 0) {
                $op = Convert-OraTesto ([string]$Script:Imp.OraPromemoria)
                $oggi = (Get-Date).ToString('yyyy-MM-dd')
                if ($op -and (Get-Date).TimeOfDay -ge $op -and $Script:Imp.UltimoPromemoria -ne $oggi -and $Script:Segmenti.Count -gt 0) { Show-Promemoria }
            }
            if ($Script:Secondi % 300 -eq 0 -and (Get-RevisioneMassimaSuDisco) -gt [int]$Script:Revisione -and $null -eq $Script:Export) {
                $Script:Tray.ShowBalloonTip(3000, 'Diario del giorno', 'Nuova revisione disponibile: riavvio automatico.', 'Info')
                Stop-App -Riavvia
            }
        } catch { Write-Log ('Timer: ' + $_.Exception.Message) }
    })
    $Script:TimerFiltro = New-Object Windows.Forms.Timer; $Script:TimerFiltro.Interval = 450
    $Script:TimerFiltro.Add_Tick({ $Script:TimerFiltro.Stop(); Invoke-Sicuro { Update-Filtri $Script:CtxDaFiltrare } 'Filtro' })
    $Script:TimerApplica = New-Object Windows.Forms.Timer; $Script:TimerApplica.Interval = 60
    $Script:TimerApplica.Add_Tick({
        $Script:TimerApplica.Stop()
        $m = $Script:ModificaInAttesa; $Script:ModificaInAttesa = $null
        if ($m) { Invoke-Sicuro { Apply-Modifica $m.Id $m.Col $m.Valore } 'Modifica riga' }
    })
    $Script:TimerExport = New-Object Windows.Forms.Timer; $Script:TimerExport.Interval = 300
    $Script:TimerExport.Add_Tick({ try { Update-Export } catch { Write-Log ('Avanzamento: ' + $_.Exception.Message) } })

    function Stop-App {
        param([switch]$Riavvia)
        try { $Script:TimerCampione.Stop(); $Script:TimerSalva.Stop(); $Script:TimerVarie.Stop() } catch { }
        try { if ($Script:PaletteTipo -eq 'Pausa') { Switch-Palette 'Pausa' } } catch { }
        try { Stop-Ocr } catch { }
        try { if ($Script:Palette) { $Script:Palette.Close() } } catch { }
        try { $Script:SegCorrente = $null; Save-Segmenti } catch { Write-Log ('Salvataggio in chiusura: ' + $_.Exception.Message) }
        try { $Script:Tray.Visible = $false; $Script:Tray.Dispose() } catch { }
        try { $Script:Mutex.ReleaseMutex(); $Script:Mutex.Dispose() } catch { }
        if ($Riavvia) { Start-NuovaIstanza 'nascosto' }
        $Script:UscitaVera = $true
        try { if ($Script:FR) { $Script:FR.Close() } } catch { }
        Write-Log 'Chiusura programma'
        $Script:AppCtx.ExitThread()
    }


    $Script:TimerCampione.Start(); $Script:TimerSalva.Start(); $Script:TimerVarie.Start()
    try { New-Palette } catch { Write-Log ('Palette non creata: ' + $_.Exception.Message) }
    Write-Log ('Avvio rev.' + $Script:Revisione + ' utente ' + $env:USERNAME)
    try { Show-RiavvioAssistenza -Avvio } catch { Write-Log ('Riavvio assistenza: ' + $_.Exception.Message) }
    $Script:AppCtx = New-Object Windows.Forms.ApplicationContext
    if ($Modo -eq 'nascosto') { $Script:Tray.ShowBalloonTip(4000, 'Diario del giorno', 'Diario attivo. Clic sull''icona per vedere il Diario.', 'Info') }
    else { Show-Report (Get-Date) }
    [Windows.Forms.Application]::Run($Script:AppCtx)
}
catch {
    Write-Log ('ERRORE all''avvio: ' + $_.Exception.Message + ' | ' + $_.InvocationInfo.PositionMessage)
    [void][Windows.Forms.MessageBox]::Show("Errore all'avvio di Diario del giorno:`n`n" + $_.Exception.Message + "`n`nDettaglio nel file:`n" + $Script:LogFile, 'Diario del giorno', 'OK', 'Error')
    try { if ($Script:Tray) { $Script:Tray.Visible = $false; $Script:Tray.Dispose() } } catch { }
    exit 1
}
