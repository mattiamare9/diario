# Calcola tests/golden/attesi.json con le funzioni ORIGINALI (regione LOGICA di originale/diario-rev31.ps1).
# Uso: pwsh -NoProfile -File tests/golden/genera.ps1   (va bene anche Windows PowerShell 5.1)
$ErrorActionPreference = 'Stop'
$radice = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$testo = [IO.File]::ReadAllText((Join-Path $radice 'originale/diario-rev31.ps1'))
$a = $testo.IndexOf('#region LOGICA'); $b = $testo.IndexOf('#endregion LOGICA')
. ([scriptblock]::Create($testo.Substring($a, $b - $a)))

$Inv = [Globalization.CultureInfo]::InvariantCulture
function D($s) { if (-not $s) { return $null }; if ($s -is [datetime]) { return $s }; return [datetime]::ParseExact($s, 'yyyy-MM-ddTHH:mm:ss', $Inv) }
function F($v) {
    # forma neutra per il confronto: date ISO, numeri a 3 decimali, oggetti come dizionari
    if ($null -eq $v) { return $null }
    if ($v -is [datetime]) { return $v.ToString('yyyy-MM-ddTHH:mm:ss', $Inv) }
    if ($v -is [double] -or $v -is [single] -or $v -is [decimal]) { return [Math]::Round([double]$v, 3) }
    if ($v -is [string] -or $v -is [bool] -or $v -is [int] -or $v -is [long]) { return $v }
    if ($v -is [hashtable] -or $v -is [Collections.Specialized.OrderedDictionary]) {
        $h = [ordered]@{}; foreach ($k in ($v.Keys | Sort-Object)) { $h[[string]$k] = F $v[$k] }; return $h
    }
    if ($v -is [Collections.IEnumerable]) { return ,@($v | ForEach-Object { F $_ }) }
    $h = [ordered]@{}; foreach ($p in ($v.psobject.Properties | Sort-Object Name)) { $h[$p.Name] = F $p.Value }; return $h
}
function Obj($j, [string[]]$date) {
    $o = [ordered]@{}; foreach ($p in $j.psobject.Properties) { $o[$p.Name] = $(if ($date -contains $p.Name) { D $p.Value } else { $p.Value }) }
    return [pscustomobject]$o
}

# funzioni degli output (fuori dalla regione LOGICA), prese per nome dallo script
function Prendi([string]$nome) {
    $i = $testo.IndexOf("`nfunction $nome "); if ($i -lt 0) { throw "manca $nome" }
    $j = $testo.IndexOf("`n}", $i + 1); return $testo.Substring($i, $j + 2 - $i)
}
foreach ($n in @('ConvertTo-Html', 'Test-Destinatari', 'Get-HtmlTabellaAttivita', 'Get-Riepiloghi', 'Get-CorpoMail', 'Get-StileRiga', 'New-FogliReport')) {
    . ([scriptblock]::Create((Prendi $n)))
}
$Script:Categorie = Get-Categorie
$Script:XlsxStili = @{
    Normale = 0; Intestazione = 1; Titolo = 2; Ora = 3; Durata = 4; Decimali = 5; Intero = 6; Grigio = 7; Corsivo = 8
    PA = 9; PB = 10; PC = 11; PD = 12; PE = 13; Testo = 14; OraP = 15; DurataP = 16; TestoP = 17; OraT = 18; DurataT = 19; TestoT = 20
    DecRosso = 21; OreMin = 22; Grassetto = 23; TestoG = 24
}
function New-Cella { param($v, [string]$stile = 'Normale') return @{ V = $v; S = $Script:XlsxStili[$stile] } }
$Script:CultIt = [Globalization.CultureInfo]::GetCultureInfo('it-IT')
$Script:Revisione = '31'; $Script:DataRev = '2026-11-14T12:22'
$Script:TestoCopyright = 'Copyright © SAFETIA SRL.'
$Script:TxtOggetto = @{ Text = '2026-11-02 Diario del giorno - Rossi Mario' }
$Script:FileLogInvii = 'log'
function Read-Tabella { param($file, $col, $date) return ,$Script:LogFinto }
function Get-OreEffettuate { param($g) return $Script:Eff }
function Get-OrePreventivo { return $Script:Prev }
function Ht($o) { $h = @{}; foreach ($p in $o.psobject.Properties) { $h[$p.Name] = $p.Value }; return $h }

$regoleAtt = Get-RegoleAttivitaPredefinite
$regoleRS = @([pscustomobject]@{ Parola = 'vigne'; Valore = 'SOCIETA AGRICOLA LE VIGNE' })
$apprese = @([pscustomobject]@{ Parola = 'D:\Lavori\Bianchi S.p.A.'; Valore = 'Bianchi SpA' })
$radici = @('D:\T1 Dropbox\DOC-SA\CLIENTI')

$casi = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'casi.json')) | ConvertFrom-Json
$out = foreach ($c in $casi) {
    $x = $c.args
    $r = switch ($c.fn) {
        'NumeroIt' { Convert-NumeroIt $x[0] }
        'Filtro' { $cond = Get-CondizioneFiltro $x[0]; @{ Cond = $cond; Ok = (Test-Filtro $x[1] $(if ($null -ne $x[2]) { [double]$x[2] } else { $null }) $cond) } }
        'SplitCsv' { @{ Campi = (Split-RigaCsv $x[0]) } }
        'Durata3' { Format-Durata3 $x[0] }
        'OraTesto' { $t = Convert-OraTesto $x[0]; $(if ($t) { $t.ToString() } else { $null }) }
        'Minuti' { ConvertTo-Minuti $x[0] }
        'Priorita' { @{ P = (ConvertTo-Priorita $x[0]); Rango = (Get-RangoPriorita $x[0]) } }
        'StessoCliente' { Test-StessoCliente $x[0] $x[1] }
        'Interpretazione' { Get-Interpretazione $x[0] $x[1] $x[2] $regoleAtt $regoleRS $apprese $radici $x[3] }
        'RSDaTesto' { Get-RagioneSocialeDaTesto $x[0] }
        'NonPertinente' { Test-TestoNonPertinente $x[0] }
        'Step' {
            $cor = $(if ($x[0]) { Obj $x[0] @('Inizio', 'Fine') } else { $null })
            Step-Rilevazione $cor (Obj $x[1] @('Ora')) $x[2]
        }
        'Legenda' { Get-LegendaTasti }
        'Destinatari' { Test-Destinatari $x[0] }
        'Registro' { @{ R = (Update-Registro @($x[0] | ForEach-Object { [pscustomobject](Ht $_) }) $x[1] @($x[2] | ForEach-Object { [pscustomobject](Ht $_) }) $x[3]) } }
        'Uscite' {
            $g = $x[0]
            $interp = foreach ($s in $g.Segmenti) {
                $i = Get-Interpretazione $s.App $s.Titolo $s.Percorso $regoleAtt $regoleRS $apprese $radici $s.Cliente
                $ril = [string]$s.App + ': ' + [string]$s.Titolo; if ($ril.Length -gt 120) { $ril = $ril.Substring(0, 120) + '...' }
                [pscustomobject]@{ Inizio = (D $s.Inizio); Fine = (D $s.Fine); RS = $i.RS; Attivita = $i.Attivita; Chiave = $i.Chiave; Percorso = $s.Percorso; Rilevato = $ril; Categoria = $i.Categoria }
            }
            $man = @($g.Manuali | ForEach-Object { Obj $_ @('Inizio', 'Fine') })
            $esc = @($g.Esclusioni | ForEach-Object { Obj $_ @('Inizio', 'Fine') })
            $piani = @($g.Piani | ForEach-Object { Obj $_ @() })
            $rep = Get-ReportGiorno (Merge-Segmenti @($interp)) $man $esc $null
            $rep.Righe = Compress-Righe $rep.Righe $g.Max
            $giorno = D $g.Giorno
            $Script:Imp = @{ TestoMail = $x[1]; SogliaRossa = 65; SogliaVerde = 75 }
            $Script:PianiVista = Get-PianiCalcolati $piani $rep.Righe
            $Script:Eff = Ht $x[3]; $Script:Prev = Ht $x[4]
            $Script:LogFinto = New-Object System.Collections.ArrayList; foreach ($l in @($x[5])) { if ($l) { [void]$Script:LogFinto.Add([pscustomobject](Ht $l)) } }
            $rp = Get-Riepiloghi $rep.Righe $giorno
            $corpo = try { Get-CorpoMail $rep.Righe $rep $giorno $x[2] $rp } catch { 'ERRORE: ' + $_.Exception.Message }
            @{ Corpo = $corpo; Riepiloghi = $rp; Scelte = (Get-HtmlTabellaAttivita $rep.Righe)
               Fogli = (New-FogliReport $rep.Righe $rep $rp $giorno $x[2] '2026-11-02T18:00' 'C:\Users\x\Desktop\Diario del giorno') }
        }
        'Giornata' {
            $g = $x[0]
            $interp = foreach ($s in $g.Segmenti) {
                $i = Get-Interpretazione $s.App $s.Titolo $s.Percorso $regoleAtt $regoleRS $apprese $radici $s.Cliente
                $ril = [string]$s.App + ': ' + [string]$s.Titolo; if ($ril.Length -gt 120) { $ril = $ril.Substring(0, 120) + '...' }
                [pscustomobject]@{ Inizio = (D $s.Inizio); Fine = (D $s.Fine); RS = $i.RS; Attivita = $i.Attivita; Chiave = $i.Chiave; Percorso = $s.Percorso; Rilevato = $ril; Categoria = $i.Categoria }
            }
            $man = @($g.Manuali | ForEach-Object { Obj $_ @('Inizio', 'Fine') })
            $esc = @($g.Esclusioni | ForEach-Object { Obj $_ @('Inizio', 'Fine') })
            $piani = @($g.Piani | ForEach-Object { Obj $_ @() })
            $auto = Merge-Segmenti @($interp)
            $rep = Get-ReportGiorno $auto $man $esc $null
            $rep.Righe = Compress-Righe $rep.Righe $g.Max
            $giorno = D $g.Giorno
            $sov = $(if ($man.Count) { Remove-SovrapposizioneManuali $man $man[0].Inizio $man[0].Inizio.AddMinutes(20) } else { @() })
            $int = $(if ($man.Count) { Test-IntervalloManuale $man[0].Inizio $man[0].Fine $man 'nessuno' $rep.Inizio $rep.Fine } else { '' })
            @{
                Auto = $auto.Count
                Report = $rep
                Piani = (Get-PianiCalcolati $piani $rep.Righe)
                Ordine = @(foreach ($o in (Get-RigheOrdinate $rep.Righe (Get-PianiCalcolati $piani $rep.Righe))) { $o.Tipo + ':' + $o.Oggetto.Id })
                Ripartizione = (Get-RipartizioneFatturato $rep.Righe)
                Soglia = (Get-LivelloSoglia (Get-RipartizioneFatturato $rep.Righe).PercCliente)
                Verificare = (Get-AttivitaDaVerificare $rep.Righe)
                Appuntamenti = (Get-AppuntamentiCalendario $rep.Righe $giorno)
                PerRS = (Get-RiepilogoPer $rep.Righe 'RS' '')
                PerTipo = (Get-RiepilogoPer $rep.Righe 'Tipo')
                Sovrapposte = $sov
                Intervallo = $int
            }
        }
        default { throw ('funzione sconosciuta ' + $c.fn) }
    }
    [ordered]@{ fn = $c.fn; atteso = (F $r) }
}
$json = ConvertTo-Json -InputObject @($out) -Depth 12 -Compress
[IO.File]::WriteAllText((Join-Path $PSScriptRoot 'attesi.json'), $json, (New-Object Text.UTF8Encoding $false))
Write-Host ('casi: ' + @($out).Count)
