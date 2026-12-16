# Scrive tests/golden/atteso.xlsx con Write-Xlsx ORIGINALE, per il confronto con il C# (XlsxTests).
$ErrorActionPreference = 'Stop'
$radice = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$righe = [IO.File]::ReadAllLines((Join-Path $radice 'originale/diario-rev31.ps1'))
$a = [Array]::FindIndex($righe, [Predicate[string]]{ param($l) $l.StartsWith('$Script:XlsxStili = @{') })
$b = [Array]::FindIndex($righe, [Predicate[string]]{ param($l) $l.StartsWith('function New-Cella') })
. ([scriptblock]::Create(($righe[$a..$b] -join "`n")))
$fogli = @(
    @{ Nome = 'Diario: 2026/11/13 [prova] con un nome lunghissimo'; Larghezze = @(8, 12.5, 40)
       Righe = @(
           @((New-Cella 'Titolo <&> "q"' 'Titolo')),
           $null,
           @((New-Cella 'Ora' 'Intestazione'), (New-Cella 'Durata' 'Intestazione'), (New-Cella 'Testo' 'Intestazione')),
           @((New-Cella 0.375 'Ora'), (New-Cella 0.0123456789 'Durata'), (New-Cella ("riga1`r`nriga2" + [char]7 + 'fine') 'Testo')),
           @((New-Cella '' 'PA'), $null, (New-Cella 1234.5 'DecRosso'), (New-Cella $true 'Normale'), (New-Cella (-2) 'Intero')),
           @((New-Cella '' 'Normale'), (New-Cella 3 'OreMin'))
       ) },
    @{ Nome = 'Secondo'; Righe = @(, @(1..28 | ForEach-Object { New-Cella $_ 'Intero' })) }
)
$out = Join-Path $PSScriptRoot 'atteso.xlsx'
Write-Xlsx $out $fogli
Write-Host $out
