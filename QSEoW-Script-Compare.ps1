<#
.SYNOPSIS
    Extracts and compares load scripts between two published Qlik Sense Enterprise apps.

.DESCRIPTION
    Connects to a Qlik Sense Enterprise on Windows (QSEoW) server using Qlik-CLI, exports
    two specified applications without data (-skipdata), decompresses the internal Zlib
    streams from the resulting .qvf files to extract raw load scripts, saves both scripts
    as .qvs files, and performs a line-by-line comparison (excluding blank/whitespace lines)
    to generate a timestamped diff report with exact line numbers.

.PARAMETER AppIdVecchia
    The GUID of the baseline/older Qlik Sense application (e.g., current Production version).

.PARAMETER AppIdNuova
    The GUID of the target/newer Qlik Sense application (e.g., UAT or new release version).

.PARAMETER Server
    The hostname or FQDN of the Qlik Sense server. Defaults to "server-address".

.PARAMETER CartellaOut
    The destination directory path where the extracted .qvs scripts and diff report will be saved.
    Defaults to "out-path".

.EXAMPLE
    .\ConfrontaScript.ps1 -AppIdVecchia "b1b98848-7813-40ca-9563-8585230c189a" -AppIdNuova "869db585-502c-4454-b6d6-2e7654b87fb7"

    Connects to the default server, extracts both scripts, and saves the .qvs files and diff report to the default output folder.

.EXAMPLE
    .\QSEoW-Script-Compare.ps1 -AppIdVecchia "11111111-1111-1111-1111-111111111111" -AppIdNuova "22222222-2222-2222-2222-222222222222" -Server "qlik.company.local" -CartellaOut "D:\Reports"

    Compares two apps on a specific Qlik Sense server and outputs the results to D:\Reports.

.NOTES
    Prerequisites: Qlik-CLI PowerShell module and Read/Export permissions on the target Qlik Sense apps.
#>

param(
    [Parameter(Mandatory=$true, HelpMessage="ID dell'app vecchia (es. Produzione)")]
    [string]$AppIdVecchia,

    [Parameter(Mandatory=$true, HelpMessage="ID dell'app nuova (es. Collaudo)")]
    [string]$AppIdNuova,

    [Parameter(Mandatory=$false)]
    [string]$Server = "server-address",

    [Parameter(Mandatory=$false)]
    [string]$CartellaOut = "out-path"
)

[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

New-Item -ItemType Directory -Force -Path $CartellaOut | Out-Null
$TempDir = Join-Path $env:TEMP "QlikScriptExtract_$(Get-Random)"
New-Item -ItemType Directory -Force -Path $TempDir | Out-Null

Write-Host "Connessione al server $Server..." -ForegroundColor Cyan
Connect-Qlik -ComputerName $Server -UseDefaultCredentials -TrustAllCerts | Out-Null

$InfoVecchia = Get-QlikApp -filter "id eq $AppIdVecchia"
$InfoNuova   = Get-QlikApp -filter "id eq $AppIdNuova"

function Estrai-ScriptDaQvf {
    param([string]$AppId, [string]$Prefisso)

    $QvfPath = Join-Path $TempDir "$Prefisso.qvf"
    Write-Host "Esportazione struttura app $Prefisso ($AppId)..." -ForegroundColor Gray
    Export-QlikApp -id $AppId -filename $QvfPath -skipdata | Out-Null

    if (-not (Test-Path $QvfPath)) {
        throw "Errore: il file $QvfPath non è stato creato."
    }

    $Bytes = [System.IO.File]::ReadAllBytes($QvfPath)
    $ScriptTrovato = $null

    for ($i = 0; $i -lt ($Bytes.Length - 6); $i++) {
        if ($Bytes[$i] -eq 0x78 -and ($Bytes[$i+1] -in 0x01, 0x5E, 0x9C, 0xDA)) {
            try {
                $InStream  = New-Object System.IO.MemoryStream($Bytes, ($i + 2), ($Bytes.Length - $i - 2))
                $Deflate   = New-Object System.IO.Compression.DeflateStream($InStream, [System.IO.Compression.CompressionMode]::Decompress)
                $OutStream = New-Object System.IO.MemoryStream
                $Deflate.CopyTo($OutStream)
                $Deflate.Dispose()
                $InStream.Dispose()

                $TestoDecompresso = [System.Text.Encoding]::UTF8.GetString($OutStream.ToArray())
                $OutStream.Dispose()

                if ($TestoDecompresso -match 'ThousandSep|DecimalSep|MonthNames|LOAD\s+|SET\s+|LET\s+') {
                    if ($TestoDecompresso.TrimStart().StartsWith("{")) {
                        try {
                            $JsonObj = $TestoDecompresso | ConvertFrom-Json
                            if ($JsonObj.qScript) { $ScriptTrovato = $JsonObj.qScript; break }
                            if ($JsonObj.script)  { $ScriptTrovato = $JsonObj.script; break }
                        } catch {
                            if ($TestoDecompresso -match '"q?script"\s*:\s*"((?:[^"\\]|\\.)*)"') {
                                $ScriptTrovato = [System.Text.RegularExpressions.Regex]::Unescape($Matches[1])
                                break
                            }
                        }
                    } else {
                        $ScriptTrovato = $TestoDecompresso
                        break
                    }
                }
            } catch {
                # Ignora stream Zlib non validi
            }
        }
    }

    if ($null -eq $ScriptTrovato) {
        throw "Impossibile estrarre lo script decompresso dal file .qvf per l'app $AppId."
    }

    return $ScriptTrovato
}

Write-Host "Estrazione e decompressione script in corso..." -ForegroundColor Cyan
$TestoVecchio = Estrai-ScriptDaQvf -AppId $AppIdVecchia -Prefisso "vecchia"
$TestoNuovo   = Estrai-ScriptDaQvf -AppId $AppIdNuova   -Prefisso "nuova"

# Pulisce i file temporanei .qvf
Remove-Item -Path $TempDir -Recurse -Force -ErrorAction SilentlyContinue

$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"

# Pulisce i nomi delle app per creare nomi file .qvs validi
$NomeFileVecchia = ($InfoVecchia.name -replace '[\\/:*?"<>|]', '_')
$NomeFileNuova   = ($InfoNuova.name   -replace '[\\/:*?"<>|]', '_')

$FileQvsVecchio = "$CartellaOut\${NomeFileVecchia}_OLD_$Timestamp.qvs"
$FileQvsNuovo   = "$CartellaOut\${NomeFileNuova}_NEW_$Timestamp.qvs"
$FileReport     = "$CartellaOut\Report_Diff_$Timestamp.txt"

# Salva i due script completi in formato .qvs
$TestoVecchio | Out-File -FilePath $FileQvsVecchio -Encoding UTF8
$TestoNuovo   | Out-File -FilePath $FileQvsNuovo   -Encoding UTF8

# Suddivide in righe mantenendo il numero di riga reale dell'editor Qlik (1-based)
$ArrayVecchio = $TestoVecchio -split "`r?`n"
$ArrayNuovo   = $TestoNuovo   -split "`r?`n"

$RigheVecchie = for ($i = 0; $i -lt $ArrayVecchio.Count; $i++) {
    if (-not [string]::IsNullOrWhiteSpace($ArrayVecchio[$i])) {
        [PSCustomObject]@{ Riga = $i + 1; Testo = $ArrayVecchio[$i] }
    }
}

$RigheNuove = for ($i = 0; $i -lt $ArrayNuovo.Count; $i++) {
    if (-not [string]::IsNullOrWhiteSpace($ArrayNuovo[$i])) {
        [PSCustomObject]@{ Riga = $i + 1; Testo = $ArrayNuovo[$i] }
    }
}

# Confronta solo il testo delle righe non vuote, preservando l'oggetto con il numero di riga
$Differenze = Compare-Object -ReferenceObject $RigheVecchie -DifferenceObject $RigheNuove -Property Testo -PassThru

# Ordina le differenze per numero di riga per rendere il report sequenziale e facile da leggere
$DifferenzeOrdinate = $Differenze | Sort-Object Riga

@"
====================================================================
REPORT CONFRONTO SCRIPT QLIK
Data        : $(Get-Date -Format "dd/MM/yyyy HH:mm:ss")
App Vecchia : $($InfoVecchia.name) [$AppIdVecchia]
App Nuova   : $($InfoNuova.name) [$AppIdNuova]
File QVS Old: $FileQvsVecchio
File QVS New: $FileQvsNuovo
====================================================================
[ + | Riga X ] = Riga presente nella NUOVA app (alla riga X)
[ - | Riga Y ] = Riga presente nella VECCHIA app (alla riga Y)
(Le righe vuote o composte solo da spazi sono state ignorate)
====================================================================

"@ | Out-File -FilePath $FileReport -Encoding UTF8

if (-not $DifferenzeOrdinate) {
    "NESSUNA DIFFERENZA TROVATA: I due script sono identici." | Out-File -FilePath $FileReport -Append -Encoding UTF8
    Write-Host "Nessuna differenza trovata!" -ForegroundColor Green
} else {
    foreach ($Diff in $DifferenzeOrdinate) {
        $Tag = if ($Diff.SideIndicator -eq "=>") { "[ + | Riga $($Diff.Riga.ToString().PadLeft(4)) ]" } else { "[ - | Riga $($Diff.Riga.ToString().PadLeft(4)) ]" }
        "$Tag $($Diff.Testo)" | Out-File -FilePath $FileReport -Append -Encoding UTF8
    }
    Write-Host "Trovate $($DifferenzeOrdinate.Count) righe modificate." -ForegroundColor Yellow
}

Write-Host "File QVS Old : $FileQvsVecchio" -ForegroundColor Gray
Write-Host "File QVS New : $FileQvsNuovo" -ForegroundColor Gray
Write-Host "Report diff  : $FileReport" -ForegroundColor Green
