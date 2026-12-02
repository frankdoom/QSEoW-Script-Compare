<#
.SYNOPSIS
Extracts and compares load scripts between two Qlik Sense Enterprise apps, tab by tab.

.DESCRIPTION
Connects to a Qlik Sense Enterprise on Windows (QSEoW) server using Qlik-CLI, exports
two specified applications without data (-skipdata), decompresses the internal Zlib
streams from the resulting .qvf files to extract the raw load scripts, saves both
scripts as .qvs files, and compares them tab by tab.

The comparison is:
  - CASE-SENSITIVE (e.g. [Cliente] and [CLIENTE] are different);
  - NORMALIZED: leading/trailing whitespace is trimmed and runs of spaces/tabs are
    collapsed to a single space, so re-indentation is not reported as a change;
  - BLANK-LINE INSENSITIVE (blank lines are ignored but still counted in line numbers);
  - ORDER-AWARE: a real line diff (LCS) is used, so moved lines are detected.

Tabs are identified by the "///$tab <name>" markers of the Qlik script. Line numbers in
the report are the line numbers inside the tab, as shown by the Qlik script editor.
A single report file is written, with one section per tab that contains differences.

.PARAMETER AppIdVecchia
The GUID of the baseline/older Qlik Sense application (e.g., current Production version).

.PARAMETER AppIdNuova
The GUID of the target/newer Qlik Sense application (e.g., UAT or new release version).

.PARAMETER Server
The hostname or FQDN of the Qlik Sense server. Defaults to "server-address".

.PARAMETER CartellaOut
The destination directory where the extracted .qvs scripts and the diff report are saved.
Defaults to "out-path".

.PARAMETER EsportaCsv
Optional switch. In addition to the .txt report, writes two CSV files (UTF-8 with BOM,
";" delimiter) that can be loaded in a Qlik Sense app, one pair per run:
  Diff_Righe_<timestamp>.csv : one row per changed line
      (RunId, AppVecchiaId, AppVecchiaNome, AppNuovaId, AppNuovaNome, Tab, Tipo, Riga, Testo, IsCommento)
  Diff_Tab_<timestamp>.csv   : one row per tab
      (RunId, AppVecchiaId, AppVecchiaNome, AppNuovaId, AppNuovaNome, Tab, Stato, RigheAggiunte, RigheRimosse)
Tipo is "+" (line only in the new app) or "-" (line only in the old app).
IsCommento is 1 when the line starts with "//", otherwise 0.

.PARAMETER ConservaQvf
Optional switch, for troubleshooting. Keeps a copy of the two exported .qvf files in the
output folder instead of discarding them. Combine with -Verbose to see in which stream of the
.qvf the script was found.

.EXAMPLE
.\QSEoW-Script-Compare.ps1 -AppIdVecchia "b1b98848-7813-40ca-9563-8585230c189a" -AppIdNuova "869db585-502c-4454-b6d6-2e7654b87fb7"

Connects to the default server, extracts both scripts, and saves the .qvs files and the diff report to the default output folder.

.EXAMPLE
.\QSEoW-Script-Compare.ps1 -AppIdVecchia "11111111-1111-1111-1111-111111111111" -AppIdNuova "22222222-2222-2222-2222-222222222222" -Server "qlik.company.local" -CartellaOut "D:\Reports"

Compares two apps on a specific Qlik Sense server and outputs the results to D:\Reports.

.NOTES
Prerequisites: Qlik-CLI PowerShell module (1.23.1 or newer tested) and Read/Export
permissions on the target Qlik Sense apps.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory=$true, HelpMessage="ID dell'app vecchia (es. Produzione)")]
    [ValidateScript({
        $g = [guid]::Empty
        if ([guid]::TryParse($_, [ref]$g)) { $true } else { throw "'$_' non e' un GUID valido." }
    })]
    [string]$AppIdVecchia,

    [Parameter(Mandatory=$true, HelpMessage="ID dell'app nuova (es. Collaudo)")]
    [ValidateScript({
        $g = [guid]::Empty
        if ([guid]::TryParse($_, [ref]$g)) { $true } else { throw "'$_' non e' un GUID valido." }
    })]
    [string]$AppIdNuova,

    [Parameter(Mandatory=$false)]
    [ValidateNotNullOrEmpty()]
    [string]$Server = "server-address",

    [Parameter(Mandatory=$false)]
    [ValidateScript({
        if (Test-Path -LiteralPath $_ -IsValid) { $true } else { throw "Il percorso '$_' non e' valido." }
    })]
    [string]$CartellaOut = "out-path",

    [Parameter(Mandatory=$false)]
    [switch]$EsportaCsv,

    [Parameter(Mandatory=$false)]
    [switch]$ConservaQvf
)

$ErrorActionPreference = 'Stop'

if ($AppIdVecchia -eq $AppIdNuova) {
    throw "AppIdVecchia e AppIdNuova sono uguali: non c'e' nulla da confrontare."
}

[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

# Dizionario condiviso (case-sensitive, ordinale): ogni riga normalizzata diventa un intero,
# cosi' il confronto nel diff e' un semplice confronto tra numeri.
$Dizionario = New-Object 'System.Collections.Generic.Dictionary[string,int]'
$RxSpazi    = New-Object System.Text.RegularExpressions.Regex('\s+')
$Utf8Bom    = New-Object System.Text.UTF8Encoding($true)

# Oltre questa soglia (righe vecchie x righe nuove, per singola tab) il diff LCS e' troppo pesante.
$MaxCelleLcs = 25000000

function Get-ScriptDaQvf {
    param([string]$AppId, [string]$Prefisso)

    $QvfPath = Join-Path $TempDir "$Prefisso.qvf"
    Write-Host "Esportazione struttura app $Prefisso ($AppId)..." -ForegroundColor Gray
    Export-QlikApp -id $AppId -filename $QvfPath -skipdata | Out-Null

    if (-not (Test-Path -LiteralPath $QvfPath)) {
        throw "Errore: il file $QvfPath non e' stato creato."
    }

    if ($ConservaQvf) {
        Copy-Item -LiteralPath $QvfPath -Destination (Join-Path $CartellaOut "${Prefisso}_${AppId}.qvf") -Force
    }

    $Bytes = [System.IO.File]::ReadAllBytes($QvfPath)
    $ScriptTrovato = $null

    for ($i = 0; $i -lt ($Bytes.Length - 6); $i++) {
        if ($Bytes[$i] -eq 0x78 -and ($Bytes[$i+1] -in 0x01, 0x5E, 0x9C, 0xDA)) {
            try {
                $InStream = New-Object System.IO.MemoryStream($Bytes, ($i + 2), ($Bytes.Length - $i - 2))
                $Deflate  = New-Object System.IO.Compression.DeflateStream($InStream, [System.IO.Compression.CompressionMode]::Decompress)
                $OutStream = New-Object System.IO.MemoryStream
                $Deflate.CopyTo($OutStream)
                $Deflate.Dispose()
                $InStream.Dispose()
                $TestoDecompresso = [System.Text.Encoding]::UTF8.GetString($OutStream.ToArray())
                $OutStream.Dispose()

                if ($TestoDecompresso -match 'ThousandSep|DecimalSep|MonthNames|LOAD\s+|SET\s+|LET\s+') {
                    if ($TestoDecompresso.TrimStart().StartsWith("{")) {
                        $Candidato = $null
                        try {
                            $JsonObj = $TestoDecompresso | ConvertFrom-Json
                            if ($JsonObj.qScript)    { $Candidato = $JsonObj.qScript }
                            elseif ($JsonObj.script) { $Candidato = $JsonObj.script }
                        } catch {
                            if ($TestoDecompresso -match '"q?script"\s*:\s*"((?:[^"\\]|\\.)*)"') {
                                $Candidato = [System.Text.RegularExpressions.Regex]::Unescape($Matches[1])
                            }
                        }
                        # Uno script vuoto o fatto di soli spazi non e' mai un risultato valido: si continua a cercare
                        if (-not [string]::IsNullOrWhiteSpace($Candidato)) {
                            $ScriptTrovato = $Candidato
                            Write-Verbose "App ${AppId}: script trovato nello stream all'offset $i ($($ScriptTrovato.Length) caratteri)."
                            break
                        }
                    } else {
                        $ScriptTrovato = $TestoDecompresso
                        Write-Verbose "App ${AppId}: testo trovato nello stream all'offset $i ($($ScriptTrovato.Length) caratteri)."
                        break
                    }
                }
            } catch {
                # Ignora stream Zlib non validi
            }
        }
    }

    if ($null -eq $ScriptTrovato) {
        throw "Impossibile estrarre uno script non vuoto dal file .qvf per l'app $AppId (lo script dell'app potrebbe essere vuoto, oppure il formato del .qvf non e' riconosciuto). Riprova con -ConservaQvf -Verbose per analizzare il file."
    }
    return $ScriptTrovato
}

function Split-ScriptInTab {
    # Divide lo script nei tab (marker "///$tab Nome"). Per ogni riga NON vuota conserva:
    #   N     = numero di riga dentro il tab (1-based, righe vuote incluse)
    #   Testo = riga originale (senza spazi finali)
    #   Id    = id della riga normalizzata (trim + spazi multipli ridotti a uno, case-sensitive)
    param([string]$Testo)

    $tabs  = New-Object 'System.Collections.Generic.List[object]'
    $nomi  = New-Object 'System.Collections.Generic.Dictionary[string,int]'
    $corrente = $null
    $nRiga = 0

    foreach ($riga in ($Testo -split "`r?`n")) {
        if ($riga -cmatch '^\s*///\$tab(?:\s+(.*?))?\s*$') {
            $nome = ''
            if ($Matches[1]) { $nome = $Matches[1].Trim() }
            if (-not $nome) { $nome = '(senza nome)' }
            if ($nomi.ContainsKey($nome)) {
                $nomi[$nome] = $nomi[$nome] + 1
                $nome = "$nome #$($nomi[$nome])"
            } else {
                $nomi[$nome] = 1
            }
            $corrente = [PSCustomObject]@{
                Nome  = $nome
                Righe = (New-Object 'System.Collections.Generic.List[object]')
            }
            $tabs.Add($corrente)
            $nRiga = 0
            continue
        }

        $nRiga++
        if ([string]::IsNullOrWhiteSpace($riga)) { continue }

        if ($null -eq $corrente) {
            # Contenuto prima del primo marker ///$tab
            $corrente = [PSCustomObject]@{
                Nome  = '(prima del primo tab)'
                Righe = (New-Object 'System.Collections.Generic.List[object]')
            }
            $tabs.Add($corrente)
        }

        $chiave = $RxSpazi.Replace($riga.Trim(), ' ')
        $id = 0
        if (-not $Dizionario.TryGetValue($chiave, [ref]$id)) {
            $id = $Dizionario.Count
            $Dizionario.Add($chiave, $id)
        }
        $corrente.Righe.Add([PSCustomObject]@{ N = $nRiga; Testo = $riga.TrimEnd(); Id = $id })
    }

    return ,$tabs
}

function Get-RigheDiff {
    # Diff riga per riga (LCS) tra due liste di righe di un tab.
    # Restituisce una lista di operazioni { Tipo = '-' | '+'; Riga; Testo } nell'ordine del diff.
    param($Vecchie, $Nuove, [string]$NomeTab)

    if ($null -eq $Vecchie) { $a = [object[]]@() }
    elseif ($Vecchie -is [System.Collections.Generic.List[object]]) { $a = $Vecchie.ToArray() }
    else { $a = [object[]]@($Vecchie) }
    if ($null -eq $Nuove) { $b = [object[]]@() }
    elseif ($Nuove -is [System.Collections.Generic.List[object]]) { $b = $Nuove.ToArray() }
    else { $b = [object[]]@($Nuove) }
    $n = $a.Count
    $m = $b.Count
    $ops = New-Object 'System.Collections.Generic.List[object]'

    # Prefisso e suffisso comuni: riducono molto la parte da calcolare
    $pre = 0
    while ($pre -lt $n -and $pre -lt $m -and $a[$pre].Id -eq $b[$pre].Id) { $pre++ }
    $suf = 0
    while ($suf -lt ($n - $pre) -and $suf -lt ($m - $pre) -and $a[$n - 1 - $suf].Id -eq $b[$m - 1 - $suf].Id) { $suf++ }

    $ni = $n - $pre - $suf
    $mi = $m - $pre - $suf
    if ($ni -eq 0 -and $mi -eq 0) { return ,$ops }

    if (([double]$ni * [double]$mi) -gt $MaxCelleLcs) {
        Write-Warning "Tab '$NomeTab': troppe righe per il diff completo; tutte le righe della zona modificata sono segnate come rimosse/aggiunte."
        for ($i = 0; $i -lt $ni; $i++) { $ops.Add([PSCustomObject]@{ Tipo = '-'; Riga = $a[$pre + $i].N; Testo = $a[$pre + $i].Testo }) }
        for ($j = 0; $j -lt $mi; $j++) { $ops.Add([PSCustomObject]@{ Tipo = '+'; Riga = $b[$pre + $j].N; Testo = $b[$pre + $j].Testo }) }
        return ,$ops
    }

    $x = New-Object 'int[]' $ni
    $y = New-Object 'int[]' $mi
    for ($i = 0; $i -lt $ni; $i++) { $x[$i] = $a[$pre + $i].Id }
    for ($j = 0; $j -lt $mi; $j++) { $y[$j] = $b[$pre + $j].Id }

    # Tabella della lunghezza della sottosequenza comune (calcolata dal fondo)
    $dp = New-Object 'int[][]' ($ni + 1)
    for ($i = 0; $i -le $ni; $i++) { $dp[$i] = New-Object 'int[]' ($mi + 1) }
    for ($i = $ni - 1; $i -ge 0; $i--) {
        $rigaI = $dp[$i]
        $rigaN = $dp[$i + 1]
        for ($j = $mi - 1; $j -ge 0; $j--) {
            if ($x[$i] -eq $y[$j]) {
                $rigaI[$j] = $rigaN[$j + 1] + 1
            } else {
                $s = $rigaN[$j]
                $t = $rigaI[$j + 1]
                if ($s -ge $t) { $rigaI[$j] = $s } else { $rigaI[$j] = $t }
            }
        }
    }

    # Percorso in avanti: genera le righe rimosse (-) e aggiunte (+) in ordine
    $i = 0
    $j = 0
    while ($i -lt $ni -and $j -lt $mi) {
        if ($x[$i] -eq $y[$j]) {
            $i++; $j++
        } elseif ($dp[$i + 1][$j] -ge $dp[$i][$j + 1]) {
            $ops.Add([PSCustomObject]@{ Tipo = '-'; Riga = $a[$pre + $i].N; Testo = $a[$pre + $i].Testo })
            $i++
        } else {
            $ops.Add([PSCustomObject]@{ Tipo = '+'; Riga = $b[$pre + $j].N; Testo = $b[$pre + $j].Testo })
            $j++
        }
    }
    while ($i -lt $ni) {
        $ops.Add([PSCustomObject]@{ Tipo = '-'; Riga = $a[$pre + $i].N; Testo = $a[$pre + $i].Testo })
        $i++
    }
    while ($j -lt $mi) {
        $ops.Add([PSCustomObject]@{ Tipo = '+'; Riga = $b[$pre + $j].N; Testo = $b[$pre + $j].Testo })
        $j++
    }

    return ,$ops
}

function Write-CsvFile {
    # Scrive un CSV (delimitatore ";", UTF-8 con BOM). Se non ci sono righe scrive comunque l'intestazione,
    # cosi' lo schema resta coerente tra le esecuzioni.
    param($Righe, [string]$Path, [string[]]$Colonne)

    $linee = New-Object 'System.Collections.Generic.List[string]'
    if ($Righe.Count -gt 0) {
        foreach ($l in ($Righe | ConvertTo-Csv -Delimiter ';' -NoTypeInformation)) { $linee.Add($l) }
    } else {
        $linee.Add((($Colonne | ForEach-Object { '"' + $_ + '"' }) -join ';'))
    }
    [System.IO.File]::WriteAllLines($Path, $linee.ToArray(), $Utf8Bom)
}

$TempDir = Join-Path $env:TEMP "QlikScriptExtract_$(Get-Random)"

try {
    $CartellaOut = (New-Item -ItemType Directory -Force -Path $CartellaOut).FullName
    New-Item -ItemType Directory -Force -Path $TempDir | Out-Null

    Write-Host "Connessione al server $Server..." -ForegroundColor Cyan
    Connect-Qlik -ComputerName $Server -UseDefaultCredentials -TrustAllCerts | Out-Null

    $InfoVecchia = Get-QlikApp -filter "id eq $AppIdVecchia"
    $InfoNuova   = Get-QlikApp -filter "id eq $AppIdNuova"
    if (-not $InfoVecchia) { throw "App vecchia non trovata sul server: $AppIdVecchia" }
    if (-not $InfoNuova)   { throw "App nuova non trovata sul server: $AppIdNuova" }

    Write-Host "Estrazione e decompressione script in corso..." -ForegroundColor Cyan
    $TestoVecchio = Get-ScriptDaQvf -AppId $AppIdVecchia -Prefisso "vecchia"
    $TestoNuovo   = Get-ScriptDaQvf -AppId $AppIdNuova   -Prefisso "nuova"

    $Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $NomeFileVecchia = ($InfoVecchia.name -replace '[\\/:*?"<>|]', '_')
    $NomeFileNuova   = ($InfoNuova.name   -replace '[\\/:*?"<>|]', '_')

    $FileQvsVecchio = Join-Path $CartellaOut "${NomeFileVecchia}_OLD_$Timestamp.qvs"
    $FileQvsNuovo   = Join-Path $CartellaOut "${NomeFileNuova}_NEW_$Timestamp.qvs"
    $FileReport     = Join-Path $CartellaOut "Report_Diff_$Timestamp.txt"

    # Salva i due script completi in formato .qvs
    [System.IO.File]::WriteAllText($FileQvsVecchio, $TestoVecchio, $Utf8Bom)
    [System.IO.File]::WriteAllText($FileQvsNuovo,   $TestoNuovo,   $Utf8Bom)

    # Divisione in tab
    $TabVecchie = Split-ScriptInTab -Testo $TestoVecchio
    $TabNuove   = Split-ScriptInTab -Testo $TestoNuovo

    $MappaNuove = New-Object 'System.Collections.Generic.Dictionary[string,object]'
    foreach ($t in $TabNuove) { $MappaNuove[$t.Nome] = $t }
    $Visti = New-Object 'System.Collections.Generic.HashSet[string]'

    # Confronto tab per tab: prima i tab della app vecchia, poi quelli presenti solo nella nuova
    $Corpo      = New-Object 'System.Collections.Generic.List[string]'
    $Riepilogo  = New-Object 'System.Collections.Generic.List[string]'
    $TotPiu     = 0
    $TotMeno    = 0
    $TabUguali  = 0
    $TabDiversi = 0

    $Coppie = New-Object 'System.Collections.Generic.List[object]'
    foreach ($tv in $TabVecchie) {
        if ($MappaNuove.ContainsKey($tv.Nome)) {
            [void]$Visti.Add($tv.Nome)
            $Coppie.Add([PSCustomObject]@{ Nome = $tv.Nome; Vecchie = $tv.Righe; Nuove = $MappaNuove[$tv.Nome].Righe; Stato = '' })
        } else {
            $Coppie.Add([PSCustomObject]@{ Nome = $tv.Nome; Vecchie = $tv.Righe; Nuove = @(); Stato = 'SOLO NELLA VECCHIA' })
        }
    }
    foreach ($tn in $TabNuove) {
        if (-not $Visti.Contains($tn.Nome)) {
            $Coppie.Add([PSCustomObject]@{ Nome = $tn.Nome; Vecchie = @(); Nuove = $tn.Righe; Stato = 'SOLO NELLA NUOVA' })
        }
    }

    $RigheCsv = New-Object 'System.Collections.Generic.List[object]'
    $TabCsv   = New-Object 'System.Collections.Generic.List[object]'

    $Linea = '-' * 68
    foreach ($c in $Coppie) {
        $ops  = Get-RigheDiff -Vecchie $c.Vecchie -Nuove $c.Nuove -NomeTab $c.Nome
        $piu  = @($ops | Where-Object { $_.Tipo -eq '+' }).Count
        $meno = @($ops | Where-Object { $_.Tipo -eq '-' }).Count

        if ($EsportaCsv) {
            if ($c.Stato) { $StatoCsv = $c.Stato }
            elseif ($ops.Count -eq 0) { $StatoCsv = 'UGUALE' }
            else { $StatoCsv = 'MODIFICATO' }
            $TabCsv.Add([PSCustomObject][ordered]@{
                RunId          = $Timestamp
                AppVecchiaId   = $AppIdVecchia
                AppVecchiaNome = $InfoVecchia.name
                AppNuovaId     = $AppIdNuova
                AppNuovaNome   = $InfoNuova.name
                Tab            = $c.Nome
                Stato          = $StatoCsv
                RigheAggiunte  = $piu
                RigheRimosse   = $meno
            })
        }

        if ($ops.Count -eq 0 -and -not $c.Stato) { $TabUguali++; continue }

        $TabDiversi++
        $TotPiu  += $piu
        $TotMeno += $meno

        $etichetta = ''
        if ($c.Stato) { $etichetta = "  [$($c.Stato)]" }
        $Riepilogo.Add(("  - {0}{1}  (+{2} / -{3})" -f $c.Nome, $etichetta, $piu, $meno))

        $Corpo.Add($Linea)
        $Corpo.Add(("TAB: {0}{1}  (+{2} / -{3})" -f $c.Nome, $etichetta, $piu, $meno))
        $Corpo.Add($Linea)
        foreach ($op in $ops) {
            $Corpo.Add(("[ {0} | Riga {1,4} ] {2}" -f $op.Tipo, $op.Riga, $op.Testo))
            if ($EsportaCsv) {
                $isCommento = 0
                if ($op.Testo.TrimStart().StartsWith('//')) { $isCommento = 1 }
                $RigheCsv.Add([PSCustomObject][ordered]@{
                    RunId          = $Timestamp
                    AppVecchiaId   = $AppIdVecchia
                    AppVecchiaNome = $InfoVecchia.name
                    AppNuovaId     = $AppIdNuova
                    AppNuovaNome   = $InfoNuova.name
                    Tab            = $c.Nome
                    Tipo           = $op.Tipo
                    Riga           = $op.Riga
                    Testo          = $op.Testo
                    IsCommento     = $isCommento
                })
            }
        }
        $Corpo.Add('')
    }

    # Report unico: costruito interamente in memoria e scritto con una sola operazione
    $Report = New-Object 'System.Collections.Generic.List[string]'
    $Sep = '=' * 68
    $Report.Add($Sep)
    $Report.Add('REPORT CONFRONTO SCRIPT QLIK')
    $Report.Add("Data        : $(Get-Date -Format 'dd/MM/yyyy HH:mm:ss')")
    $Report.Add("App Vecchia : $($InfoVecchia.name) [$AppIdVecchia]")
    $Report.Add("App Nuova   : $($InfoNuova.name) [$AppIdNuova]")
    $Report.Add("File QVS Old: $FileQvsVecchio")
    $Report.Add("File QVS New: $FileQvsNuovo")
    $Report.Add($Sep)
    $Report.Add('[ + | Riga X ] = riga presente nella NUOVA app (riga X del tab)')
    $Report.Add('[ - | Riga Y ] = riga presente nella VECCHIA app (riga Y del tab)')
    $Report.Add('Confronto: case-sensitive; spazi iniziali/finali e spazi multipli ignorati;')
    $Report.Add('righe vuote ignorate (ma contate nella numerazione). Le righe sono numerate')
    $Report.Add('all''interno di ciascun tab, a partire da 1.')
    $Report.Add($Sep)

    if ($TabDiversi -eq 0) {
        $Report.Add('NESSUNA DIFFERENZA TROVATA: i due script sono identici.')
    } else {
        $Report.Add("Tab totali: $($Coppie.Count)  |  uguali: $TabUguali  |  con differenze: $TabDiversi")
        $Report.Add("Righe aggiunte (+): $TotPiu  |  righe rimosse (-): $TotMeno")
        $Report.Add('')
        $Report.Add('Tab con differenze:')
        foreach ($r in $Riepilogo) { $Report.Add($r) }
        $Report.Add('')
        foreach ($r in $Corpo) { $Report.Add($r) }
    }

    [System.IO.File]::WriteAllLines($FileReport, $Report.ToArray(), $Utf8Bom)

    # Output opzionale leggibile da un'app Qlik Sense: un paio di CSV per ogni esecuzione
    if ($EsportaCsv) {
        $FileCsvRighe = Join-Path $CartellaOut "Diff_Righe_$Timestamp.csv"
        $FileCsvTab   = Join-Path $CartellaOut "Diff_Tab_$Timestamp.csv"
        Write-CsvFile -Righe $RigheCsv -Path $FileCsvRighe -Colonne @('RunId','AppVecchiaId','AppVecchiaNome','AppNuovaId','AppNuovaNome','Tab','Tipo','Riga','Testo','IsCommento')
        Write-CsvFile -Righe $TabCsv   -Path $FileCsvTab   -Colonne @('RunId','AppVecchiaId','AppVecchiaNome','AppNuovaId','AppNuovaNome','Tab','Stato','RigheAggiunte','RigheRimosse')
    }

    if ($TabDiversi -eq 0) {
        Write-Host "Nessuna differenza trovata!" -ForegroundColor Green
    } else {
        Write-Host "Tab con differenze: $TabDiversi su $($Coppie.Count) (+$TotPiu / -$TotMeno righe)." -ForegroundColor Yellow
    }
    Write-Host "File QVS Old : $FileQvsVecchio" -ForegroundColor Gray
    Write-Host "File QVS New : $FileQvsNuovo" -ForegroundColor Gray
    Write-Host "Report diff  : $FileReport" -ForegroundColor Green
    if ($EsportaCsv) {
        Write-Host "CSV righe    : $FileCsvRighe" -ForegroundColor Green
        Write-Host "CSV tab      : $FileCsvTab" -ForegroundColor Green
    }
}
finally {
    # Pulizia dei .qvf temporanei, anche in caso di errore
    if (Test-Path -LiteralPath $TempDir) {
        Remove-Item -LiteralPath $TempDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
