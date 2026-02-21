# CopyFoldersFromExcel.ps1
# Reads folder names from OV.xlsx and Round Shap.xlsx (Column A), finds on all drives, copies to HK HUB\OV 1 and HK HUB\Round shap 1.
# Uses only Windows built-in: PowerShell + Robocopy. No extra install.
# Compatible with Windows 7, 8, 10, 11 (PowerShell 2.0+). v1.2
$ScriptVersion = "1.2"

$ErrorActionPreference = "Continue"
$ScriptRoot = $PSScriptRoot
if (-not $ScriptRoot) { $ScriptRoot = (Get-Location).Path }
$BaseFolder = $ScriptRoot

$OVExcel = Join-Path $BaseFolder "OV.xlsx"
$RoundShapeExcel = Join-Path $BaseFolder "Round Shap.xlsx"
$DestOV = Join-Path $BaseFolder "OV 1"
$DestRoundShape = Join-Path $BaseFolder "Round shap 1"
$IndexFile = Join-Path $BaseFolder "FolderIndex.dat"
$LogFolder = Join-Path $BaseFolder "CopyLogs"
$NotFoundOV = Join-Path $LogFolder "Folders_Not_Found_OV.txt"
$NotFoundRound = Join-Path $LogFolder "Folders_Not_Found_RoundShape.txt"
$CopyFailedOV = Join-Path $LogFolder "Copy_Failed_OV.txt"
$CopyFailedRound = Join-Path $LogFolder "Copy_Failed_RoundShape.txt"
$VerifyLog = Join-Path $LogFolder "Verification_Report.txt"
$ProgressLog = Join-Path $LogFolder "Progress_Log.txt"

# Create log folder immediately so errors can be written
if (-not (Test-Path $LogFolder)) { New-Item -ItemType Directory -Path $LogFolder -Force | Out-Null }

# ---- Startup checks (so user sees clear error if something is wrong) ----
$missing = @()
if (-not (Test-Path $OVExcel)) { $missing += "OV.xlsx" }
if (-not (Test-Path $RoundShapeExcel)) { $missing += "Round Shap.xlsx" }
if ($missing.Count -gt 0) {
    $msg = "ERROR: Ye file(s) is folder me nahi mili: " + ($missing -join ", ") + ". Inhe isi folder me rakhe (jahan CopyFoldersFromExcel.ps1 hai)."
    Write-Host $msg -ForegroundColor Red
    try { Add-Content -Path $ProgressLog -Value "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $msg" -ErrorAction SilentlyContinue } catch {}
    exit 1
}
# If Excel files are open, script will fail when reading - close Excel and run again
Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue
if (-not ([System.AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq "System.IO.Compression.FileSystem" })) {
    Write-Host "ERROR: Is Windows me System.IO.Compression.FileSystem load nahi ho paya. Windows 7+ / .NET 4.5+ check kare." -ForegroundColor Red
    exit 1
}

function Write-Log {
    param([string]$Msg)
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $Msg"
    Write-Host $line
    try { Add-Content -Path $ProgressLog -Value $line -ErrorAction SilentlyContinue } catch {}
}

function Get-SharedStringsFromZip {
    param([System.IO.Compression.ZipArchive]$Zip)
    $entry = $Zip.GetEntry("xl/sharedStrings.xml")
    if (-not $entry) { return @() }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    $xml = $reader.ReadToEnd()
    $reader.Close()
    $list = New-Object System.Collections.ArrayList
    $regex = [regex]'<si>(.*?)</si>'
    $matches = $regex.Matches($xml)
    foreach ($m in $matches) {
        $block = $m.Groups[1].Value
        if ($block -match '<t[^>]*>([^<]*)</t>') {
            [void]$list.Add($Matches[1])
        } elseif ($block -match '<t[^>]*/>') {
            [void]$list.Add("")
        } else {
            [void]$list.Add("")
        }
    }
    return $list
}

function Get-ColumnAFromSheet {
    param([System.IO.Compression.ZipArchive]$Zip, [string]$SheetPath, [System.Collections.ArrayList]$SharedStrings)
    $entry = $Zip.GetEntry($SheetPath)
    if (-not $entry) { return @() }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    $xml = $reader.ReadToEnd()
    $reader.Close()
    $names = New-Object System.Collections.ArrayList
    $rowRegex = [regex]'(?s)<row r="(\d+)"[^>]*>(.*?)</row>'
    $cellRegex = [regex]'<c r="A\d+"[^>]*t="s"[^>]*><v>(\d+)</v></c>'
    $rowMatches = $rowRegex.Matches($xml)
    foreach ($row in $rowMatches) {
        $rowXml = $row.Groups[2].Value
        $cellMatch = $cellRegex.Match($rowXml)
        if ($cellMatch.Success) {
            $idx = [int]$cellMatch.Groups[1].Value
            if ($idx -ge 0 -and $idx -lt $SharedStrings.Count) {
                $val = ($SharedStrings[$idx] -as [string]).Trim()
                if ($val -ne "") { [void]$names.Add($val) }
            }
        }
    }
    return $names
}

function Read-FolderNamesFromExcel {
    param([string]$ExcelPath, [string]$Label)
    if (-not (Test-Path $ExcelPath)) {
        Write-Log "ERROR: File not found - $ExcelPath"
        return @()
    }
    $names = @()
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($ExcelPath)
        try {
            $shared = Get-SharedStringsFromZip -Zip $zip
            $sheetPath = "xl/worksheets/sheet1.xml"
            $colA = Get-ColumnAFromSheet -Zip $zip -SheetPath $sheetPath -SharedStrings $shared
            $names = $colA | Select-Object -Unique
            Write-Log "$Label - $($names.Count) unique folder names read from Excel."
        } finally {
            $zip.Dispose()
        }
    } catch {
        Write-Log "ERROR reading $ExcelPath : $_"
    }
    return @($names)
}

function Build-FolderIndex {
    param([string]$SavePath)
    $index = @{}
    # Get drive letters using .Name (e.g. "C:\") - most reliable on all Windows
    $driveList = @()
    try {
        foreach ($d in [System.IO.DriveInfo]::GetDrives()) {
            if (-not $d.IsReady) { continue }
            $name = $d.Name
            if ($name -and $name -match '^[A-Za-z]:\\?$') {
                $root = $name.TrimEnd('\') + '\'
                $driveList += [pscustomobject]@{ Root = $root; Label = $root.TrimEnd('\') }
            }
        }
    } catch {}
    if ($driveList.Count -eq 0) {
        try {
            Get-PSDrive -PSProvider FileSystem | Where-Object { $_.Root } | ForEach-Object {
                $r = $_.Root.TrimEnd('\') + '\'
                $driveList += [pscustomobject]@{ Root = $r; Label = $_.Root.TrimEnd('\') }
            }
        } catch {}
    }
    $driveList = $driveList | Sort-Object -Property Root -Unique
    if ($driveList.Count -eq 0) { Write-Log "WARNING: No drives found to scan."; return $index }
    $driveLetters = ($driveList | ForEach-Object { $_.Label }) -join ", "
    Write-Log "Will scan these drives: $driveLetters (Run as Administrator if index me kam names aaye)."
    foreach ($dr in $driveList) {
        $root = $dr.Root
        $label = $dr.Label
        if (-not $label) { $label = $root.TrimEnd('\') }
        Write-Log "Scanning drive $label (entire drive for folder names)..."
        $countBefore = $index.Count
        try {
            $dirs = @(Get-ChildItem -LiteralPath $root -Recurse -Directory -ErrorAction SilentlyContinue)
            foreach ($dir in $dirs) {
                $name = $dir.Name
                if (-not $index.ContainsKey($name)) { $index[$name] = [System.Collections.ArrayList]@() }
                [void]$index[$name].Add($dir.FullName)
            }
            Write-Log "  -> $label done: $($dirs.Count) folders, index total: $($index.Count) names."
        } catch {
            Write-Log "  -> $label error: $_"
        }
    }
    Write-Log "Scanned all drives. Total unique folder names in index: $($index.Count)"
    try {
        $dir = [System.IO.Path]::GetDirectoryName($SavePath)
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $lines = New-Object System.Collections.ArrayList
        foreach ($k in $index.Keys) {
            $firstPath = $index[$k][0]
            [void]$lines.Add("$k|$firstPath")
        }
        [System.IO.File]::WriteAllLines($SavePath, $lines)
        Write-Log "Folder index saved: $($index.Count) names."
    } catch { Write-Log "Index save error: $_" }
    return $index
}

function Load-FolderIndex {
    param([string]$IndexPath)
    $index = @{}
    if (-not (Test-Path $IndexPath)) { return $index }
    $lines = [System.IO.File]::ReadAllLines($IndexPath)
    foreach ($line in $lines) {
        $parts = $line -split '\|', 2
        if ($parts.Length -eq 2) {
            $name = $parts[0]
            $path = $parts[1]
            if (-not $index.ContainsKey($name)) { $index[$name] = [System.Collections.ArrayList]@() }
            [void]$index[$name].Add($path)
        }
    }
    Write-Log "Folder index loaded: $($index.Count) names."
    return $index
}

function Get-FolderStats {
    param([string]$Path)
    if (-not (Test-Path $Path)) { return @{ Count = 0; Size = 0 } }
    $count = 0
    $size = 0
    try {
        Get-ChildItem -Path $Path -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object {
            $count++
            $size += $_.Length
        }
    } catch {}
    return @{ Count = $count; Size = $size }
}

function Test-FolderAlreadyCopied {
    param([string]$SourcePath, [string]$DestPath)
    if (-not (Test-Path $DestPath)) { return $false }
    $src = Get-FolderStats -Path $SourcePath
    $dst = Get-FolderStats -Path $DestPath
    if ($src.Count -eq 0) { return $true }
    if ($src.Count -ne $dst.Count) { return $false }
    if ($src.Size -ne $dst.Size) { return $false }
    return $true
}

function Copy-FolderWithRobocopy {
    param([string]$Source, [string]$Dest, [string]$FolderName)
    $parent = [System.IO.Path]::GetDirectoryName($Dest)
    if (-not (Test-Path $parent)) { New-Item -ItemType Directory -Path $parent -Force | Out-Null }
    $args = @("`"$Source`"", "`"$Dest`"", "/E", "/COPY:DAT", "/R:5", "/W:10", "/NP", "/NFL", "/NDL", "/NJH", "/NJS")
    $rc = -1
    try {
        $proc = Start-Process -FilePath "robocopy" -ArgumentList $args -Wait -PassThru -NoNewWindow
        $rc = $proc.ExitCode
        if ($rc -ge 8) {
            Write-Log "Robocopy exit $rc for $FolderName - retrying once..."
            Start-Sleep -Seconds 3
            $proc2 = Start-Process -FilePath "robocopy" -ArgumentList $args -Wait -PassThru -NoNewWindow
            $rc = $proc2.ExitCode
        }
        if ($rc -ge 8) { Write-Log "Robocopy failed for $FolderName (exit $rc)" }
    } catch {
        Write-Log "Robocopy error for $FolderName : $_"
        $rc = -1
    }
    return $rc
}

function Invoke-Verification {
    param(
        [hashtable]$CopiedMap,
        [string]$LogPath
    )
    $failed = New-Object System.Collections.ArrayList
    foreach ($name in $CopiedMap.Keys) {
        $src = $CopiedMap[$name].Source
        $dest = $CopiedMap[$name].Dest
        if (-not (Test-Path $src) -or -not (Test-Path $dest)) {
            [void]$failed.Add("$name : Source or Dest missing")
            continue
        }
        $s = Get-FolderStats -Path $src
        $d = Get-FolderStats -Path $dest
        if ($s.Count -ne $d.Count -or $s.Size -ne $d.Size) {
            [void]$failed.Add("$name : File count/size mismatch (Src: $($s.Count) files, $($s.Size) bytes | Dest: $($d.Count) files, $($d.Size) bytes)")
        }
    }
    $report = "Verification at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`r`nTotal folders checked: $($CopiedMap.Count)`r`nFailed (file count or size mismatch): $($failed.Count)`r`n"
    if ($failed.Count -gt 0) {
        $report += "`r`nVERIFICATION RESULT: FAILED - see list below.`r`n`r`nFailed items:`r`n" + ($failed -join "`r`n")
    } else {
        $report += "`r`nVERIFICATION RESULT: ALL OK - all copied folders match source (file count and total size).`r`n"
    }
    try {
        $dir = [System.IO.Path]::GetDirectoryName($LogPath)
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        [System.IO.File]::WriteAllText($LogPath, $report)
    } catch {}
    Write-Log $report
    return $failed.Count
}

# Main
if (-not (Test-Path $LogFolder)) { New-Item -ItemType Directory -Path $LogFolder -Force | Out-Null }

try {
Write-Log "Script v$ScriptVersion - Start. Base folder: $BaseFolder"

$ovNames = Read-FolderNamesFromExcel -ExcelPath $OVExcel -Label "OV"
$roundNames = Read-FolderNamesFromExcel -ExcelPath $RoundShapeExcel -Label "Round Shap"
$totalFolders = ($ovNames | Select-Object -Unique).Count + ($roundNames | Select-Object -Unique).Count
Write-Log "Total to process: OV=$($ovNames.Count) , RoundShape=$($roundNames.Count)"

$FolderIndex = $null
if (Test-Path $IndexFile) {
    $FolderIndex = Load-FolderIndex -IndexPath $IndexFile
    if ($FolderIndex.Count -eq 0) { $FolderIndex = $null }
}
if (-not $FolderIndex -or $FolderIndex.Count -eq 0) {
    Write-Log "Building folder index (full scan). This may take a while (Run as Administrator agar bahut kam folders mile)."
    $FolderIndex = Build-FolderIndex -SavePath $IndexFile
}
if ($FolderIndex -and $FolderIndex.Count -lt 100 -and $totalFolders -gt 0) {
    $warnFile = Join-Path $LogFolder "INDEX_LOW_READ_ME.txt"
    $warnMsg = @"
Folder index me bahut kam names hai ($($FolderIndex.Count)). Isliye Excel ke folders copy nahi ho pa rahe.

Kya kare:
1. Run_Copy_Folders.bat pe RIGHT-CLICK kare -> "Run as administrator" choose kare.
2. Is folder me se FolderIndex.dat file DELETE kare (taaki naya scan ho).
3. Dubara Run_Copy_Folders.bat (as Administrator) chalaye. Ab drive scan sahi se hoga aur copy ho jayegi.
"@
    Write-Log "WARNING: Index me sirf $($FolderIndex.Count) names - copy nahi ho payegi. Run as Administrator + FolderIndex.dat delete + dubara run kare."
    Write-Host "" ; Write-Host $warnMsg -ForegroundColor Yellow ; Write-Host ""
    try { [System.IO.File]::WriteAllText($warnFile, $warnMsg) } catch {}
}

if (-not (Test-Path $DestOV)) { New-Item -ItemType Directory -Path $DestOV -Force | Out-Null }
$notFoundOVList = New-Object System.Collections.ArrayList
$copyFailedOVList = New-Object System.Collections.ArrayList
$copiedOV = @{}
$ovNum = 0
foreach ($name in $ovNames) {
    $ovNum++
    if ($ovNum % 500 -eq 0) { Write-Log "OV progress: $ovNum / $($ovNames.Count)" }
    if (-not $FolderIndex.ContainsKey($name)) {
        [void]$notFoundOVList.Add($name)
        continue
    }
    $srcPath = $FolderIndex[$name][0]
    $destPath = Join-Path $DestOV $name
    if (Test-FolderAlreadyCopied -SourcePath $srcPath -DestPath $destPath) {
        $copiedOV[$name] = @{ Source = $srcPath; Dest = $destPath }
        continue
    }
    $exitCode = Copy-FolderWithRobocopy -Source $srcPath -Dest $destPath -FolderName $name
    if ($exitCode -ge 0 -and $exitCode -lt 8) {
        $copiedOV[$name] = @{ Source = $srcPath; Dest = $destPath }
    } else {
        [void]$copyFailedOVList.Add($name)
    }
}

if (-not (Test-Path $DestRoundShape)) { New-Item -ItemType Directory -Path $DestRoundShape -Force | Out-Null }
$notFoundRoundList = New-Object System.Collections.ArrayList
$copyFailedRoundList = New-Object System.Collections.ArrayList
$copiedRound = @{}
$roundNum = 0
foreach ($name in $roundNames) {
    $roundNum++
    if ($roundNum % 500 -eq 0) { Write-Log "Round Shape progress: $roundNum / $($roundNames.Count)" }
    if (-not $FolderIndex.ContainsKey($name)) {
        [void]$notFoundRoundList.Add($name)
        continue
    }
    $srcPath = $FolderIndex[$name][0]
    $destPath = Join-Path $DestRoundShape $name
    if (Test-FolderAlreadyCopied -SourcePath $srcPath -DestPath $destPath) {
        $copiedRound[$name] = @{ Source = $srcPath; Dest = $destPath }
        continue
    }
    $exitCode = Copy-FolderWithRobocopy -Source $srcPath -Dest $destPath -FolderName $name
    if ($exitCode -ge 0 -and $exitCode -lt 8) {
        $copiedRound[$name] = @{ Source = $srcPath; Dest = $destPath }
    } else {
        [void]$copyFailedRoundList.Add($name)
    }
}

[System.IO.File]::WriteAllLines($NotFoundOV, $notFoundOVList)
[System.IO.File]::WriteAllLines($NotFoundRound, $notFoundRoundList)
if ($copyFailedOVList.Count -gt 0) { [System.IO.File]::WriteAllLines($CopyFailedOV, $copyFailedOVList) }
if ($copyFailedRoundList.Count -gt 0) { [System.IO.File]::WriteAllLines($CopyFailedRound, $copyFailedRoundList) }
Write-Log "Not found - OV: $($notFoundOVList.Count) , Round Shape: $($notFoundRoundList.Count)"
Write-Log "Copy failed (retry later or check manually) - OV: $($copyFailedOVList.Count) , Round Shape: $($copyFailedRoundList.Count)"

$allCopied = @{}
foreach ($k in $copiedOV.Keys) { $allCopied[$k] = $copiedOV[$k] }
foreach ($k in $copiedRound.Keys) { $allCopied[$k] = $copiedRound[$k] }
$verifyFailCount = Invoke-Verification -CopiedMap $allCopied -LogPath $VerifyLog

$summary = "Done. OV copied: $($copiedOV.Count) | Round Shape copied: $($copiedRound.Count) | Verification failed: $verifyFailCount"
if ($verifyFailCount -eq 0 -and $copyFailedOVList.Count -eq 0 -and $copyFailedRoundList.Count -eq 0) {
    $summary += " - All data verified OK."
} else {
    $summary += " - Check CopyLogs for failed/not-found lists and Verification_Report.txt"
}
Write-Log $summary
Write-Host "`nLogs in CopyLogs: Not found, Copy failed (if any), Verification_Report.txt"
} catch {
    $errMsg = "SCRIPT ERROR: " + $_.Exception.Message
    Write-Host "`n$errMsg" -ForegroundColor Red
    Write-Host "Agar OV.xlsx ya Round Shap.xlsx Excel me open hai to band karke dubara run kare." -ForegroundColor Yellow
    try { Add-Content -Path $ProgressLog -Value $errMsg -ErrorAction SilentlyContinue } catch {}
    exit 1
}
