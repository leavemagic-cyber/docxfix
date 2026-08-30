param(
    [string]$Executable = "dist\DocxFix-windows-x64.exe",
    [Parameter(Mandatory = $true)]
    [string]$Fixture,
    [int]$Port = 8765
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-Sha256([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    try {
        $algorithm = [Security.Cryptography.SHA256]::Create()
        try {
            $bytes = $algorithm.ComputeHash($stream)
        } finally {
            $algorithm.Dispose()
        }
    } finally {
        $stream.Dispose()
    }
    return [BitConverter]::ToString($bytes).Replace("-", "")
}

function Update-OwnedProcessIds([int]$RootId, $OwnedIds) {
    $children = Get-CimInstance Win32_Process -Filter "ParentProcessId = $RootId"
    foreach ($child in $children) {
        [void]$OwnedIds.Add([int]$child.ProcessId)
    }
}

function Get-LiveProcessIds($OwnedIds) {
    return @(
        $OwnedIds | Where-Object {
            $null -ne (Get-Process -Id $_ -ErrorAction SilentlyContinue)
        }
    )
}

$binary = (Resolve-Path -LiteralPath $Executable).Path
$fixturePath = (Resolve-Path -LiteralPath $Fixture).Path
$fixtureHash = Get-Sha256 $fixturePath
$download = Join-Path ([IO.Path]::GetTempPath()) "docxfix-smoke-$PID.docx"
$reportDownload = Join-Path ([IO.Path]::GetTempPath()) "docxfix-smoke-$PID-report.json"
$activePorts = [Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().GetActiveTcpListeners().Port
if ($activePorts -contains $Port) {
    throw "The smoke-test port $Port is already in use"
}
$process = Start-Process `
    -FilePath $binary `
    -ArgumentList @("ui", "--no-browser", "--port", "$Port") `
    -PassThru `
    -WindowStyle Hidden
$ownedProcessIds = [Collections.Generic.HashSet[int]]::new()
[void]$ownedProcessIds.Add($process.Id)

try {
    $ready = $false
    $deadline = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $deadline) {
        Update-OwnedProcessIds $process.Id $ownedProcessIds
        if ($process.HasExited) {
            throw "DocxFix exited before the local interface became ready"
        }
        try {
            $response = Invoke-WebRequest `
                -Uri "http://127.0.0.1:$Port/api/schemes" `
                -UseBasicParsing `
                -TimeoutSec 2
            if ($response.StatusCode -eq 200) {
                $ready = $true
                break
            }
        } catch {
            Start-Sleep -Milliseconds 250
        }
    }
    if (-not $ready) {
        throw "DocxFix did not become ready within 30 seconds"
    }

    $schemes = Invoke-RestMethod `
        -Uri "http://127.0.0.1:$Port/api/schemes" `
        -Method Get `
        -TimeoutSec 5
    $publicScheme = $schemes.schemes | Where-Object { $_.id -eq "tw-public" }
    $expectedPublicPreview = -join @(
        [char]0x4E00
        [char]0x3001
        " "
        [char]0x2192
        " ("
        [char]0x4E00
        ") "
        [char]0x2192
        " "
        [char]0xFF11
        [char]0x3001
        " "
        [char]0x2192
        " ("
        [char]0xFF11
        ")"
    )
    if ($publicScheme.preview -ne $expectedPublicPreview) {
        throw "The packaged app does not contain the verified public-document preset"
    }
    $englishScheme = $schemes.schemes | Where-Object { $_.id -eq "en-legal" }
    if ($englishScheme.preview -ne "I. → A. → 1. → a. → (1) → (a)") {
        throw "The packaged app does not contain the English legal preset"
    }

    $scan = Invoke-RestMethod `
        -Uri "http://127.0.0.1:$Port/api/scan?filename=smoke.docx&scheme=auto" `
        -Method Post `
        -ContentType "application/octet-stream" `
        -InFile $fixturePath `
        -TimeoutSec 15
    $candidateIds = @(
        $scan.report.candidates |
            Where-Object { $_.selected_by_default } |
            ForEach-Object { $_.id }
    )
    $payload = @{
        token = $scan.token
        scheme = $scan.report.scheme
        candidateIds = $candidateIds
        toc = @{ enabled = $false }
        pagination = @{
            enabled = $true
            mode = "continuous"
            format = "lowerRoman"
            start = 3
        }
        tables = @{
            enabled = $true
            repeatHeaderRows = 1
            rowPolicy = "allow_split"
        }
    } | ConvertTo-Json -Depth 6 -Compress
    $fixed = Invoke-RestMethod `
        -Uri "http://127.0.0.1:$Port/api/fix" `
        -Method Post `
        -ContentType "application/json" `
        -Body $payload `
        -TimeoutSec 30
    Invoke-WebRequest `
        -Uri "http://127.0.0.1:$Port$($fixed.downloadUrl)" `
        -OutFile $download `
        -UseBasicParsing `
        -TimeoutSec 15
    if (-not $fixed.reportUrl) {
        throw "The packaged app did not return a repair-report URL"
    }
    Invoke-WebRequest `
        -Uri "http://127.0.0.1:$Port$($fixed.reportUrl)" `
        -OutFile $reportDownload `
        -UseBasicParsing `
        -TimeoutSec 15
    $repairReport = Get-Content -Raw -Encoding UTF8 -LiteralPath $reportDownload | ConvertFrom-Json
    if ($repairReport.input_path -ne "smoke.docx" -or
        $repairReport.output_path -ne "smoke-fixed.docx") {
        throw "The packaged repair report exposed an unexpected path"
    }
    if ($repairReport.applied_changes.Count -eq 0 -or
        $repairReport.summary.numbering_converted -eq 0) {
        throw "The packaged repair report did not record the applied numbering changes"
    }
    $archive = [IO.Compression.ZipFile]::OpenRead($download)
    try {
        $documentEntry = $archive.GetEntry("word/document.xml")
        $reader = [IO.StreamReader]::new($documentEntry.Open())
        try {
            $documentXml = $reader.ReadToEnd()
        } finally {
            $reader.Dispose()
        }
        if ($documentXml -notmatch 'w:pgNumType[^>]+w:fmt="lowerRoman"[^>]+w:start="3"') {
            throw "The packaged app did not apply the selected continuous page numbers"
        }
        $footerEntry = $archive.Entries |
            Where-Object { $_.FullName -like "word/footer*.xml" } |
            Select-Object -First 1
        $reader = [IO.StreamReader]::new($footerEntry.Open())
        try {
            $footerXml = $reader.ReadToEnd()
        } finally {
            $reader.Dispose()
        }
        if ($footerXml -notmatch '>\s*PAGE\s*<') {
            throw "The packaged app did not create a page-number field"
        }
    } finally {
        $archive.Dispose()
    }
    if ((Get-Sha256 $fixturePath) -ne $fixtureHash) {
        throw "The packaged app changed the source fixture"
    }

    Invoke-WebRequest `
        -Uri "http://127.0.0.1:$Port/api/shutdown" `
        -Method Post `
        -ContentType "application/json" `
        -Body "{}" `
        -UseBasicParsing `
        -TimeoutSec 5 | Out-Null
    $shutdownDeadline = (Get-Date).AddSeconds(15)
    do {
        Update-OwnedProcessIds $process.Id $ownedProcessIds
        $liveProcessIds = Get-LiveProcessIds $ownedProcessIds
        if ($liveProcessIds.Count -eq 0) {
            break
        }
        Start-Sleep -Milliseconds 250
    } while ((Get-Date) -lt $shutdownDeadline)
    if ($liveProcessIds.Count -ne 0) {
        throw "DocxFix did not stop after the close request"
    }
} finally {
    Update-OwnedProcessIds $process.Id $ownedProcessIds
    $liveProcessIds = Get-LiveProcessIds $ownedProcessIds
    if ($liveProcessIds.Count -ne 0) {
        Stop-Process -Id $liveProcessIds -Force -ErrorAction SilentlyContinue
    }
    Remove-Item -LiteralPath $download -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $reportDownload -Force -ErrorAction SilentlyContinue
}
