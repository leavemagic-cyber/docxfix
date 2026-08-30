param(
    [string]$Executable = "dist\DocxFix-windows-x64.exe",
    [Parameter(Mandatory = $true)]
    [string]$Fixture,
    [int]$Port = 8765
)

$ErrorActionPreference = "Stop"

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

$binary = (Resolve-Path -LiteralPath $Executable).Path
$fixturePath = (Resolve-Path -LiteralPath $Fixture).Path
$fixtureHash = Get-Sha256 $fixturePath
$download = Join-Path ([IO.Path]::GetTempPath()) "docxfix-smoke-$PID.docx"
$process = Start-Process `
    -FilePath $binary `
    -ArgumentList @("ui", "--no-browser", "--port", "$Port") `
    -PassThru `
    -WindowStyle Hidden

try {
    $ready = $false
    $deadline = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $deadline) {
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
    if ($publicScheme.preview -ne "一、 → (一) → １、 → (１)") {
        throw "The packaged app does not contain the verified public-document preset"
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
    Wait-Process -Id $process.Id -Timeout 10
    if (-not $process.HasExited) {
        throw "DocxFix did not stop after the close request"
    }
} finally {
    if (-not $process.HasExited) {
        Stop-Process -Id $process.Id -Force
    }
    Remove-Item -LiteralPath $download -Force -ErrorAction SilentlyContinue
}
