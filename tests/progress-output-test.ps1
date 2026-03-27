$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Path $PSScriptRoot -Parent
$scriptPath = Join-Path $repoRoot "fix-docx-inline-style.ps1"
$sourceDocx = Get-ChildItem -LiteralPath $repoRoot -Filter *.docx | Select-Object -First 1 -ExpandProperty FullName

if (-not $sourceDocx) {
    throw "Missing test fixture: no .docx file found in $repoRoot"
}

$tempRoot = Join-Path $env:TEMP ("progress-output-test-" + [guid]::NewGuid().ToString("N"))
$outputDocx = Join-Path $tempRoot "output.docx"

try {
    [System.IO.Directory]::CreateDirectory($tempRoot) | Out-Null

    $output = & powershell -NoProfile -ExecutionPolicy Bypass -File $scriptPath -InputPath $sourceDocx -OutputPath $outputDocx 2>&1 | Out-String

    if ($output -notmatch 'Stage 1/\d+: Resolving input') {
        throw "Expected progress output for resolving input"
    }

    if ($output -notmatch 'Stage 5\.1: Updating inline styles') {
        throw "Expected sub-stage output for inline styles"
    }

    if ($output -notmatch 'Stage 5\.2: Updating code block paragraphs') {
        throw "Expected sub-stage output for code block paragraphs"
    }

    if ($output -notmatch 'Stage 5\.3: Updating table formatting') {
        throw "Expected sub-stage output for table formatting"
    }

    if ($output -notmatch 'Stage \d+/\d+: Repacking DOCX') {
        throw "Expected progress output for repacking DOCX"
    }

    if ($output -notmatch 'Completed in ') {
        throw "Expected final elapsed-time output"
    }

    Write-Output "PASS"
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}
