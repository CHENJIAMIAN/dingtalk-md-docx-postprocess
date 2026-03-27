$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Path $PSScriptRoot -Parent
$scriptPath = Join-Path $repoRoot "fix-docx-inline-style.ps1"
$sourceDocx = Get-ChildItem -LiteralPath $repoRoot -Filter *.docx | Select-Object -First 1 -ExpandProperty FullName

if (-not $sourceDocx) {
    throw "Missing test fixture: no .docx file found in $repoRoot"
}

$tempRoot = Join-Path $env:TEMP ("table-progress-output-test-" + [guid]::NewGuid().ToString("N"))
$outputDocx = Join-Path $tempRoot "output.docx"

try {
    [System.IO.Directory]::CreateDirectory($tempRoot) | Out-Null

    $output = & powershell -NoProfile -ExecutionPolicy Bypass -File $scriptPath -InputPath $sourceDocx -OutputPath $outputDocx 2>&1 | Out-String

    if ($output -notmatch 'Table progress: 1/\d+') {
        throw "Expected per-table progress output"
    }

    Write-Output "PASS"
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}
