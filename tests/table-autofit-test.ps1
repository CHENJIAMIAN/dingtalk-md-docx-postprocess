$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$repoRoot = Split-Path -Path $PSScriptRoot -Parent
$sourceDocx = Get-ChildItem -LiteralPath $repoRoot -Filter *.docx | Select-Object -First 1 -ExpandProperty FullName
$scriptPath = Join-Path $repoRoot "fix-docx-inline-style.ps1"

if (-not $sourceDocx) {
    throw "Missing test fixture: no .docx file found in $repoRoot"
}

$tempRoot = Join-Path $env:TEMP ("table-autofit-test-" + [guid]::NewGuid().ToString("N"))
$inputDocx = Join-Path $tempRoot "input.docx"
$outputDocx = Join-Path $tempRoot "output.docx"
$zipPath = Join-Path $tempRoot "input.zip"
$extractPath = Join-Path $tempRoot "unzipped"

try {
    [System.IO.Directory]::CreateDirectory($tempRoot) | Out-Null
    Copy-Item -LiteralPath $sourceDocx -Destination $inputDocx
    Copy-Item -LiteralPath $inputDocx -Destination $zipPath
    [System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $extractPath)

    $documentXmlPath = Join-Path $extractPath "word\document.xml"
    $documentXml = [System.IO.File]::ReadAllText($documentXmlPath)
    $documentXml = [regex]::Replace($documentXml, '<w:tblW\b[^>]*/>', '<w:tblW w:w="8640" w:type="dxa"/>', 1)
    $documentXml = [regex]::Replace($documentXml, '<w:tblLayout\b[^>]*/>', '<w:tblLayout w:type="fixed"/>', 1)
    [System.IO.File]::WriteAllText($documentXmlPath, $documentXml)

    if (Test-Path -LiteralPath $inputDocx) {
        Remove-Item -LiteralPath $inputDocx -Force
    }

    [System.IO.Compression.ZipFile]::CreateFromDirectory(
        $extractPath,
        $inputDocx,
        [System.IO.Compression.CompressionLevel]::Optimal,
        $false
    )

    & powershell -NoProfile -ExecutionPolicy Bypass -File $scriptPath -InputPath $inputDocx -OutputPath $outputDocx | Out-Null

    $outputZipPath = Join-Path $tempRoot "output.zip"
    $outputExtractPath = Join-Path $tempRoot "output-unzipped"
    Copy-Item -LiteralPath $outputDocx -Destination $outputZipPath
    [System.IO.Compression.ZipFile]::ExtractToDirectory($outputZipPath, $outputExtractPath)

    $updatedDocumentXml = [System.IO.File]::ReadAllText((Join-Path $outputExtractPath "word\document.xml"))
    $tables = [regex]::Matches($updatedDocumentXml, '<w:tbl\b[\s\S]*?</w:tbl>')
    if ($tables.Count -lt 1) {
        throw "Expected at least one table in output document"
    }

    $firstTable = $tables[0].Value
    if ($firstTable -notmatch '<w:tblW w:w="5000" w:type="pct"\s*/>') {
        throw "Expected first table width to be set to 100% of the window"
    }

    if ($firstTable -notmatch '<w:tblLayout w:type="autofit"\s*/>') {
        throw "Expected first table layout to be autofit"
    }

    Write-Output "PASS"
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        Remove-Item -LiteralPath $tempRoot -Recurse -Force
    }
}
