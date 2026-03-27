[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath,

    [string]$OutputPath,

    [string]$InlineFill = "F0F1F1",

    [string]$CodeBlockFill = "D0CECE",

    [int]$CodeBlockIndent = 420
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-DefaultOutputPath {
    param(
        [string]$SourcePath
    )

    $directory = Split-Path -Path $SourcePath -Parent
    $name = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    return Join-Path -Path $directory -ChildPath ($name + "_已修改.docx")
}

function Update-DocumentXml {
    param(
        [string]$XmlPath,
        [string]$FillColor
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $content = [System.IO.File]::ReadAllText($XmlPath, $encoding)

    $pattern = '<w:rPr>(?<before>[\s\S]*?)<w:shd\b[^>]*w:fill="' +
        [regex]::Escape($FillColor) +
        '"\s*/>(?<after>[\s\S]*?)</w:rPr>'

    $script:matchCount = 0
    $updated = [regex]::Replace(
        $content,
        $pattern,
        {
            param($match)

            $script:matchCount++
            $before = $match.Groups["before"].Value
            $after = $match.Groups["after"].Value
            $props = $before + $after

            if ($props -match '<w:b\b') {
                return "<w:rPr>$props</w:rPr>"
            }

            return "<w:rPr>$props<w:b/></w:rPr>"
        },
        [System.Text.RegularExpressions.RegexOptions]::Singleline
    )

    [System.IO.File]::WriteAllText($XmlPath, $updated, $encoding)
    return $matchCount
}

function Update-CodeBlockParagraphs {
    param(
        [string]$XmlPath,
        [string]$FillColor,
        [int]$Indent
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $content = [System.IO.File]::ReadAllText($XmlPath, $encoding)
    $pattern = '<w:pPr><w:pStyle w:val="(?:dingding_code|8)"\s*/><w:shd\b[^>]*w:fill="' +
        [regex]::Escape($FillColor) +
        '"\s*/>(?:<w:rPr>[\s\S]*?</w:rPr>)?</w:pPr>'
    $replacement = '<w:pPr><w:ind w:leftChars="100"/></w:pPr>'
    $count = ([regex]::Matches($content, $pattern, [System.Text.RegularExpressions.RegexOptions]::Singleline)).Count
    $content = [regex]::Replace($content, $pattern, $replacement, [System.Text.RegularExpressions.RegexOptions]::Singleline)
    [System.IO.File]::WriteAllText($XmlPath, $content, $encoding)
    return $count
}

function Update-TableCellParagraphAlignment {
    param(
        [string]$XmlPath
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $content = [System.IO.File]::ReadAllText($XmlPath, $encoding)
    $script:tableParagraphCount = 0

    $updated = [regex]::Replace(
        $content,
        '<w:tc\b[\s\S]*?</w:tc>',
        {
            param($cellMatch)

            return [regex]::Replace(
                $cellMatch.Value,
                '<w:p\b(?<attrs>[^>]*)>(?<inner>[\s\S]*?)</w:p>',
                {
                    param($paragraphMatch)

                    $script:tableParagraphCount++
                    $paragraph = $paragraphMatch.Value

                    if ($paragraph -match '<w:pPr>') {
                        if ($paragraph -match '<w:jc\b[^>]*/>') {
                            return [regex]::Replace($paragraph, '<w:jc\b[^>]*/>', '<w:jc w:val="left"/>', 1)
                        }

                        return $paragraph.Replace('<w:pPr>', '<w:pPr><w:jc w:val="left"/>')
                    }

                    return $paragraph -replace '^(<w:p\b[^>]*>)', '$1<w:pPr><w:jc w:val="left"/></w:pPr>'
                },
                [System.Text.RegularExpressions.RegexOptions]::Singleline
            )
        },
        [System.Text.RegularExpressions.RegexOptions]::Singleline
    )

    [System.IO.File]::WriteAllText($XmlPath, $updated, $encoding)
    return $script:tableParagraphCount
}

function Update-TableAutoFit {
    param(
        [string]$XmlPath
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $content = [System.IO.File]::ReadAllText($XmlPath, $encoding)
    $script:tableAutoFitCount = 0

    $updated = [regex]::Replace(
        $content,
        '<w:tbl\b[\s\S]*?</w:tbl>',
        {
            param($tableMatch)

            $table = $tableMatch.Value
            $script:tableAutoFitCount++

            if ($table -notmatch '<w:tblPr>') {
                return $table -replace '^(<w:tbl\b[^>]*>)', '$1<w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="autofit"/></w:tblPr>'
            }

            $tblPrRegex = [regex]::new('<w:tblPr>(?<props>[\s\S]*?)</w:tblPr>', [System.Text.RegularExpressions.RegexOptions]::Singleline)
            return $tblPrRegex.Replace(
                $table,
                {
                    param($tblPrMatch)

                    $props = $tblPrMatch.Groups["props"].Value

                    if ($props -match '<w:tblW\b[^>]*/>') {
                        $props = [regex]::Replace($props, '<w:tblW\b[^>]*/>', '<w:tblW w:w="5000" w:type="pct"/>', 1)
                    }
                    else {
                        $props = '<w:tblW w:w="5000" w:type="pct"/>' + $props
                    }

                    if ($props -match '<w:tblLayout\b[^>]*/>') {
                        $props = [regex]::Replace($props, '<w:tblLayout\b[^>]*/>', '<w:tblLayout w:type="autofit"/>', 1)
                    }
                    else {
                        $props += '<w:tblLayout w:type="autofit"/>'
                    }

                    return "<w:tblPr>$props</w:tblPr>"
                },
                1
            )
        },
        [System.Text.RegularExpressions.RegexOptions]::Singleline
    )

    [System.IO.File]::WriteAllText($XmlPath, $updated, $encoding)
    return $script:tableAutoFitCount
}

function Update-StylesXml {
    param(
        [string]$XmlPath
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $content = [System.IO.File]::ReadAllText($XmlPath, $encoding)

    $pattern = '(<w:style w:type="paragraph"[^>]*w:styleId="(?:dingding_quote|9)"[^>]*>[\s\S]*?<w:rPr>[\s\S]*?<w:color w:val=")(?<color>[0-9A-F]+)("(?:\s*/)>)'
    $updated = [regex]::Replace(
        $content,
        $pattern,
        '$1000000$3',
        [System.Text.RegularExpressions.RegexOptions]::Singleline
    )

    [System.IO.File]::WriteAllText($XmlPath, $updated, $encoding)
}

# Override the original default path helper to avoid invalid characters in output file names.
function Get-DefaultOutputPath {
    param(
        [string]$SourcePath
    )

    $directory = Split-Path -Path $SourcePath -Parent
    $name = [System.IO.Path]::GetFileNameWithoutExtension($SourcePath)
    return Join-Path -Path $directory -ChildPath ($name + "_processed.docx")
}

$resolvedInput = (Resolve-Path -LiteralPath $InputPath).Path
$resolvedOutput = if ($OutputPath) {
    [System.IO.Path]::GetFullPath($OutputPath)
} else {
    Get-DefaultOutputPath -SourcePath $resolvedInput
}

$tempRoot = Join-Path -Path ([System.IO.Path]::GetTempPath()) -ChildPath ("docx-inline-style-" + [guid]::NewGuid().ToString("N"))
$zipPath = Join-Path -Path $tempRoot -ChildPath "source.zip"
$extractPath = Join-Path -Path $tempRoot -ChildPath "unzipped"

try {
    [System.IO.Directory]::CreateDirectory($tempRoot) | Out-Null
    [System.IO.File]::Copy($resolvedInput, $zipPath, $true)
    [System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $extractPath)

    $documentXmlPath = Join-Path -Path $extractPath -ChildPath "word\document.xml"
    $stylesXmlPath = Join-Path -Path $extractPath -ChildPath "word\styles.xml"
    if (-not (Test-Path -LiteralPath $documentXmlPath)) {
        throw "Missing word\\document.xml in $resolvedInput"
    }
    if (-not (Test-Path -LiteralPath $stylesXmlPath)) {
        throw "Missing word\\styles.xml in $resolvedInput"
    }

    $replacedCount = Update-DocumentXml -XmlPath $documentXmlPath -FillColor $InlineFill
    $codeBlockCount = Update-CodeBlockParagraphs -XmlPath $documentXmlPath -FillColor $CodeBlockFill -Indent $CodeBlockIndent
    $tableCellParagraphCount = Update-TableCellParagraphAlignment -XmlPath $documentXmlPath
    $tableAutoFitCount = Update-TableAutoFit -XmlPath $documentXmlPath
    Update-StylesXml -XmlPath $stylesXmlPath

    if (Test-Path -LiteralPath $resolvedOutput) {
        [System.IO.File]::Delete($resolvedOutput)
    }

    [System.IO.Compression.ZipFile]::CreateFromDirectory(
        $extractPath,
        $resolvedOutput,
        [System.IO.Compression.CompressionLevel]::Optimal,
        $false
    )

    Write-Output ("OutputPath=" + $resolvedOutput)
    Write-Output ("ReplacedCount=" + $replacedCount)
    Write-Output ("CodeBlockCount=" + $codeBlockCount)
    Write-Output ("TableCellParagraphCount=" + $tableCellParagraphCount)
    Write-Output ("TableAutoFitCount=" + $tableAutoFitCount)
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        [System.IO.Directory]::Delete($tempRoot, $true)
    }
}
