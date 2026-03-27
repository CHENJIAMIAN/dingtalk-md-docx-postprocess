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

$script:progressActivity = "Processing DOCX"
$script:progressStart = Get-Date
$script:totalStages = 8

function Write-StageProgress {
    param(
        [int]$Stage,
        [string]$Status
    )

    $percentComplete = [math]::Floor(($Stage / $script:totalStages) * 100)
    $elapsed = ((Get-Date) - $script:progressStart).TotalSeconds
    $message = "Stage $Stage/$($script:totalStages): $Status (elapsed: {0:N1}s)" -f $elapsed

    Write-Output $message
    Write-Progress -Activity $script:progressActivity -Status $Status -PercentComplete $percentComplete
}

function Complete-StageProgress {
    $elapsed = ((Get-Date) - $script:progressStart).TotalSeconds
    Write-Output ("Completed in {0:N1}s" -f $elapsed)
    Write-Progress -Activity $script:progressActivity -Completed
}

function Write-SubStageProgress {
    param(
        [string]$Stage,
        [string]$Status
    )

    $elapsed = ((Get-Date) - $script:progressStart).TotalSeconds
    Write-Output ("Stage {0}: {1} (elapsed: {2:N1}s)" -f $Stage, $Status, $elapsed)
}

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
        [System.Xml.XmlDocument]$Document,
        [System.Xml.XmlNamespaceManager]$NamespaceManager,
        [string]$FillColor
    )

    $runPropertyNodes = @($Document.SelectNodes("//w:rPr[w:shd[@w:fill='$FillColor']]", $NamespaceManager))
    foreach ($runPropertyNode in $runPropertyNodes) {
        $shadingNodes = @($runPropertyNode.SelectNodes("./w:shd[@w:fill='$FillColor']", $NamespaceManager))
        foreach ($shadingNode in $shadingNodes) {
            [void]$runPropertyNode.RemoveChild($shadingNode)
        }

        $boldNode = $runPropertyNode.SelectSingleNode("./w:b", $NamespaceManager)
        if (-not $boldNode) {
            $boldNode = $Document.CreateElement("w", "b", $NamespaceManager.LookupNamespace("w"))
            [void]$runPropertyNode.AppendChild($boldNode)
        }
    }

    return $runPropertyNodes.Count
}

function Update-CodeBlockParagraphs {
    param(
        [System.Xml.XmlDocument]$Document,
        [System.Xml.XmlNamespaceManager]$NamespaceManager,
        [string]$FillColor,
        [int]$Indent
    )

    $paragraphPropertyNodes = @(
        $Document.SelectNodes(
            "//w:pPr[(w:pStyle[@w:val='dingding_code'] or w:pStyle[@w:val='8']) and w:shd[@w:fill='$FillColor']]",
            $NamespaceManager
        )
    )

    foreach ($paragraphPropertyNode in $paragraphPropertyNodes) {
        while ($paragraphPropertyNode.HasChildNodes) {
            [void]$paragraphPropertyNode.RemoveChild($paragraphPropertyNode.FirstChild)
        }

        $indentNode = $Document.CreateElement("w", "ind", $NamespaceManager.LookupNamespace("w"))
        [void]$indentNode.SetAttribute("leftChars", $NamespaceManager.LookupNamespace("w"), "100")
        [void]$paragraphPropertyNode.AppendChild($indentNode)
    }

    return $paragraphPropertyNodes.Count
}

function Update-TableFormatting {
    param(
        [string]$XmlPath
    )

    $encoding = [System.Text.UTF8Encoding]::new($false)
    $content = [System.IO.File]::ReadAllText($XmlPath, $encoding)
    $document = New-Object System.Xml.XmlDocument
    $document.PreserveWhitespace = $true
    $document.LoadXml($content)

    $namespaceManager = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $namespaceManager.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")

    $tableNodes = @($document.SelectNodes("//w:tbl", $namespaceManager))
    $tableAutoFitCount = $tableNodes.Count
    $tableParagraphCount = 0

    for ($index = 0; $index -lt $tableNodes.Count; $index++) {
        $tableNode = $tableNodes[$index]
        Write-Output ("Table progress: {0}/{1}" -f ($index + 1), $tableNodes.Count)

        $tblPrNode = $tableNode.SelectSingleNode("./w:tblPr", $namespaceManager)
        if (-not $tblPrNode) {
            $tblPrNode = $document.CreateElement("w", "tblPr", $namespaceManager.LookupNamespace("w"))
            if ($tableNode.FirstChild) {
                [void]$tableNode.InsertBefore($tblPrNode, $tableNode.FirstChild)
            }
            else {
                [void]$tableNode.AppendChild($tblPrNode)
            }
        }

        $tblWNode = $tblPrNode.SelectSingleNode("./w:tblW", $namespaceManager)
        if (-not $tblWNode) {
            $tblWNode = $document.CreateElement("w", "tblW", $namespaceManager.LookupNamespace("w"))
            [void]$tblPrNode.PrependChild($tblWNode)
        }
        [void]$tblWNode.SetAttribute("w", $namespaceManager.LookupNamespace("w"), "5000")
        [void]$tblWNode.SetAttribute("type", $namespaceManager.LookupNamespace("w"), "pct")

        $tblLayoutNode = $tblPrNode.SelectSingleNode("./w:tblLayout", $namespaceManager)
        if (-not $tblLayoutNode) {
            $tblLayoutNode = $document.CreateElement("w", "tblLayout", $namespaceManager.LookupNamespace("w"))
            [void]$tblPrNode.AppendChild($tblLayoutNode)
        }
        [void]$tblLayoutNode.SetAttribute("type", $namespaceManager.LookupNamespace("w"), "autofit")

        $paragraphNodes = @($tableNode.SelectNodes(".//w:tc//w:p", $namespaceManager))
        foreach ($paragraphNode in $paragraphNodes) {
            $tableParagraphCount++

            $pPrNode = $paragraphNode.SelectSingleNode("./w:pPr", $namespaceManager)
            if (-not $pPrNode) {
                $pPrNode = $document.CreateElement("w", "pPr", $namespaceManager.LookupNamespace("w"))
                if ($paragraphNode.FirstChild) {
                    [void]$paragraphNode.InsertBefore($pPrNode, $paragraphNode.FirstChild)
                }
                else {
                    [void]$paragraphNode.AppendChild($pPrNode)
                }
            }

            $jcNode = $pPrNode.SelectSingleNode("./w:jc", $namespaceManager)
            if (-not $jcNode) {
                $jcNode = $document.CreateElement("w", "jc", $namespaceManager.LookupNamespace("w"))
                if ($pPrNode.FirstChild) {
                    [void]$pPrNode.InsertBefore($jcNode, $pPrNode.FirstChild)
                }
                else {
                    [void]$pPrNode.AppendChild($jcNode)
                }
            }

            [void]$jcNode.SetAttribute("val", $namespaceManager.LookupNamespace("w"), "left")
        }
    }

    [System.IO.File]::WriteAllText($XmlPath, $document.OuterXml, $encoding)

    return @{
        TableAutoFitCount = $tableAutoFitCount
        TableParagraphCount = $tableParagraphCount
    }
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
    Write-StageProgress -Stage 1 -Status "Resolving input and output paths"
    [System.IO.Directory]::CreateDirectory($tempRoot) | Out-Null

    Write-StageProgress -Stage 2 -Status "Copying source DOCX to temporary workspace"
    [System.IO.File]::Copy($resolvedInput, $zipPath, $true)

    Write-StageProgress -Stage 3 -Status "Extracting DOCX archive"
    [System.IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $extractPath)

    Write-StageProgress -Stage 4 -Status "Locating Word XML parts"
    $documentXmlPath = Join-Path -Path $extractPath -ChildPath "word\document.xml"
    $stylesXmlPath = Join-Path -Path $extractPath -ChildPath "word\styles.xml"
    if (-not (Test-Path -LiteralPath $documentXmlPath)) {
        throw "Missing word\\document.xml in $resolvedInput"
    }
    if (-not (Test-Path -LiteralPath $stylesXmlPath)) {
        throw "Missing word\\styles.xml in $resolvedInput"
    }

    $documentXml = New-Object System.Xml.XmlDocument
    $documentXml.PreserveWhitespace = $true
    $documentXml.Load($documentXmlPath)
    $documentNamespaceManager = New-Object System.Xml.XmlNamespaceManager($documentXml.NameTable)
    $documentNamespaceManager.AddNamespace("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main")

    Write-StageProgress -Stage 5 -Status "Updating document.xml content"
    Write-SubStageProgress -Stage "5.1" -Status "Updating inline styles"
    $replacedCount = Update-DocumentXml -Document $documentXml -NamespaceManager $documentNamespaceManager -FillColor $InlineFill
    Write-SubStageProgress -Stage "5.2" -Status "Updating code block paragraphs"
    $codeBlockCount = Update-CodeBlockParagraphs -Document $documentXml -NamespaceManager $documentNamespaceManager -FillColor $CodeBlockFill -Indent $CodeBlockIndent
    Write-SubStageProgress -Stage "5.3" -Status "Updating table formatting"
    $documentXml.Save($documentXmlPath)
    $tableFormattingOutput = @(Update-TableFormatting -XmlPath $documentXmlPath)
    if ($tableFormattingOutput.Count -gt 1) {
        $tableFormattingOutput[0..($tableFormattingOutput.Count - 2)] | ForEach-Object { Write-Output $_ }
    }
    $tableFormattingResult = $tableFormattingOutput[-1]
    $tableCellParagraphCount = $tableFormattingResult.TableParagraphCount
    $tableAutoFitCount = $tableFormattingResult.TableAutoFitCount

    Write-StageProgress -Stage 6 -Status "Updating styles.xml content"
    Update-StylesXml -XmlPath $stylesXmlPath

    Write-StageProgress -Stage 7 -Status "Preparing output file"
    if (Test-Path -LiteralPath $resolvedOutput) {
        [System.IO.File]::Delete($resolvedOutput)
    }

    Write-StageProgress -Stage 8 -Status "Repacking DOCX"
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
    Complete-StageProgress
}
finally {
    if (Test-Path -LiteralPath $tempRoot) {
        [System.IO.Directory]::Delete($tempRoot, $true)
    }
}
