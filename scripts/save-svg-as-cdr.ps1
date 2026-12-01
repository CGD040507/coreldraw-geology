[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SvgPath,
    [Parameter(Mandatory)][string]$CdrPath,
    [Parameter(Mandatory)][double]$ContentLeftMm,
    [Parameter(Mandatory)][double]$ContentTopMm
)

$ErrorActionPreference = 'Stop'
$source = Get-Item -LiteralPath $SvgPath
$target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CdrPath)
if ($source -isnot [IO.FileInfo] -or $source.Extension -ine '.svg' -or [IO.Path]::GetExtension($target) -ine '.cdr') {
    throw 'Specify an SVG input file and a new .cdr output path.'
}
if (Test-Path -LiteralPath $target) { throw "Output already exists: $target" }
$outDir = Get-Item -LiteralPath ([IO.Path]::GetDirectoryName($target))
if ($outDir -isnot [IO.DirectoryInfo]) { throw 'Output directory must exist.' }

function Read-Millimeters([string]$value) {
    if ($value -cnotmatch '^\s*(?<n>(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?)mm\s*$') {
        throw "Specify both root width and height in millimeters. Found '$value'."
    }
    $length = [double]::Parse($Matches['n'], [Globalization.CultureInfo]::InvariantCulture)
    if ($length -le 0 -or [double]::IsInfinity($length)) { throw 'SVG dimensions must be positive and finite.' }
    return $length
}

$id = [guid]::NewGuid().ToString('N')
# A sibling copy preserves all relative image and stylesheet URLs.
$svgCopy = Join-Path $source.DirectoryName ("corel-import-$id.svg")
$staged = Join-Path $outDir.FullName ("corel-proof-$id.cdr")
$copied = $false
$app = $null
$doc = $null
$previous = $null
$initialCount = $null
$alreadyRunning = @(Get-Process CorelDRW -ErrorAction SilentlyContinue).Count -gt 0
$result = $null
try {
    $settings = [Xml.XmlReaderSettings]::new()
    # CorelDRAW exports a standard SVG 1.1 DOCTYPE. Drop it without resolving it.
    $settings.DtdProcessing = [Xml.DtdProcessing]::Ignore
    $settings.XmlResolver = $null
    $inputStream = [IO.File]::OpenRead($source.FullName)
    try {
        $reader = [Xml.XmlReader]::Create($inputStream, $settings)
        try {
            $xml = [Xml.XmlDocument]::new()
            $xml.XmlResolver = $null
            $xml.PreserveWhitespace = $true
            $xml.Load($reader)
        } finally { $reader.Dispose() }
    } finally { $inputStream.Dispose() }
    $root = $xml.DocumentElement
    if ($root.LocalName -cne 'svg' -or $root.NamespaceURI -cne 'http://www.w3.org/2000/svg') {
        throw 'Expected a namespaced SVG document.'
    }
    $width = Read-Millimeters $root.GetAttribute('width')
    $height = Read-Millimeters $root.GetAttribute('height')
    if (!($ContentLeftMm -ge 0 -and $ContentLeftMm -lt $width -and $ContentTopMm -ge 0 -and $ContentTopMm -lt $height)) {
        throw 'Specify finite left and top margins inside the page, measured from a known content anchor.'
    }
    # Pass only the parsed document to CorelDRAW; the source stays read-only.
    $copyStream = [IO.File]::Open($svgCopy, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
    $copied = $true
    try { $xml.Save($copyStream) } finally { $copyStream.Dispose() }
    $app = New-Object -ComObject CorelDRAW.Application.25
    $initialCount = $app.Documents.Count
    if ($initialCount -gt 0) { $previous = $app.ActiveDocument }
    $doc = $app.OpenDocument($svgCopy)
    $doc.Unit = 3  # cdrMillimeter
    $page = $doc.ActivePage
    $page.SetSize($width, $height)
    $art = $page.Shapes.All()
    if ($art.Count -eq 0) { throw 'CorelDRAW imported an empty page.' }
    $art.Move($page.LeftX + $ContentLeftMm - $art.LeftX, $page.TopY - $ContentTopMm - $art.TopY)
    $options = $app.CreateStructSaveAsOptions()
    $options.Filter = 1795  # cdrCDR
    $options.Overwrite = $false
    $doc.SaveAs($staged, $options)
    $doc.Close()
    $doc = $null
    $doc = $app.OpenDocument($staged)
    $doc.Unit = 3
    $page = $doc.ActivePage
    $art = $page.Shapes.All()
    $left = $art.LeftX - $page.LeftX
    $top = $page.TopY - $art.TopY
    $sizeOk = [Math]::Abs($page.SizeWidth - $width) -le 0.01 -and [Math]::Abs($page.SizeHeight - $height) -le 0.01
    $marginsOk = [Math]::Abs($left - $ContentLeftMm) -le 0.01 -and [Math]::Abs($top - $ContentTopMm) -le 0.01
    if ($doc.Pages.Count -ne 1 -or $art.Count -eq 0 -or !$sizeOk -or !$marginsOk) {
        throw 'Reopened CDR failed the page, size, or content margin check (0.01 mm tolerance).'
    }
    $result = [ordered]@{cdr = $target; pages = 1; width_mm = $page.SizeWidth; height_mm = $page.SizeHeight; content_left_mm = $left; content_top_mm = $top}
} finally {
    $sessionClean = $false
    try {
        if ($null -ne $doc) {
            $active = $app.ActiveDocument
            $restore = $null -ne $active -and $active.FullFileName -in @($svgCopy, $staged)
            $doc.Dirty = $false
            $doc.Close()
            if ($restore -and $null -ne $previous) { $previous.Activate() }
        }
        if ($null -ne $app -and $initialCount -eq 0 -and !$alreadyRunning -and $app.Documents.Count -eq 0) { $app.Quit() }
        $sessionClean = $true
    } finally {
        try {
            if ($copied) { Remove-Item -LiteralPath $svgCopy -Force }
            if ($sessionClean -and $null -ne $result) {
                # Same-directory rename fails if another writer published this name.
                [IO.File]::Move($staged, $target)
            }
        } finally {
            if (Test-Path -LiteralPath $staged) { Remove-Item -LiteralPath $staged -Force }
        }
    }
}
$result | ConvertTo-Json
