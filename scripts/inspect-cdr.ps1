[CmdletBinding()]
param(
    [Parameter(Mandatory, Position = 0)]
    [string]$Path,
    [ValidateRange(1, 2147483647)]
    [int]$Page = 1,
    [AllowEmptyString()]
    [string[]]$Label = @(),
    [string]$ScratchDirectory = [IO.Path]::GetTempPath()
)

$ErrorActionPreference = 'Stop'
$source = Get-Item -LiteralPath $Path -ErrorAction Stop
if ($source -isnot [IO.FileInfo] -or $source.Extension -ine '.cdr') {
    throw 'Specify a saved .cdr file.'
}
$scratch = Get-Item -LiteralPath $ScratchDirectory -ErrorAction Stop
if ($scratch -isnot [IO.DirectoryInfo]) {
    throw 'ScratchDirectory must be an existing directory.'
}

# Open a private disk copy even if the source is open and has unsaved edits.
$copyPath = Join-Path $scratch.FullName ('inspect-' + [guid]::NewGuid().ToString('N') + '.cdr')
$copied = $false
$app = $null
$doc = $null
$previous = $null
$originalCount = $null
$alreadyRunning = @(Get-Process -Name CorelDRW -ErrorAction SilentlyContinue).Count -gt 0
try {
    [IO.File]::Copy($source.FullName, $copyPath, $false)
    $copied = $true
    $hash = (Get-FileHash -Algorithm SHA256 -LiteralPath $copyPath).Hash
    $app = New-Object -ComObject CorelDRAW.Application.25
    $originalCount = $app.Documents.Count
    if ($originalCount -gt 0) { $previous = $app.ActiveDocument }
    $doc = $app.OpenDocument($copyPath)
    $pageCount = $doc.Pages.Count
    if ($Page -gt $pageCount) { throw "Requested page $Page, but the document contains $pageCount page(s)." }
    $doc.Unit = 3  # cdrMillimeter (private copy only).
    $drawingPage = $doc.Pages.Item($Page)
    $layers = @(foreach ($layer in $drawingPage.Layers) {
        [ordered]@{
            name = $layer.Name
            visible = [bool]$layer.Visible
            printable = [bool]$layer.Printable
            top_level_objects = [int]$layer.Shapes.Count
        }
    })
    $shapes = $drawingPage.Shapes
    $texts = $shapes.FindShapes('', 6, $true, '')   # cdrTextShape, recursively.
    $curves = $shapes.FindShapes('', 3, $true, '')  # cdrCurveShape only.
    $bitmaps = $shapes.FindShapes('', 5, $true, '') # cdrBitmapShape.
    $matchesByText = [Collections.Generic.Dictionary[string,int]]::new([StringComparer]::Ordinal)
    foreach ($requested in $Label) { $matchesByText[$requested] = 0 }
    if ($matchesByText.Count -gt 0) {
        foreach ($textShape in $texts) {
            $value = [string]$textShape.Text.Story.Text
            if ($matchesByText.ContainsKey($value)) { $matchesByText[$value]++ }
        }
    }
    $result = [ordered]@{
        source = $source.FullName
        inspected = 'saved disk copy'
        sha256 = $hash
        page_count = [int]$pageCount
        page = $Page
        width_mm = [double]$drawingPage.SizeWidth
        height_mm = [double]$drawingPage.SizeHeight
        layers = $layers
        top_level_objects = [int]$shapes.Count
        text_objects = [int]$texts.Count
        curve_objects = [int]$curves.Count
        bitmap_objects = [int]$bitmaps.Count
        label_matches = @(foreach ($requested in $Label) {
            [ordered]@{text = $requested; objects = $matchesByText[$requested]}
        })
    }
} finally {
    try {
        if ($null -ne $doc) {
            # Preserve a different document that the user selected while the script ran.
            $active = $app.ActiveDocument
            $restore = $null -ne $active -and $active.FullFileName -eq $copyPath
            $doc.Dirty = $false
            $doc.Close()
            if ($restore -and $null -ne $previous) { $previous.Activate() }
        }
        if ($null -ne $app -and $originalCount -eq 0 -and !$alreadyRunning -and $app.Documents.Count -eq 0) {
            $app.Quit()
        }
    } finally {
        if ($copied) {
            # File.Copy may have carried the source's read-only attribute.
            $copyItem = Get-Item -LiteralPath $copyPath -Force
            if ($copyItem.IsReadOnly) { $copyItem.IsReadOnly = $false }
            Remove-Item -LiteralPath $copyPath -Force
        }
    }
}
$result | ConvertTo-Json -Depth 6
