# Inserts the ink from one Xournal++ page into the page open in desktop OneNote.
# Run with Windows PowerShell (built into Windows); nothing to install.
# Typed text, images, LaTeX, shape fills and backgrounds are not converted.
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [int]$Page = 1
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationCore, WindowsBase

# Read the .xopp file (gzipped XML)
$full = (Resolve-Path -LiteralPath $Path).ProviderPath
$file = [IO.File]::OpenRead($full)
try {
    $gzip = [IO.Compression.GZipStream]::new($file, [IO.Compression.CompressionMode]::Decompress)
    $doc = [Xml.XmlDocument]::new()
    $doc.Load($gzip)
} finally { $file.Dispose() }

$pages = @($doc.DocumentElement.SelectNodes('page'))
if ($Page -lt 1 -or $Page -gt $pages.Count) { throw "The file has $($pages.Count) page(s)." }

$inv = [Globalization.CultureInfo]::InvariantCulture
$toDip = 96 / 72    # Xournal++ points -> Windows ink units
$topMargin = 80     # points, so the ink clears the OneNote title
$xml = [Text.StringBuilder]::new()
$count = 0

foreach ($el in $pages[$Page - 1].SelectNodes('layer/stroke')) {
    $n = @($el.InnerText.Trim() -split '\s+' | ForEach-Object { [double]::Parse($_, $inv) })
    if ($n.Count -lt 2) { continue }

    $points = [System.Windows.Input.StylusPointCollection]::new()
    for ($i = 0; $i + 1 -lt $n.Count; $i += 2) {
        $points.Add([System.Windows.Input.StylusPoint]::new($n[$i] * $toDip, $n[$i + 1] * $toDip))
    }

    # Width: nominal value, then optional pressure widths (averaged here)
    $widths = @($el.GetAttribute('width').Trim() -split '\s+' | ForEach-Object { [double]::Parse($_, $inv) })
    if ($widths.Count -gt 1) { $widths = $widths[1..($widths.Count - 1)] }
    $size = ($widths | Measure-Object -Average).Average * $toDip

    $tool = $el.GetAttribute('tool')
    $color = $el.GetAttribute('color')
    if ($color.StartsWith('#')) { $color = $color.Substring(0, 7) }
    if ($tool -eq 'eraser') { $color = 'white' }    # whiteout eraser

    $stroke = [System.Windows.Ink.Stroke]::new($points)
    $look = $stroke.DrawingAttributes
    $look.Color = [System.Windows.Media.ColorConverter]::ConvertFromString($color)
    $look.Width = $size
    $look.Height = $size
    $look.IgnorePressure = $true
    $look.FitToCurve = $false
    if ($tool -eq 'highlighter') {
        $look.IsHighlighter = $true
        $look.StylusTip = [System.Windows.Ink.StylusTip]::Rectangle
    }

    # Save the stroke as ISF, the ink format OneNote stores
    $set = [System.Windows.Ink.StrokeCollection]::new()
    $set.Add($stroke)
    $ms = [IO.MemoryStream]::new()
    $set.Save($ms)
    $data = [Convert]::ToBase64String($ms.ToArray())

    $box = $stroke.GetBounds()
    $x = 36 + $box.X / $toDip
    $y = $topMargin + $box.Y / $toDip
    $w = $box.Width / $toDip
    $h = $box.Height / $toDip
    [void]$xml.Append("<one:InkDrawing><one:Position x=`"$x`" y=`"$y`" z=`"$count`"/>" +
        "<one:Size width=`"$w`" height=`"$h`"/><one:Data>$data</one:Data></one:InkDrawing>")
    $count++
}

if ($count -eq 0) { throw "No ink found on page $Page." }

$oneNote = New-Object -ComObject OneNote.Application
[string]$tree = ''
$oneNote.GetHierarchy('', 4, [ref]$tree)    # 4 = list everything down to pages
$open = ([xml]$tree).SelectSingleNode("//*[local-name()='Page' and @isCurrentlyViewed='true']")
if ($null -eq $open) {
    $total = ([xml]$tree).SelectNodes("//*[local-name()='Page']").Count
    throw "OneNote reported $total pages, but none marked as open."
}
$id = $open.GetAttribute('ID')
Write-Host "Adding ink to: $($open.GetAttribute('name'))"
$update = "<one:Page xmlns:one=`"http://schemas.microsoft.com/office/onenote/2013/onenote`" ID=`"$id`">$xml</one:Page>"
$oneNote.UpdatePageContent($update)
Write-Host "Inserted $count strokes into the open OneNote page."
