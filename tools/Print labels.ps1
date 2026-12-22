# Prints label PNGs on the Brother PT-D600 at exact size (180 dpi, 24mm tape).
# Right-click > Run with PowerShell. Press Enter at the prompt to print 1 test label.
param([string]$Pick, [switch]$ListOnly)
$ErrorActionPreference = 'Stop'

function Select-Labels($rows, [string]$text) {
    $t = $text.Trim()
    if ($t -eq '') { return @($rows | Select-Object -First 1) }
    if ($t -eq 'all') { return @($rows) }
    if ($t -match '^#(\d+)(?:-(\d+))?$') {
        $a = [int]$Matches[1]; $b = $a
        if ($Matches[2]) { $b = [int]$Matches[2] }
        return @($rows | Where-Object { [int]$_.No -ge $a -and [int]$_.No -le $b })
    }
    return @($rows | Where-Object { $_.Serial -eq $t })
}

try {
    $dir = Join-Path $PSScriptRoot 'All labels'
    $rows = @(Import-Csv -LiteralPath (Join-Path $dir 'index.csv') -Encoding UTF8)
    Write-Host "$($rows.Count) labels available."
    if (-not $PSBoundParameters.ContainsKey('Pick')) {
        Write-Host '  Enter      print 1 test label (the first one)'
        Write-Host '  a serial   print that item'
        Write-Host '  #2-20      print labels numbered 2 to 20'
        Write-Host '  all        print everything'
        $Pick = Read-Host 'What to print'
    }
    $sel = @(Select-Labels $rows $Pick)
    if ($sel.Count -eq 0) { throw "Nothing matches '$Pick'." }
    Write-Host "Selected $($sel.Count) label(s), first: $($sel[0].Serial)"
    if ($ListOnly) { return }

    Add-Type -AssemblyName System.Drawing
    $names = @([System.Drawing.Printing.PrinterSettings]::InstalledPrinters)
    $printer = $names | Where-Object { $_ -like '*PT-D600*' } | Select-Object -First 1
    if (-not $printer) {
        throw "No PT-D600 printer found. Installed printers: $($names -join ', ')"
    }
    Write-Host "Printer: $printer"
    if ($sel.Count -gt 1) {
        if ((Read-Host "Print $($sel.Count) labels? Type YES") -cne 'YES') { throw 'Cancelled.' }
    }

    $script:files = @($sel | ForEach-Object { Join-Path $dir $_.File })
    $script:i = 0
    $doc = New-Object System.Drawing.Printing.PrintDocument
    $doc.PrinterSettings.PrinterName = $printer
    $doc.DocumentName = 'Item labels'
    $doc.PrintController = New-Object System.Drawing.Printing.StandardPrintController

    # Each label is its own page, as long as its image needs. Sizes are 1/100 inch.
    $doc.add_QueryPageSettings({
        param($s, $e)
        $img = [System.Drawing.Image]::FromFile($script:files[$script:i])
        $len = [int][math]::Ceiling($img.Width / 180 * 100) + 16
        $img.Dispose()
        $e.PageSettings.PaperSize = New-Object System.Drawing.Printing.PaperSize('Label', 94, $len)
        $e.PageSettings.Landscape = $true
        $e.PageSettings.Margins = New-Object System.Drawing.Printing.Margins(0, 0, 0, 0)
    })
    $doc.add_PrintPage({
        param($s, $e)
        $img = [System.Drawing.Image]::FromFile($script:files[$script:i])
        $g = $e.Graphics
        $g.PageUnit = [System.Drawing.GraphicsUnit]::Pixel
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::NearestNeighbor
        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Half
        $w = [int]($img.Width * $g.DpiX / 180); $h = [int]($img.Height * $g.DpiY / 180)
        $g.DrawImage($img, (New-Object System.Drawing.Rectangle(0, 0, $w, $h)))
        $img.Dispose()
        $script:i++
        $e.HasMorePages = $script:i -lt $script:files.Count
    })
    $doc.Print()
    Write-Host "Sent $($script:i) label(s) to the printer."
}
catch { Write-Host "ERROR: $($_.Exception.Message)" -ForegroundColor Red }
finally { if (-not $ListOnly) { Read-Host 'Press Enter to close' | Out-Null } }
