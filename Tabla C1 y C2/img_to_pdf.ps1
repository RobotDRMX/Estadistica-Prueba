param()

Add-Type -AssemblyName System.Drawing

$screenshotsDir = Get-ChildItem "C:\Users\angel\OneDrive" -Directory | Where-Object { $_.Name -like "Im*genes" } | Select-Object -First 1 -ExpandProperty FullName
$screenshotsDir = Join-Path $screenshotsDir "Screenshots"

$items = @(
    @{ Img = (Join-Path $screenshotsDir "Captura de pantalla 2026-09-27 165121.png"); Name = "Tabla C.5" },
    @{ Img = (Join-Path $screenshotsDir "Captura de pantalla 2026-09-27 165043.png"); Name = "Tabla C.6" },
    @{ Img = (Join-Path $screenshotsDir "Captura de pantalla 2026-09-27 150811.png"); Name = "Tabla C.7" }
)

$outRoot = "C:\xampp\htdocs\Estadistica\Tabla C1 y C2"

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

foreach ($item in $items) {
    $imgPath = $item.Img
    $name = $item.Name
    $pdfPath = Join-Path $outRoot ($name + ".pdf")

    $img = [System.Drawing.Image]::FromFile($imgPath)
    $pxW = $img.Width
    $pxH = $img.Height
    $img.Dispose()

    # convert px (96 dpi) to points (72 dpi)
    $ptW = $pxW * 72.0 / 96.0
    $ptH = $pxH * 72.0 / 96.0

    $pres = $ppt.Presentations.Add()
    $pres.PageSetup.SlideWidth = $ptW
    $pres.PageSetup.SlideHeight = $ptH

    $slide = $pres.Slides.Add(1, 12) # ppLayoutBlank = 12
    $null = $slide.Shapes.AddPicture($imgPath, [Microsoft.Office.Core.MsoTriState]::msoFalse, [Microsoft.Office.Core.MsoTriState]::msoTrue, 0, 0, $ptW, $ptH)

    $pres.SaveAs($pdfPath, 32) # ppSaveAsPDF = 32
    Write-Output "Guardado: $pdfPath"

    $pres.Close()
}

$ppt.Quit()
Write-Output "=== LISTO ==="
