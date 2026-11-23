param()

$files = @(
    "C:\Users\angel\Downloads\DISTRI MUESTRAL PARA LA VARIANZ.ppt",
    "C:\Users\angel\Downloads\DISTRIBUCIONES MUESTRALES DIF DE DOS MEDIAS.ppt",
    "C:\Users\angel\Downloads\DISTR MUESTRAL DIF DE PROPORCIO.ppt",
    "C:\Users\angel\Downloads\DIST MUESTRAL COCIENTE DE VARIANZA.ppt",
    "C:\Users\angel\Downloads\EJERCICIOS PARA PRACTICAR(1).ppt"
)

$outRoot = "C:\xampp\htdocs\Estadistica\PPTs_extraidos"

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

foreach ($f in $files) {
    $base = [System.IO.Path]::GetFileNameWithoutExtension($f)
    $safe = ($base -replace '[^a-zA-Z0-9 _\-]', '_')
    $imgDir = Join-Path $outRoot ($safe + "_img")
    New-Item -ItemType Directory -Force -Path $imgDir | Out-Null
    $txtPath = Join-Path $outRoot ($safe + ".txt")

    Write-Output "=== Abriendo: $f ==="
    $pres = $ppt.Presentations.Open($f, $true, $false, $true)

    $sb = New-Object System.Text.StringBuilder
    $slideCount = $pres.Slides.Count
    [void]$sb.AppendLine("ARCHIVO: $f")
    [void]$sb.AppendLine("TOTAL DIAPOSITIVAS: $slideCount")
    [void]$sb.AppendLine("")

    for ($i = 1; $i -le $slideCount; $i++) {
        $slide = $pres.Slides.Item($i)
        [void]$sb.AppendLine("----- DIAPOSITIVA $i -----")
        foreach ($shape in $slide.Shapes) {
            try {
                if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
                    $t = $shape.TextFrame.TextRange.Text
                    if ($t -and $t.Trim().Length -gt 0) {
                        [void]$sb.AppendLine($t)
                    }
                }
            } catch {}
            try {
                if ($shape.HasTable) {
                    $tbl = $shape.Table
                    for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
                        $rowVals = @()
                        for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
                            $cellText = $tbl.Cell($r, $c).Shape.TextFrame.TextRange.Text
                            $rowVals += $cellText
                        }
                        [void]$sb.AppendLine("TABLA_FILA: " + ($rowVals -join " | "))
                    }
                }
            } catch {}
        }
        # notes
        try {
            $notesPage = $slide.NotesPage
            foreach ($ns in $notesPage.Shapes) {
                if ($ns.HasTextFrame -and $ns.TextFrame.HasText) {
                    $nt = $ns.TextFrame.TextRange.Text
                    if ($nt -and $nt.Trim().Length -gt 0 -and $nt -notmatch '^\s*\d+\s*$') {
                        [void]$sb.AppendLine("NOTAS: $nt")
                    }
                }
            }
        } catch {}

        # export image
        $imgPath = Join-Path $imgDir ("slide_{0:D3}.png" -f $i)
        try {
            $slide.Export($imgPath, "PNG", 1280, 960)
        } catch {}
        [void]$sb.AppendLine("")
    }

    [System.IO.File]::WriteAllText($txtPath, $sb.ToString(), [System.Text.Encoding]::UTF8)
    Write-Output "Guardado texto: $txtPath"
    Write-Output "Imagenes en: $imgDir"

    $pres.Close()
}

$ppt.Quit()
Write-Output "=== LISTO ==="
