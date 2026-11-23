$docPath = "C:\xampp\htdocs\Estadistica\Resultados\Taller 2 - Teoria y Ejercicios.docx"
$pdfPath = "C:\xampp\htdocs\Estadistica\Resultados\Taller 2 - Teoria y Ejercicios.pdf"

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Open($docPath)
$doc.ExportAsFixedFormat($pdfPath, 17)  # 17 = wdExportFormatPDF
$doc.Close($false)
$word.Quit()
Write-Output "PDF generado: $pdfPath"
