param()

$outDir = "C:\xampp\htdocs\Estadistica\plantillas"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

$wb = $excel.Workbooks.Add()

# ================= Hoja 1: EJEMPLO 2.3.3 (una proporcion) =================
$ws = $wb.Worksheets.Item(1)
$ws.Name = "EJEMPLO 2.3.3"
$ws.Columns.Item("A").ColumnWidth = 30
$ws.Columns.Item("B").ColumnWidth = 14

$ws.Range("A1:N1").Merge() | Out-Null
$ws.Range("A1").Formula = '="Ejemplo 2.3.3  Si en una muestra aleatoria de "&C5&" companias, "&C4&" tienen directores ejecutivos con mas de 35 anos de edad, un intervalo de confianza del "&TEXT(C7,"0%")&" para la proporcion poblacional p."'
$ws.Range("A1").WrapText = $true
$ws.Rows.Item(1).RowHeight = 30

$ws.Cells.Item(3,2).Value2 = "1. DATOS"
$ws.Cells.Item(3,5).Value2 = "2. INTERVALO PEDIDO"
$ws.Cells.Item(3,7).Value2 = "TABLA C6"
$ws.Range("B3,E3,G3").Font.Bold = $true

$ws.Cells.Item(4,2).Value2 = "Pob n>=30 (aprox. normal)"
$ws.Cells.Item(5,2).Value2 = "x (con la caracteristica)"
$ws.Cells.Item(5,3).Value2 = 77
$ws.Cells.Item(6,2).Value2 = "n"
$ws.Cells.Item(6,3).Value2 = 350
$ws.Cells.Item(7,2).Value2 = "p-hat"
$ws.Cells.Item(7,3).Formula = "=C5/C6"
$ws.Cells.Item(8,2).Value2 = "G.C."
$ws.Cells.Item(8,3).Value2 = 0.99
$ws.Cells.Item(9,2).Value2 = "alpha"
$ws.Cells.Item(9,3).Formula = "=1-C8"
$ws.Cells.Item(9,5).Value2 = "3. CALCULO DE Z(alpha/2)"
$ws.Cells.Item(9,5).Font.Bold = $true
$ws.Cells.Item(10,2).Value2 = "alpha/2"
$ws.Cells.Item(10,3).Formula = "=C9/2"
$ws.Cells.Item(11,5).Formula = "=NORMSINV(C8+C10)"
$ws.Cells.Item(11,9).Value2 = "5. CONCLUSION"
$ws.Cells.Item(11,9).Font.Bold = $true

$ws.Cells.Item(13,2).Value2 = "4. CALCULO DEL INTERVALO"
$ws.Cells.Item(13,2).Font.Bold = $true
$ws.Cells.Item(15,2).Formula = "=C7-(E11*SQRT(C7*(1-C7)/C6))"
$ws.Cells.Item(15,3).Value2 = "<"
$ws.Cells.Item(15,4).Value2 = "p"
$ws.Cells.Item(15,5).Value2 = "<"
$ws.Cells.Item(15,6).Formula = "=C7+(E11*SQRT(C7*(1-C7)/C6))"

$ws.Range("I13:N14").Merge() | Out-Null
$ws.Range("I13").Formula = '="Con un "&TEXT(C8,"0%")&" de confianza, la proporcion poblacional esta entre "&TEXT(B15,"0.0%")&" y "&TEXT(F15,"0.0%")&"."'
$ws.Range("I13").WrapText = $true

$ws.Cells.Item(18,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
$ws.Cells.Item(18,1).Font.Bold = $true
$ws.Range("A18:H18").Interior.Color = 0xD9D9D9
$ws.Cells.Item(19,1).Value2 = "StatGraphics / Calculadora R:"
$ws.Cells.Item(19,1).Font.Bold = $true
$ws.Cells.Item(32,1).Value2 = "Python:"
$ws.Cells.Item(32,1).Font.Bold = $true
$ws.Cells.Item(45,1).Value2 = "R:"
$ws.Cells.Item(45,1).Font.Bold = $true

# ================= Hoja 2: EJEMPLO 2.4.3 (diferencia de proporciones) =================
$ws2 = $wb.Worksheets.Add([System.Reflection.Missing]::Value, $ws)
$ws2.Name = "EJEMPLO 2.4.3"
$ws2.Columns.Item("A").ColumnWidth = 34
$ws2.Columns.Item("B").ColumnWidth = 12

$ws2.Range("A1:N1").Merge() | Out-Null
$ws2.Range("A1").Formula = '="Ejemplo 2.4.3  Proceso de fabricacion de soportes para piezas de motores: muestra 1 de "&B4&" ejes con "&B5&" defectuosos y muestra 2 de "&B6&" ejes con "&B7&" defectuosos. Intervalo de confianza del "&TEXT(B11,"0%")&" para la diferencia en la proporcion de defectuosos."'
$ws2.Range("A1").WrapText = $true
$ws2.Rows.Item(1).RowHeight = 30

$ws2.Cells.Item(3,1).Value2 = "1. DATOS"
$ws2.Cells.Item(3,5).Value2 = "2. INTERVALO PEDIDO"
$ws2.Cells.Item(3,7).Value2 = "TABLA C6"
$ws2.Range("A3,E3,G3").Font.Bold = $true

$ws2.Cells.Item(4,1).Value2 = "n1 (muestra 1)"
$ws2.Cells.Item(4,2).Value2 = 85
$ws2.Cells.Item(5,1).Value2 = "x1 (defectuosos en muestra 1)"
$ws2.Cells.Item(5,2).Value2 = 10
$ws2.Cells.Item(6,1).Value2 = "n2 (muestra 2)"
$ws2.Cells.Item(6,2).Value2 = 85
$ws2.Cells.Item(7,1).Value2 = "x2 (defectuosos en muestra 2)"
$ws2.Cells.Item(7,2).Value2 = 8
$ws2.Cells.Item(8,1).Value2 = "p1-hat"
$ws2.Cells.Item(8,2).Formula = "=B5/B4"
$ws2.Cells.Item(8,5).Value2 = "3. CALCULO DE Z(alpha/2)"
$ws2.Cells.Item(8,5).Font.Bold = $true
$ws2.Cells.Item(9,1).Value2 = "p2-hat"
$ws2.Cells.Item(9,2).Formula = "=B7/B6"
$ws2.Cells.Item(9,3).Value2 = "p1-p2"
$ws2.Cells.Item(9,4).Formula = "=B8-B9"
$ws2.Cells.Item(10,1).Value2 = "G.C."
$ws2.Cells.Item(10,2).Value2 = 0.95
$ws2.Cells.Item(10,5).Formula = "=NORMSINV(1-B12)"
$ws2.Cells.Item(10,9).Value2 = "5. CONCLUSION"
$ws2.Cells.Item(10,9).Font.Bold = $true
$ws2.Cells.Item(11,1).Value2 = "alpha"
$ws2.Cells.Item(11,2).Formula = "=1-B10"
$ws2.Cells.Item(12,1).Value2 = "alpha/2"
$ws2.Cells.Item(12,2).Formula = "=B11/2"

$ws2.Cells.Item(13,1).Value2 = "4. CALCULO DEL INTERVALO"
$ws2.Cells.Item(13,1).Font.Bold = $true
$ws2.Cells.Item(15,1).Formula = "=D9-(E10*SQRT((B8*(1-B8)/B4)+(B9*(1-B9)/B6)))"
$ws2.Cells.Item(15,2).Value2 = "<"
$ws2.Cells.Item(15,3).Value2 = "p1-p2"
$ws2.Cells.Item(15,5).Value2 = "<"
$ws2.Cells.Item(15,6).Formula = "=D9+(E10*SQRT((B8*(1-B8)/B4)+(B9*(1-B9)/B6)))"

$ws2.Range("I13:N14").Merge() | Out-Null
$ws2.Range("I13").Formula = '="Con un "&TEXT(B10,"0%")&" de confianza, la diferencia de proporciones esta entre "&TEXT(A15,"0.0%")&" y "&TEXT(F15,"0.0%")&". Si el intervalo incluye el cero, no hay diferencia significativa."'
$ws2.Range("I13").WrapText = $true

$ws2.Cells.Item(18,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
$ws2.Cells.Item(18,1).Font.Bold = $true
$ws2.Range("A18:H18").Interior.Color = 0xD9D9D9
$ws2.Cells.Item(19,1).Value2 = "StatGraphics / Calculadora R:"
$ws2.Cells.Item(19,1).Font.Bold = $true
$ws2.Cells.Item(32,1).Value2 = "Python:"
$ws2.Cells.Item(32,1).Font.Bold = $true
$ws2.Cells.Item(45,1).Value2 = "R:"
$ws2.Cells.Item(45,1).Font.Bold = $true

$ws.Activate()
$path = Join-Path $outDir "PLANTILLA IC PARA LA PROPORCION Y DIFERENCIA DE PROPORCIONES.xlsx"
$wb.SaveAs($path, 51)
$wb.Close($false)
$excel.Quit()
Write-Output "Creado: $path"
