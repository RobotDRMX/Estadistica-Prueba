param()

$downloads = "C:\Users\angel\Downloads"
$outDir = "C:\xampp\htdocs\Estadistica\Parcial II"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Add-Evidencias {
    param($ws, $r)
    $ws.Cells.Item($r,1).Value2 = "5 | EVIDENCIAS (pega aqui los pantallazos)"
    $ws.Cells.Item($r,1).Font.Bold = $true
    $ws.Range($ws.Cells.Item($r,1), $ws.Cells.Item($r,8)).Interior.Color = 0xD9D9D9
    $ws.Cells.Item($r+1,1).Value2 = "StatGraphics / Calculadora R:"
    $ws.Cells.Item($r+1,1).Font.Bold = $true
    $ws.Cells.Item($r+14,1).Value2 = "Python:"
    $ws.Cells.Item($r+14,1).Font.Bold = $true
    $ws.Cells.Item($r+27,1).Value2 = "R:"
    $ws.Cells.Item($r+27,1).Font.Bold = $true
}

# ============================================================
# Ejercicio 3: duplicar EJEMPLO 2.2.6 (media, muestra pequeña) - GC 92%
# ============================================================
$wbSrc = $excel.Workbooks.Open((Join-Path $downloads "PLANTILLA I.C. MEDIA POB.xlsx"), 0, $true)
$wsSrc = $wbSrc.Worksheets.Item("EJEMPLO 2.2.6")
$wbNew = $excel.Workbooks.Add()
$wsSrc.Copy($wbNew.Worksheets.Item(1))
$wbNew.Worksheets.Item(2).Delete()
$ws = $wbNew.Worksheets.Item(1)
$ws.Name = "Ejercicio 3"

$data = @(1.014,1.009,1.041,0.962,1.058,1.024,1.019,1.020,1.002,0.958)
for ($i=0; $i -lt $data.Count; $i++) {
    $col = 12 + $i
    $ws.Cells.Item(7, $col).Value2 = [double]$data[$i]
}
$ws.Range("L8:L13").ClearContents()
$ws.Range("L7:U7").NumberFormat = "0.000"
$lastCell = $ws.Cells.Item(7, 12+$data.Count-1).Address($false,$false)
$ws.Range("C4").Formula = "=STDEV.S(L7:$lastCell)"
$ws.Range("C5").Value2 = $data.Count
$ws.Range("C6").Formula = "=AVERAGE(L7:$lastCell)"
$ws.Range("C7").Value2 = 0.92
$ws.Range("E10").Formula = "=TINV(C8,C5-1)"
$ws.Cells.Item(1,1).Value2 = "Ejercicio 3 (Parcial II) - Maquina produce varillas metalicas; n=10 diametros (cm), poblacion normal. IC 92% para el diametro medio."
$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(C7,"0%")&" de confianza, el diametro medio poblacional de las varillas esta entre "&TEXT(B14,"0.000")&" y "&TEXT(F14,"0.000")&" cm."'
$ws.Range("I12").WrapText = $true
Add-Evidencias $ws 17

$wbNew.SaveAs((Join-Path $outDir "Ejercicio 3.xlsx"), 51)
$wbNew.Close($false)
$wbSrc.Close($false)
Write-Output "Creado: Ejercicio 3.xlsx"

# ============================================================
# Ejercicio 4: nuevo (mismo estilo de Ejercicio 67) - GC 94%
# ============================================================
$wb = $excel.Workbooks.Add()
$ws = $wb.Worksheets.Item(1)
$ws.Name = "Ejercicio 4"
$ws.Cells.Item(1,1).Value2 = "Ejercicio 4 (Parcial II) - Colegio A: n=1000, 726 sin habito de lectura. Colegio B: n=760, 240 con habito. IC 94% para la diferencia de proporciones."
$ws.Columns.Item("A").ColumnWidth = 34
$ws.Columns.Item("B").ColumnWidth = 12

$ws.Cells.Item(2,1).Value2 = "1. DATOS"
$ws.Cells.Item(2,5).Value2 = "2. INTERVALO PEDIDO"
$ws.Cells.Item(2,7).Value2 = "TABLA C6"
$ws.Range("A2,E2,G2").Font.Bold = $true

$ws.Cells.Item(3,1).Value2 = "n1 (colegio A)"
$ws.Cells.Item(3,2).Value2 = 1000
$ws.Cells.Item(4,1).Value2 = "n2 (colegio B)"
$ws.Cells.Item(4,2).Value2 = 760
$ws.Cells.Item(5,1).Value2 = "Sin habito de lectura (colegio A)"
$ws.Cells.Item(5,2).Value2 = 726
$ws.Cells.Item(6,1).Value2 = "x1 = con habito, colegio A (B3-B5)"
$ws.Cells.Item(6,2).Formula = "=B3-B5"
$ws.Cells.Item(7,1).Value2 = "x2 = con habito, colegio B"
$ws.Cells.Item(7,2).Value2 = 240
$ws.Cells.Item(8,1).Value2 = "p1-hat"
$ws.Cells.Item(8,2).Formula = "=B6/B3"
$ws.Cells.Item(8,5).Value2 = "3. CALCULO DE Z(alpha/2)"
$ws.Cells.Item(8,5).Font.Bold = $true
$ws.Cells.Item(9,1).Value2 = "p2-hat"
$ws.Cells.Item(9,2).Formula = "=B7/B4"
$ws.Cells.Item(9,3).Value2 = "p1-p2"
$ws.Cells.Item(9,4).Formula = "=B8-B9"
$ws.Cells.Item(10,1).Value2 = "G.C."
$ws.Cells.Item(10,2).Value2 = 0.94
$ws.Cells.Item(10,5).Formula = "=NORMSINV(1-B12)"
$ws.Cells.Item(10,9).Value2 = "5. CONCLUSION"
$ws.Cells.Item(10,9).Font.Bold = $true
$ws.Cells.Item(11,1).Value2 = "alpha"
$ws.Cells.Item(11,2).Formula = "=1-B10"
$ws.Cells.Item(12,1).Value2 = "alpha/2"
$ws.Cells.Item(12,2).Formula = "=B11/2"

$ws.Cells.Item(13,1).Value2 = "4. CALCULO DEL INTERVALO"
$ws.Cells.Item(13,1).Font.Bold = $true
$ws.Cells.Item(15,1).Formula = "=D9-(E10*SQRT((B8*(1-B8)/B3)+(B9*(1-B9)/B4)))"
$ws.Cells.Item(15,2).Value2 = "<"
$ws.Cells.Item(15,3).Value2 = "p1-p2"
$ws.Cells.Item(15,5).Value2 = "<"
$ws.Cells.Item(15,6).Formula = "=D9+(E10*SQRT((B8*(1-B8)/B3)+(B9*(1-B9)/B4)))"

$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(B10,"0%")&" de confianza, la diferencia entre las proporciones (colegio A - colegio B) esta entre "&TEXT(A15,"0.0%")&" y "&TEXT(F15,"0.0%")&". "&IF(AND(A15<0,F15>0),"No hay diferencia significativa.","Si hay diferencia significativa.")'
$ws.Range("I12").WrapText = $true
Add-Evidencias $ws 18

$wb.SaveAs((Join-Path $outDir "Ejercicio 4.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 4.xlsx"

# ============================================================
# Ejercicio 2: nuevo (mismo estilo de Ejercicio 53) - proporcion amas de casa, GC 98%
# ============================================================
$wb = $excel.Workbooks.Add()
$ws = $wb.Worksheets.Item(1)
$ws.Name = "Ejercicio 2"
$ws.Cells.Item(1,1).Value2 = "Ejercicio 2 (Parcial II) - Muestra de 249 amas de casa, 87% realizaron carreras universitarias. IC 98% para la proporcion poblacional."
$ws.Columns.Item("A").ColumnWidth = 8
$ws.Columns.Item("B").ColumnWidth = 34

$ws.Cells.Item(2,2).Value2 = "1. DATOS"
$ws.Cells.Item(2,5).Value2 = "2. INTERVALO PEDIDO"
$ws.Cells.Item(2,7).Value2 = "TABLA C6"
$ws.Range("B2,E2,G2").Font.Bold = $true

$ws.Cells.Item(3,2).Value2 = "Pob n>=30 (aprox. normal)"
$ws.Cells.Item(4,2).Value2 = "n"
$ws.Cells.Item(4,3).Value2 = 249
$ws.Cells.Item(5,2).Value2 = "p-hat (dado directamente: 87%)"
$ws.Cells.Item(5,3).Value2 = 0.87
$ws.Cells.Item(6,2).Value2 = "G.C."
$ws.Cells.Item(6,3).Value2 = 0.98
$ws.Cells.Item(7,2).Value2 = "alpha"
$ws.Cells.Item(7,3).Formula = "=1-C6"
$ws.Cells.Item(7,5).Value2 = "3. CALCULO DE Z(alpha/2)"
$ws.Cells.Item(7,5).Font.Bold = $true
$ws.Cells.Item(8,2).Value2 = "alpha/2"
$ws.Cells.Item(8,3).Formula = "=C7/2"
$ws.Cells.Item(9,5).Formula = "=NORMSINV(C6+C8)"
$ws.Cells.Item(9,9).Value2 = "5. CONCLUSION"
$ws.Cells.Item(9,9).Font.Bold = $true

$ws.Cells.Item(11,2).Value2 = "4. CALCULO DEL INTERVALO"
$ws.Cells.Item(11,2).Font.Bold = $true
$ws.Cells.Item(13,2).Formula = "=C5-(E9*SQRT(C5*(1-C5)/C4))"
$ws.Cells.Item(13,3).Value2 = "<"
$ws.Cells.Item(13,4).Value2 = "p"
$ws.Cells.Item(13,5).Value2 = "<"
$ws.Cells.Item(13,6).Formula = "=C5+(E9*SQRT(C5*(1-C5)/C4))"

$ws.Range("I11:N12").Merge() | Out-Null
$ws.Range("I11").Formula = '="Con un "&TEXT(C6,"0%")&" de confianza, la proporcion poblacional de amas de casa con carrera universitaria esta entre "&TEXT(B13,"0.0%")&" y "&TEXT(F13,"0.0%")&"."'
$ws.Range("I11").WrapText = $true
Add-Evidencias $ws 16

$wb.SaveAs((Join-Path $outDir "Ejercicio 2.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 2.xlsx"

$excel.Quit()
Write-Output "=== LISTO 2, 3, 4 ==="
