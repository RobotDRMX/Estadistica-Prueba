param()

$outDir = "C:\xampp\htdocs\Estadistica\Resultados"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function New-Sheet {
    param($wb, $title)
    $ws = $wb.Worksheets.Item(1)
    $ws.Cells.Item(1,1).Value2 = $title
    $ws.Range("A1:H1").Merge() | Out-Null
    $ws.Range("A1").Font.Bold = $true
    $ws.Range("A1").Font.Size = 13
    $ws.Columns.Item("A").ColumnWidth = 30
    $ws.Columns.Item("B").ColumnWidth = 16
    return $ws
}

function Add-Section {
    param($ws, $row, $text)
    $ws.Cells.Item($row,1).Value2 = $text
    $ws.Range($ws.Cells.Item($row,1), $ws.Cells.Item($row,8)).Font.Bold = $true
    $ws.Range($ws.Cells.Item($row,1), $ws.Cells.Item($row,8)).Interior.Color = 0xD9D9D9
}

function Add-Evidence {
    param($ws, $startRow)
    Add-Section $ws $startRow "5 | EVIDENCIAS (pega aqui los pantallazos)"
    $ws.Cells.Item($startRow+1,1).Value2 = "StatGraphics / Calculadora R:"
    $ws.Cells.Item($startRow+1,1).Font.Bold = $true
    $ws.Cells.Item($startRow+14,1).Value2 = "Python:"
    $ws.Cells.Item($startRow+14,1).Font.Bold = $true
    $ws.Cells.Item($startRow+27,1).Value2 = "R:"
    $ws.Cells.Item($startRow+27,1).Font.Bold = $true
    for ($r = $startRow+2; $r -le $startRow+39; $r++) {
        $ws.Rows.Item($r).RowHeight = 15
    }
}

# ================= Ejercicio 38 =================
$wb = $excel.Workbooks.Add()
$ws = New-Sheet $wb "EJERCICIO 38 - INTERVALO DE CONFIANZA PARA LA MEDIA (sigma desconocida, n < 30)"
$ws.Name = "Ejercicio 38"

Add-Section $ws 3 "1 | DATOS"
$ws.Cells.Item(4,1).Value2 = "Muestra (diametros, cm)"
$data38 = @(1.014,1.009,1.041,0.962,1.058,1.024,1.019,1.020,1.002,0.958)
for ($i=0; $i -lt $data38.Count; $i++) { $ws.Cells.Item(4, 2+$i).Value2 = $data38[$i] }

$ws.Cells.Item(6,1).Value2 = "n"
$ws.Cells.Item(6,2).Formula = "=COUNT(B4:K4)"
$ws.Cells.Item(7,1).Value2 = "x-bar (media muestral)"
$ws.Cells.Item(7,2).Formula = "=AVERAGE(B4:K4)"
$ws.Cells.Item(8,1).Value2 = "s (desviacion estandar muestral)"
$ws.Cells.Item(8,2).Formula = "=STDEV.S(B4:K4)"
$ws.Cells.Item(9,1).Value2 = "Nivel de confianza (no especificado en el enunciado; ajustable)"
$ws.Cells.Item(9,2).Value2 = 0.95
$ws.Cells.Item(10,1).Value2 = "alpha"
$ws.Cells.Item(10,2).Formula = "=1-B9"
$ws.Cells.Item(11,1).Value2 = "grados de libertad (n-1)"
$ws.Cells.Item(11,2).Formula = "=B6-1"

Add-Section $ws 13 "2 | FORMULA DEL INTERVALO (t-Student, sigma desconocida)"
$ws.Cells.Item(14,1).Value2 = "x-bar +/- t(alpha/2, gl) * s / raiz(n)"

Add-Section $ws 16 "3 | CALCULOS"
$ws.Cells.Item(17,1).Value2 = "t(alpha/2,gl)"
$ws.Cells.Item(17,2).Formula = "=T.INV.2T(B10,B11)"
$ws.Cells.Item(18,1).Value2 = "Error estandar (s/raiz(n))"
$ws.Cells.Item(18,2).Formula = "=B8/SQRT(B6)"
$ws.Cells.Item(19,1).Value2 = "Margen de error"
$ws.Cells.Item(19,2).Formula = "=B17*B18"

Add-Section $ws 21 "4 | INTERVALO DE CONFIANZA"
$ws.Cells.Item(22,1).Value2 = "Limite inferior"
$ws.Cells.Item(22,2).Formula = "=B7-B19"
$ws.Cells.Item(23,1).Value2 = "Limite superior"
$ws.Cells.Item(23,2).Formula = "=B7+B19"
$ws.Cells.Item(24,1).Value2 = "Conclusion"
$ws.Cells.Item(24,2).Formula = '="Con un "&TEXT(B9,"0%")&" de confianza, el diametro medio poblacional esta entre "&TEXT(B22,"0.000")&" y "&TEXT(B23,"0.000")&" cm."'
$ws.Range("B24:H24").Merge() | Out-Null
$ws.Range("B24").WrapText = $true

Add-Evidence $ws 26

$wb.SaveAs((Join-Path $outDir "Ejercicio 38.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 38.xlsx"

# ================= Ejercicio 53 =================
$wb = $excel.Workbooks.Add()
$ws = New-Sheet $wb "EJERCICIO 53 - INTERVALO DE CONFIANZA PARA UNA PROPORCION"
$ws.Name = "Ejercicio 53"

Add-Section $ws 3 "1 | DATOS"
$ws.Cells.Item(4,1).Value2 = "x (estudiantes de estratos altos)"
$ws.Cells.Item(4,2).Value2 = 74
$ws.Cells.Item(5,1).Value2 = "n (tamano de muestra)"
$ws.Cells.Item(5,2).Value2 = 140
$ws.Cells.Item(6,1).Value2 = "Nivel de confianza"
$ws.Cells.Item(6,2).Value2 = 0.90
$ws.Cells.Item(7,1).Value2 = "alpha"
$ws.Cells.Item(7,2).Formula = "=1-B6"
$ws.Cells.Item(8,1).Value2 = "p-hat (proporcion muestral)"
$ws.Cells.Item(8,2).Formula = "=B4/B5"

Add-Section $ws 10 "2 | FORMULA DEL INTERVALO (proporcion, aprox. normal)"
$ws.Cells.Item(11,1).Value2 = "p-hat +/- Z(alpha/2) * raiz(p-hat*(1-p-hat)/n)"

Add-Section $ws 13 "3 | CALCULOS"
$ws.Cells.Item(14,1).Value2 = "Z(alpha/2)"
$ws.Cells.Item(14,2).Formula = "=NORM.S.INV(1-B7/2)"
$ws.Cells.Item(15,1).Value2 = "Error estandar"
$ws.Cells.Item(15,2).Formula = "=SQRT(B8*(1-B8)/B5)"
$ws.Cells.Item(16,1).Value2 = "Margen de error"
$ws.Cells.Item(16,2).Formula = "=B14*B15"

Add-Section $ws 18 "4 | INTERVALO DE CONFIANZA"
$ws.Cells.Item(19,1).Value2 = "Limite inferior"
$ws.Cells.Item(19,2).Formula = "=B8-B16"
$ws.Cells.Item(20,1).Value2 = "Limite superior"
$ws.Cells.Item(20,2).Formula = "=B8+B16"
$ws.Cells.Item(21,1).Value2 = "Conclusion"
$ws.Cells.Item(21,2).Formula = '="Con un "&TEXT(B6,"0%")&" de confianza, la proporcion poblacional de estudiantes de estratos altos esta entre "&TEXT(B19,"0.0%")&" y "&TEXT(B20,"0.0%")&"."'
$ws.Range("B21:H21").Merge() | Out-Null
$ws.Range("B21").WrapText = $true

Add-Evidence $ws 23

$wb.SaveAs((Join-Path $outDir "Ejercicio 53.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 53.xlsx"

# ================= Ejercicio 67 =================
$wb = $excel.Workbooks.Add()
$ws = New-Sheet $wb "EJERCICIO 67 - INTERVALO DE CONFIANZA PARA LA DIFERENCIA DE DOS PROPORCIONES"
$ws.Name = "Ejercicio 67"

Add-Section $ws 3 "1 | DATOS"
$ws.Cells.Item(4,1).Value2 = "n1 (colegio A)"
$ws.Cells.Item(4,2).Value2 = 1000
$ws.Cells.Item(5,1).Value2 = "Sin habito de lectura (colegio A)"
$ws.Cells.Item(5,2).Value2 = 726
$ws.Cells.Item(6,1).Value2 = "x1 = con habito de lectura (n1 - sin habito)"
$ws.Cells.Item(6,2).Formula = "=B4-B5"
$ws.Cells.Item(7,1).Value2 = "n2 (colegio B)"
$ws.Cells.Item(7,2).Value2 = 760
$ws.Cells.Item(8,1).Value2 = "x2 = con habito de lectura (colegio B)"
$ws.Cells.Item(8,2).Value2 = 240
$ws.Cells.Item(9,1).Value2 = "Nivel de confianza"
$ws.Cells.Item(9,2).Value2 = 0.95
$ws.Cells.Item(10,1).Value2 = "alpha"
$ws.Cells.Item(10,2).Formula = "=1-B9"
$ws.Cells.Item(11,1).Value2 = "p1-hat"
$ws.Cells.Item(11,2).Formula = "=B6/B4"
$ws.Cells.Item(12,1).Value2 = "p2-hat"
$ws.Cells.Item(12,2).Formula = "=B8/B7"

Add-Section $ws 14 "2 | FORMULA DEL INTERVALO (diferencia de proporciones)"
$ws.Cells.Item(15,1).Value2 = "(p1-p2) +/- Z(alpha/2) * raiz(p1(1-p1)/n1 + p2(1-p2)/n2)"

Add-Section $ws 17 "3 | CALCULOS"
$ws.Cells.Item(18,1).Value2 = "p1-hat - p2-hat"
$ws.Cells.Item(18,2).Formula = "=B11-B12"
$ws.Cells.Item(19,1).Value2 = "Z(alpha/2)"
$ws.Cells.Item(19,2).Formula = "=NORM.S.INV(1-B10/2)"
$ws.Cells.Item(20,1).Value2 = "Error estandar"
$ws.Cells.Item(20,2).Formula = "=SQRT(B11*(1-B11)/B4 + B12*(1-B12)/B7)"
$ws.Cells.Item(21,1).Value2 = "Margen de error"
$ws.Cells.Item(21,2).Formula = "=B19*B20"

Add-Section $ws 23 "4 | INTERVALO DE CONFIANZA"
$ws.Cells.Item(24,1).Value2 = "Limite inferior"
$ws.Cells.Item(24,2).Formula = "=B18-B21"
$ws.Cells.Item(25,1).Value2 = "Limite superior"
$ws.Cells.Item(25,2).Formula = "=B18+B21"
$ws.Cells.Item(26,1).Value2 = "Conclusion"
$ws.Cells.Item(26,2).Formula = '="Con un "&TEXT(B9,"0%")&" de confianza, la diferencia entre las proporciones (colegio A - colegio B) esta entre "&TEXT(B24,"0.0%")&" y "&TEXT(B25,"0.0%")&". Si el intervalo incluye el cero, no hay diferencia significativa."'
$ws.Range("B26:H26").Merge() | Out-Null
$ws.Range("B26").WrapText = $true

Add-Evidence $ws 28

$wb.SaveAs((Join-Path $outDir "Ejercicio 67.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 67.xlsx"

# ================= Ejercicio 83 =================
$wb = $excel.Workbooks.Add()
$ws = New-Sheet $wb "EJERCICIO 83 - IC DIFERENCIA DE MEDIAS (muestras pequenas, varianzas iguales)"
$ws.Name = "Ejercicio 83"

Add-Section $ws 3 "1 | DATOS"
$ws.Cells.Item(4,1).Value2 = "n1 (con medicamento)"
$ws.Cells.Item(4,2).Value2 = 9
$ws.Cells.Item(5,1).Value2 = "x1-bar"
$ws.Cells.Item(5,2).Value2 = 9.78
$ws.Cells.Item(6,1).Value2 = "s1^2 (varianza muestral)"
$ws.Cells.Item(6,2).Value2 = 17.64
$ws.Cells.Item(7,1).Value2 = "n2 (grupo control)"
$ws.Cells.Item(7,2).Value2 = 10
$ws.Cells.Item(8,1).Value2 = "x2-bar"
$ws.Cells.Item(8,2).Value2 = 15.10
$ws.Cells.Item(9,1).Value2 = "s2^2 (varianza muestral)"
$ws.Cells.Item(9,2).Value2 = 27.01
$ws.Cells.Item(10,1).Value2 = "Nivel de confianza"
$ws.Cells.Item(10,2).Value2 = 0.90
$ws.Cells.Item(11,1).Value2 = "alpha"
$ws.Cells.Item(11,2).Formula = "=1-B10"
$ws.Cells.Item(12,1).Value2 = "grados de libertad (n1+n2-2)"
$ws.Cells.Item(12,2).Formula = "=B4+B7-2"

Add-Section $ws 14 "2 | FORMULA DEL INTERVALO (t-Student, varianzas poblacionales iguales, desconocidas)"
$ws.Cells.Item(15,1).Value2 = "(x1-x2) +/- t(alpha/2,gl) * raiz(Sp^2*(1/n1+1/n2)) ; Sp^2 = ((n1-1)s1^2+(n2-1)s2^2)/(n1+n2-2)"
$ws.Range("A15:H15").Merge() | Out-Null
$ws.Range("A15").WrapText = $true

Add-Section $ws 17 "3 | CALCULOS"
$ws.Cells.Item(18,1).Value2 = "diferencia (x1-x2)"
$ws.Cells.Item(18,2).Formula = "=B5-B8"
$ws.Cells.Item(19,1).Value2 = "Sp^2 (varianza combinada)"
$ws.Cells.Item(19,2).Formula = "=((B4-1)*B6+(B7-1)*B9)/B12"
$ws.Cells.Item(20,1).Value2 = "t(alpha/2,gl)"
$ws.Cells.Item(20,2).Formula = "=T.INV.2T(B11,B12)"
$ws.Cells.Item(21,1).Value2 = "Error estandar"
$ws.Cells.Item(21,2).Formula = "=SQRT(B19*(1/B4+1/B7))"
$ws.Cells.Item(22,1).Value2 = "Margen de error"
$ws.Cells.Item(22,2).Formula = "=B20*B21"

Add-Section $ws 24 "4 | INTERVALO DE CONFIANZA"
$ws.Cells.Item(25,1).Value2 = "Limite inferior"
$ws.Cells.Item(25,2).Formula = "=B18-B22"
$ws.Cells.Item(26,1).Value2 = "Limite superior"
$ws.Cells.Item(26,2).Formula = "=B18+B22"
$ws.Cells.Item(27,1).Value2 = "Conclusion"
$ws.Cells.Item(27,2).Formula = '="Con un "&TEXT(B10,"0%")&" de confianza, la diferencia entre las calificaciones medias esta entre "&TEXT(B25,"0.00")&" y "&TEXT(B26,"0.00")&". Si el intervalo incluye el cero, no hay diferencia significativa."'
$ws.Range("B27:H27").Merge() | Out-Null
$ws.Range("B27").WrapText = $true

Add-Evidence $ws 29

$wb.SaveAs((Join-Path $outDir "Ejercicio 83.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 83.xlsx"

# ================= Ejercicio 84 =================
$wb = $excel.Workbooks.Add()
$ws = New-Sheet $wb "EJERCICIO 84 - IC DIFERENCIA DE MEDIAS (muestras pequenas, varianzas iguales)"
$ws.Name = "Ejercicio 84"

Add-Section $ws 3 "1 | DATOS"
$ws.Cells.Item(4,1).Value2 = "n1 (universidad A)"
$ws.Cells.Item(4,2).Value2 = 20
$ws.Cells.Item(5,1).Value2 = "x1-bar (kg)"
$ws.Cells.Item(5,2).Value2 = 72.1
$ws.Cells.Item(6,1).Value2 = "s1 (desviacion tipica)"
$ws.Cells.Item(6,2).Value2 = 11.3
$ws.Cells.Item(7,1).Value2 = "n2 (universidad B)"
$ws.Cells.Item(7,2).Value2 = 18
$ws.Cells.Item(8,1).Value2 = "x2-bar (kg)"
$ws.Cells.Item(8,2).Value2 = 73.8
$ws.Cells.Item(9,1).Value2 = "s2 (desviacion tipica)"
$ws.Cells.Item(9,2).Value2 = 10.6
$ws.Cells.Item(10,1).Value2 = "Nivel de confianza"
$ws.Cells.Item(10,2).Value2 = 0.80
$ws.Cells.Item(11,1).Value2 = "alpha"
$ws.Cells.Item(11,2).Formula = "=1-B10"
$ws.Cells.Item(12,1).Value2 = "grados de libertad (n1+n2-2)"
$ws.Cells.Item(12,2).Formula = "=B4+B7-2"

Add-Section $ws 14 "2 | FORMULA DEL INTERVALO (t-Student, varianzas poblacionales iguales, desconocidas)"
$ws.Cells.Item(15,1).Value2 = "(x1-x2) +/- t(alpha/2,gl) * raiz(Sp^2*(1/n1+1/n2)) ; Sp^2 = ((n1-1)s1^2+(n2-1)s2^2)/(n1+n2-2)"
$ws.Range("A15:H15").Merge() | Out-Null
$ws.Range("A15").WrapText = $true

Add-Section $ws 17 "3 | CALCULOS"
$ws.Cells.Item(18,1).Value2 = "diferencia (x1-x2)"
$ws.Cells.Item(18,2).Formula = "=B5-B8"
$ws.Cells.Item(19,1).Value2 = "Sp^2 (varianza combinada)"
$ws.Cells.Item(19,2).Formula = "=((B4-1)*B6^2+(B7-1)*B9^2)/B12"
$ws.Cells.Item(20,1).Value2 = "t(alpha/2,gl)"
$ws.Cells.Item(20,2).Formula = "=T.INV.2T(B11,B12)"
$ws.Cells.Item(21,1).Value2 = "Error estandar"
$ws.Cells.Item(21,2).Formula = "=SQRT(B19*(1/B4+1/B7))"
$ws.Cells.Item(22,1).Value2 = "Margen de error"
$ws.Cells.Item(22,2).Formula = "=B20*B21"

Add-Section $ws 24 "4 | INTERVALO DE CONFIANZA"
$ws.Cells.Item(25,1).Value2 = "Limite inferior"
$ws.Cells.Item(25,2).Formula = "=B18-B22"
$ws.Cells.Item(26,1).Value2 = "Limite superior"
$ws.Cells.Item(26,2).Formula = "=B18+B22"
$ws.Cells.Item(27,1).Value2 = "Conclusion"
$ws.Cells.Item(27,2).Formula = '="Con un "&TEXT(B10,"0%")&" de confianza, la diferencia entre los pesos medios esta entre "&TEXT(B25,"0.00")&" y "&TEXT(B26,"0.00")&" kg. Si el intervalo incluye el cero, no hay diferencia significativa."'
$ws.Range("B27:H27").Merge() | Out-Null
$ws.Range("B27").WrapText = $true

Add-Evidence $ws 29

$wb.SaveAs((Join-Path $outDir "Ejercicio 84.xlsx"), 51)
$wb.Close($false)
Write-Output "Creado: Ejercicio 84.xlsx"

$excel.Quit()
Write-Output "=== LISTO ==="
