param()

$downloads = "C:\Users\angel\Downloads"
$outDir = "C:\xampp\htdocs\Estadistica\Resultados"

# borrar los archivos improvisados anteriores
foreach ($n in @("Ejercicio 38.xlsx","Ejercicio 53.xlsx","Ejercicio 67.xlsx","Ejercicio 83.xlsx","Ejercicio 84.xlsx")) {
    $p = Join-Path $outDir $n
    if (Test-Path $p) { Remove-Item $p -Force }
}

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

function Style-Header {
    param($ws)
    $ws.Rows.Item(2).Font.Bold = $true
    $ws.Rows.Item(2).Interior.Color = 0xD9D9D9
}

# ===================================================================
# Ejercicio 38: duplicar EJEMPLO 2.2.6 de PLANTILLA I.C. MEDIA POB.xlsx
# ===================================================================
$wbSrc = $excel.Workbooks.Open((Join-Path $downloads "PLANTILLA I.C. MEDIA POB.xlsx"), 0, $true)
$wsSrc = $wbSrc.Worksheets.Item("EJEMPLO 2.2.6")
$wbNew = $excel.Workbooks.Add()
$wsSrc.Copy($wbNew.Worksheets.Item(1))
$wbNew.Worksheets.Item(2).Delete()
$ws = $wbNew.Worksheets.Item(1)
$ws.Name = "Ejercicio 38"

$data38 = @(1.014,1.009,1.041,0.962,1.058,1.024,1.019,1.020,1.002,0.958)
for ($i=0; $i -lt $data38.Count; $i++) {
    $col = 12 + $i  # L, M, N...
    $ws.Cells.Item(7, $col).Value2 = [double]$data38[$i]
}
# limpiar celdas de datos viejas que ya no aplican (L7:L13 originales de 7 datos)
$ws.Range("L7:R7").NumberFormat = "0.000"
$ws.Range("C4").Formula = "=STDEV.S(L7:" + $ws.Cells.Item(7, 12+$data38.Count-1).Address($false,$false) + ")"
$ws.Range("C5").Value2 = 10
$ws.Range("C6").Formula = "=AVERAGE(L7:" + $ws.Cells.Item(7, 12+$data38.Count-1).Address($false,$false) + ")"
$ws.Range("C7").Value2 = 0.95
$ws.Cells.Item(1,1).Value2 = "Ejercicio 38 - Maquina produce varillas metalicas; n=10 diametros (cm). Nivel de confianza no especificado en el enunciado: se asume 95% (celda C7 editable)."

$wbNew.SaveAs((Join-Path $outDir "Ejercicio 38.xlsx"), 51)
$wbNew.Close($false)
$wbSrc.Close($false)
Write-Output "Creado: Ejercicio 38.xlsx"

# ===================================================================
# Ejercicio 83 y 84: duplicar EJEMPLO 2.5.6 de PLANTILLA IC PARA DIF DE MEDIAS.xlsx
# ===================================================================
$wbSrc = $excel.Workbooks.Open((Join-Path $downloads "PLANTILLA IC PARA DIF DE MEDIAS.xlsx"), 0, $true)
$wsSrc = $wbSrc.Worksheets.Item("EJEMPLO 2.5.6")

# --- 83 ---
$wbNew = $excel.Workbooks.Add()
$wsSrc.Copy($wbNew.Worksheets.Item(1))
$wbNew.Worksheets.Item(2).Delete()
$ws = $wbNew.Worksheets.Item(1)
$ws.Name = "Ejercicio 83"
$ws.Range("B3").Value2 = 9      # n1
$ws.Range("B4").Value2 = 10     # n2
$ws.Range("B5").Value2 = 9.78   # x1
$ws.Range("B6").Value2 = 15.10  # x2
$ws.Range("B7").Value2 = [Math]::Sqrt(17.64)  # s1 (se guarda como desviacion; la formula usa s^2)
$ws.Range("B8").Value2 = [Math]::Sqrt(27.01)  # s2
$ws.Range("B9").Value2 = 0.90   # G.C.
$ws.Cells.Item(1,1).Value2 = "Ejercicio 83 - Efectividad de medicamento (n1=9 con medicamento, n2=10 control), varianzas pob. iguales, IC 90% para diferencia de medias."
$wbNew.SaveAs((Join-Path $outDir "Ejercicio 83.xlsx"), 51)
$wbNew.Close($false)
Write-Output "Creado: Ejercicio 83.xlsx"

# --- 84 ---
$wbNew = $excel.Workbooks.Add()
$wsSrc.Copy($wbNew.Worksheets.Item(1))
$wbNew.Worksheets.Item(2).Delete()
$ws = $wbNew.Worksheets.Item(1)
$ws.Name = "Ejercicio 84"
$ws.Range("B3").Value2 = 20     # n1
$ws.Range("B4").Value2 = 18     # n2
$ws.Range("B5").Value2 = 72.1   # x1
$ws.Range("B6").Value2 = 73.8   # x2
$ws.Range("B7").Value2 = 11.3   # s1
$ws.Range("B8").Value2 = 10.6   # s2
$ws.Range("B9").Value2 = 0.80   # G.C.
$ws.Cells.Item(1,1).Value2 = "Ejercicio 84 - Peso medio profesores universidad A (n1=20) y B (n2=18), varianzas pob. iguales, IC 80% para diferencia de medias."
$wbNew.SaveAs((Join-Path $outDir "Ejercicio 84.xlsx"), 51)
$wbNew.Close($false)
$wbSrc.Close($false)
Write-Output "Creado: Ejercicio 84.xlsx"

$excel.Quit()
Write-Output "=== PARTE 1 LISTA (38, 83, 84) ==="
