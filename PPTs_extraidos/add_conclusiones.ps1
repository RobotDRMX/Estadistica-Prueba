param()
$outDir = "C:\xampp\htdocs\Estadistica\Resultados"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

# ---- Ejercicio 38 (IC media) ----
$wb = $excel.Workbooks.Open((Join-Path $outDir "Ejercicio 38.xlsx"))
$ws = $wb.Worksheets.Item("Ejercicio 38")
$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(C7,"0%")&" de confianza, el diametro medio poblacional de las varillas esta entre "&TEXT(B14,"0.000")&" y "&TEXT(F14,"0.000")&" cm."'
$ws.Range("I12").WrapText = $true
$wb.Save()
$wb.Close($false)
Write-Output "Conclusion agregada: Ejercicio 38.xlsx"

# ---- Ejercicio 83 (IC diferencia de medias) ----
$wb = $excel.Workbooks.Open((Join-Path $outDir "Ejercicio 83.xlsx"))
$ws = $wb.Worksheets.Item("Ejercicio 83")
$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(B9,"0%")&" de confianza, la diferencia entre las calificaciones medias esta entre "&TEXT(A14,"0.00")&" y "&TEXT(F14,"0.00")&". "&IF(AND(A14<0,F14>0),"Como el intervalo incluye el cero, no hay diferencia significativa.","Como el intervalo no incluye el cero, si hay diferencia significativa.")'
$ws.Range("I12").WrapText = $true
$wb.Save()
$wb.Close($false)
Write-Output "Conclusion agregada: Ejercicio 83.xlsx"

# ---- Ejercicio 84 (IC diferencia de medias) ----
$wb = $excel.Workbooks.Open((Join-Path $outDir "Ejercicio 84.xlsx"))
$ws = $wb.Worksheets.Item("Ejercicio 84")
$ws.Range("I12:N13").Merge() | Out-Null
$ws.Range("I12").Formula = '="Con un "&TEXT(B9,"0%")&" de confianza, la diferencia entre los pesos medios esta entre "&TEXT(A14,"0.00")&" y "&TEXT(F14,"0.00")&" kg. "&IF(AND(A14<0,F14>0),"Como el intervalo incluye el cero, no hay diferencia significativa.","Como el intervalo no incluye el cero, si hay diferencia significativa.")'
$ws.Range("I12").WrapText = $true
$wb.Save()
$wb.Close($false)
Write-Output "Conclusion agregada: Ejercicio 84.xlsx"

$excel.Quit()
