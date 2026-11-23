param()
$path = "C:\xampp\htdocs\Estadistica\plantillas\PLANTILLA IC PARA LA PROPORCION Y DIFERENCIA DE PROPORCIONES.xlsx"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($path)
$ws = $wb.Worksheets.Item("EJEMPLO 2.4.3")
$ws.Range("A1").Formula = '="Ejemplo 2.4.3  Proceso de fabricacion de soportes para piezas de motores: muestra 1 de "&B4&" ejes con "&B5&" defectuosos y muestra 2 de "&B6&" ejes con "&B7&" defectuosos. Intervalo de confianza del "&TEXT(B10,"0%")&" para la diferencia en la proporcion de defectuosos."'
$wb.Save()
$wb.Close($false)
$excel.Quit()
Write-Output "Corregido."
