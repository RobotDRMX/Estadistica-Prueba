param()
$path = "C:\xampp\htdocs\Estadistica\plantillas\PLANTILLA IC PARA LA PROPORCION Y DIFERENCIA DE PROPORCIONES.xlsx"
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($path)
$ws = $wb.Worksheets.Item("EJEMPLO 2.3.3")
$ws.Range("A1").Formula = '="Ejemplo 2.3.3  Si en una muestra aleatoria de "&C6&" companias, "&C5&" tienen directores ejecutivos con mas de 35 anos de edad, un intervalo de confianza del "&TEXT(C8,"0%")&" para la proporcion poblacional p."'
$wb.Save()
$wb.Close($false)
$excel.Quit()
Write-Output "Corregido."
