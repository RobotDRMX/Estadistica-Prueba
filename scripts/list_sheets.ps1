param([string]$File)
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Open($File, 0, $true)
foreach ($ws in $wb.Worksheets) { Write-Output $ws.Name }
$wb.Close($false)
$excel.Quit()
