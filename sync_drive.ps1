$src = "C:\Anti Gravity\unified_toolkit\dist\Ultimate_Toolkit"
$dest = "G:\My Drive\PDF TO EXCEL APP\Ultimate_Toolkit"
$zip = "G:\My Drive\PDF TO EXCEL APP\Ultimate_Toolkit.zip"

Write-Host "Mirroring files to Google Drive folder..."
robocopy $src $dest /MIR /R:2 /W:2 /NP /NFL /NDL

Write-Host "Creating updated ZIP archive..."
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path "$src\*" -DestinationPath $zip -CompressionLevel Optimal

Write-Host "Done. Verifying Google Drive files..."
Get-Item "$dest\Ultimate_Toolkit.exe" | Select-Object Name, Length, LastWriteTime
Get-Item $zip | Select-Object Name, Length, LastWriteTime
