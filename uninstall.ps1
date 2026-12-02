# Removes the add-in registration. Learned data in %AppData%\OutlookQuickFile is kept (delete it by hand if wanted).
$clsid  = '{7D3A1C52-4B8E-4F0A-9C61-2E5B8A3F9D10}'
$progId = 'OutlookQuickFile.Connect'
Remove-Item -Recurse -Force "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId" -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force "HKCU:\Software\Classes\CLSID\$clsid" -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force "HKCU:\Software\Classes\$progId" -ErrorAction SilentlyContinue
Write-Host 'Quick File uninstalled. Restart Outlook.'
