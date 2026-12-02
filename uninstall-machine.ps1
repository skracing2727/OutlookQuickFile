# Removes the all-users (HKLM) registration. Needs admin.
$clsid  = '{7D3A1C52-4B8E-4F0A-9C61-2E5B8A3F9D10}'
$progId = 'OutlookQuickFile.Connect'
Remove-Item -Recurse -Force "HKLM:\Software\Microsoft\Office\Outlook\Addins\$progId" -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force "HKLM:\Software\Classes\CLSID\$clsid" -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force "HKLM:\Software\Classes\$progId" -ErrorAction SilentlyContinue
Write-Host 'Quick File (all users) uninstalled. Restart Outlook.'
