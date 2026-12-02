# Registers the add-in for the current user only (no admin needed). Close Outlook first.
$ErrorActionPreference = 'Stop'
$dll  = Join-Path $PSScriptRoot 'bin\OutlookQuickFile.dll'
# Files from a downloaded zip are marked as 'from the internet'; .NET refuses to load such a DLL.
Get-ChildItem $PSScriptRoot -Recurse -File | Unblock-File
if (-not (Test-Path $dll)) { throw "Build first: $dll not found" }
$clsid  = '{7D3A1C52-4B8E-4F0A-9C61-2E5B8A3F9D10}'
$progId = 'OutlookQuickFile.Connect'
$asm    = [Reflection.AssemblyName]::GetAssemblyName($dll).FullName
$code   = 'file:///' + ($dll -replace '\\', '/')

$cls = "HKCU:\Software\Classes\CLSID\$clsid"
New-Item -Force $cls | Out-Null
Set-ItemProperty $cls '(default)' $progId
New-Item -Force "$cls\ProgId" | Out-Null
Set-ItemProperty "$cls\ProgId" '(default)' $progId
New-Item -Force "$cls\Implemented Categories\{62C8FE65-4EBB-45e7-B440-6E39B2CDBF29}" | Out-Null
$ips = "$cls\InprocServer32"
New-Item -Force $ips | Out-Null
Set-ItemProperty $ips '(default)'      "$env:WINDIR\System32\mscoree.dll"
Set-ItemProperty $ips 'ThreadingModel' 'Both'
Set-ItemProperty $ips 'Class'          $progId
Set-ItemProperty $ips 'Assembly'       $asm
Set-ItemProperty $ips 'RuntimeVersion' 'v4.0.30319'
Set-ItemProperty $ips 'CodeBase'       $code

New-Item -Force "HKCU:\Software\Classes\$progId\CLSID" | Out-Null
Set-ItemProperty "HKCU:\Software\Classes\$progId" '(default)' $progId
Set-ItemProperty "HKCU:\Software\Classes\$progId\CLSID" '(default)' $clsid

$addin = "HKCU:\Software\Microsoft\Office\Outlook\Addins\$progId"
New-Item -Force $addin | Out-Null
Set-ItemProperty $addin 'FriendlyName' 'Quick File'
Set-ItemProperty $addin 'Description'  'Search, move and go to folders; local filing suggestions.'
Set-ItemProperty $addin 'LoadBehavior' 3 -Type DWord

# Clear any crash-disable entry, and tell Outlook never to auto-disable it for slow startup.
$res = 'HKCU:\Software\Microsoft\Office\16.0\Outlook\Resiliency'
if (-not (Test-Path "$res\DoNotDisableAddinList")) { New-Item -Force "$res\DoNotDisableAddinList" | Out-Null }
Set-ItemProperty "$res\DoNotDisableAddinList" $progId 1 -Type DWord
Write-Host "Installed Quick File for $env:USERNAME. Start Outlook."
