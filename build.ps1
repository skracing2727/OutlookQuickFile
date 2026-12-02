# Builds bin\OutlookQuickFile.dll with the C# compiler from Visual Studio Build Tools.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
$vs = & "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe" -products * -latest -property installationPath
$csc = Join-Path $vs 'MSBuild\Current\Bin\Roslyn\csc.exe'
$fw = "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319"
$gac = "$env:WINDIR\assembly\GAC_MSIL"
$olk = Get-ChildItem "$gac\Microsoft.Office.Interop.Outlook" -Recurse -Filter Microsoft.Office.Interop.Outlook.dll | Sort-Object FullName -Descending | Select-Object -First 1
$off = Get-ChildItem "$gac\office" -Recurse -Filter office.dll | Sort-Object FullName -Descending | Select-Object -First 1
if (-not $olk -or -not $off) { throw 'Outlook / Office interop assemblies not found in the GAC.' }

New-Item -ItemType Directory -Force "$root\bin" | Out-Null
$out = "$root\bin\OutlookQuickFile.dll"
& $csc /nologo /target:library /platform:anycpu /optimize+ /out:$out `
    /r:"$fw\System.dll" /r:"$fw\System.Core.dll" /r:"$fw\System.Drawing.dll" /r:"$fw\System.Windows.Forms.dll" `
    /r:"$fw\System.Web.Extensions.dll" /r:"$fw\Microsoft.CSharp.dll" `
    /r:"$($olk.FullName)" /r:"$($off.FullName)" `
    (Get-ChildItem "$root\src\*.cs").FullName
if ($LASTEXITCODE -ne 0) { throw "Build failed ($LASTEXITCODE)" }
Write-Host "Built $out"
