$ErrorActionPreference='Stop'
$stage=Join-Path $env:TEMP 'Panoburg-build_x'
New-Item -ItemType Directory -Path $stage -Force | Out-Null
Set-Location (Split-Path $PSScriptRoot)
$office=(Get-ChildItem "$env:windir\assembly\GAC_MSIL\office\*\OFFICE.DLL" | Select-Object -Last 1).FullName
$ext=(Get-ChildItem "$env:windir\assembly\GAC\Extensibility\*\extensibility.dll" | Select-Object -Last 1).FullName
& "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:library /optimize+ /platform:anycpu "/link:$office" "/link:$ext" /r:Microsoft.CSharp.dll /r:System.Windows.Forms.dll "/out:$stage\Panoburg.dll" desktop\Addin.cs desktop\LocalHost.cs
if($LASTEXITCODE){throw 'C# compilation failed'}
Copy-Item app.js,index.html,styles.css,desktop\ribbon.xml,desktop\certificate.ps1 -Destination $stage
Copy-Item assets -Destination $stage -Recurse -Force
python desktop\templates.py $stage
if($LASTEXITCODE){throw 'Template build failed'}
if($env:PANOBURG_STAGE_ONLY -eq '1'){return}
& "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe" /Qp "/DStage=$stage" "/O$stage" desktop\Panoburg.iss
if($LASTEXITCODE){throw 'Setup compilation failed'}
