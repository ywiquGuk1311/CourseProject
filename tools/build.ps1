$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$out=Join-Path $root 'build'
New-Item -ItemType Directory -Force $out | Out-Null
$compiler='C:/Program Files (x86)/Microsoft Visual Studio/18/BuildTools/MSBuild/Current/Bin/Roslyn/csc.exe'
if(!(Test-Path $compiler)) { $compiler='C:/Windows/Microsoft.NET/Framework64/v4.0.30319/csc.exe' }
$framework='C:/Windows/Microsoft.NET/Framework64/v4.0.30319'
$wpf=Join-Path $framework 'WPF'
& $compiler /nologo /target:library "/out:$out/Sberegatel.Contracts.dll" /r:System.ServiceModel.dll /r:System.Runtime.Serialization.dll "$root/src/Contracts.cs"
if($LASTEXITCODE) {throw 'Contracts build failed'}
& $compiler /nologo /target:exe "/out:$out/Sberegatel.Server.exe" "/r:$out/Sberegatel.Contracts.dll" /r:System.ServiceModel.dll /r:System.Data.dll /r:System.Runtime.Serialization.dll "$root/src/Server.cs"
if($LASTEXITCODE) {throw 'Server build failed'}
& $compiler /nologo /target:winexe "/out:$out/Sberegatel.exe" "/r:$out/Sberegatel.Contracts.dll" /r:System.ServiceModel.dll /r:System.Runtime.Serialization.dll "/r:$wpf/PresentationFramework.dll" "/r:$wpf/PresentationCore.dll" "/r:$wpf/WindowsBase.dll" /r:System.Xaml.dll "$root/src/Client.cs"
if($LASTEXITCODE) {throw 'Client build failed'}
Copy-Item "$root/src/MainWindow.xaml" $out
& $compiler /nologo /target:winexe "/out:$root/Сберегатель.exe" /r:System.Windows.Forms.dll "/resource:$out/Sberegatel.exe,Sberegatel.exe" "/resource:$out/Sberegatel.Server.exe,Sberegatel.Server.exe" "/resource:$out/Sberegatel.Contracts.dll,Sberegatel.Contracts.dll" "/resource:$out/MainWindow.xaml,MainWindow.xaml" "$root/src/Launcher.cs"
if($LASTEXITCODE) {throw 'Single EXE build failed'}
Write-Output "Built: $out"

