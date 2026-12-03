$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$csc='C:/Program Files (x86)/Microsoft Visual Studio/18/BuildTools/MSBuild/Current/Bin/Roslyn/csc.exe'
& $csc /nologo /target:exe "/out:$root/build/Integration.exe" "/r:$root/build/Sberegatel.Contracts.dll" "/r:$root/build/Sberegatel.Server.exe" /r:System.ServiceModel.dll /r:System.Data.dll /r:System.Runtime.Serialization.dll "$root/tests/Integration.cs"
if($LASTEXITCODE){throw 'Test compilation failed'}
& "$root/build/Integration.exe" | Tee-Object "$root/tests/results.txt"
if($LASTEXITCODE){throw 'Tests failed'}
$wpf='C:/Windows/Microsoft.NET/Framework64/v4.0.30319/WPF'
& $csc /nologo /target:exe "/out:$root/build/Interface.exe" "/r:$root/build/Sberegatel.exe" "/r:$root/build/Sberegatel.Contracts.dll" /r:System.ServiceModel.dll /r:System.Runtime.Serialization.dll "/r:$wpf/PresentationFramework.dll" "/r:$wpf/PresentationCore.dll" "/r:$wpf/WindowsBase.dll" /r:System.Xaml.dll "$root/tests/Interface.cs"
if($LASTEXITCODE){throw 'UI test compilation failed'}
& "$root/build/Interface.exe" "$root/docs/images" | Tee-Object "$root/tests/ui-results.txt"
if($LASTEXITCODE){throw 'UI tests failed'}
& $csc /nologo /target:exe "/out:$root/build/Dialogs.exe" "/r:$root/build/Sberegatel.exe" "/r:$root/build/Sberegatel.Contracts.dll" "/r:$root/build/Sberegatel.Server.exe" /r:System.ServiceModel.dll /r:System.Runtime.Serialization.dll /r:System.Data.dll "/r:$wpf/PresentationFramework.dll" "/r:$wpf/PresentationCore.dll" "/r:$wpf/WindowsBase.dll" /r:System.Xaml.dll "$root/tests/Dialogs.cs"
if($LASTEXITCODE){throw 'Dialog test compilation failed'}
& "$root/build/Dialogs.exe" | Tee-Object "$root/tests/dialog-results.txt"
if($LASTEXITCODE){throw 'Dialog tests failed'}
& $csc /nologo /target:exe "/out:$root/build/LogoutView.exe" "/r:$root/build/Sberegatel.exe" "/r:$root/build/Sberegatel.Contracts.dll" /r:System.ServiceModel.dll /r:System.Runtime.Serialization.dll "/r:$wpf/PresentationFramework.dll" "/r:$wpf/PresentationCore.dll" "/r:$wpf/WindowsBase.dll" /r:System.Xaml.dll "$root/tests/LogoutView.cs"
if($LASTEXITCODE){throw 'Logout UI test compilation failed'}
& "$root/build/LogoutView.exe" | Tee-Object "$root/tests/logout-view-results.txt"
if($LASTEXITCODE){throw 'Logout UI tests failed'}
