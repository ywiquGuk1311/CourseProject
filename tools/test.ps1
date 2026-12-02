$ErrorActionPreference='Stop'
$root=Split-Path $PSScriptRoot -Parent
$csc='C:/Program Files (x86)/Microsoft Visual Studio/18/BuildTools/MSBuild/Current/Bin/Roslyn/csc.exe'
& $csc /nologo /target:exe "/out:$root/build/Integration.exe" "/r:$root/build/Sberegatel.Contracts.dll" "/r:$root/build/Sberegatel.Server.exe" /r:System.ServiceModel.dll /r:System.Data.dll /r:System.Runtime.Serialization.dll "$root/tests/Integration.cs"
if($LASTEXITCODE){throw 'Test compilation failed'}
& "$root/build/Integration.exe" | Tee-Object "$root/tests/results.txt"
if($LASTEXITCODE){throw 'Tests failed'}
