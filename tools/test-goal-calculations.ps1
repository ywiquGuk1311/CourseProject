$ErrorActionPreference='Stop'
$taskRoot=Split-Path $PSScriptRoot -Parent
$taskOut=Join-Path $env:LOCALAPPDATA 'Sberegatel/GoalCalculationTests'
New-Item -ItemType Directory -Force $taskOut | Out-Null
$compiler='C:/Program Files (x86)/Microsoft Visual Studio/18/BuildTools/MSBuild/Current/Bin/Roslyn/csc.exe'
if(!(Test-Path -LiteralPath $compiler)) {$compiler='C:/Windows/Microsoft.NET/Framework64/v4.0.30319/csc.exe'}
& $compiler /nologo /target:library "/out:$taskOut/Sberegatel.Contracts.dll" /r:System.ServiceModel.dll /r:System.Runtime.Serialization.dll "$taskRoot/src/Contracts.cs"
if($LASTEXITCODE) {throw 'Contracts compilation failed'}
& $compiler /nologo /target:exe "/out:$taskOut/GoalCalculationTests.exe" "/r:$taskOut/Sberegatel.Contracts.dll" "$taskRoot/tests/GoalCalculationTests.cs"
if($LASTEXITCODE) {throw 'Test compilation failed'}
& "$taskOut/GoalCalculationTests.exe"
if($LASTEXITCODE) {throw 'Goal calculation tests failed'}
