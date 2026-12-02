$ErrorActionPreference='Stop'
if(!(Test-Path "$PSScriptRoot/build/Sberegatel.exe")){ & "$PSScriptRoot/tools/build.ps1" }
if(!(Get-Process Sberegatel.Server -ErrorAction SilentlyContinue)){Start-Process "$PSScriptRoot/build/Sberegatel.Server.exe" -WindowStyle Hidden}
Start-Process "$PSScriptRoot/build/Sberegatel.exe" -WindowStyle Hidden
