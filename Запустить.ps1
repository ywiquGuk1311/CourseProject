$ErrorActionPreference='Stop'
$root=$PSScriptRoot
if(!(Test-Path "$root/build/Sberegatel.exe")){ & "$root/tools/build.ps1" }
if(!(Get-Process Sberegatel.Server -ErrorAction SilentlyContinue)){Start-Process "$root/build/Sberegatel.Server.exe" -WindowStyle Hidden}
Start-Process "$root/build/Sberegatel.exe" -WindowStyle Hidden
