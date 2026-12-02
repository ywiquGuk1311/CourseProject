$ErrorActionPreference='Stop'
& "$PSScriptRoot/tools/build.ps1"
& sqlcmd -S localhost -E -C -b -i "$PSScriptRoot/database/001_schema.sql"
if($LASTEXITCODE){throw 'SQL setup failed. Check SQL Server service and permissions.'}
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$PSScriptRoot/tools/seed.ps1"
if($LASTEXITCODE){throw 'Demo setup failed'}
& "$PSScriptRoot/Start.ps1"
