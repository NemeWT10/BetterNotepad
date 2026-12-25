# Searches every file (and every zip part) under the given folders for personal data.
#   powershell -File verify.ps1 -Path dir,dir
param([Parameter(Mandatory)][string[]]$Path)
. (Join-Path $PSScriptRoot 'OfficeCom.ps1')
$env:OFFICE_PRIVATE = (Get-PrivateStrings) -join "`n"
# With -File a comma separated list arrives as one string.
$Path = @($Path | ForEach-Object { $_ -split ',' })
& (Get-RefTool) verify @Path
exit $LASTEXITCODE
