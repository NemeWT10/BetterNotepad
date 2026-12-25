# Exports a workbook with the installed Excel: excel.pdf, page-N.png (192 dpi), lines.json and cells.json.
#   powershell -File excel-ref.ps1 -In a.xlsx -OutDir dir [-Password p] [-FormulaLocal]
param([Parameter(Mandatory)][string]$In, [Parameter(Mandatory)][string]$OutDir, [string]$Password = '', [switch]$FormulaLocal, [int]$MaxPages = 60, [int]$TimeoutSeconds = 600)
. (Join-Path $PSScriptRoot 'Refs.ps1')
$In = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($In)
$OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)
$null = Get-RefTool
Invoke-Office Excel -TimeoutSeconds $TimeoutSeconds { param($excel) Export-ExcelRef $excel $In $OutDir -Password $Password -FormulaLocal:$FormulaLocal -MaxPages $MaxPages }
