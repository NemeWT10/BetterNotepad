# Exports Word documents with the installed Word: word.pdf, page-N.png (192 dpi) and lines.json (points, top left origin).
#   powershell -File word-ref.ps1 -In a.docx -OutDir dir [-Password p] [-Markup] [-NoImages]
#   powershell -File word-ref.ps1 -InDir folder -OutDir root [-NoImages] [-Force]
# The folder form runs one Word for all files, writes root\<name>\ and skips references newer than their document.
param([string]$In, [string]$InDir, [Parameter(Mandatory)][string]$OutDir, [string]$Password = '', [switch]$Markup, [switch]$NoImages, [switch]$Force,
    [int]$TimeoutSeconds = 0)
. (Join-Path $PSScriptRoot 'Refs.ps1')
if ([bool]$In -eq [bool]$InDir) { throw 'Give either -In or -InDir.' }
function Resolve-Any([string]$Path) { $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path) }
$OutDir = Assert-InProject (Resolve-Any $OutDir)
if ($In) { $jobs = @(, @((Assert-InProject (Resolve-Any $In)), $OutDir)) }
else {
    $folder = Assert-InProject (Resolve-Any $InDir)
    $jobs = @(Get-ChildItem -LiteralPath $folder -File | Where-Object { $_.Extension -in '.docx', '.docm', '.doc', '.dotx' -and -not $_.Name.StartsWith('~$') } | Sort-Object Name | ForEach-Object {
            $target = Join-Path $OutDir $_.BaseName
            $done = Get-Item -LiteralPath "$target\lines.json" -ErrorAction SilentlyContinue
            if ($Force -or -not $done -or $done.LastWriteTime -lt $_.LastWriteTime) { , @($_.FullName, $target) }
        })
}
if ($jobs.Count -eq 0) { 'All references are up to date.'; exit 0 }
if ($TimeoutSeconds -le 0) { $TimeoutSeconds = 240 + 30 * $jobs.Count }
$null = Get-RefTool
$script:Failed = @()
Invoke-Office Word -TimeoutSeconds $TimeoutSeconds { param($word)
    foreach ($job in $jobs) {
        Split-Path $job[0] -Leaf
        try { Export-WordRef $word $job[0] $job[1] -Password $Password -Markup:$Markup -NoImages:$NoImages }
        catch { $script:Failed += $job[0]; Write-Warning "$($job[0]): $($_.Exception.Message)" }
    }
}
if ($script:Failed) { "Failed: $($script:Failed.Count) of $($jobs.Count)"; exit 1 }
