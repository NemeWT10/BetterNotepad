# Authors the Excel test workbooks with Excel itself, removes personal data and exports the references.
#   powershell -File make-xlsx.ps1 [-Only name,name] [-OutRoot dir] [-NoRef]
param([string[]]$Only, [string]$OutRoot, [switch]$NoRef)

. (Join-Path $PSScriptRoot 'Refs.ps1')
. (Join-Path $PSScriptRoot 'Content.ps1')
. (Join-Path $PSScriptRoot 'XlsxLib.ps1')
if (-not $OutRoot) { $OutRoot = Join-Path $script:ProjectRoot 'artifacts\office-corpus' }
$OutRoot = Assert-InProject $OutRoot
$script:Img = Join-Path $OutRoot '_work\img'
New-Item -ItemType Directory -Force "$OutRoot\xlsx", "$OutRoot\ref", "$OutRoot\legacy", "$OutRoot\protected", $script:Img | Out-Null
New-TestImage "$script:Img\a.png" 600 400 'Obraz A'
New-TestImage "$script:Img\logo.png" 300 100 'FIRMA' '#FFFFFF' '#8FB8DE'

# name -> script that fills $script:Book (argument: the Excel application).
$script:Books = [ordered]@{}
foreach ($file in Get-ChildItem (Join-Path $PSScriptRoot 'books') -Filter '*.ps1' | Sort-Object Name) { . $file.FullName }

$names = @($script:Books.Keys | Where-Object { -not $Only -or $Only -contains $_ })
if ($Only) { foreach ($n in $Only) { if (-not $script:Books.Contains($n)) { throw "Unknown workbook: $n" } } }
$tool = Get-RefTool
$failed = @()
foreach ($name in $names) {
    $spec = $script:Books[$name]
    $path = if ($spec.Path) { Join-Path $OutRoot $spec.Path } else { Join-Path $OutRoot "xlsx\$name.xlsx" }
    $refDir = Join-Path $OutRoot "ref\$([IO.Path]::GetFileNameWithoutExtension($path))$($spec.RefSuffix)"
    Write-Host "== $name"
    try {
        Invoke-Office Excel -TimeoutSeconds 600 { param($excel)
            $env:OFFICE_PRIVATE = (Get-PrivateStrings $excel) -join "`n"
            if (Test-Path $path) { Remove-Item -LiteralPath $path }
            & $spec.Write $excel
            $book = $script:Book
            $book.Worksheets.Item(1).Activate()
            if ($spec.Private) { $book.RemovePersonalInformation = $true }
            $format = if ($path -like '*.xls') { 56 } else { 51 }
            if ($spec.Password) { $book.SaveAs([string]$path, $format, [string]$spec.Password) } else { $book.SaveAs([string]$path, $format) }
            $book.Close($false)
            & $tool sanitize $path
            if ($LASTEXITCODE -ne 0) { throw 'Sanitizing failed.' }
            if (-not $NoRef) { Export-ExcelRef $excel $path $refDir -Password ([string]$spec.Password) -FormulaLocal:([bool]$spec.FormulaLocal) }
        }
    }
    catch {
        $failed += $name
        Write-Host "FAILED $name : $($_.Exception.Message) @ $($_.InvocationInfo.ScriptName):$($_.InvocationInfo.ScriptLineNumber)"
    }
}
if ($failed) { Write-Host "Failed: $($failed -join ', ')"; exit 1 }
