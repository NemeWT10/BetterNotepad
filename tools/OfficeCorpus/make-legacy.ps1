# Saves some of the test files again in the old binary formats and with passwords ("test1234"), with references.
#   powershell -File make-legacy.ps1 [-OutRoot dir] [-Only legacy-word,legacy-excel,protected-word,protected-excel]
# Office removes the author names itself (RemovePersonalInformation); unencrypted files are also cleaned and checked.
param([string]$OutRoot, [string[]]$Only = @('legacy-word', 'legacy-excel', 'protected-word', 'protected-excel'),
    [string[]]$Documents = @('01-letter', '02-cv-table', '03-thesis', '04-report-tables', '05-lists', '06-images', '07-columns', '08-sections-headers', '09-equations', '10-comments', '12-shapes', '15-tabs-borders-dropcap', '17-contract'),
    [string[]]$Workbooks = @('01-budget', '02-number-formats', '03-styles', '04-merged-dimensions', '05-freeze-split', '06-filter-table', '07-conditional', '08-validation-comments', '09-charts', '10-pictures-shapes', '11-many-sheets', '12-dates-1904', '19-formulas'))

. (Join-Path $PSScriptRoot 'Refs.ps1')
$Only = @($Only | ForEach-Object { $_ -split ',' })
$Documents = @($Documents | ForEach-Object { $_ -split ',' })
$Workbooks = @($Workbooks | ForEach-Object { $_ -split ',' })
if (-not $OutRoot) { $OutRoot = Join-Path $script:ProjectRoot 'artifacts\office-corpus' }
$OutRoot = Assert-InProject $OutRoot
New-Item -ItemType Directory -Force "$OutRoot\legacy", "$OutRoot\protected", "$OutRoot\ref" | Out-Null
$tool = Get-RefTool
$password = 'test1234'

# Reports (never prints) private strings, cleans, and fails when something is left.
function Protect-Privacy([string]$Path) {
    $before = @(& $tool verify $Path)
    if ($LASTEXITCODE -ne 0) { "  $(Split-Path $Path -Leaf): Office had written a private name; cleaning" }
    & $tool sanitize $Path
    $after = @(& $tool verify $Path)
    if ($LASTEXITCODE -ne 0) { Remove-Item -LiteralPath $Path; throw "Private data left in $Path; the file was removed." }
}

if ($Only -contains 'legacy-word') {
    Invoke-Office Word -TimeoutSeconds 900 { param($word)
        $env:OFFICE_PRIVATE = (Get-PrivateStrings $word) -join "`n"
        foreach ($name in $Documents) {
            "== $name.doc"
            $path = "$OutRoot\legacy\$name.doc"
            if (Test-Path $path) { Remove-Item -LiteralPath $path }
            $doc = $word.Documents.Open("$OutRoot\docx\$name.docx", $false, $true, $false)
            $doc.RemovePersonalInformation = $true
            $doc.SaveAs2([string]$path, 0, $false, '', $false)
            $doc.Close([ref]0)
            Protect-Privacy $path
            Export-WordRef $word $path "$OutRoot\ref\$name-doc"
        }
    }
}

if ($Only -contains 'legacy-excel') {
    Invoke-Office Excel -TimeoutSeconds 1200 { param($excel)
        $env:OFFICE_PRIVATE = (Get-PrivateStrings $excel) -join "`n"
        foreach ($name in $Workbooks) {
            "== $name.xls"
            $path = "$OutRoot\legacy\$name.xls"
            if (Test-Path $path) { Remove-Item -LiteralPath $path }
            $book = $excel.Workbooks.Open("$OutRoot\xlsx\$name.xlsx", 0, $true)
            $book.RemovePersonalInformation = $true
            $book.CheckCompatibility = $false
            $book.SaveAs([string]$path, 56)
            $book.Close($false)
            Protect-Privacy $path
            Export-ExcelRef $excel $path "$OutRoot\ref\$name-xls" -FormulaLocal:($name -like '*formulas')
        }
    }
}

if ($Only -contains 'protected-word') {
    Invoke-Office Word -TimeoutSeconds 600 { param($word)
        $env:OFFICE_PRIVATE = (Get-PrivateStrings $word) -join "`n"
        foreach ($job in @(@('protected-docx.docx', 16), @('protected-doc.doc', 0))) {
            "== $($job[0])"
            $path = "$OutRoot\protected\$($job[0])"
            if (Test-Path $path) { Remove-Item -LiteralPath $path }
            $doc = $word.Documents.Open("$OutRoot\docx\01-letter.docx", $false, $true, $false)
            $doc.RemovePersonalInformation = $true
            $doc.SaveAs2([string]$path, [int]$job[1], $false, $password, $false)
            $doc.Close([ref]0)
            Export-WordRef $word $path "$OutRoot\ref\$([IO.Path]::GetFileNameWithoutExtension($job[0]))" -Password $password
        }
    }
}

if ($Only -contains 'protected-excel') {
    Invoke-Office Excel -TimeoutSeconds 600 { param($excel)
        $env:OFFICE_PRIVATE = (Get-PrivateStrings $excel) -join "`n"
        $m = [Type]::Missing
        foreach ($job in 'protected-xlsx.xlsx', 'protected-xls.xls', 'protected-rc4.xls', 'write-reserved.xls', 'protected-structure.xls') {
            "== $job"
            $path = "$OutRoot\protected\$job"
            if (Test-Path $path) { Remove-Item -LiteralPath $path }
            $book = $excel.Workbooks.Open("$OutRoot\xlsx\01-budget.xlsx", 0, $true)
            $book.RemovePersonalInformation = $true
            $book.CheckCompatibility = $false
            $format = if ($job -like '*.xlsx') { 51 } else { 56 }
            $open = $password
            try {
                switch ($job) {
                    'write-reserved.xls' { $open = ''; $book.SaveAs([string]$path, $format, $m, $password) }
                    'protected-structure.xls' { $open = ''; $book.Protect($password, $true, $false); $book.SaveAs([string]$path, $format) }
                    'protected-rc4.xls' { $book.SetPasswordEncryptionOptions('Microsoft Enhanced Cryptographic Provider v1.0', 'RC4', 128); $book.SaveAs([string]$path, $format, $password) }
                    default { $book.SaveAs([string]$path, $format, $password) }
                }
            }
            catch { Write-Warning "$job not made: $($_.Exception.Message)"; $book.Close($false); continue }
            $book.Close($false)
            if (-not $open) { Protect-Privacy $path }
            Export-ExcelRef $excel $path "$OutRoot\ref\$([IO.Path]::GetFileNameWithoutExtension($job))" -Password $open
        }
    }
}
