# Authors the Word test documents with Word itself, removes personal data and exports the references.
#   powershell -File make-docx.ps1 [-Only name,name] [-OutRoot dir] [-NoRef]
param([string[]]$Only, [string]$OutRoot, [switch]$NoRef, [string]$DocsDir)

. (Join-Path $PSScriptRoot 'Refs.ps1')
. (Join-Path $PSScriptRoot 'Content.ps1')
. (Join-Path $PSScriptRoot 'DocxLib.ps1')
if (-not $OutRoot) { $OutRoot = Join-Path $script:ProjectRoot 'artifacts\office-corpus' }
$OutRoot = Assert-InProject $OutRoot
$script:Img = Join-Path $OutRoot '_work\img'
New-Item -ItemType Directory -Force "$OutRoot\docx\micro", "$OutRoot\ref", "$OutRoot\legacy", "$OutRoot\protected", $script:Img | Out-Null
New-TestImage "$script:Img\a.png" 600 400 'Obraz A'
New-TestImage "$script:Img\b.png" 400 400 'Obraz B' '#7A1F5C' '#F6E3B4'
New-TestImage "$script:Img\c.jpg" 800 500 'Obraz C' '#1E6B52' '#CFE8FF'
New-TestImage "$script:Img\logo.png" 300 100 'FIRMA' '#FFFFFF' '#8FB8DE'

# name -> script that writes into $script:Doc (argument: the Word application). A name may hold a folder.
$script:Docs = [ordered]@{}
if (-not $DocsDir) { $DocsDir = Join-Path $PSScriptRoot 'docs' }
foreach ($file in Get-ChildItem $DocsDir -Filter '*.ps1' | Sort-Object Name) { . $file.FullName }

$names = @($script:Docs.Keys | Where-Object { -not $Only -or $Only -contains $_ })
if ($Only) { foreach ($n in $Only) { if (-not $script:Docs.Contains($n)) { throw "Unknown document: $n" } } }
$tool = Get-RefTool
$failed = @()
foreach ($name in $names) {
    $spec = $script:Docs[$name]
    $path = if ($spec.Path) { Join-Path $OutRoot $spec.Path } else { Join-Path $OutRoot "docx\$name.docx" }
    $refDir = Join-Path $OutRoot "ref\$([IO.Path]::GetFileNameWithoutExtension($path))$($spec.RefSuffix)"
    Write-Host "== $name"
    try {
        Invoke-Office Word -TimeoutSeconds 420 { param($word)
            $env:OFFICE_PRIVATE = (Get-PrivateStrings $word) -join "`n"
            $word.ScreenUpdating = $false
            if (Test-Path $path) { Remove-Item -LiteralPath $path }
            & $spec.Write $word $spec.Arg
            $doc = $script:Doc
            if ($spec.Private) { $doc.RemovePersonalInformation = $true }
            $format = if ($path -like '*.doc') { 0 } else { 16 }
            $doc.SaveAs2([string]$path, $format, $false, [string]$spec.Password, $false)
            $doc.Close([ref]0)
            & $tool sanitize $path
            if ($LASTEXITCODE -ne 0) { throw 'Sanitizing failed.' }
            if (-not $NoRef) { Export-WordRef $word $path $refDir -Password ([string]$spec.Password) -Markup:([bool]$spec.Markup) }
        }
    }
    catch {
        $failed += $name
        Write-Host "FAILED $name : $($_.Exception.Message) @ $($_.InvocationInfo.ScriptName):$($_.InvocationInfo.ScriptLineNumber)"
    }
}
if ($failed) { Write-Host "Failed: $($failed -join ', ')"; exit 1 }
