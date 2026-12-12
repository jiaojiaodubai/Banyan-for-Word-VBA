$ErrorActionPreference = "Stop"
$helperPath = Join-Path $PSScriptRoot "VbeEncodingHelpers.ps1"
. $helperPath
. (Join-Path $PSScriptRoot "VbaModuleManifest.ps1")

$root = (Resolve-Path ".").Path
$importRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("banyan-vbe-import-" + [System.Guid]::NewGuid().ToString("N"))
$word = $null

function Get-VbeImportPath([string]$RelativePath) {
    $sourcePath = Join-Path $root $RelativePath
    if (-not (Test-Path -LiteralPath $sourcePath)) {
        throw "Missing $RelativePath"
    }

    $targetPath = Join-Path $importRoot $RelativePath
    $text = Get-VbeImportText $sourcePath
    Write-VbeImportText $targetPath $text

    if ([System.IO.Path]::GetExtension($RelativePath).Equals(".frm", [System.StringComparison]::OrdinalIgnoreCase)) {
        Copy-VbeFrmBinary $sourcePath $targetPath
    }

    return $targetPath
}

try {
    New-Item -ItemType Directory -Path $importRoot | Out-Null

    $word = New-Object -ComObject Word.Application
    $word.Visible = $false

    $doc = $word.Documents.Add()
    $vbProject = $doc.VBProject

    # Shipped modules plus every discovered dev test suite.
    $files = @($BanyanDotmModuleFiles)
    $files += @(Get-ChildItem -LiteralPath (Join-Path $root "test") -Filter "test*.bas" -File |
            Where-Object {
                $text = Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8
                $text -match '(?m)^\s*Public\s+Function\s+RunTests\s*\('
            } |
            Sort-Object Name |
            ForEach-Object { "test\" + $_.Name })

    foreach ($relPath in $files) {
        Write-Host "Importing $relPath"
        $vbProject.VBComponents.Import((Get-VbeImportPath $relPath)) | Out-Null
    }

    Write-Host "Import OK"
    $doc.Close($false)
}
finally {
    if ($null -ne $word) {
        $word.Quit() | Out-Null
    }
    Remove-Item -LiteralPath $importRoot -Recurse -Force -ErrorAction SilentlyContinue
}
