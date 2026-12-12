# ============================================================================
# Test-DotmConsistency.ps1 - committed Banyan.dotm vs. checked-in source.
#
# The shipped artifact must be a real build of the checked-in sources. This
# stage checks the artifact, not the build script:
#
#   1. ribbon: the dotm's customUI/customUI14.xml declares exactly the controls
#      and callbacks of Ribbon.xml, and every control is dispatched by
#      modRibbonCallbacks.OnAction to a Public procedure that exists in src;
#   2. modules: exporting every VBA component from the dotm yields exactly the
#      shipped module set (src + packaged test modules, see VbaModuleManifest),
#      with no missing or extra modules, and each module's code matches the
#      source after VBE export formatting is normalized;
#   3. form designer data: the dotm's frmSettings designer snapshot (control
#      names, captions, geometry) equals a fresh import of src/frmSettings.frm
#      (+ .frx). The .frx binary is re-serialized by the VBE, so comparing the
#      designer object is the reliable way to detect a stale form in the dotm;
#   4. release build: the dotm's modTest carries DEV_MODE = False.
#
# The dotm's full-project compile is asserted by VbaCompileGate.ps1 -Mode Dotm
# (a separate stage of test/Verify-Release.ps1).
#
# Usage: powershell -ExecutionPolicy Bypass -File test/Test-DotmConsistency.ps1
# ============================================================================
param(
    [string]$DotmPath = '',
    [string]$ResultPath = ''
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\VbeEncodingHelpers.ps1')
. (Join-Path $PSScriptRoot '..\VbaModuleManifest.ps1')
. (Join-Path $PSScriptRoot 'BanyanSourceHelpers.ps1')
. (Join-Path $PSScriptRoot 'VbeWindowHelpers.ps1')

$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if (-not $DotmPath) { $DotmPath = Join-Path $root 'Banyan.dotm' }
$workRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('banyan-dotm-check-' + [System.Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workRoot | Out-Null
$exportRoot = Join-Path $workRoot 'exports'
New-Item -ItemType Directory -Path $exportRoot | Out-Null
if (-not $ResultPath) { $ResultPath = Join-Path $workRoot 'dotm-consistency-result.json' }

$script:checks = New-Object System.Collections.ArrayList
$script:preExistingWordPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$script:ownedWordPids = New-Object System.Collections.ArrayList
$word = $null
$fatalError = ''

function Add-Check {
    param([string]$Name, [bool]$Ok, [string]$Detail = '')
    [void]$script:checks.Add([pscustomobject]@{ name = $Name; ok = $Ok; detail = $Detail })
    $tag = if ($Ok) { '[PASS]' } else { '[FAIL]' }
    if ($Detail.Length -gt 0) {
        Write-Output ("{0} {1} - {2}" -f $tag, $Name, $Detail)
    }
    else {
        Write-Output ("{0} {1}" -f $tag, $Name)
    }
}

function Write-Result {
    param([bool]$Ok, [string]$ErrorText = '')
    Write-BanyanJsonFile -Path $ResultPath -Value ([ordered]@{
            ok        = $Ok
            checks    = @($script:checks)
            error     = $ErrorText
            wordPids  = @($script:ownedWordPids)
            timestamp = (Get-Date).ToString('o')
        })
}

function Get-ExpectedModules {
    $expected = @{}
    foreach ($relativePath in $BanyanDotmModuleFiles) {
        $name = [System.IO.Path]::GetFileNameWithoutExtension($relativePath)
        $expected[$name] = $relativePath
    }
    return $expected
}

function Get-DesignerSnapshot($Component) {
    $designer = $Component.Designer
    $items = @()
    foreach ($control in @($designer.Controls)) {
        $items += [pscustomobject]@{
            name    = [string]$control.Name
            caption = [string]$control.Caption
            left    = [int]$control.Left
            top     = [int]$control.Top
            width   = [int]$control.Width
            height  = [int]$control.Height
            visible = [bool]$control.Visible
        }
    }
    return @($items | Sort-Object name)
}

function Format-TextDiff($expectedText, $actualText) {
    $expectedLines = @($expectedText -split "`n")
    $actualLines = @($actualText -split "`n")
    $messages = New-Object System.Collections.ArrayList
    $max = [Math]::Max($expectedLines.Count, $actualLines.Count)
    for ($index = 0; $index -lt $max; $index++) {
        $expectedLine = if ($index -lt $expectedLines.Count) { $expectedLines[$index] } else { '<no line>' }
        $actualLine = if ($index -lt $actualLines.Count) { $actualLines[$index] } else { '<no line>' }
        if ($expectedLine -ne $actualLine) {
            [void]$messages.Add(("line {0}: source='{1}' artifact='{2}'" -f ($index + 1), $expectedLine, $actualLine))
            if ($messages.Count -ge 4) { break }
        }
    }
    return ((@($messages) -join '; ') -replace '\s+', ' ')
}

function Get-NewWordProcessId {
    param([int]$TimeoutSeconds = 15)
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $newPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue |
                Where-Object { $_.Id -notin $script:preExistingWordPids } |
                Select-Object -ExpandProperty Id)
        if ($newPids.Count -eq 1) { return [int]$newPids[0] }
        if ($newPids.Count -gt 1) {
            throw ("Ambiguous Word process ownership: {0} new WINWORD processes appeared. Close all Word windows and rerun." -f ($newPids -join ', '))
        }
        Start-Sleep -Milliseconds 250
    }
    throw "Could not identify the Word automation instance this stage started."
}

$exitCode = 1
try {
    # --- static artifact checks ---------------------------------------------
    Add-Check "committed Banyan.dotm exists" (Test-Path -LiteralPath $DotmPath) $DotmPath
    if (-not (Test-Path -LiteralPath $DotmPath)) { throw "Banyan.dotm not found: $DotmPath" }

    $dotmCopy = Join-Path $workRoot 'Banyan.dotm'
    Copy-Item -LiteralPath $DotmPath -Destination $dotmCopy -Force

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zetaArchive = $null
    try {
        $zetaArchive = [System.IO.Compression.ZipFile]::OpenRead($dotmCopy)
        $customUiEntry = @($zetaArchive.Entries | Where-Object { $_.FullName -eq 'customUI/customUI14.xml' })
        Add-Check "dotm carries customUI/customUI14.xml" ($customUiEntry.Count -eq 1)
        $dotmCustomUiText = ''
        if ($customUiEntry.Count -eq 1) {
            $reader = New-Object System.IO.StreamReader($customUiEntry[0].Open())
            try { $dotmCustomUiText = $reader.ReadToEnd() } finally { $reader.Close() }
        }
    }
    finally {
        if ($null -ne $zetaArchive) { $zetaArchive.Dispose() }
    }

    $ribbonSourceText = Get-Content -LiteralPath (Join-Path $root 'Ribbon.xml') -Raw -Encoding UTF8
    $sourceRibbon = Get-BanyanRibbonDefinition -XmlText $ribbonSourceText
    $onActionMap = Get-BanyanOnActionMap -ModRibbonCallbacksPath (Join-Path $root 'src\modRibbonCallbacks.bas')
    $publicProcedures = Get-BanyanPublicProcedures -SourceRoot (Join-Path $root 'src')

    if ($dotmCustomUiText.Length -gt 0) {
        $dotmRibbon = Get-BanyanRibbonDefinition -XmlText $dotmCustomUiText
        Add-Check "customUI onLoad matches Ribbon.xml" ($dotmRibbon.onLoad -eq $sourceRibbon.onLoad -and $dotmRibbon.onLoad -eq 'OnRibbonLoad') `
            ("artifact={0} source={1}" -f $dotmRibbon.onLoad, $sourceRibbon.onLoad)

        $sourceTabIds = @($sourceRibbon.tabs | ForEach-Object { $_.id })
        $dotmTabIds = @($dotmRibbon.tabs | ForEach-Object { $_.id })
        Add-Check "customUI tab ids match Ribbon.xml" (($sourceTabIds -join ',') -eq ($dotmTabIds -join ',')) `
            ("source=[{0}] artifact=[{1}]" -f ($sourceTabIds -join ', '), ($dotmTabIds -join ', '))

        $sourceGroupIds = @($sourceRibbon.tabs | ForEach-Object { $_.groups } | ForEach-Object { $_.id })
        $dotmGroupIds = @($dotmRibbon.tabs | ForEach-Object { $_.groups } | ForEach-Object { $_.id })
        Add-Check "customUI group ids match Ribbon.xml" (($sourceGroupIds -join ',') -eq ($dotmGroupIds -join ',')) `
            ("source=[{0}] artifact=[{1}]" -f ($sourceGroupIds -join ', '), ($dotmGroupIds -join ', '))

        $sourceControls = @($sourceRibbon.tabs | ForEach-Object { $_.groups } | ForEach-Object { $_.buttons })
        $dotmControls = @($dotmRibbon.tabs | ForEach-Object { $_.groups } | ForEach-Object { $_.buttons })
        $sourceControlIds = @($sourceControls | ForEach-Object { $_.id })
        $dotmControlIds = @($dotmControls | ForEach-Object { $_.id })
        Add-Check "customUI control ids equal Ribbon.xml control ids" (($sourceControlIds -join ',') -eq ($dotmControlIds -join ',')) `
            ("source=[{0}] artifact=[{1}]" -f ($sourceControlIds -join ', '), ($dotmControlIds -join ', '))

        $attributeMismatches = New-Object System.Collections.ArrayList
        for ($index = 0; $index -lt [Math]::Min($sourceControls.Count, $dotmControls.Count); $index++) {
            $sourceButton = $sourceControls[$index]
            $dotmButton = $dotmControls[$index]
            foreach ($attribute in @('id', 'onAction', 'getLabel', 'getVisible', 'image', 'size')) {
                if ([string]$sourceButton.$attribute -ne [string]$dotmButton.$attribute) {
                    [void]$attributeMismatches.Add(("{0}.{1} source='{2}' artifact='{3}'" -f $sourceButton.id, $attribute, $sourceButton.$attribute, $dotmButton.$attribute))
                }
            }
        }
        Add-Check "customUI button callback attributes match Ribbon.xml" ($attributeMismatches.Count -eq 0) `
            ((@($attributeMismatches) -join '; ') -replace '\s+', ' ')

        # Every artifact control must be dispatched by OnAction to a real handler.
        $legacyNoOpIds = @('btnCitationPane')
        $wiringErrors = New-Object System.Collections.ArrayList
        foreach ($button in $dotmControls) {
            if ($button.onAction -ne 'OnAction') {
                [void]$wiringErrors.Add(("{0}.onAction is '{1}', expected OnAction" -f $button.id, $button.onAction))
            }
            if (-not $onActionMap.ContainsKey($button.id)) {
                [void]$wiringErrors.Add(("{0} has no OnAction Case" -f $button.id))
                continue
            }
            $handler = [string]$onActionMap[$button.id]
            if ($handler.Length -eq 0 -or $handler -match '^Exit\s+Sub$') {
                if ($legacyNoOpIds -notcontains $button.id) {
                    [void]$wiringErrors.Add(("{0} dispatches to a no-op" -f $button.id))
                }
                continue
            }
            if (-not $publicProcedures.ContainsKey($handler)) {
                [void]$wiringErrors.Add(("{0} dispatches to missing Public procedure {1}" -f $button.id, $handler))
            }
        }
        Add-Check "every customUI control has an OnAction handler with a Public macro" ($wiringErrors.Count -eq 0) `
            ((@($wiringErrors) -join '; ') -replace '\s+', ' ')

        $unexpectedCases = @($onActionMap.Keys | Where-Object { $dotmControlIds -notcontains $_ -and $legacyNoOpIds -notcontains $_ })
        Add-Check "no undocumented extra OnAction cases" ($unexpectedCases.Count -eq 0) ($unexpectedCases -join ', ')

        $callbackHandlers = @(
            @{ attribute = 'onLoad'; name = $dotmRibbon.onLoad; expected = 'OnRibbonLoad' },
            @{ attribute = 'getLabel'; name = $(if ($dotmControls.Count -gt 0) { $dotmControls[0].getLabel } else { '' }); expected = 'OnGetLabel' },
            @{ attribute = 'getVisible'; name = $(if ($dotmControls.Count -gt 0) { $dotmControls[0].getVisible } else { '' }); expected = 'OnGetVisible' }
        )
        $callbackErrors = New-Object System.Collections.ArrayList
        foreach ($callback in $callbackHandlers) {
            if ($callback.name -ne $callback.expected -or -not $publicProcedures.ContainsKey($callback.expected)) {
                [void]$callbackErrors.Add(("{0}='{1}' expected Public {2}" -f $callback.attribute, $callback.name, $callback.expected))
            }
        }
        Add-Check "customUI lifecycle/label/visible callbacks resolve to Public macros" ($callbackErrors.Count -eq 0) `
            ((@($callbackErrors) -join '; '))
    }

    # --- artifact modules vs source -----------------------------------------
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $ownedWordPid = Get-NewWordProcessId
    [void]$script:ownedWordPids.Add($ownedWordPid)

    $doc = $word.Documents.Open($dotmCopy, $false, $true)
    $project = $doc.VBProject
    $expectedModules = Get-ExpectedModules
    $expectedNames = @($expectedModules.Keys | Sort-Object)
    $actualComponents = @{}
    foreach ($component in @($project.VBComponents)) {
        $actualComponents[[string]$component.Name] = $component
    }
    $actualNames = @($actualComponents.Keys | Sort-Object)

    $missing = @($expectedNames | Where-Object { -not $actualComponents.ContainsKey($_) })
    $extra = @($actualNames | Where-Object { $expectedModules.ContainsKey($_) -eq $false -and $BanyanBuiltinDotmModules -notcontains $_ })
    Add-Check ("dotm contains exactly the {0} shipped modules" -f $expectedNames.Count) ($missing.Count -eq 0 -and $extra.Count -eq 0) `
        (("missing=[{0}] extra=[{1}]" -f ($missing -join ', '), ($extra -join ', ')).Trim())

    $codeMismatches = New-Object System.Collections.ArrayList
    $comparedCount = 0
    foreach ($moduleName in $expectedNames) {
        if (-not $actualComponents.ContainsKey($moduleName)) { continue }
        $relativePath = $expectedModules[$moduleName]
        $exportPath = Join-Path $exportRoot ($moduleName + [System.IO.Path]::GetExtension($relativePath))
        $actualComponents[$moduleName].Export($exportPath) | Out-Null
        $artifactText = ConvertTo-BanyanComparableModuleText (Read-TextWithFallbackEncoding $exportPath)
        $sourceText = ConvertTo-BanyanComparableModuleText (Get-VbeImportText (Join-Path $root $relativePath))
        $comparedCount++
        if ($artifactText -ne $sourceText) {
            [void]$codeMismatches.Add(("{0}: {1}" -f $moduleName, (Format-TextDiff $sourceText $artifactText)))
        }
    }
    Add-Check ("dotm module code matches src for {0} modules" -f $comparedCount) ($codeMismatches.Count -eq 0) `
        ((@($codeMismatches) -join ' | ') -replace '\s+', ' ')

    # --- form designer data --------------------------------------------------
    $formMismatches = New-Object System.Collections.ArrayList
    $comparedForms = 0
    $formModules = @($BanyanDotmModuleFiles | Where-Object { [System.IO.Path]::GetExtension($_) -eq '.frm' })
    if ($formModules.Count -gt 0) {
        $freshDoc = $word.Documents.Add()
        try {
            foreach ($relativePath in $formModules) {
                $moduleName = [System.IO.Path]::GetFileNameWithoutExtension($relativePath)
                $sourcePath = Join-Path $root $relativePath
                $targetPath = Join-Path $workRoot $moduleName
                Write-VbeImportText $targetPath (Get-VbeImportText $sourcePath)
                Copy-VbeFrmBinary $sourcePath $targetPath
                $freshComponent = $freshDoc.VBProject.VBComponents.Import($targetPath)
                $sourceSnapshot = Get-DesignerSnapshot $freshComponent
                $artifactSnapshot = Get-DesignerSnapshot ($actualComponents[$moduleName])
                $comparedForms++
                if ($sourceSnapshot.Count -ne $artifactSnapshot.Count) {
                    [void]$formMismatches.Add(("{0}: source has {1} controls, artifact has {2}" -f $moduleName, $sourceSnapshot.Count, $artifactSnapshot.Count))
                    continue
                }
                for ($index = 0; $index -lt $sourceSnapshot.Count; $index++) {
                    $sourceControl = $sourceSnapshot[$index]
                    $artifactControl = $artifactSnapshot[$index]
                    foreach ($field in @('name', 'caption', 'left', 'top', 'width', 'height', 'visible')) {
                        if ([string]$sourceControl.$field -ne [string]$artifactControl.$field) {
                            [void]$formMismatches.Add(("{0}.{1}.{2} source='{3}' artifact='{4}'" -f $moduleName, $sourceControl.name, $field, $sourceControl.$field, $artifactControl.$field))
                        }
                    }
                }
            }
        }
        finally {
            try { $freshDoc.Close(0) } catch { }
        }
    }
    Add-Check ("dotm form designer data matches src for {0} form(s)" -f $comparedForms) ($formMismatches.Count -eq 0) `
        ((@($formMismatches) -join '; ') -replace '\s+', ' ')

    # --- release build flag --------------------------------------------------
    if ($actualComponents.ContainsKey('modTest')) {
        $modTestExport = Join-Path $exportRoot 'modTest.bas'
        $actualComponents['modTest'].Export($modTestExport) | Out-Null
        $modTestText = Read-TextWithFallbackEncoding $modTestExport
        $devModeMatch = [regex]::Match($modTestText, '(?m)^Private Const DEV_MODE As Boolean = (True|False)\s*$')
        $isRelease = ($devModeMatch.Success -and $devModeMatch.Groups[1].Value -eq 'False')
        Add-Check "dotm is a release build (modTest DEV_MODE = False)" $isRelease `
            $(if ($devModeMatch.Success) { 'DEV_MODE = ' + $devModeMatch.Groups[1].Value } else { 'DEV_MODE declaration not found' })
    }
    else {
        Add-Check "dotm is a release build (modTest DEV_MODE = False)" $false "modTest is not in the dotm"
    }

    try { $doc.Close(0) } catch { }
}
catch {
    $fatalError = $_.Exception.Message
    Add-Check "dotm consistency runtime" $false $fatalError
}
finally {
    try {
        if ($word) {
            while ($word.Documents.Count -gt 0) { $word.Documents.Item(1).Close(0) | Out-Null }
            $word.Quit() | Out-Null
        }
    }
    catch { }
    try { if ($word) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } } catch { }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 800

    foreach ($ownedPid in @($script:ownedWordPids)) {
        if ($null -ne (Get-Process -Id $ownedPid -ErrorAction SilentlyContinue)) {
            Stop-Process -Id $ownedPid -Force -ErrorAction SilentlyContinue
        }
    }
    Start-Sleep -Milliseconds 400

    $failCount = @($script:checks | Where-Object { -not $_.ok }).Count
    $ok = ($failCount -eq 0 -and $fatalError.Length -eq 0)
    Write-Result -Ok $ok -ErrorText $fatalError
    Write-Output ("DOTM CONSISTENCY: {0} passed, {1} failed" -f (@($script:checks).Count - $failCount), $failCount)
    if ($ok) { $exitCode = 0 } else { $exitCode = 1 }

    Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
}

exit $exitCode
