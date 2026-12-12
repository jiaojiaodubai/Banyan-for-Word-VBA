# ============================================================================
# Test-FeatureMatrix.ps1 - Ribbon action coverage matrix for Banyan for Word.
#
# Two contracts are checked:
#
#   1. Ribbon wiring: every control in Ribbon.xml is dispatched by
#      modRibbonCallbacks.OnAction, and every dispatched handler is a Public
#      procedure that exists in a src module (callbacks cannot reference a
#      macro that no longer exists - VBA would only fail at click time).
#
#   2. Feature coverage: every user feature is mapped either to the VBA test
#      module(s) that exercise it or to an explicit live-test command that is
#      documented in README.MD. A feature with neither fails the gate, so a new
#      ribbon button cannot ship without automated or documented live coverage.
#      Live checks are not part of this gate (they need a real Word session,
#      a running Zotero backend, or a mirrored manual document); the gate only
#      proves the documented command exists.
#
# Usage: powershell -ExecutionPolicy Bypass -File test/Test-FeatureMatrix.ps1
# ============================================================================
param(
    [string]$ResultPath = ''
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\VbeEncodingHelpers.ps1')
. (Join-Path $PSScriptRoot '..\VbaModuleManifest.ps1')
. (Join-Path $PSScriptRoot 'BanyanSourceHelpers.ps1')
. (Join-Path $PSScriptRoot 'VbeWindowHelpers.ps1')

$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if (-not $ResultPath) {
    $ResultPath = Join-Path ([System.IO.Path]::GetTempPath()) ('banyan-feature-matrix-' + [System.Guid]::NewGuid().ToString('N') + '.json')
}

$script:checks = New-Object System.Collections.ArrayList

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

# --- the matrix ------------------------------------------------------------
#
# control: ribbon control id ('' when the feature has no ribbon entry).
# tests:   test/test*.bas modules that exercise the feature.
# live:    exact command/procedure documented in README.MD's live-check table;
#          required when there is no automated test module.
$features = @(
    [pscustomobject]@{
        id = 'intext-citation'; title = 'In-text citation'; control = 'btnCitation'
        tests = @('testField'); live = 'test\Run-Flow.ps1'
    },
    [pscustomobject]@{
        id = 'footnote-citation'; title = 'Footnote citation'; control = 'btnCitation'
        tests = @('testField'); live = ''
    },
    [pscustomobject]@{
        id = 'endnote-citation'; title = 'Endnote citation'; control = 'btnCitation'
        tests = @('testField', 'testEndnoteScenario'); live = ''
    },
    [pscustomobject]@{
        id = 'bibliography'; title = 'Bibliography'; control = 'btnBibliography'
        tests = @('testField', 'testRefresh', 'testEndnoteScenario'); live = 'test\Run-Flow.ps1'
    },
    [pscustomobject]@{
        id = 'chapter-break'; title = 'Chapter break'; control = 'btnChapterBreak'
        tests = @('testEndnoteScenario', 'testField'); live = ''
    },
    [pscustomobject]@{
        id = 'refresh'; title = 'Refresh'; control = 'btnRefresh'
        tests = @('testRefresh', 'testHttp'); live = 'test\Run-Flow.ps1'
    },
    [pscustomobject]@{
        id = 'convert'; title = 'Convert Zotero fields'; control = 'btnConvert'
        tests = @(); live = 'Application.Run "modConvert.ConvertAction"'
    },
    [pscustomobject]@{
        id = 'finalize'; title = 'Finalize'; control = 'btnUnlink'
        tests = @(); live = 'Application.Run "modFinalize.FinalizeAction"'
    },
    [pscustomobject]@{
        id = 'settings'; title = 'Preferences dialog'; control = 'btnSettings'
        tests = @('testPreference'); live = 'Application.Run "modBusinessLogic.SettingsAction"'
    },
    [pscustomobject]@{
        id = 'automation'; title = 'COM/agent automation API'; control = ''
        tests = @(); live = 'test\Run-Flow.ps1'
    },
    [pscustomobject]@{
        id = 'dev-test-button'; title = 'Dev test button (debug builds)'; control = 'btnTest'
        tests = @('testI10n', 'testJson', 'testDict'); live = ''
    }
)

function Format-Matrix {
    $lines = @(
        '| feature | ribbon control | automated tests | documented live check |',
        '| --- | --- | --- | --- |'
    )
    foreach ($feature in $features) {
        $control = if ($feature.control) { $feature.control } else { '- (no ribbon entry)' }
        $tests = if (@($feature.tests).Count -gt 0) { (@($feature.tests) -join ', ') } else { '-' }
        $live = if ($feature.live) { '`' + $feature.live + '`' } else { '-' }
        $lines += ('| {0} | {1} | {2} | {3} |' -f $feature.title, $control, $tests, $live)
    }
    return ($lines -join "`n")
}

function Write-Result {
    param([bool]$Ok, [string]$ErrorText = '')
    Write-BanyanJsonFile -Path $ResultPath -Value ([ordered]@{
            ok        = $Ok
            checks    = @($script:checks)
            error     = $ErrorText
            timestamp = (Get-Date).ToString('o')
        })
}

$exitCode = 1
$fatalError = ''
try {
    # --- ribbon wiring ------------------------------------------------------
    $ribbonText = Get-Content -LiteralPath (Join-Path $root 'Ribbon.xml') -Raw -Encoding UTF8
    $ribbonDefinition = Get-BanyanRibbonDefinition -XmlText $ribbonText
    $ribbonControls = @($ribbonDefinition.tabs | ForEach-Object { $_.groups } | ForEach-Object { $_.buttons })
    $ribbonControlIds = @($ribbonControls | ForEach-Object { $_.id })
    Add-Check ("Ribbon.xml declares {0} controls under {1} tab(s)" -f $ribbonControls.Count, $ribbonDefinition.tabs.Count) `
        ($ribbonControls.Count -gt 0 -and $ribbonDefinition.tabs.Count -gt 0)

    $onActionMap = Get-BanyanOnActionMap -ModRibbonCallbacksPath (Join-Path $root 'src\modRibbonCallbacks.bas')
    $publicProcedures = Get-BanyanPublicProcedures -SourceRoot (Join-Path $root 'src')

    $unmappedControls = @($ribbonControlIds | Where-Object { -not $onActionMap.ContainsKey($_) })
    Add-Check "every ribbon control is dispatched by modRibbonCallbacks.OnAction" ($unmappedControls.Count -eq 0) `
        ($unmappedControls -join ', ')

    $missingHandlers = New-Object System.Collections.ArrayList
    $dispatchedIds = @($onActionMap.Keys | Where-Object { $ribbonControlIds -contains $_ })
    foreach ($controlId in $dispatchedIds) {
        $handler = [string]$onActionMap[$controlId]
        if ($handler.Length -eq 0) {
            [void]$missingHandlers.Add(("{0} has no handler" -f $controlId))
            continue
        }
        if ($handler -match '^Exit\s+Sub$') {
            # Documented legacy no-op: the control id is not in Ribbon.xml.
            continue
        }
        if (-not $publicProcedures.ContainsKey($handler)) {
            [void]$missingHandlers.Add(("{0} -> {1} is not a Public procedure" -f $controlId, $handler))
        }
    }
    Add-Check "every ribbon handler resolves to an existing Public macro" ($missingHandlers.Count -eq 0) `
        ((@($missingHandlers) -join '; '))

    $unknownCases = @($onActionMap.Keys | Where-Object { $ribbonControlIds -notcontains $_ -and $_ -ne 'btnCitationPane' })
    Add-Check "no OnAction case for a control that Ribbon.xml does not declare" ($unknownCases.Count -eq 0) `
        ($unknownCases -join ', ')

    $callbackProblems = New-Object System.Collections.ArrayList
    if ($ribbonDefinition.onLoad -ne 'OnRibbonLoad' -or -not $publicProcedures.ContainsKey('OnRibbonLoad')) {
        [void]$callbackProblems.Add("onLoad='$($ribbonDefinition.onLoad)'")
    }
    foreach ($control in $ribbonControls) {
        foreach ($callback in @($control.getLabel, $control.getVisible)) {
            if ($callback.Length -eq 0 -or -not $publicProcedures.ContainsKey($callback)) {
                [void]$callbackProblems.Add(("{0} callback '{1}'" -f $control.id, $callback))
            }
        }
    }
    Add-Check "ribbon lifecycle/label/visible callbacks resolve to Public macros" ($callbackProblems.Count -eq 0) `
        ((@($callbackProblems) -join '; '))

    # --- feature coverage ---------------------------------------------------
    $claimedControls = @($features | Where-Object { $_.control } | ForEach-Object { $_.control })
    $unclaimedControls = @($ribbonControlIds | Where-Object { $claimedControls -notcontains $_ })
    Add-Check "every ribbon control is claimed by the feature matrix" ($unclaimedControls.Count -eq 0) `
        ($unclaimedControls -join ', ')

    $unknownFeatureControls = @($claimedControls | Where-Object { $ribbonControlIds -notcontains $_ })
    Add-Check "feature matrix does not reference an undeclared ribbon control" ($unknownFeatureControls.Count -eq 0) `
        ($unknownFeatureControls -join ', ')

    # The test modules referenced by the matrix must be discovered and run by
    # test/Run-Tests.ps1 (a suite that exists but is never run is not coverage).
    $discoveredSuites = @(Get-ChildItem -LiteralPath (Join-Path $root 'test') -Filter 'test*.bas' -File |
            Where-Object {
                $text = Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8
                $text -match '(?m)^\s*Public\s+Function\s+RunTests\s*\('
            } |
            ForEach-Object { $_.BaseName } |
            Sort-Object)
    Add-Check ("Run-Tests discovers {0} test suites" -f $discoveredSuites.Count) ($discoveredSuites.Count -gt 0) `
        ($discoveredSuites -join ', ')

    $coverageProblems = New-Object System.Collections.ArrayList
    $readmePath = Join-Path $root 'README.MD'
    $readmeText = Get-Content -LiteralPath $readmePath -Raw -Encoding UTF8
    foreach ($feature in $features) {
        $tests = @($feature.tests)
        $live = [string]$feature.live
        if ($tests.Count -eq 0 -and $live.Length -eq 0) {
            [void]$coverageProblems.Add(("{0} has neither a test module nor a live check" -f $feature.id))
        }
        foreach ($testName in $tests) {
            $testPath = Join-Path $root ("test\{0}.bas" -f $testName)
            if (-not (Test-Path -LiteralPath $testPath)) {
                [void]$coverageProblems.Add(("{0} references missing test module {1}" -f $feature.id, $testName))
                continue
            }
            if ($discoveredSuites -notcontains $testName) {
                [void]$coverageProblems.Add(("{0} test module {1} is not discovered by Run-Tests.ps1" -f $feature.id, $testName))
            }
        }
        if ($live.Length -gt 0 -and -not $readmeText.Contains($live)) {
            [void]$coverageProblems.Add(("{0} live check is not documented in README.MD: {1}" -f $feature.id, $live))
        }
    }
    Add-Check "every feature has automated tests or a documented live check" ($coverageProblems.Count -eq 0) `
        ((@($coverageProblems) -join '; ') -replace '\s+', ' ')

    Write-Output ''
    Write-Output 'Feature coverage matrix:'
    Write-Output ''
    Write-Output (Format-Matrix)
}
catch {
    $fatalError = $_.Exception.Message
    Add-Check 'feature matrix runtime' $false $fatalError
}

$failCount = @($script:checks | Where-Object { -not $_.ok }).Count
$ok = ($failCount -eq 0 -and $fatalError.Length -eq 0)
Write-Result -Ok $ok -ErrorText $fatalError
Write-Output ''
Write-Output ("FEATURE MATRIX: {0} passed, {1} failed" -f (@($script:checks).Count - $failCount), $failCount)
if ($ok) { $exitCode = 0 } else { $exitCode = 1 }
exit $exitCode
