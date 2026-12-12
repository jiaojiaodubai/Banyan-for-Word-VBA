# ============================================================================
# Run-Tests.ps1 - Full-suite test runner for Banyan (dev gate).
#
# Mirrors the "lint + mocha" habit from TS projects: after code changes, run
# this script. It injects ALL src modules plus ALL discovered test modules
# (test\test*.bas exposing Public Function RunTests) into a throwaway Word
# document through COM, runs every test module's RunTests(), and reports the
# aggregate. Exits non-zero if any test fails.
#
# Test suites are discovered from the test\ directory instead of a hardcoded
# subset, so a new test module cannot be added but silently never run. The
# document-mutating suite (testField) always runs last.
#
# The gate always runs the DEBUG configuration: modTest.bas is imported with
# DEV_MODE = True (see Set-VbeDevModeConstant) so DiagnosticsReraiseIfDev is
# active and swallowed business bugs surface as loud test failures.
#
# Usage:  powershell -ExecutionPolicy Bypass -File .\test\Run-Tests.ps1
# ============================================================================
$ErrorActionPreference = 'Stop'
$helperPath = Join-Path $PSScriptRoot "..\VbeEncodingHelpers.ps1"
. $helperPath
. (Join-Path $PSScriptRoot "..\VbaModuleManifest.ps1")

$root = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$importRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("banyan-tests-" + [System.Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $importRoot | Out-Null

# Packaged modules (src) that the tests depend on.
$srcFiles = @($BanyanSrcModuleFiles)

# Test modules, auto-discovered in run order. testField mutates the document,
# so it always runs last; the others stay in stable name order.
$discoveredTestFiles = @(Get-ChildItem -LiteralPath (Join-Path $root "test") -Filter "test*.bas" -File |
        Where-Object {
            $text = Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8
            $text -match '(?m)^\s*Public\s+Function\s+RunTests\s*\('
        } |
        Sort-Object Name)
$testModules = @($discoveredTestFiles |
        Where-Object { $_.BaseName -ne $BanyanDocMutatingTestSuite } |
        ForEach-Object { $_.BaseName }) +
    @($discoveredTestFiles |
        Where-Object { $_.BaseName -eq $BanyanDocMutatingTestSuite } |
        ForEach-Object { $_.BaseName })

if ($testModules.Count -eq 0) {
    Write-Output "ERROR: no test suites discovered under test\ (expected Public Function RunTests)."
    exit 1
}
Write-Output ("Discovered {0} test suites: {1}" -f $testModules.Count, ($testModules -join ", "))

function Import-VbaModule([string]$relPath) {
    $sourcePath = Join-Path $root $relPath
    $targetPath = Join-Path $importRoot ([System.IO.Path]::GetFileName($relPath))
    $text = Get-VbeImportText $sourcePath
    if ($relPath.EndsWith(".bas") -and $text -notmatch "Attribute VB_Name") {
        $name = [System.IO.Path]::GetFileNameWithoutExtension($relPath)
        $text = "Attribute VB_Name = `"$name`"`r`n" + $text
    }
    # The dev gate always runs the DEBUG configuration: force DEV_MODE = True
    # in the imported modTest.bas so the dev-mode error policy
    # (DiagnosticsReraiseIfDev) is active and swallowed bugs fail loudly.
    if ($relPath -eq "src\modTest.bas") {
        $text = Set-VbeDevModeConstant $text $true
    }
    Write-VbeImportText $targetPath $text
    # A UserForm needs its sibling .frx binary next to the temp .frm, otherwise
    # VBComponents.Import fails with a generic "error occurred while opening
    # the file" message.
    if ($relPath.EndsWith(".frm")) {
        Copy-VbeFrmBinary $sourcePath $targetPath
    }
    Write-Host "Importing $relPath"
    $script:vbProject.VBComponents.Import($targetPath) | Out-Null
}

# Word processes that exist before this script starts. Anything with the
# /Automation flag that appears AFTER this point is ours and MUST be killed
# in the finally block (a blocked Quit() would otherwise leave it behind).
$script:preExistingWordPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Add()
    $doc.Content.Text = "Banyan test doc. "
    $script:vbProject = $doc.VBProject

    Write-Host "=== Injecting source modules ==="
    foreach ($rel in $srcFiles) { Import-VbaModule $rel }
    Write-Host ""

    Write-Host "=== Injecting test modules ==="
    foreach ($m in $testModules) { Import-VbaModule "test\$m.bas" }
    Write-Host ""

    # --- Run every test module ---
    $allReports = ""
    $totalPass = 0
    $totalFail = 0
    foreach ($m in $testModules) {
        Write-Host "Running $m.RunTests() ..."
        try {
            $report = $word.Run("$m.RunTests")
        } catch {
            $report = "[FAIL] $m - could not run: $($_.Exception.Message)`n"
        }
        $allReports += $report + "`n"

        $passCount = ([regex]::Matches($report, "\[PASS\]")).Count
        $failCount = ([regex]::Matches($report, "\[FAIL\]")).Count
        $totalPass += $passCount
        $totalFail += $failCount
        Write-Host ("  PASS: {0}  FAIL: {1}" -f $passCount, $failCount)
    }

    Write-Output ""
    Write-Output "==================== FULL TEST REPORT ===================="
    Write-Output $allReports
    Write-Output ("SUITES: {0}" -f $testModules.Count)
    Write-Output ("TOTAL  PASS: {0}  FAIL: {1}" -f $totalPass, $totalFail)

    $leftover = "fields: " + $doc.Fields.Count + ", footnotes: " + $doc.Footnotes.Count + ", endnotes: " + $doc.Endnotes.Count
    Write-Output ("Leftover in doc after tests: " + $leftover)

    if ($totalFail -gt 0) {
        Write-Output ""
        Write-Output "*** TEST FAILURES DETECTED - fix before committing ***"
        exit 1
    }
    Write-Output ""
    Write-Output "ALL TESTS PASSED"
    exit 0
} catch {
    Write-Output ("ERROR: " + $_.Exception.Message)
    Write-Output $_.ScriptStackTrace
    exit 1
} finally {
    # Robust cleanup: never leave Word (or a stray blank document) behind,
    # even if a step above threw before $doc was assigned. Each step is
    # guarded so a failure in one cannot skip the others.
    try {
        if ($word) {
            while ($word.Documents.Count -gt 0) {
                $word.Documents.Item(1).Close(0) | Out-Null
            }
            $word.Quit()
        }
    } catch {}
    try {
        if ($word) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()

    # Force-kill any Word automation instance this script spawned whose
    # Quit() did not complete (e.g. a modal dialog blocked it). Only touch
    # processes that did not exist before we started.
    $currentWordPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $leftoverPids = @($currentWordPids | Where-Object { $_ -notin $script:preExistingWordPids })
    foreach ($pidToKill in $leftoverPids) {
        Stop-Process -Id $pidToKill -Force -ErrorAction SilentlyContinue
    }
    Start-Sleep -Milliseconds 500
    $remaining = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    if ($remaining.Count -gt 0) {
        Write-Warning "WINWORD processes still present after cleanup: $($remaining -join ', ') - inspect manually."
    } else {
        Write-Host "Cleanup OK: no WINWORD processes left."
    }

    Remove-Item -Recurse -Force $importRoot -ErrorAction SilentlyContinue
}
