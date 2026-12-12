# ============================================================================
# Verify-Release.ps1 - pre-release gate for Banyan for Word.
#
# Single entry point (the command is referenced by the parent repository's
# release docs):
#
#   powershell -ExecutionPolicy Bypass -File test/Verify-Release.ps1
#
# It exits 0 only when every stage passes:
#
#   1. environment ......... Word installed, VBE object-model trust enabled
#   2. static feature matrix Ribbon control -> handler -> Public macro wiring,
#                            plus the feature coverage matrix
#                            (test\Test-FeatureMatrix.ps1)
#   3. dotm consistency .... committed Banyan.dotm modules/customUI/form match
#                            src/ and Ribbon.xml (test\Test-DotmConsistency.ps1)
#   4. compile src ......... real VBE Debug > Compile Project of the shipped
#                            module set with a negative control
#                            (test\VbaCompileGate.ps1 -Mode Src)
#   5. compile dotm ........ same full-project compile for the committed artifact
#                            (test\VbaCompileGate.ps1 -Mode Dotm)
#   6. VBA test suites ..... every discovered test/test*.bas suite
#                            (test\Run-Tests.ps1)
#
# Every Word-touching stage runs as a child process with a hard timeout. A
# hung child (modal dialog, COM deadlock) is killed, its watchdog-reported
# compile dialog text is printed when available, and only WINWORD processes
# that appeared after the gate started are force-killed. Temp files are
# removed on exit.
# ============================================================================
param(
    [switch]$SkipCompile,
    [switch]$SkipDotm
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$workRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('banyan-verify-release-' + [System.Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workRoot | Out-Null

$powerShellEdition = if ($PSVersionTable.PSEdition -eq 'Core') { 'pwsh.exe' } else { 'powershell.exe' }
$powerShellExe = Join-Path $PSHOME $powerShellEdition
if (-not (Test-Path -LiteralPath $powerShellExe)) { $powerShellExe = 'powershell.exe' }

$script:preExistingWordPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$script:stageResults = New-Object System.Collections.ArrayList
$script:startedAt = Get-Date

function Write-Line {
    param([string]$Text = '')
    # Host output, not the pipeline: stage functions return result objects and
    # their progress lines must not be captured as part of that return value.
    Write-Host $Text
}

function Get-NewWordProcessIds {
    return @(Get-Process WINWORD -ErrorAction SilentlyContinue |
            Select-Object -ExpandProperty Id |
            Where-Object { $_ -notin $script:preExistingWordPids })
}

function Stop-NewWordProcesses {
    $killed = 0
    foreach ($wordPid in @(Get-NewWordProcessIds)) {
        $process = Get-Process -Id $wordPid -ErrorAction SilentlyContinue
        if ($null -ne $process) {
            Stop-Process -Id $wordPid -Force -ErrorAction SilentlyContinue
            $killed++
        }
    }
    if ($killed -gt 0) {
        Start-Sleep -Milliseconds 500
        Write-Line ("[INFO] force-killed {0} leftover Word process(es) started by the gate" -f $killed)
    }
}

# Quote one argument for the .NET ProcessStartInfo.Arguments string (called
# from Windows PowerShell 5.1, so there is no ArgumentList property).
function ConvertTo-QuotedArgument {
    param([string]$Value)
    if ($Value -match '[\s"]') {
        return '"' + ($Value -replace '"', '\"') + '"'
    }
    return $Value
}

# Run one gate stage as a child process with a watchdog. The child's stdout is
# captured, printed, and scanned for its PASS/FAIL summary; the process is
# killed on timeout and the stage fails.
#
# Uses System.Diagnostics.Process rather than Start-Process -PassThru: in
# Windows PowerShell 5.1 the Start-Process object reports an empty ExitCode
# when the child's output is redirected, which would silently fail the gate.
function Invoke-GateStage {
    param(
        [string]$Name,
        [string]$ScriptPath,
        [string[]]$ScriptArguments = @(),
        [int]$TimeoutSeconds = 300
    )

    $scriptDisplay = $ScriptPath
    $stdoutPath = Join-Path $workRoot ($Name + '.out.log')
    $stderrPath = Join-Path $workRoot ($Name + '.err.log')
    $argumentList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $ScriptPath) + $ScriptArguments
    Write-Line ''
    Write-Line ("=== stage: {0} ({1}) ===" -f $Name, $scriptDisplay)
    $startedAt = Get-Date

    $startInfo = New-Object System.Diagnostics.ProcessStartInfo
    $startInfo.FileName = $powerShellExe
    $startInfo.Arguments = (($argumentList | ForEach-Object { ConvertTo-QuotedArgument ([string]$_) }) -join ' ')
    $startInfo.RedirectStandardOutput = $true
    $startInfo.RedirectStandardError = $true
    $startInfo.UseShellExecute = $false
    $startInfo.CreateNoWindow = $true
    # Child Windows PowerShell encodes redirected output with the system ANSI
    # code page (the VBE dialog text is localized, e.g. Chinese), so decode the
    # pipe the same way instead of assuming UTF-8.
    $startInfo.StandardOutputEncoding = [System.Text.Encoding]::Default
    $startInfo.StandardErrorEncoding = [System.Text.Encoding]::Default

    $process = [System.Diagnostics.Process]::Start($startInfo)
    $stdoutTask = $process.StandardOutput.ReadToEndAsync()
    $stderrTask = $process.StandardError.ReadToEndAsync()
    $completed = $process.WaitForExit($TimeoutSeconds * 1000)

    $passCount = 0
    $failCount = 0
    $exitCode = $null
    if (-not $completed) {
        try { $process.Kill() } catch { }
        Start-Sleep -Milliseconds 500
        Stop-NewWordProcesses
        Write-Line ("[FAIL] stage {0}: timed out after {1}s (possible modal dialog or COM deadlock)" -f $Name, $TimeoutSeconds)
        $failCount = 1
    }
    else {
        try { $process.WaitForExit() } catch { }
        $exitCode = $process.ExitCode
        $stdoutText = ''
        $stderrText = ''
        try { $stdoutText = $stdoutTask.Result } catch { }
        try { $stderrText = $stderrTask.Result } catch { }
        [System.IO.File]::WriteAllText($stdoutPath, $stdoutText, (New-Object System.Text.UTF8Encoding($false)))
        [System.IO.File]::WriteAllText($stderrPath, $stderrText, (New-Object System.Text.UTF8Encoding($false)))

        $outputLines = @($stdoutText -split "`r?`n" | Where-Object { $_.Length -gt 0 })
        foreach ($line in $outputLines) { Write-Line $line }
        $passCount = @($outputLines | Where-Object { $_ -match '^\[PASS\]' }).Count
        $failCount = @($outputLines | Where-Object { $_ -match '^\[FAIL\]' }).Count
        if ($stderrText.Trim().Length -gt 0) {
            foreach ($line in @($stderrText -split "`r?`n" | Where-Object { $_.Length -gt 0 })) {
                Write-Line ('[stderr] ' + $line)
            }
        }
        if ($exitCode -ne 0) {
            $failCount = [Math]::Max($failCount, 1)
            Write-Line ("[FAIL] stage {0}: exited {1}" -f $Name, $exitCode)
        }
        else {
            Write-Line ("[PASS] stage {0}" -f $Name)
        }
    }

    $duration = [Math]::Round(((Get-Date) - $startedAt).TotalSeconds, 1)
    $ok = ($completed -and $exitCode -eq 0)
    $result = [pscustomobject]@{
        name     = $Name
        ok       = $ok
        passes   = $passCount
        failures = $failCount
        seconds  = $duration
        log      = $stdoutPath
    }
    [void]$script:stageResults.Add($result)
    return $result
}

function Add-EnvironmentCheck {
    param([string]$Name, [bool]$Ok, [string]$Detail = '')
    $tag = if ($Ok) { '[PASS]' } else { '[FAIL]' }
    if ($Detail.Length -gt 0) {
        Write-Line ("{0} {1} - {2}" -f $tag, $Name, $Detail)
    }
    else {
        Write-Line ("{0} {1}" -f $tag, $Name)
    }
    [void]$script:stageResults.Add([pscustomobject]@{
            name     = 'environment.' + $Name
            ok       = $Ok
            passes   = $(if ($Ok) { 1 } else { 0 })
            failures = $(if ($Ok) { 0 } else { 1 })
            seconds  = 0
            log      = ''
        })
}

$exitCode = 1
try {
    Write-Line '================================================================'
    Write-Line ' Banyan for Word - pre-release gate'
    Write-Line (" Repository: {0}" -f $root)
    Write-Line (" Command:    powershell -ExecutionPolicy Bypass -File test/Verify-Release.ps1")
    Write-Line '================================================================'

    # --- stage 0: environment ------------------------------------------------
    Write-Line ''
    Write-Line '=== stage: environment ==='
    $wordProcessPath = ''
    try {
        $wordProcess = Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($null -ne $wordProcess) { $wordProcessPath = [string]$wordProcess.Path }
    }
    catch { }
    $wordInstall = $null
    foreach ($registryPath in @(
            'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe',
            'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Winword.exe')) {
        if (Test-Path -LiteralPath $registryPath) {
            $wordInstall = [string](Get-Item -LiteralPath $registryPath).GetValue('')
            break
        }
    }
    Add-EnvironmentCheck 'Microsoft Word is installed' ($null -ne $wordInstall -or $wordProcessPath.Length -gt 0) `
        $(if ($wordInstall) { $wordInstall } else { $wordProcessPath })

    $accessVbom = $null
    foreach ($officeVersion in @('16.0', '15.0', '14.0')) {
        $securityPath = "HKCU:\Software\Microsoft\Office\$officeVersion\Word\Security"
        if (Test-Path -LiteralPath $securityPath) {
            $accessVbom = (Get-ItemProperty -LiteralPath $securityPath -ErrorAction SilentlyContinue).AccessVBOM
            break
        }
    }
    Add-EnvironmentCheck 'VBE object-model trust is enabled (AccessVBOM=1)' ($accessVbom -eq 1) `
        $(if ($null -ne $accessVbom) { "AccessVBOM=$accessVbom" } else { 'AccessVBOM not set - enable Word Options > Trust Center > Macro Settings > Trust access to the VBA project object model' })

    if ($script:preExistingWordPids.Count -gt 0) {
        Write-Line ("[INFO] Word is already running (pid {0}); the gate starts its own instance and only kills the one it starts." -f ($script:preExistingWordPids -join ', '))
    }

    # --- stages --------------------------------------------------------------
    Invoke-GateStage -Name 'feature-matrix' `
        -ScriptPath (Join-Path $PSScriptRoot 'Test-FeatureMatrix.ps1') `
        -ScriptArguments @('-ResultPath', (Join-Path $workRoot 'feature-matrix.json')) `
        -TimeoutSeconds 120 | Out-Null

    if (-not $SkipDotm) {
        Invoke-GateStage -Name 'dotm-consistency' `
            -ScriptPath (Join-Path $PSScriptRoot 'Test-DotmConsistency.ps1') `
            -ScriptArguments @('-ResultPath', (Join-Path $workRoot 'dotm-consistency.json')) `
            -TimeoutSeconds 300 | Out-Null
    }

    if (-not $SkipCompile) {
        Invoke-GateStage -Name 'compile-src' `
            -ScriptPath (Join-Path $PSScriptRoot 'VbaCompileGate.ps1') `
            -ScriptArguments @('-Mode', 'Src', '-ResultPath', (Join-Path $workRoot 'compile-src.json')) `
            -TimeoutSeconds 300 | Out-Null

        if (-not $SkipDotm) {
            Invoke-GateStage -Name 'compile-dotm' `
                -ScriptPath (Join-Path $PSScriptRoot 'VbaCompileGate.ps1') `
                -ScriptArguments @('-Mode', 'Dotm', '-DotmPath', (Join-Path $root 'Banyan.dotm'), '-ResultPath', (Join-Path $workRoot 'compile-dotm.json')) `
                -TimeoutSeconds 300 | Out-Null
        }
    }

    Invoke-GateStage -Name 'vba-suites' `
        -ScriptPath (Join-Path $PSScriptRoot 'Run-Tests.ps1') `
        -TimeoutSeconds 900 | Out-Null

    # --- summary -------------------------------------------------------------
    Write-Line ''
    Write-Line '================================================================'
    Write-Line ' RELEASE GATE SUMMARY'
    Write-Line '================================================================'
    $stageFailures = 0
    $totalPasses = 0
    $totalFailures = 0
    foreach ($stage in @($script:stageResults)) {
        $totalPasses += [int]$stage.passes
        $totalFailures += [int]$stage.failures
        if (-not $stage.ok) { $stageFailures++ }
        $status = if ($stage.ok) { 'PASS' } else { 'FAIL' }
        Write-Line ("[{0}] {1} - {2} passed, {3} failed{4}" -f $status, $stage.name, $stage.passes, $stage.failures,
            $(if ($stage.seconds -gt 0) { " ({0}s)" -f $stage.seconds } else { '' }))
    }
    Write-Line ''
    Write-Line ("Checks: {0} passed, {1} failed across {2} stage(s)" -f $totalPasses, $totalFailures, @($script:stageResults).Count)
    $elapsed = [Math]::Round(((Get-Date) - $script:startedAt).TotalSeconds, 1)
    Write-Line ("Elapsed: {0}s" -f $elapsed)

    if ($stageFailures -eq 0) {
        Write-Line ''
        Write-Line 'RELEASE GATE PASSED'
        $exitCode = 0
    }
    else {
        Write-Line ''
        Write-Line ('RELEASE GATE FAILED: {0} stage(s) failed' -f $stageFailures)
        $exitCode = 1
    }
}
catch {
    Write-Line ('RELEASE GATE ERROR: ' + $_.Exception.Message)
    Write-Line $_.ScriptStackTrace
    $exitCode = 1
}
finally {
    Stop-NewWordProcesses
    $remainingWordPids = @(Get-NewWordProcessIds)
    if ($remainingWordPids.Count -gt 0) {
        Write-Line ("[WARN] Word processes still present after cleanup: {0} - inspect manually." -f ($remainingWordPids -join ', '))
    }
    else {
        Write-Line '[INFO] Cleanup OK: no Word processes left from this gate run.'
    }

    for ($attempt = 1; $attempt -le 3; $attempt++) {
        Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
        if (-not (Test-Path -LiteralPath $workRoot)) { break }
        Start-Sleep -Milliseconds 300
    }
    if (Test-Path -LiteralPath $workRoot) {
        Write-Line ("[WARN] Temporary directory could not be removed: {0}" -f $workRoot)
    }
}

exit $exitCode
