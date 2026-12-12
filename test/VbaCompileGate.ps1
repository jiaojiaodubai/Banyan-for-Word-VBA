# ============================================================================
# VbaCompileGate.ps1 - real full-project VBA compile gate for Banyan for Word.
#
# Why: VBA compiles modules on demand, so a project with an undeclared
# identifier (the timeoutMs regression in modHttp) imports cleanly and only
# fails later when the affected module is first touched from the VBE. The only
# full-project compile the VBE offers is Debug > Compile Project, and a compile
# error opens a modal dialog that blocks its COM thread. This script therefore:
#
#   1. starts its own hidden Word instance (it refuses to reuse a running one
#      and it only ever kills the WINWORD process it started);
#   2. initializes the VBE UI (CommandBars exist only after the VBE main window
#      is created), then hides Word again - the VBE keeps working;
#   3. imports every module from VbaModuleManifest.ps1 (DEV_MODE = True) into a
#      throwaway document, or opens a copy of Banyan.dotm (-Mode Dotm);
#   4. arms VbeDialogWatcher.ps1 in a child process, executes the VBE
#      Debug > Compile Project command, and decides from the watcher's dialog
#      report: dialog = compile error, no dialog within the grace window =
#      compile OK;
#   5. in Src mode (unless -SkipSelfTest) injects a synthetic module with an
#      undeclared identifier and compiles again, asserting that the watchdog
#      DOES see a compile error. A silent compile gate is worse than none.
#
# The script always exits: the parent release gate runs it as a child process
# with a hard timeout and kills the Word instance recorded in the result file if
# this script itself ever hangs.
#
# Usage:
#   powershell -ExecutionPolicy Bypass -File test/VbaCompileGate.ps1 -Mode Src
#   powershell -ExecutionPolicy Bypass -File test/VbaCompileGate.ps1 -Mode Dotm `
#       -DotmPath .\Banyan.dotm
#   (both accept -ResultPath <json> to report to the release gate)
# ============================================================================
param(
    [ValidateSet('Src', 'Dotm')]
    [string]$Mode = 'Src',

    [string]$DotmPath = '',

    [string]$ResultPath = '',

    [switch]$SkipSelfTest,

    # How long to watch for a compile-error dialog after executing the command.
    [int]$DialogGraceSeconds = 8
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '..\VbeEncodingHelpers.ps1')
. (Join-Path $PSScriptRoot 'VbeWindowHelpers.ps1')
. (Join-Path $PSScriptRoot '..\VbaModuleManifest.ps1')

$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$workRoot = Join-Path ([System.IO.Path]::GetTempPath()) ('banyan-compile-gate-' + [System.Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $workRoot | Out-Null
if (-not $ResultPath) { $ResultPath = Join-Path $workRoot 'compile-gate-result.json' }

$script:checks = New-Object System.Collections.ArrayList
$script:preExistingWordPids = @(Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$script:ownedWordPids = New-Object System.Collections.ArrayList
$word = $null
$doc = $null
$vbe = $null
$compileControl = $null
$fatalError = ''
$tempFiles = New-Object System.Collections.ArrayList

function Add-GateCheck {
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

function Write-GateResult {
    param([bool]$Ok, [string]$ErrorText = '')
    $result = [ordered]@{
        ok         = $Ok
        mode       = $Mode
        checks     = @($script:checks)
        error      = $ErrorText
        wordPids   = @($script:ownedWordPids)
        timestamp  = (Get-Date).ToString('o')
    }
    Write-BanyanJsonFile -Path $ResultPath -Value $result
}

function Get-NewWordPids {
    return @(Get-Process WINWORD -ErrorAction SilentlyContinue |
            Select-Object -ExpandProperty Id |
            Where-Object { $_ -notin $script:preExistingWordPids })
}

# The Word automation instance we just created must be identifiable: a WINWORD
# process that did not exist before AND whose main window appeared after the
# COM object was created. Never guess - killing a user's Word would lose work.
function Get-OwnedWordProcessId {
    param([int]$TimeoutSeconds = 15)
    $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
    while ((Get-Date) -lt $deadline) {
        $newPids = Get-NewWordPids
        if ($newPids.Count -eq 1) { return [int]$newPids[0] }
        if ($newPids.Count -gt 1) {
            throw ("Ambiguous Word process ownership: {0} new WINWORD processes appeared. Close all Word windows and rerun the gate." -f ($newPids -join ', '))
        }
        Start-Sleep -Milliseconds 250
    }
    throw "The gate could not identify the Word automation instance it started. Close all Word windows and rerun the gate."
}

function Initialize-Vbe {
    param($WordApplication)
    $deadline = (Get-Date).AddSeconds(30)
    $lastError = ''
    while ((Get-Date) -lt $deadline) {
        try {
            $script:vbe = $WordApplication.VBE
            $script:vbe.MainWindow.Visible = $true
            return $true
        }
        catch {
            $lastError = $_.Exception.Message
            Start-Sleep -Milliseconds 500
        }
    }
    throw ("The VBE never became available: {0}. Enable Word trust access to the VBA project object model." -f $lastError)
}

# Find VBE Debug > Compile Project by caption (English "Compile Project",
# Simplified Chinese "编译 Project"), falling back to the stable command id.
function Get-CompileProjectControl {
    param($Vbe)
    $menubar = @($Vbe.CommandBars | Where-Object { $_.Type -eq 1 })[0]
    if ($null -ne $menubar) {
        foreach ($popup in $menubar.Controls) {
            if ($popup.Type -ne 10) { continue }
            foreach ($control in $popup.Controls) {
                if ($control.Caption -match '(?i)compile|\u7F16\u8BD1') {
                    if ($control.Id -eq 578 -or $control.Caption -match '(?i)project|\u5DE5\u7A0B') {
                        return $control
                    }
                }
            }
        }
    }
    foreach ($bar in @($Vbe.CommandBars)) {
        foreach ($control in @($bar.Controls)) {
            if ($control.Id -eq 578) { return $control }
        }
    }
    throw "VBE Debug > Compile Project command was not found."
}

function Get-CompileControlCaption {
    param($Control)
    try { return [string]$Control.Caption } catch { return '' }
}

function Invoke-CompileAndWait {
    param(
        $Control,
        [int]$WordPid,
        [string]$Label,
        [int]$GraceSeconds
    )

    $dialogPath = Join-Path $workRoot ("dialog-$Label-" + [System.Guid]::NewGuid().ToString('N') + '.json')
    $stdoutPath = "$dialogPath.out"
    $stderrPath = "$dialogPath.err"
    $watcherArguments = @(
        '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
        '-File', (Join-Path $PSScriptRoot 'VbeDialogWatcher.ps1'),
        '-WordPid', [string]$WordPid,
        '-ResultPath', $dialogPath,
        '-TimeoutSeconds', [string]([Math]::Max($GraceSeconds + 4, 8))
    )
    $watcher = Start-Process -FilePath 'powershell' -ArgumentList $watcherArguments `
        -PassThru -WindowStyle Hidden -RedirectStandardOutput $stdoutPath -RedirectStandardError $stderrPath

    try {
        # Arm the watcher first: it must be polling before the command runs.
        $readyPath = "$dialogPath.ready"
        $armDeadline = (Get-Date).AddSeconds(20)
        while ((Get-Date) -lt $armDeadline -and -not (Test-Path -LiteralPath $readyPath)) {
            if ($watcher.HasExited) { break }
            Start-Sleep -Milliseconds 100
        }
        if (-not (Test-Path -LiteralPath $readyPath)) {
            throw "The compile-error watchdog did not start in time."
        }

        $Control.Execute()

        # Compile Project returns immediately. Watch for the error dialog for a
        # bounded grace window; the watcher dismisses it once it is found.
        $dialog = $null
        $watchDeadline = (Get-Date).AddSeconds($GraceSeconds)
        while ((Get-Date) -lt $watchDeadline) {
            if (Test-Path -LiteralPath $dialogPath) {
                try {
                    $reported = Get-Content -LiteralPath $dialogPath -Raw -Encoding UTF8 | ConvertFrom-Json
                }
                catch { $reported = $null }
                if ($null -ne $reported -and $reported.found) {
                    $dialog = $reported
                    break
                }
            }
            if ($watcher.HasExited) { break }
            Start-Sleep -Milliseconds 120
        }

        $text = ''
        if ($null -ne $dialog) {
            $text = (@($dialog.texts) -join "`r`n")
            # Make sure the watcher got to dismiss it before the gate reuses COM.
            if (-not $watcher.HasExited) { $null = $watcher.WaitForExit(10000) }
            $remaining = @(Find-BanyanDialog -ProcessId @($WordPid))
            foreach ($leftover in $remaining) { Close-BanyanDialog -DialogHandle $leftover.Handle }
        }
        return [pscustomobject]@{
            dialogFound = ($null -ne $dialog)
            title       = $(if ($null -ne $dialog) { [string]$dialog.title } else { '' })
            text        = $text
        }
    }
    finally {
        if (-not $watcher.HasExited) { Stop-Process -Id $watcher.Id -Force -ErrorAction SilentlyContinue }
        Remove-Item -LiteralPath $dialogPath, "$dialogPath.ready" -Force -ErrorAction SilentlyContinue
    }
}

function Import-ShippedModules {
    # Compile the shipped module set (src + the test modules packaged inside
    # Banyan.dotm): modTest.RunAllTests references the shipped test modules, so
    # compiling src alone would produce a "Variable not defined" error that the
    # real artifact does not have.
    param($WordApplication, $Document)
    $project = $Document.VBProject
    foreach ($relativePath in $BanyanDotmModuleFiles) {
        $sourcePath = Join-Path $root $relativePath
        if (-not (Test-Path -LiteralPath $sourcePath)) { throw "Missing source module: $relativePath" }
        $text = Get-VbeImportText $sourcePath
        $extension = [System.IO.Path]::GetExtension($relativePath).ToLowerInvariant()
        if ($extension -eq '.bas') {
            $moduleName = [System.IO.Path]::GetFileNameWithoutExtension($relativePath)
            $text = Assert-BasAttributeHeader $text $moduleName
            if ($moduleName -eq 'modTest') { $text = Set-VbeDevModeConstant $text $true }
        }
        $targetPath = Join-Path $workRoot (([System.IO.Path]::GetFileNameWithoutExtension($relativePath)) + $extension)
        Write-VbeImportText $targetPath $text
        if ($extension -eq '.frm') { Copy-VbeFrmBinary $sourcePath $targetPath }
        [void]$project.VBComponents.Import($targetPath)
    }
    return $project
}

function Write-SyntheticBrokenModule {
    $text = "Attribute VB_Name = `"modCompileSelfTest`"`r`n" +
    "Option Explicit`r`n" +
    "Public Sub BanyanCompileSelfTest()`r`n" +
    "    banyanUndeclaredCompileProbe = 1`r`n" +
    "End Sub`r`n"
    $targetPath = Join-Path $workRoot 'modCompileSelfTest.bas'
    Write-VbeImportText $targetPath $text
    return $targetPath
}

$exitCode = 1
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    $word.DisplayAlerts = 0

    $ownedWordPid = Get-OwnedWordProcessId
    [void]$script:ownedWordPids.Add($ownedWordPid)
    Write-Output ("[INFO] compile gate Word pid: {0} (mode {1})" -f $ownedWordPid, $Mode)

    Initialize-Vbe $word | Out-Null
    # The VBE CommandBars only exist after the VBE main window was created; Word
    # itself can stay invisible from here on.
    $word.Visible = $false
    Start-Sleep -Milliseconds 400

    $compileControl = Get-CompileProjectControl $vbe
    $compileCaption = Get-CompileControlCaption $compileControl
    Add-GateCheck ("VBE Debug > Compile Project command found ({0})" -f $compileCaption) $true

    if ($Mode -eq 'Dotm') {
        if (-not $DotmPath) { $DotmPath = Join-Path $root 'Banyan.dotm' }
        if (-not (Test-Path -LiteralPath $DotmPath)) { throw "Banyan.dotm not found: $DotmPath" }
        $dotmCopy = Join-Path $workRoot 'Banyan.dotm'
        Copy-Item -LiteralPath $DotmPath -Destination $dotmCopy -Force
        [void]$tempFiles.Add($dotmCopy)
        $doc = $word.Documents.Open($dotmCopy, $false, $false, $false)
        Add-GateCheck ("opened artifact {0}" -f [System.IO.Path]::GetFileName($DotmPath)) $true
    }
    else {
        $doc = $word.Documents.Add()
        $doc.Content.Text = "Banyan compile gate document. "
        $project = Import-ShippedModules $word $doc
        $expectedCount = @($BanyanDotmModuleFiles).Count
        Add-GateCheck ("imported {0} shipped modules (src + packaged tests)" -f $expectedCount) ($project.VBComponents.Count -ge $expectedCount)
    }

    # --- full-project compile ------------------------------------------------
    $cleanCompile = Invoke-CompileAndWait -Control $compileControl -WordPid $ownedWordPid `
        -Label 'clean' -GraceSeconds $DialogGraceSeconds
    if ($cleanCompile.dialogFound) {
        Add-GateCheck "full-project compile (real Debug > Compile Project)" $false `
            ("compile error dialog: {0} :: {1}" -f $cleanCompile.title, ($cleanCompile.text -replace '\s+', ' '))
    }
    else {
        Add-GateCheck "full-project compile (real Debug > Compile Project)" $true "no compile error dialog"
    }

    # --- negative control ----------------------------------------------------
    # Only meaningful when the clean compile itself passed: if the project is
    # already broken the dialog proves nothing about the watchdog's precision.
    if ($Mode -eq 'Src' -and -not $SkipSelfTest) {
        if ($cleanCompile.dialogFound) {
            Add-GateCheck "negative control: undeclared identifier is reported as a compile error" $false `
                "skipped - the clean compile already failed, fix that first"
        }
        else {
            $brokenPath = Write-SyntheticBrokenModule
            $brokenComponent = $doc.VBProject.VBComponents.Import($brokenPath)
            $selfTest = Invoke-CompileAndWait -Control $compileControl -WordPid $ownedWordPid `
                -Label 'selftest' -GraceSeconds $DialogGraceSeconds
            if ($selfTest.dialogFound) {
                $snippet = ($selfTest.text -replace '\s+', ' ')
                if ($snippet.Length -gt 160) { $snippet = $snippet.Substring(0, 160) + '...' }
                Add-GateCheck "negative control: undeclared identifier is reported as a compile error" $true $snippet
            }
            else {
                Add-GateCheck "negative control: undeclared identifier is reported as a compile error" $false `
                    "the gate did not detect the synthetic compile error - the compile gate would silently pass broken projects"
            }
            try { $doc.VBProject.VBComponents.Remove($brokenComponent) } catch { }
        }
    }

    # --- the project is still usable after the compile -----------------------
    try {
        $componentCount = $doc.VBProject.VBComponents.Count
        Add-GateCheck "VBE project still responsive after compile" ($componentCount -gt 0) ("{0} components" -f $componentCount)
    }
    catch {
        Add-GateCheck "VBE project still responsive after compile" $false $_.Exception.Message
    }
}
catch {
    $fatalError = $_.Exception.Message
    Add-GateCheck "compile gate runtime" $false $fatalError
}
finally {
    try { if ($word -and $vbe) { $vbe.MainWindow.Visible = $false } } catch { }
    try {
        if ($word) {
            while ($word.Documents.Count -gt 0) { $word.Documents.Item(1).Close(0) | Out-Null }
            $word.Quit() | Out-Null
        }
    }
    catch { }
    try {
        if ($word) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    }
    catch { }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    Start-Sleep -Milliseconds 800

    foreach ($ownedPid in @($script:ownedWordPids)) {
        $process = Get-Process -Id $ownedPid -ErrorAction SilentlyContinue
        if ($null -ne $process) {
            Stop-Process -Id $ownedPid -Force -ErrorAction SilentlyContinue
            Write-Output ("[INFO] force-killed gate-owned Word pid {0}" -f $ownedPid)
        }
    }
    Start-Sleep -Milliseconds 500

    $failCount = @($script:checks | Where-Object { -not $_.ok }).Count
    $ok = ($failCount -eq 0 -and $fatalError.Length -eq 0)
    Write-GateResult -Ok $ok -ErrorText $fatalError
    Write-Output ("COMPILE GATE {0}: {1} passed, {2} failed" -f ($Mode.ToUpperInvariant()), (@($script:checks).Count - $failCount), $failCount)
    if ($ok) { $exitCode = 0 } else { $exitCode = 1 }
}

foreach ($path in @($tempFiles)) {
    if (Test-Path -LiteralPath $path) {
        try { [System.IO.File]::SetAttributes($path, [System.IO.FileAttributes]::Normal) } catch { }
    }
}
for ($attempt = 1; $attempt -le 3; $attempt++) {
    Remove-Item -LiteralPath $workRoot -Recurse -Force -ErrorAction SilentlyContinue
    if (-not (Test-Path -LiteralPath $workRoot)) { break }
    Start-Sleep -Milliseconds 300
}
exit $exitCode
