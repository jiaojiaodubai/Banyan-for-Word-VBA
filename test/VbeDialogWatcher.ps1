# ============================================================================
# VbeDialogWatcher.ps1 - watchdog for the VBE "Compile Project" command.
#
# The VBE compile is asynchronous: CommandBarControl.Execute() returns before
# the compiler runs. On success nothing visible happens; on failure the VBE
# opens a modal "#32770 / Microsoft Visual Basic for Applications" dialog that
# blocks the Word instance's VBE thread. A caller that only waits for the
# dialog would hang, so the compile gate starts this watcher in a separate
# process BEFORE executing the command:
#
#   1. the watcher writes <ResultPath>.ready so the gate knows it is armed;
#   2. the gate executes Debug > Compile Project;
#   3. the watcher polls the target Word process for the compile dialog, reads
#      its text into <ResultPath> as JSON, then dismisses it (OK) so the Word
#      instance can be cleaned up;
#   4. if no dialog appears before -TimeoutSeconds the watcher writes
#      { found: false } and exits.
#
# Usage (internal to VbaCompileGate.ps1):
#   powershell -NoProfile -File VbeDialogWatcher.ps1 -WordPid 1234 `
#       -ResultPath C:\Temp\compile-dialog.json -TimeoutSeconds 10
# ============================================================================
param(
    [Parameter(Mandatory = $true)][int]$WordPid,
    [Parameter(Mandatory = $true)][string]$ResultPath,
    [int]$TimeoutSeconds = 10
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'VbeWindowHelpers.ps1')

# The VBE/product title is not localized on zh-CN Office (it stays
# "Microsoft Visual Basic for Applications"); the Chinese caption tokens are
# only used as a fallback.
$titlePattern = '(?i)visual basic|\u7F16\u8BD1'

$readyPath = "$ResultPath.ready"
Write-BanyanJsonFile -Path $readyPath -Value @{ ready = $true; wordPid = $WordPid }

$deadline = (Get-Date).AddSeconds($TimeoutSeconds)
$dialog = $null
$matchedTitle = $false
while ((Get-Date) -lt $deadline) {
    $candidates = @(Find-BanyanDialog -ProcessId @($WordPid))
    if ($candidates.Count -gt 0) {
        $preferred = @($candidates | Where-Object { $_.Title -match $titlePattern })
        if ($preferred.Count -gt 0) {
            $dialog = $preferred[0]
            $matchedTitle = $true
        }
        else {
            # A modal dialog owned by the Word instance during a compile is the
            # compile dialog even when its title is localized differently.
            $dialog = $candidates[0]
        }
        break
    }
    Start-Sleep -Milliseconds 150
}

if ($null -eq $dialog) {
    Write-BanyanJsonFile -Path $ResultPath -Value @{
        found    = $false
        wordPid  = $WordPid
        title    = ''
        titleMatched = $false
        texts    = @()
        dismissed = $false
    }
    exit 2
}

$texts = @(Get-BanyanDialogText -DialogHandle $dialog.Handle)
Write-BanyanJsonFile -Path $ResultPath -Value @{
    found    = $true
    wordPid  = $WordPid
    title    = $dialog.Title
    titleMatched = $matchedTitle
    texts    = $texts
    dismissed = $false
}

Close-BanyanDialog -DialogHandle $dialog.Handle
Start-Sleep -Milliseconds 400

$stillOpen = @(Find-BanyanDialog -ProcessId @($WordPid) | Where-Object { $_.Handle -eq $dialog.Handle }).Count -gt 0
Write-BanyanJsonFile -Path $ResultPath -Value @{
    found    = $true
    wordPid  = $WordPid
    title    = $dialog.Title
    titleMatched = $matchedTitle
    texts    = $texts
    dismissed = (-not $stillOpen)
}
exit 0
