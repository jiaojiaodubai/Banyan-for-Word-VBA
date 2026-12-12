# ============================================================================
# VbeWindowHelpers.ps1 - Win32 window helpers for the Banyan release gate.
#
# The VBE has no "compile" API: the only full-project compile is the VBE
# Debug > Compile Project command, and a compile error opens a modal message
# box. A COM caller that triggers it can block forever, so the compile gate
# runs a small watchdog process (VbeDialogWatcher.ps1) that uses these helpers
# to find the dialog, read its text, and dismiss it. The release gate also uses
# them to report a dialog left behind by a hung gate.
#
# These helpers are deliberately locale-tolerant: the English and Simplified
# Chinese captions are matched with .NET regex \u escapes so this file stays
# pure ASCII (Windows PowerShell 5.1 reads non-BOM scripts as ANSI).
# ============================================================================

if (-not ('BanyanWin32' -as [type])) {
    Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class BanyanWin32
{
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumWindows(EnumWindowsProc callback, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool IsWindowEnabled(IntPtr hWnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder buffer, int maxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder buffer, int maxCount);

    [DllImport("user32.dll")]
    public static extern int GetDlgCtrlID(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr hWnd, uint message, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern IntPtr GetAncestor(IntPtr hWnd, uint flags);

    public const uint WM_COMMAND = 0x0111;
    public const uint WM_CLOSE = 0x0010;
    public const uint BM_CLICK = 0x00F5;
    public const uint GA_ROOT = 2;

    public static IntPtr[] GetTopLevelWindows()
    {
        List<IntPtr> windows = new List<IntPtr>();
        EnumWindows(delegate(IntPtr hWnd, IntPtr lParam) { windows.Add(hWnd); return true; }, IntPtr.Zero);
        return windows.ToArray();
    }

    public static IntPtr[] GetChildWindows(IntPtr parent)
    {
        List<IntPtr> windows = new List<IntPtr>();
        EnumChildWindows(parent, delegate(IntPtr hWnd, IntPtr lParam) { windows.Add(hWnd); return true; }, IntPtr.Zero);
        return windows.ToArray();
    }

    public static string GetClassName(IntPtr hWnd)
    {
        StringBuilder buffer = new StringBuilder(512);
        GetClassName(hWnd, buffer, buffer.Capacity);
        return buffer.ToString();
    }

    public static string GetWindowText(IntPtr hWnd)
    {
        StringBuilder buffer = new StringBuilder(4096);
        GetWindowText(hWnd, buffer, buffer.Capacity);
        return buffer.ToString();
    }

    public static uint GetProcessId(IntPtr hWnd)
    {
        uint processId;
        GetWindowThreadProcessId(hWnd, out processId);
        return processId;
    }
}
"@
}

function Get-BanyanTopLevelWindows {
    return [BanyanWin32]::GetTopLevelWindows()
}

function Get-BanyanChildWindows([IntPtr]$WindowHandle) {
    return [BanyanWin32]::GetChildWindows($WindowHandle)
}

function Get-BanyanWindowClass([IntPtr]$WindowHandle) {
    return [BanyanWin32]::GetClassName($WindowHandle)
}

function Get-BanyanWindowText([IntPtr]$WindowHandle) {
    return [BanyanWin32]::GetWindowText($WindowHandle)
}

function Get-BanyanWindowProcessId([IntPtr]$WindowHandle) {
    return [BanyanWin32]::GetProcessId($WindowHandle)
}

function Test-BanyanWindowVisible([IntPtr]$WindowHandle) {
    return [BanyanWin32]::IsWindowVisible($WindowHandle)
}

# A message box (VBE compile error, VBA MsgBox) is a dialog window of class
# "#32770". Find the first visible one owned by $ProcessId whose title matches
# $TitlePattern (when supplied).
function Find-BanyanDialog {
    param(
        [Parameter(Mandatory = $true)][int[]]$ProcessId,
        [string]$TitlePattern = ''
    )

    $result = New-Object System.Collections.ArrayList
    foreach ($handle in @(Get-BanyanTopLevelWindows)) {
        if (-not (Test-BanyanWindowVisible $handle)) { continue }
        $ownerPid = [int](Get-BanyanWindowProcessId $handle)
        if ($ProcessId -notcontains $ownerPid) { continue }
        if ((Get-BanyanWindowClass $handle) -ne '#32770') { continue }
        if ($TitlePattern.Length -gt 0) {
            $title = Get-BanyanWindowText $handle
            if ($title -notmatch $TitlePattern) { continue }
        }
        $childCount = @(Get-BanyanChildWindows $handle).Count
        if ($childCount -eq 0) { continue }
        [void]$result.Add([pscustomobject]@{
                Handle    = $handle
                ProcessId = $ownerPid
                Title     = (Get-BanyanWindowText $handle)
            })
    }
    return @($result)
}

# Concatenate the text of every child control of a dialog (static labels, the
# error body, buttons) so the gate can report exactly what the VBE said.
function Get-BanyanDialogText([IntPtr]$DialogHandle) {
    $lines = New-Object System.Collections.ArrayList
    foreach ($child in @(Get-BanyanChildWindows $DialogHandle)) {
        $text = Get-BanyanWindowText $child
        if ($text.Length -gt 0) { [void]$lines.Add($text) }
    }
    return (@($lines) -join "`r`n").Trim()
}

# Find a dialog button by control id (IDOK = 1) or by caption. Defaults to the
# affirmative button so a compile-error dialog can be dismissed exactly like a
# user pressing OK.
function Get-BanyanDialogButton {
    param(
        [Parameter(Mandatory = $true)][IntPtr]$DialogHandle,
        [int]$ControlId = 1,
        [string]$CaptionPattern = ''
    )

    foreach ($child in @(Get-BanyanChildWindows $DialogHandle)) {
        if ((Get-BanyanWindowClass $child) -ne 'Button') { continue }
        if ([BanyanWin32]::GetDlgCtrlID($child) -eq $ControlId) { return $child }
    }
    if ($CaptionPattern.Length -gt 0) {
        foreach ($child in @(Get-BanyanChildWindows $DialogHandle)) {
            if ((Get-BanyanWindowClass $child) -ne 'Button') { continue }
            if ((Get-BanyanWindowText $child) -match $CaptionPattern) { return $child }
        }
    }
    return [IntPtr]::Zero
}

function Close-BanyanDialog {
    param(
        [Parameter(Mandatory = $true)][IntPtr]$DialogHandle,
        [int]$ControlId = 1
    )

    $button = Get-BanyanDialogButton -DialogHandle $DialogHandle -ControlId $ControlId `
        -CaptionPattern '(?i)^(ok|yes)|\u786E\u5B9A$|\u662F$'
    if ($button -ne [IntPtr]::Zero) {
        [void][BanyanWin32]::SendMessage($button, [BanyanWin32]::BM_CLICK, [IntPtr]::Zero, [IntPtr]::Zero)
    }
    else {
        # Fall back to the dialog's default command id, then WM_CLOSE.
        [void][BanyanWin32]::SendMessage($DialogHandle, [BanyanWin32]::WM_COMMAND, [IntPtr]$ControlId, [IntPtr]::Zero)
    }
}

# Write a JSON result file atomically enough for a watcher: write to .tmp and
# rename, so the reader never sees a half-written file.
function Write-BanyanJsonFile {
    param(
        [Parameter(Mandatory = $true)][string]$Path,
        [Parameter(Mandatory = $true)]$Value
    )

    $json = $Value | ConvertTo-Json -Depth 8
    $tempPath = "$Path.tmp"
    [System.IO.File]::WriteAllText($tempPath, $json, (New-Object System.Text.UTF8Encoding($false)))
    Move-Item -LiteralPath $tempPath -Destination $Path -Force
}
