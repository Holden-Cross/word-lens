<#
.SYNOPSIS
Force-stops all WINWORD processes, including those without visible windows.
.DESCRIPTION
Unsaved changes in every affected Word document will be lost.
Run with -WhatIf to inspect the targets without stopping them.
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param()

$ErrorActionPreference = 'Stop'
$wordProcesses = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)
if ($wordProcesses.Count -eq 0) {
    Write-Host 'No Word processes are running.'
    return
}

$processIds = ($wordProcesses.Id | Sort-Object) -join ', '
if (!$PSCmdlet.ShouldProcess("WINWORD processes (PID: $processIds)", 'Force-stop Word; discard all unsaved changes')) {
    return
}

foreach ($wordProcess in $wordProcesses) {
    try {
        if ($wordProcess.HasExited) { continue }
        Stop-Process -InputObject $wordProcess -Force -ErrorAction Stop
        if (!$wordProcess.WaitForExit(5000)) {
            Write-Warning "Word process $($wordProcess.Id) did not exit within 5 seconds."
        }
    } catch {
        # A process may exit on its own after enumeration. Verify the final state below.
        if (!$wordProcess.HasExited) {
            Write-Warning "Could not stop Word process $($wordProcess.Id): $($_.Exception.Message)"
        }
    }
}

$remaining = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)
if ($remaining.Count -gt 0) {
    $remainingIds = ($remaining.Id | Sort-Object) -join ', '
    throw "Word processes remain (PID: $remainingIds). If access was denied, run this script in an administrator PowerShell."
}

Write-Host 'All Word processes have exited.'
