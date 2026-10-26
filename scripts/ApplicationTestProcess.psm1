#Requires -Version 7.0
function Invoke-WordLensApplicationTest {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [Parameter(Mandatory)][string]$Name,
        [string[]]$Arguments = @(),
        [string]$WorkingDirectory = (Get-Location).Path,
        [ValidateRange(1, 2147483)][int]$TimeoutSeconds = 300,
        [ValidateRange(0, 2147483646)][int]$RetryCount = 1,
        [ValidateRange(0, 2147483)][int]$RetryDelaySeconds = 2,
        [switch]$Word
    )

    if (-not ('WordLens.Testing.ProcessWait' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
namespace WordLens.Testing {
    public static class ProcessWait {
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint WaitForSingleObject(SafeProcessHandle process, uint milliseconds);
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool TerminateProcess(SafeProcessHandle process, uint exitCode);
        public static bool Wait(SafeProcessHandle process, int milliseconds) {
            uint result = WaitForSingleObject(process, (uint)milliseconds);
            if (result == 0) return true;
            if (result == 258) return false;
            throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot wait for test process.");
        }
        public static void Stop(SafeProcessHandle process) {
            if (!TerminateProcess(process, 124)) {
                int error = Marshal.GetLastWin32Error();
                if (!Wait(process, 0)) throw new Win32Exception(error, "Cannot terminate timed-out test process.");
            }
            if (!Wait(process, 5000)) throw new TimeoutException("Test process did not exit within 5 seconds after termination.");
        }
    }
}
'@
    }

    $totalAttempts = [long]$RetryCount + 1
    for ([long]$attempt = 1; $attempt -le $totalAttempts; $attempt++) {
        $info = [Diagnostics.ProcessStartInfo]::new($Path)
        $info.UseShellExecute = $false
        $info.WorkingDirectory = $WorkingDirectory
        # Inherit stdout/stderr: output stays live and no redirected pipe can block exit.
        foreach ($argument in $Arguments) { $info.ArgumentList.Add($argument) }
        $elapsed = [Diagnostics.Stopwatch]::StartNew()
        $process = $null
        try {
            try { $process = [Diagnostics.Process]::Start($info) }
            catch { throw "$Name attempt $attempt/$totalAttempts could not start: $($_.Exception.Message)" }
            Write-Host "$Name attempt $attempt/$totalAttempts PID $($process.Id), timeout ${TimeoutSeconds}s."
            # ExitCode can already be 0 while native DLL detach is still blocked.
            # Only the signaled process handle proves that shutdown has completed.
            if ([WordLens.Testing.ProcessWait]::Wait($process.SafeHandle, $TimeoutSeconds * 1000)) {
                $exitCode = $process.ExitCode
                Write-Host "$Name attempt $attempt/$totalAttempts PID $($process.Id) exited $exitCode after $($elapsed.Elapsed.TotalSeconds.ToString('F2'))s."
                if ($exitCode -ne 0) { throw "$Name failed with exit code $exitCode; not retrying." }
                return
            }

            $timeoutMessage = "$Name attempt $attempt/$totalAttempts PID $($process.Id) timed out after $($elapsed.Elapsed.TotalSeconds.ToString('F2'))s (limit ${TimeoutSeconds}s)."
            Write-Host $timeoutMessage
            try { [WordLens.Testing.ProcessWait]::Stop($process.SafeHandle) }
            catch { throw "$timeoutMessage Cleanup failed; not retrying: $($_.Exception.Message)" }
            Write-Warning "$timeoutMessage Process terminated." -WarningAction Continue

            if ($Word) {
                $remainingWord = @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue)
                if ($remainingWord.Count -gt 0) {
                    throw "$timeoutMessage Word processes remain (PID $($remainingWord.Id -join ', ')); not retrying. Close them before running Word tests again."
                }
            }
            if ($attempt -eq $totalAttempts) { throw "$timeoutMessage No timeout retries remain." }
            Write-Host "Retrying $Name in ${RetryDelaySeconds}s after confirmed process exit."
            if ($RetryDelaySeconds -gt 0) { Start-Sleep -Seconds $RetryDelaySeconds }
        }
        finally {
            $elapsed.Stop()
            if ($null -ne $process) { $process.Dispose() }
        }
    }
}

Export-ModuleMember -Function Invoke-WordLensApplicationTest
