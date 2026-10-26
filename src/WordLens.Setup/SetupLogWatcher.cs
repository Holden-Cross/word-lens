using System;
using System.Diagnostics;
using System.IO;
using System.Text;

namespace WordLens.Setup
{
    internal static class SetupLogWatcher
    {
        // The script lives only in the child process: no helper script or executable is left on disk.
        internal static Process Start(int processId, string logPath)
        {
            logPath = Path.GetFullPath(logPath);
            if (!Path.GetFileName(logPath).StartsWith("Setup Log ", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Not a default Setup log.");
            long started;
            using (var installer = Process.GetProcessById(processId)) started = installer.StartTime.ToUniversalTime().Ticks;
            string encodedPath = Convert.ToBase64String(Encoding.Unicode.GetBytes(logPath));
            string script = @"
$ErrorActionPreference = 'Stop'
try {
    $installer = Get-Process -Id " + processId + @" -ErrorAction SilentlyContinue
    if ($null -ne $installer) {
        if ($installer.StartTime.ToUniversalTime().Ticks -ne " + started + @") { exit }
        $installer.WaitForExit()
    }
    $source = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('" + encodedPath + @"'))
    $directory = [IO.Path]::GetDirectoryName($source)
    $name = 'WordLens ' + [IO.Path]::GetFileNameWithoutExtension($source)
    for ($attempt = 0; $attempt -lt 50; $attempt++) {
        if (-not [IO.File]::Exists($source)) { exit }
        $number = 0
        do {
            $suffix = if ($number -eq 0) { '' } else { ' (' + $number + ')' }
            $target = [IO.Path]::Combine($directory, $name + $suffix + '.txt')
            $number++
        } while ([IO.File]::Exists($target) -or [IO.Directory]::Exists($target))
        try { [IO.File]::Move($source, $target); exit }
        catch [IO.IOException] { Start-Sleep -Milliseconds 200 }
        catch [UnauthorizedAccessException] { Start-Sleep -Milliseconds 200 }
    }
} catch { exit }
";
            return Process.Start(new ProcessStartInfo
            {
                FileName = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),
                    @"WindowsPowerShell\v1.0\powershell.exe"),
                Arguments = "-NoLogo -NoProfile -NonInteractive -EncodedCommand " +
                    Convert.ToBase64String(Encoding.Unicode.GetBytes(script)),
                UseShellExecute = false,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden
            });
        }
    }
}
