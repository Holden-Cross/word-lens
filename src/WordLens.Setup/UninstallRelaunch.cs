using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;

namespace WordLens.Setup
{
    internal static class UninstallRelaunch
    {
        // Quote one Windows argv value, including embedded quotes and trailing backslashes.
        internal static string Quote(string value)
        {
            var result = new StringBuilder("\"");
            int slashes = 0;
            foreach (char ch in value)
            {
                if (ch == '\\') { slashes++; continue; }
                result.Append('\\', ch == '"' ? slashes * 2 + 1 : slashes);
                result.Append(ch);
                slashes = 0;
            }
            result.Append('\\', slashes * 2);
            return result.Append('"').ToString();
        }

        internal static Process Start(int processId, string executable, string argumentsFile, bool chinese)
        {
            executable = Path.GetFullPath(executable);
            if (!File.Exists(executable)) throw new FileNotFoundException("Uninstaller is missing.", executable);
            string original = File.ReadAllText(argumentsFile, Encoding.UTF8);
            File.Delete(argumentsFile);
            var arguments = original.Length == 0 ? new string[0] : original.Split('\0');
            string command = String.Join(" ", arguments.Select(Quote).ToArray()) +
                " /SILENT /WORDLENSINTERACTIVE /NORESTART";
            long started;
            using (var parent = Process.GetProcessById(processId)) started = parent.StartTime.ToUniversalTime().Ticks;
            string message = chinese ? "无法启动 WordLens 卸载程序。请重试或通过控制面板卸载。" :
                "Could not start WordLens uninstallation. Retry or uninstall from Control Panel.";
            string script = @"
$ErrorActionPreference = 'Stop'
try {
    $parent = Get-Process -Id " + processId + @" -ErrorAction SilentlyContinue
    if ($null -ne $parent -and $parent.StartTime.ToUniversalTime().Ticks -eq " + started + @") {
        $parent.WaitForExit()
    }
    $info = New-Object Diagnostics.ProcessStartInfo
    $info.FileName = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('" + Encode(executable) + @"'))
    $info.Arguments = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('" + Encode(command) + @"'))
    $info.UseShellExecute = $false
    $null = [Diagnostics.Process]::Start($info)
} catch {
    Add-Type -AssemblyName System.Windows.Forms
    $message = [Text.Encoding]::Unicode.GetString([Convert]::FromBase64String('" + Encode(message) + @"'))
    $null = [Windows.Forms.MessageBox]::Show($message, 'WordLens', 'OK', 'Error')
    exit 1
}
";
            // The waiter holds no files in the installation directory, so uninstall can remove it.
            return Process.Start(new ProcessStartInfo
            {
                FileName = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System),
                    @"WindowsPowerShell\v1.0\powershell.exe"),
                Arguments = "-NoLogo -NoProfile -NonInteractive -EncodedCommand " + Encode(script),
                UseShellExecute = false,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden
            });
        }

        static string Encode(string value) { return Convert.ToBase64String(Encoding.Unicode.GetBytes(value)); }
    }
}
