using System;
using System.IO;

namespace WordLens.Word {
    internal static class DiagnosticLog {
        [System.Diagnostics.Conditional("DEBUG")]
        internal static void Write(string message) {
            try {
                string directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLens");
                Directory.CreateDirectory(directory);
                string path = Path.Combine(directory, "debug.log");
                if (File.Exists(path) && new FileInfo(path).Length > 1024 * 1024) {
                    File.WriteAllText(path, "");
                }

                File.AppendAllText(path, DateTime.UtcNow.ToString("O") + " " + message + Environment.NewLine);
            }
            catch { /* Diagnostics must never break Word. */ }
        }
    }
}