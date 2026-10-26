using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;

namespace WordLens.Core {
    public sealed class AppConfiguration {
        public static string DefaultPath {
            get {
                return Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLens", "config.ini");
            }
        }
        public string FilePath {
            get; private set;
        }

        public AppConfiguration(string path = null) {
            FilePath = Path.GetFullPath(path ?? DefaultPath);
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern uint GetPrivateProfileString(string section, string key, string fallback,
            StringBuilder result, uint size, string path);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool WritePrivateProfileString(string section, string key, string value, string path);

        private string Read(string section, string key) {
            var value = new StringBuilder(1024);
            GetPrivateProfileString(section, key, "", value, (uint)value.Capacity, FilePath);
            return value.ToString();
        }
        private void Write(string section, string key, string value) {
            if (!WritePrivateProfileString(section, key, value, FilePath)) {
                throw new IOException("Could not write WordLens configuration.", new Win32Exception(Marshal.GetLastWin32Error()));
            }
        }
        public string Language {
            get {
                string value = Read("General", "language");
                return value == "en" || value == "zh-CN" ? value : "auto";
            }
        }
        public bool VstoRuntimeInstalledByWordLens {
            get {
                return
            string.Equals(Read("Installation", "vsto_runtime_installed_by_wordlens"), "true", StringComparison.OrdinalIgnoreCase);
            }
        }

        private void Update(Action action) {
            string name;
            using (var hash = SHA256.Create()) {
                name = "Local\\WordLens.Config." + BitConverter.ToString(hash.ComputeHash(
                    Encoding.UTF8.GetBytes(FilePath.ToUpperInvariant()))).Replace("-", "");
            }

            using (var mutex = new Mutex(false, name)) {
                bool acquired = false;
                try {
                    try {
                        acquired = mutex.WaitOne(TimeSpan.FromSeconds(10));
                    }
                    catch (AbandonedMutexException) { acquired = true; }
                    if (!acquired) {
                        throw new IOException("WordLens configuration is busy.");
                    }

                    Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                    if (!File.Exists(FilePath)) {
                        // A BOM makes the Windows profile APIs preserve Unicode values and comments.
                        using (var stream = new FileStream(FilePath, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
                        using (var writer = new StreamWriter(stream, Encoding.Unicode)) {
                            writer.Write("[General]\r\nlanguage=auto\r\n\r\n[Installation]\r\nvsto_runtime_installed_by_wordlens=false\r\n");
                        }
                    }
                    if (Read("General", "language").Length == 0) {
                        Write("General", "language", "auto");
                    }

                    if (Read("Installation", "vsto_runtime_installed_by_wordlens").Length == 0) {
                        Write("Installation", "vsto_runtime_installed_by_wordlens", "false");
                    }

                    action();
                }
                finally {
                    if (acquired) {
                        mutex.ReleaseMutex();
                    }
                }
            }
        }
        public void EnsureDefaults() {
            Update(() => { });
        }
        public void InitializeInstallation() {
            Update(() => Write("Installation", "vsto_runtime_installed_by_wordlens", "false"));
        }
        public void SetLanguage(string value) {
            if (value != "auto" && value != "zh-CN" && value != "en") {
                throw new ArgumentException("Unknown language.", "value");
            }

            Update(() => Write("General", "language", value));
        }
        public void RecordVstoRuntimeInstallation() {
            Update(() => Write("Installation", "vsto_runtime_installed_by_wordlens", "true"));
        }
    }
}