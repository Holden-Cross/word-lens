using System;
using System.IO;
using System.Security;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace WordLens.Viewer {
    // Recovery paths are private metadata, never diagnostic log content.
    internal sealed class ExportRecovery : IDisposable {
        private const string Header = "WordLens.ExportRecovery.1";
        private readonly string record;
        private FileStream lease;
        private static int started;
        internal string TemporaryPath {
            get;
        }
        internal static string RecoveryDirectory {
            get; set;
        } = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLens", "ExportRecovery");

        private ExportRecovery(string record, string temporaryPath, FileStream lease) {
            this.record = record;
            TemporaryPath = temporaryPath;
            this.lease = lease;
        }

        internal static ExportRecovery Register(string destination, string directory = null) {
            directory = Path.GetFullPath(directory ?? RecoveryDirectory);
            if (HasReparsePoint(directory)) {
                throw new IOException("Recovery directory is redirected.");
            }
            Directory.CreateDirectory(directory);
            if (HasReparsePoint(directory)) {
                throw new IOException("Recovery directory is redirected.");
            }
            string id = Guid.NewGuid().ToString("N");
            string temporary = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(destination)), ".wordlens-" + id + ".tmp");
            string record = Path.Combine(directory, id + ".entry");
            var stream = new FileStream(record, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None);
            try {
                using (var writer = new BinaryWriter(stream, Encoding.UTF8, true)) {
                    writer.Write(Header);
                    writer.Write(temporary);
                    writer.Flush();
                }
                // The recovery record must reach disk before the temporary output is created.
                stream.Flush(true);
                return new ExportRecovery(record, temporary, stream);
            }
            catch {
                try {
                    stream.Dispose();
                }
                catch (Exception ex) when (IsFileError(ex)) { }
                TryDeleteRecord(record);
                throw;
            }
        }

        internal static void StartCleanup() {
            if (Interlocked.Exchange(ref started, 1) == 0) {
                Task.Run(() => Cleanup(RecoveryDirectory));
            }
        }

        internal static void Cleanup(string directory) {
            try {
                directory = Path.GetFullPath(directory);
                if (!Directory.Exists(directory) || HasReparsePoint(directory)) {
                    return;
                }
                foreach (string record in Directory.EnumerateFiles(directory, "*.entry", SearchOption.TopDirectoryOnly)) {
                    Recover(record);
                }
            }
            catch (Exception ex) when (IsFileError(ex)) { }
        }

        private static void Recover(string record) {
            try {
                string id = Path.GetFileNameWithoutExtension(record);
                if (!Guid.TryParseExact(id, "N", out _) || HasReparsePoint(record)) {
                    return;
                }
                // An active export or another cleaner holds this file exclusively.
                using (var stream = new FileStream(record, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
                    if (stream.Length == 0 || stream.Length > 32768) {
                        return;
                    }
                    using (var reader = new BinaryReader(stream, Encoding.UTF8, true)) {
                        if (reader.ReadString() != Header) {
                            return;
                        }
                        string temporary = reader.ReadString();
                        if (stream.Position != stream.Length || !Path.IsPathRooted(temporary) ||
                            !string.Equals(Path.GetFullPath(temporary), temporary, StringComparison.OrdinalIgnoreCase) ||
                            !string.Equals(Path.GetFileName(temporary), ".wordlens-" + id + ".tmp", StringComparison.Ordinal) ||
                            HasReparsePoint(temporary)) {
                            return;
                        }
                        File.Delete(temporary);
                    }
                }
                TryDeleteRecord(record);
            }
            catch (Exception ex) when (IsFileError(ex) || ex is FormatException) { }
        }

        public void Dispose() {
            if (lease == null) {
                return;
            }
            bool removed = false;
            try {
                if (!HasReparsePoint(TemporaryPath)) {
                    File.Delete(TemporaryPath);
                    removed = true;
                }
            }
            catch (Exception ex) when (IsFileError(ex)) { }
            finally {
                try {
                    lease.Dispose();
                }
                catch (Exception ex) when (IsFileError(ex)) { }
                lease = null;
            }
            if (removed) {
                TryDeleteRecord(record);
            }
        }

        private static bool HasReparsePoint(string path) {
            for (string current = Path.GetFullPath(path); current != null; current = Path.GetDirectoryName(current)) {
                try {
                    if ((File.GetAttributes(current) & FileAttributes.ReparsePoint) != 0) {
                        return true;
                    }
                }
                catch (FileNotFoundException) { }
                catch (DirectoryNotFoundException) { }
            }
            return false;
        }

        private static void TryDeleteRecord(string path) {
            try {
                File.Delete(path);
            }
            catch (Exception ex) when (IsFileError(ex)) { }
        }

        private static bool IsFileError(Exception ex) => ex is IOException || ex is UnauthorizedAccessException ||
            ex is SecurityException || ex is ArgumentException || ex is NotSupportedException;
    }
}