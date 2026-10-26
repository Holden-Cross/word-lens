using System;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void ExportRecoveryTests() {
            string root = Path.Combine(Path.GetTempPath(), "WordLensRecovery-" + Guid.NewGuid().ToString("N"));
            string records = Path.Combine(root, "records");
            Directory.CreateDirectory(records);
            try {
                string destination = Path.Combine(root, "正式导出.png");
                File.WriteAllText(destination, "original");
                using (var active = ExportRecovery.Register(destination, records)) {
                    File.WriteAllText(active.TemporaryPath, "active");
                    ExportRecovery.Cleanup(records);
                    Check(File.Exists(active.TemporaryPath) && Directory.GetFiles(records).Length == 1,
                        "Recovery skips exclusively leased active exports");
                }
                Check(Directory.GetFiles(records).Length == 0 && Directory.GetFiles(root).Length == 1,
                    "Normal disposal removes temporary output and recovery record");

                var interruptedCleanup = ExportRecovery.Register(destination, records);
                string retainedTemporary = interruptedCleanup.TemporaryPath;
                File.WriteAllText(retainedTemporary, "retained");
                using (var held = new FileStream(retainedTemporary, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
                    interruptedCleanup.Dispose();
                    Check(File.Exists(retainedTemporary) && Directory.GetFiles(records).Length == 1,
                        "Failed normal cleanup retains recovery record without throwing");
                }
                ExportRecovery.Cleanup(records);
                Check(!File.Exists(retainedTemporary) && Directory.GetFiles(records).Length == 0,
                    "Startup retries cleanup left behind by normal disposal");

                // Exit a separate process without disposing its recovery lease.
                var child = new ProcessStartInfo(typeof(Program).Assembly.Location,
                    "--export-recovery-orphan \"" + records + "\" \"" + destination + "\"") {
                    UseShellExecute = false,
                    CreateNoWindow = true
                };
                using (var process = Process.Start(child)) {
                    if (!process.WaitForExit(15000)) {
                        process.Kill();
                        throw new InvalidOperationException("Recovery fixture did not exit.");
                    }
                    Check(process.ExitCode == 0, "Recovery fixture exits without disposing its lease");
                }
                Check(Directory.GetFiles(root, ".wordlens-*.tmp").Length == 1 && Directory.GetFiles(records).Length == 1,
                    "Process exit leaves durable recovery metadata and temporary output");
                ExportRecovery.Cleanup(records);
                Check(Directory.GetFiles(records).Length == 0 && Directory.GetFiles(root, ".wordlens-*.tmp").Length == 0 &&
                    File.ReadAllText(destination) == "original", "Next startup cleanup removes orphan without touching destination");

                string missingRecord = RecoveryFixture(records, root, out string missing);
                ExportRecovery.Cleanup(records);
                Check(!File.Exists(missingRecord), "Missing temporary output clears stale recovery record");

                string lockedRecord = RecoveryFixture(records, root, out string locked);
                File.WriteAllText(locked, "locked");
                using (var held = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
                    ExportRecovery.Cleanup(records);
                    Check(File.Exists(locked) && File.Exists(lockedRecord), "Occupied orphan is retained for retry");
                }
                ExportRecovery.Cleanup(records);
                Check(!File.Exists(locked) && !File.Exists(lockedRecord), "Released orphan is removed on retry");

                string heldRecord = RecoveryFixture(records, root, out string heldTemporary);
                File.WriteAllText(heldTemporary, "held record");
                using (var held = new FileStream(heldRecord, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) {
                    ExportRecovery.Cleanup(records);
                    Check(File.Exists(heldTemporary), "Recovery respects another process holding a record");
                }
                Task.WaitAll(Task.Run(() => ExportRecovery.Cleanup(records)), Task.Run(() => ExportRecovery.Cleanup(records)));
                Check(!File.Exists(heldTemporary) && !File.Exists(heldRecord), "Concurrent cleaners safely recover one orphan");

                string mismatched = RecoveryFixture(records, root, out _, destination);
                string truncated = Path.Combine(records, Guid.NewGuid().ToString("N") + ".entry");
                File.WriteAllBytes(truncated, new byte[] { 127 });
                string oversized = Path.Combine(records, Guid.NewGuid().ToString("N") + ".entry");
                File.WriteAllBytes(oversized, new byte[32769]);
                string unknownVersion = RecoveryFixture(records, root, out string future, header: "WordLens.ExportRecovery.2");
                File.WriteAllText(future, "future");
                string relativeRecord = RecoveryFixture(records, root, out _, "relative.tmp");
                string trailingRecord = RecoveryFixture(records, root, out string trailing);
                File.WriteAllText(trailing, "trailing");
                using (var append = new FileStream(trailingRecord, FileMode.Append)) {
                    append.WriteByte(1);
                }
                string unregistered = Path.Combine(root, ".wordlens-" + Guid.NewGuid().ToString("N") + ".tmp");
                File.WriteAllText(unregistered, "unregistered");
                string healthyRecord = RecoveryFixture(records, root, out string healthy);
                File.WriteAllText(healthy, "healthy");
                ExportRecovery.Cleanup(records);
                Check(File.Exists(mismatched) && File.ReadAllText(destination) == "original", "Mismatched filename cannot delete exported destination");
                Check(File.Exists(truncated) && File.Exists(oversized), "Malformed and oversized records are retained without deletion");
                Check(File.Exists(unknownVersion) && File.Exists(future), "Unknown recovery version is skipped");
                Check(File.Exists(relativeRecord) && File.Exists(trailingRecord) && File.Exists(trailing), "Relative paths and trailing record data are rejected");
                Check(File.Exists(unregistered), "Unregistered files are never scanned or deleted");
                Check(!File.Exists(healthyRecord) && !File.Exists(healthy), "Invalid records do not block other recovery work");

                string blockedDirectory = Path.Combine(root, "blocked");
                File.WriteAllText(blockedDirectory, "not a directory");
                bool rejected = false;
                try {
                    using (ExportRecovery.Register(destination, blockedDirectory)) {
                    }
                }
                catch (IOException) { rejected = true; }
                Check(rejected && File.ReadAllText(destination) == "original", "Registration failure preserves destination before creating output");
                ExportRecovery.Cleanup(blockedDirectory);
                ExportRecovery.Cleanup(Path.Combine(root, "absent"));
                Check(true, "Unavailable recovery directory does not fail startup");

                RecoveryJunctionTest(root, records, destination);
            }
            finally { Directory.Delete(root, true); }
        }

        private static string RecoveryFixture(string records, string output, out string temporary, string storedPath = null,
            string header = "WordLens.ExportRecovery.1") {
            string id = Guid.NewGuid().ToString("N");
            temporary = Path.Combine(output, ".wordlens-" + id + ".tmp");
            string record = Path.Combine(records, id + ".entry");
            using (var writer = new BinaryWriter(File.Create(record))) {
                writer.Write(header);
                writer.Write(storedPath ?? temporary);
            }
            return record;
        }

        private static void RecoveryJunctionTest(string root, string records, string destination) {
            string actual = Path.Combine(root, "actual");
            string junction = Path.Combine(root, "junction");
            Directory.CreateDirectory(actual);
            string script = "$ErrorActionPreference = 'Stop'; $null = New-Item -ItemType Junction -Path '" +
                junction.Replace("'", "''") + "' -Target '" + actual.Replace("'", "''") + "'";
            using (var process = Process.Start(new ProcessStartInfo("pwsh", "-NoProfile -NonInteractive -EncodedCommand " +
                Convert.ToBase64String(Encoding.Unicode.GetBytes(script))) {
                UseShellExecute = false,
                CreateNoWindow = true
            })) {
                if (!process.WaitForExit(15000)) {
                    process.Kill();
                    throw new InvalidOperationException("Junction fixture did not exit.");
                }
                Check(process.ExitCode == 0, "Recovery junction fixture created");
            }
            try {
                string record = RecoveryFixture(records, junction, out string redirected);
                File.WriteAllText(redirected, "preserve");
                ExportRecovery.Cleanup(records);
                Check(File.Exists(redirected) && File.Exists(record), "Recovery rejects temporary paths through directory junctions");
                string redirectedRecords = Path.Combine(junction, "records");
                Directory.CreateDirectory(redirectedRecords);
                string indirectRecord = RecoveryFixture(redirectedRecords, root, out string indirectTemporary);
                File.WriteAllText(indirectTemporary, "preserve");
                ExportRecovery.Cleanup(redirectedRecords);
                Check(File.Exists(indirectTemporary) && File.Exists(indirectRecord), "Recovery rejects redirected record directories");
                bool rejected = false;
                try {
                    using (ExportRecovery.Register(destination, redirectedRecords)) {
                    }
                }
                catch (IOException) { rejected = true; }
                Check(rejected, "Registration rejects redirected record directories");
            }
            finally { Directory.Delete(junction); }
        }
    }
}