using System;
using System.IO;
using System.Reflection;
using System.Linq;
using System.Xml.Linq;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;
using Microsoft.Win32;
using WordLens.Setup;
using WordLens.Core;

internal static class SetupTests
{
    static int count;
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);
    static void RetryTests(string temp)
    {
        var delays = new List<int>();
        var logs = new List<string>();
        var originalDelay = Program.RetryDelay;
        var originalLog = Program.RetryLog;
        var originalMove = Program.MoveTransactionDirectory;
        FileStream cleanupLock = null;
        Program.RetryDelay = delays.Add;
        Program.RetryLog = logs.Add;
        try
        {
            int attempts = 0;
            Program.RetryFileOperation("immediate", () => attempts++);
            Check(attempts == 1 && delays.Count == 0 && logs.Count == 0, "successful file operation does not wait");
            attempts = 0;
            Program.RetryFileOperation("transient", () => { if (++attempts < 3) throw new UnauthorizedAccessException("busy"); });
            Check(attempts == 3 && delays.SequenceEqual(new[] { 200, 400 }), "transient access failure retries and succeeds");
            delays.Clear(); logs.Clear(); attempts = 0;
            var original = new IOException("persistent");
            try { Program.RetryFileOperation("persistent", () => { attempts++; throw original; }); }
            catch (IOException e) { Check(Object.ReferenceEquals(e, original), "retry preserves original exception"); }
            Check(attempts == 6 && delays.SequenceEqual(new[] { 200, 400, 800, 1200, 1600 }) && logs.Count == 6,
                "persistent failure exhausts six attempts with diagnostics");
            delays.Clear(); attempts = 0;
            Reject(() => Program.RetryFileOperation("invalid", () => { attempts++; throw new InvalidOperationException(); }), "non-file failure propagates");
            Check(attempts == 1 && delays.Count == 0, "non-file failure is not retried");

            Directory.CreateDirectory(Program.Transaction);
            File.WriteAllText(Path.Combine(Program.Transaction, "journal.xml"), "preserve transaction");
            // Open the directory without FILE_SHARE_DELETE to reproduce a real Windows rename denial.
            using (var handle = CreateFile(Program.Transaction, 0x80000000, 3, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero))
            {
                Check(!handle.IsInvalid, "test holds transaction directory open");
                Reject(() => Invoke("Commit"), "locked commit exhausts retries");
                Check(File.Exists(Path.Combine(Program.Transaction, "journal.xml")) && !Directory.Exists(Program.Transaction + ".committed"),
                    "failed commit preserves uncommitted journal for rollback");
                Program.RetryDelay = milliseconds => handle.Dispose();
                Invoke("Commit");
                Check(!Directory.Exists(Program.Transaction), "commit succeeds after actual directory lock is released");
            }
            Program.RetryDelay = delays.Add;
            Directory.CreateDirectory(Program.Transaction);
            string lockedFile = Path.Combine(Program.Transaction, "backup.dat");
            File.WriteAllText(lockedFile, "backup");
            Program.MoveTransactionDirectory = (source, destination) => {
                Directory.Move(source, destination);
                cleanupLock = File.Open(Path.Combine(destination, "backup.dat"), FileMode.Open, FileAccess.Read, FileShare.Read);
            };
            Invoke("Commit");
            Check(!Directory.Exists(Program.Transaction) && File.Exists(Path.Combine(Program.Transaction + ".committed", "backup.dat")),
                "post-commit cleanup failure keeps committed backup without failing install");
            cleanupLock.Dispose(); cleanupLock = null;
            Directory.Delete(Program.Transaction + ".committed", true);
        }
        finally {
            if (cleanupLock != null) cleanupLock.Dispose();
            Program.RetryDelay = originalDelay; Program.RetryLog = originalLog; Program.MoveTransactionDirectory = originalMove;
        }
    }
    static void Check(bool value, string name) { if (!value) throw new Exception(name); Console.WriteLine("PASS " + name); count++; }
    static void Invoke(string name) {
        try { typeof(Program).GetMethod(name, BindingFlags.NonPublic | BindingFlags.Static).Invoke(null, null); }
        catch (TargetInvocationException e) { throw e.InnerException; }
    }
    static void Reject(Action action, string name) {
        bool rejected = false;
        try { action(); } catch { rejected = true; }
        Check(rejected, name);
    }
    static void Payload(string path) {
        Directory.CreateDirectory(Program.Root);
        foreach (var name in new[] { "WordLens.AddIn.vsto", "WordLens.AddIn.dll.manifest" })
            File.Copy(Path.Combine(path, name), Path.Combine(Program.Root, name), true);
    }
    static int Main(string[] args)
    {
        if (args.Length >= 2 && args[0] == "--echo-arguments")
        {
            File.WriteAllText(args[1], String.Join("\0", args.Skip(2).ToArray()));
            return 0;
        }
        if (ConfigurationTests.TryRunChild(args)) return 0;
        if (args.Length == 2 && args[0] == "--cleanup-data")
        {
            Program.UserData = Path.GetFullPath(args[1]);
            try { Invoke("CleanupUserData"); return 0; }
            catch (Exception e) { Console.Error.WriteLine(e.Message); return 1; }
        }
        bool configurationOnly = args.Length > 0 && args[0] == "--configuration";
        string temp = Path.Combine(Path.GetTempPath(), "WordLens 安装 tests " + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(temp);
        Program.Root = Path.Combine(temp, "app");
        Program.Transaction = Path.Combine(temp, "transaction");
        Program.Configuration = new AppConfiguration(Path.Combine(temp, "data", "config.ini"));
        Program.UserData = Path.Combine(temp, "cleanup-data");
        Program.Registration = @"Software\WordLens\InstallerTests\" + Guid.NewGuid().ToString("N");
        string state = Path.Combine(Program.Root, "setup-state.xml");
        try
        {
            string echoPath = Path.Combine(temp, "arguments.txt");
            string[] values = { "", @"C:\中文 path\", @"/LOG=C:\中文 path\uninstall.txt", "embedded\"quote", @"backslash\""quote", "a`$();&b" };
            string echoArguments = "--echo-arguments " + UninstallRelaunch.Quote(echoPath) + " " +
                String.Join(" ", values.Select(UninstallRelaunch.Quote).ToArray());
            using (var child = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo {
                FileName = Assembly.GetExecutingAssembly().Location, Arguments = echoArguments,
                UseShellExecute = false, CreateNoWindow = true }))
            {
                Check(child.WaitForExit(10000) && child.ExitCode == 0, "argument round-trip child exits");
            }
            Check(File.ReadAllText(echoPath).Split('\0').SequenceEqual(values), "Windows argument quoting preserves empty, Unicode, quotes, trailing slashes and shell characters");
            Reject(() => UninstallRelaunch.Start(System.Diagnostics.Process.GetCurrentProcess().Id,
                Path.Combine(temp, "missing.exe"), echoPath, false), "missing relaunch executable fails before starting waiter");
            RetryTests(temp);
            ConfigurationTests.Run(temp);
            Invoke("CleanupUserData");
            Check(!Directory.Exists(Program.UserData), "missing user data cleanup succeeds without creating it");
            Directory.CreateDirectory(Path.Combine(Program.UserData, "ExportRecovery", "nested"));
            Directory.CreateDirectory(Path.Combine(Program.UserData, "SetupTransaction"));
            foreach (string file in new[] { "config.ini", "diagnostic.log", "ExportRecovery/nested/image.png", "SetupTransaction/journal.xml" })
                File.WriteAllText(Path.Combine(Program.UserData, file), "disposable user data");
            string outside = Path.Combine(temp, "original.docx");
            File.WriteAllText(outside, "original document");
            using (var locked = File.Open(Path.Combine(Program.UserData, "config.ini"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Reject(() => Invoke("CleanupUserData"), "locked data reports cleanup failure");
            Invoke("CleanupUserData");
            Check(!Directory.Exists(Program.UserData), "cleanup removes configuration logs and nested recovery data");
            Check(File.ReadAllText(outside) == "original document", "cleanup preserves files outside user data");
            if (configurationOnly) return 0;
            Program.CheckConflict(new string[0], false, false, false); count++;
            Program.CheckConflict(new[] { ReleaseIdentity.PublicKey }, false, false, false); count++;
            Reject(() => Program.CheckConflict(new[] { "different" }, false, false, false), "different signing key rejected");
            Reject(() => Program.CheckConflict(new string[0], true, false, false), "development registration rejected");
            Reject(() => Program.CheckConflict(new string[0], true, true, false), "changed registration rejected");
            Invoke("Begin"); Payload(args[0]); Invoke("Apply");
            Program.Configuration.EnsureDefaults();
            Program.Configuration.RecordVstoRuntimeInstallation();
            Check(Program.TrustKeys().SequenceEqual(new[] { ReleaseIdentity.PublicKey }), "real VSTO inclusion API adds exact URI and public key");
            Check((bool)XElement.Load(state).Attribute("trustOwned"), "new trust ownership recorded");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration))
                Check((int)key.GetValue("LoadBehavior") == 3, "first install enables add-in");
            Invoke("Rollback");
            Check(Program.Configuration.VstoRuntimeInstalledByWordLens, "runtime installation fact survives add-in rollback");
            Check(!Directory.Exists(Program.Root) && Program.TrustKeys().Length == 0, "first-install rollback removes files and new trust");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration)) Check(key == null, "first-install rollback removes registration");

            Invoke("Begin"); Payload(args[0]); Invoke("Apply");
            Invoke("Commit"); // Commit, isolated test directory.
            File.WriteAllText(Path.Combine(Program.Root, "old.txt"), "old payload");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration, true)) key.SetValue("LoadBehavior", 0);
            Invoke("Begin"); File.WriteAllText(Path.Combine(Program.Root, "old.txt"), "new payload"); Invoke("Apply");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration))
                Check((int)key.GetValue("LoadBehavior") == 0, "upgrade preserves disabled state");
            Check((bool)XElement.Load(state).Attribute("trustOwned"), "same-key upgrade retains ownership");
            Invoke("Rollback");
            Check(File.ReadAllText(Path.Combine(Program.Root, "old.txt")) == "old payload", "upgrade rollback restores old files");
            Check(Program.TrustKeys().Length == 1, "upgrade rollback retains existing trust");
            Invoke("Begin"); Invoke("Apply"); Invoke("Commit");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration, true)) key.SetValue("LoadBehavior", 2);
            Invoke("Uninstall");
            Check(File.Exists(Program.Configuration.FilePath) && Program.Configuration.VstoRuntimeInstalledByWordLens,
                "uninstall preserves user configuration and runtime installation fact");
            Check(Program.TrustKeys().Length == 0, "uninstall removes setup-owned trust");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration)) Check(key == null, "uninstall removes matching registration");
            Directory.Delete(Program.Root, true);

            Invoke("AddTrust");
            Invoke("Begin"); Payload(args[0]); Invoke("Apply"); Invoke("Commit");
            Check(!(bool)XElement.Load(state).Attribute("trustOwned"), "pre-existing trust not claimed");
            Invoke("Uninstall");
            Check(Program.TrustKeys().Length == 1, "uninstall preserves pre-existing trust");
            Invoke("RemoveOwnedTrust");
            Directory.Delete(Program.Root, true);

            Invoke("Begin"); Payload(args[0]); Invoke("Apply"); Invoke("Commit");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration, true)) key.SetValue("Description", "external");
            Invoke("Uninstall");
            using (var key = Registry.CurrentUser.OpenSubKey(Program.Registration)) Check(key != null, "externally modified registration preserved");
            Registry.CurrentUser.DeleteSubKeyTree(Program.Registration);
            Directory.Delete(Program.Root, true);

            Invoke("Begin"); Payload(args[0]); Invoke("Apply"); Invoke("Commit");
            var installed = XElement.Load(state);
            installed.SetAttributeValue("version", "999.0.0"); installed.Save(state);
            Reject(() => Invoke("Check"), "downgrade rejected");
            installed.SetAttributeValue("version", ReleaseIdentity.Version); installed.Save(state);
            Invoke("Begin");
            string manifest = Path.Combine(Program.Root, "WordLens.AddIn.vsto");
            File.WriteAllText(manifest, File.ReadAllText(manifest).Replace("WordLens.AddIn.vsto", "Tampered.AddIn.vsto"));
            Reject(() => Invoke("Apply"), "tampered manifest rejected before registration");
            Invoke("Rollback");
            Program.VerifyManifest(manifest); count++;
            Invoke("Uninstall");
            Console.WriteLine(count + " installer checks passed.");
            return 0;
        }
        catch (Exception e) { Console.Error.WriteLine(e); return 1; }
        finally
        {
            if (!configurationOnly)
            {
                Invoke("RemoveOwnedTrust");
                Registry.CurrentUser.DeleteSubKeyTree(Program.Registration, false);
            }
            if (Directory.Exists(temp)) Directory.Delete(temp, true);
        }
    }
}
