using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Security.Cryptography.Xml;
using System.Security.Principal;
using System.Xml;
using System.Xml.Linq;
using System.Threading;
using Microsoft.Win32;
using WordLens.Core;

namespace WordLens.Setup
{
    public sealed class RsaSha256Description : SignatureDescription
    {
        public RsaSha256Description()
        {
            KeyAlgorithm = typeof(RSACryptoServiceProvider).FullName;
            DigestAlgorithm = typeof(SHA256Managed).FullName;
            FormatterAlgorithm = typeof(RSAPKCS1SignatureFormatter).FullName;
            DeformatterAlgorithm = typeof(RSAPKCS1SignatureDeformatter).FullName;
        }
        public override AsymmetricSignatureDeformatter CreateDeformatter(AsymmetricAlgorithm key)
        {
            var formatter = new RSAPKCS1SignatureDeformatter(key);
            formatter.SetHashAlgorithm("SHA256");
            return formatter;
        }
    }
    internal static class Program
    {
        internal static string Root = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Programs", "WordLens");
        internal static string Transaction = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLens", "SetupTransaction");
        internal static string Registration = @"Software\Microsoft\Office\Word\Addins\WordLens.AddIn";
        internal static AppConfiguration Configuration = new AppConfiguration();
        internal static string UserData = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "WordLens");
        const string Inclusion = @"Software\Microsoft\VSTO\Security\Inclusion";
        static string Manifest { get { return Path.Combine(Root, "WordLens.AddIn.vsto"); } }
        static Uri Location { get { return new Uri(Manifest); } }
        static string StatePath { get { return Path.Combine(Root, "setup-state.xml"); } }
        static string Journal { get { return Path.Combine(Transaction, "journal.xml"); } }
        static bool Chinese;
        internal static Action<int> RetryDelay = Thread.Sleep;
        internal static Action<string, string> MoveTransactionDirectory = Directory.Move;
        internal static Action<string> RetryLog = message => Console.Error.WriteLine(message);
        internal static void RetryFileOperation(string operation, Action action)
        {
            int[] delays = { 200, 400, 800, 1200, 1600 };
            for (int attempt = 0; ; attempt++)
            {
                try
                {
                    action();
                    if (attempt > 0) RetryLog(operation + " succeeded on attempt " + (attempt + 1) + "/6.");
                    return;
                }
                catch (Exception e)
                {
                    if (!(e is IOException) && !(e is UnauthorizedAccessException)) throw;
                    RetryLog(operation + " attempt " + (attempt + 1) + "/6: " + e);
                    if (attempt == delays.Length) throw;
                    RetryDelay(delays[attempt]);
                }
            }
        }
        static void FileOperation(bool retry, string operation, Action action)
        {
            if (retry) RetryFileOperation(operation, action); else action();
        }
        static Exception Fail(string en, string zh) { return new InvalidOperationException(Chinese ? zh : en); }
        static XElement Read(string path) { return File.Exists(path) ? XElement.Load(path) : null; }
        static void Save(XElement value, string path)
        {
            RetryFileOperation("create state directory", () => Directory.CreateDirectory(Path.GetDirectoryName(path)));
            string temp = path + ".tmp";
            RetryFileOperation("write state", () => value.Save(temp));
            RetryFileOperation("publish state", () => { if (File.Exists(path)) File.Replace(temp, path, null); else File.Move(temp, path); });
        }
        internal static void NoLinks(string path)
        {
            for (var d = new DirectoryInfo(path); d != null; d = d.Parent)
                if (d.Exists && (d.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("Reparse points are not supported: " + d.FullName);
        }
        internal static void CopyTree(string source, string destination)
        {
            NoLinks(source); NoLinks(destination);
            RetryFileOperation("create backup directory", () => Directory.CreateDirectory(destination));
            foreach (string file in Directory.GetFiles(source))
            {
                if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0) throw new IOException("Linked file: " + file);
                RetryFileOperation("copy backup file", () => File.Copy(file, Path.Combine(destination, Path.GetFileName(file)), true));
            }
            foreach (string dir in Directory.GetDirectories(source)) CopyTree(dir, Path.Combine(destination, Path.GetFileName(dir)));
        }
        static void DeleteTree(string path, bool retry = false)
        {
            NoLinks(path);
            if (!Directory.Exists(path)) return;
            foreach (string dir in Directory.GetDirectories(path)) DeleteTree(dir, retry);
            foreach (string file in Directory.GetFiles(path))
            {
                if ((File.GetAttributes(file) & FileAttributes.ReparsePoint) != 0) throw new IOException("Linked file: " + file);
                FileOperation(retry, "delete transaction file", () => File.Delete(file));
            }
            FileOperation(retry, "delete transaction directory", () => Directory.Delete(path));
        }
        static bool WordRunning()
        {
            int session = Process.GetCurrentProcess().SessionId;
            return Process.GetProcessesByName("WINWORD").Any(p => { using (p) { return p.SessionId == session; } });
        }
        static void RequireClosed()
        {
            if (WordRunning()) throw Fail("Save your documents and close all Word windows, then retry.", "请保存文档并关闭所有 Word 窗口后重试。");
        }
        internal static bool RuntimePresent()
        {
            string loader = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonProgramFiles), "Microsoft Shared", "VSTO", "10.0", "VSTOLoader.dll");
            if (!File.Exists(loader)) return false;
            using (var reader = new BinaryReader(File.OpenRead(loader)))
            {
                reader.BaseStream.Position = 0x3c;
                reader.BaseStream.Position = reader.ReadInt32();
                if (reader.ReadUInt32() != 0x4550 || reader.ReadUInt16() != 0x8664) return false;
            }
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
                using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                    foreach (var name in new[] { "v4R", "v4" })
                        using (var key = machine.OpenSubKey(@"SOFTWARE\Microsoft\VSTO Runtime Setup\" + name))
                        {
                            Version version;
                            if (key != null && Version.TryParse(Convert.ToString(key.GetValue("Version")), out version) &&
                                version >= new Version(10, 0, 21022)) return true;
                        }
            return false;
        }
        static void CheckEnvironment()
        {
            RequireClosed();
            using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
            {
                using (var os = machine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion"))
                    if (!Environment.Is64BitOperatingSystem || Int32.Parse(Convert.ToString(os.GetValue("CurrentBuildNumber", "0"))) < 22000 ||
                        Environment.GetEnvironmentVariable("PROCESSOR_ARCHITECTURE") != "AMD64")
                        throw Fail("Windows 11 x64 is required.", "需要 Windows 11 x64。");
                using (var net = machine.OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full"))
                    if (net == null || Convert.ToInt32(net.GetValue("Release", 0)) < 528040)
                        throw Fail(".NET Framework 4.8 or newer is required.", "需要 .NET Framework 4.8 或更新版本。");
                using (var word = machine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE"))
                {
                    string path = word == null ? null : Convert.ToString(word.GetValue(""));
                    if (String.IsNullOrEmpty(path) || !File.Exists(path))
                        throw Fail("64-bit desktop Word is required.", "需要 64 位桌面 Word。");
                    using (var reader = new BinaryReader(File.OpenRead(path)))
                    {
                        reader.BaseStream.Position = 0x3c;
                        reader.BaseStream.Position = reader.ReadInt32();
                        if (reader.ReadUInt32() != 0x4550 || reader.ReadUInt16() != 0x8664)
                            throw Fail("32-bit Word is not supported.", "不支持 32 位 Word。");
                    }
                }
                using (var office = machine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
                {
                    string products = office == null ? "" : Convert.ToString(office.GetValue("ProductReleaseIds", ""));
                    string[] supported = { "O365", "2024" };
                    if (!supported.Any(s => products.IndexOf(s, StringComparison.OrdinalIgnoreCase) >= 0))
                        throw Fail("Only Microsoft 365 or Word/Office 2024 is supported. This Office edition could not be confirmed.", "仅支持 Microsoft 365 或 Word/Office 2024，无法确认当前 Office 版本。");
                }
            }
        }
        static Type TrustType(string name)
        {
            return Assembly.Load("Microsoft.VisualStudio.Tools.Office.Runtime.v10.0, Version=10.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a")
                .GetType("Microsoft.VisualStudio.Tools.Office.Runtime.Security." + name, true);
        }
        internal static string[] TrustKeys()
        {
            // The public API exposes Contains/Add/Remove, but no enumeration. Inspect only this exact URI.
            using (var parent = Registry.CurrentUser.OpenSubKey(Inclusion))
            {
                if (parent == null) return new string[0];
                return parent.GetSubKeyNames().Select(name => {
                    using (var key = parent.OpenSubKey(name))
                    {
                        Uri uri;
                        return Uri.TryCreate(Convert.ToString(key.GetValue("Url")), UriKind.Absolute, out uri) &&
                            uri == Location ? Convert.ToString(key.GetValue("PublicKey")) : null;
                    }
                }).Where(key => key != null).ToArray();
            }
        }
        static void AddTrust()
        {
            object entry = Activator.CreateInstance(TrustType("AddInSecurityEntry"), Location, ReleaseIdentity.PublicKey);
            TrustType("UserInclusionList").GetMethod("Add").Invoke(null, new[] { entry });
            if (!(bool)TrustType("UserInclusionList").GetMethod("Contains").Invoke(null, new[] { entry }))
                throw Fail("VSTO trust was not accepted. Check organization policy.", "VSTO 信任未生效，请检查组织策略。");
        }
        static void RemoveOwnedTrust()
        {
            var keys = TrustKeys();
            if (keys.Length > 0 && keys.All(k => k == ReleaseIdentity.PublicKey))
                TrustType("UserInclusionList").GetMethod("Remove").Invoke(null, new object[] { Location });
        }
        static XElement SnapshotRegistration()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(Registration))
            {
                var result = new XElement("registration", new XAttribute("exists", key != null));
                if (key != null)
                {
                    if (key.GetSubKeyNames().Length > 0) throw new IOException("Unexpected registration subkeys.");
                    foreach (var name in key.GetValueNames().OrderBy(n => n, StringComparer.Ordinal))
                    {
                        var kind = key.GetValueKind(name);
                        if (kind != RegistryValueKind.String && kind != RegistryValueKind.DWord) throw new IOException("Unexpected registration value type.");
                        result.Add(new XElement("value", new XAttribute("name", name), new XAttribute("kind", kind), key.GetValue(name)));
                    }
                }
                return result;
            }
        }
        static bool OurRegistration()
        {
            using (var key = Registry.CurrentUser.OpenSubKey(Registration))
                return key != null && String.Equals(Convert.ToString(key.GetValue("Manifest")), Location.AbsoluteUri + "|vstolocal", StringComparison.OrdinalIgnoreCase);
        }
        static void RestoreRegistration(XElement previous)
        {
            // Do not remove a registration changed by another installer or development build.
            using (var key = Registry.CurrentUser.OpenSubKey(Registration))
                if (key != null && !OurRegistration()) return;
            Registry.CurrentUser.DeleteSubKeyTree(Registration, false);
            if ((bool)previous.Attribute("exists"))
                using (var key = Registry.CurrentUser.CreateSubKey(Registration))
                    foreach (var value in previous.Elements("value"))
                    {
                        var kind = (RegistryValueKind)Enum.Parse(typeof(RegistryValueKind), (string)value.Attribute("kind"));
                        key.SetValue((string)value.Attribute("name"), kind == RegistryValueKind.DWord ? (object)Int32.Parse(value.Value) : value.Value, kind);
                    }
        }
        internal static void CheckConflict(string[] keys, bool registrationExists, bool owned, bool matches)
        {
            if (keys.Any(k => k != ReleaseIdentity.PublicKey)) throw Fail(
                "A different signing key is trusted at this location. This signing key change is unexpected.\r\n\r\nOnly if you have verified and trust the source of this installer, close Word, manually uninstall the previous version of WordLens from Windows Settings > Apps > Installed apps, then run this installer again.",
                "此安装位置已有其他签名公钥的信任项。签名公钥发生了预期之外的变更。\r\n\r\n解决方法：仅在您已确认并信任本安装包来源的情况下，请关闭 Word，在 Windows“设置 → 应用 → 已安装的应用”中手动卸载旧版本 WordLens，然后重新运行本安装程序。");
            if (registrationExists && (!owned || !matches)) throw Fail("A different or development WordLens registration exists. Remove it first.", "已有其他或开发版 WordLens 注册，请先移除该注册。");
        }
        static void Check()
        {
            RequireClosed(); NoLinks(Root); NoLinks(Transaction);
            if (File.Exists(Journal)) Rollback();
            DeleteTree(Transaction + ".committed", true);
            var state = Read(StatePath);
            var registration = SnapshotRegistration();
            CheckConflict(TrustKeys(), (bool)registration.Attribute("exists"), state != null, OurRegistration());
            if (state != null)
            {
                if ((string)state.Attribute("key") != ReleaseIdentity.PublicKey) throw Fail("Signing key changed.", "签名公钥已变更。");
                if (new Version((string)state.Attribute("version")) > new Version(ReleaseIdentity.Version))
                    throw Fail("A newer version is already installed.", "已安装较新版本，不能降级。");
            }
            else if (Directory.Exists(Root) && Directory.EnumerateFileSystemEntries(Root).Any())
                throw Fail("The installation folder already contains unmanaged files.", "安装目录中已有不属于本安装器管理的文件。");
        }
        internal static void VerifyManifest(string path)
        {
            CryptoConfig.AddAlgorithm(typeof(SHA256Managed), "http://www.w3.org/2000/09/xmldsig#sha256");
            CryptoConfig.AddAlgorithm(typeof(RsaSha256Description), "http://www.w3.org/2000/09/xmldsig#rsa-sha256");
            var doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            doc.Load(path);
            var ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("d", SignedXml.XmlDsigNamespaceUrl);
            var signature = doc.DocumentElement.SelectSingleNode("d:Signature", ns) as XmlElement;
            if (signature == null) throw new IOException("Missing manifest signature.");
            var rsaNode = signature.SelectSingleNode("d:KeyInfo/d:KeyValue/d:RSAKeyValue", ns);
            using (var rsa = new RSACryptoServiceProvider())
            {
                rsa.FromXmlString(ReleaseIdentity.PublicKey);
                var signed = new SignedXml(doc);
                signed.LoadXml(signature);
                if (rsaNode == null || !signed.CheckSignature(rsa)) throw new IOException("Invalid manifest signature or signing key.");
            }
        }
        static void Begin()
        {
            Check();
            DeleteTree(Transaction, true);
            RetryFileOperation("create transaction directory", () => Directory.CreateDirectory(Transaction));
            if (Directory.Exists(Root)) CopyTree(Root, Path.Combine(Transaction, "backup"));
            var old = Read(StatePath);
            Save(new XElement("transaction",
                new XAttribute("hadDirectory", Directory.Exists(Root)),
                new XAttribute("addTrust", TrustKeys().Length == 0),
                new XAttribute("trustOwned", old != null && (bool)old.Attribute("trustOwned")),
                SnapshotRegistration()), Journal);
        }
        static void Apply()
        {
            RequireClosed();
            var journal = Read(Journal);
            if (journal == null) throw new IOException("Missing install transaction.");
            VerifyManifest(Manifest);
            VerifyManifest(Path.Combine(Root, "WordLens.AddIn.dll.manifest"));
            CheckConflict(TrustKeys(), false, false, false);
            if ((bool)journal.Attribute("addTrust")) AddTrust();
            using (var key = Registry.CurrentUser.CreateSubKey(Registration))
            {
                key.SetValue("Manifest", Location.AbsoluteUri + "|vstolocal");
                key.SetValue("FriendlyName", "WordLens");
                key.SetValue("Description", "WordLens image viewer");
                // Preserve user-disabled state on upgrades.
                key.SetValue("LoadBehavior", key.GetValue("LoadBehavior", 3), RegistryValueKind.DWord);
            }
            Save(new XElement("installation", new XAttribute("version", ReleaseIdentity.Version),
                new XAttribute("key", ReleaseIdentity.PublicKey),
                new XAttribute("trustOwned", (bool)journal.Attribute("addTrust") || (bool)journal.Attribute("trustOwned")), SnapshotRegistration()), StatePath);
        }
        static void Rollback()
        {
            RequireClosed();
            var journal = Read(Journal);
            if (journal == null) return;
            if ((bool)journal.Attribute("addTrust")) RemoveOwnedTrust();
            RestoreRegistration(journal.Element("registration"));
            DeleteTree(Root, true);
            if ((bool)journal.Attribute("hadDirectory")) CopyTree(Path.Combine(Transaction, "backup"), Root);
            DeleteTree(Transaction, true);
        }
        static void Commit()
        {
            // The atomic rename is the commit point. Interrupted cleanup cannot make a committed install roll back.
            NoLinks(Transaction);
            DeleteTree(Transaction + ".committed", true);
            RetryFileOperation("commit transaction rename", () => MoveTransactionDirectory(Transaction, Transaction + ".committed"));
            try { DeleteTree(Transaction + ".committed", true); }
            catch (IOException) { /* Retry garbage collection on the next install. */ }
            catch (UnauthorizedAccessException) { /* The committed backup is never used for rollback. */ }
        }
        static bool MatchesOwnedRegistration(XElement expected, XElement actual)
        {
            if (expected == null) return false;
            expected = new XElement(expected);
            actual = new XElement(actual);
            // Word and users legitimately change LoadBehavior when disabling the add-in.
            foreach (var node in expected.Elements("value").Where(n => (string)n.Attribute("name") == "LoadBehavior").ToArray()) node.Remove();
            foreach (var node in actual.Elements("value").Where(n => (string)n.Attribute("name") == "LoadBehavior").ToArray()) node.Remove();
            return XElement.DeepEquals(expected, actual);
        }
        static void Uninstall()
        {
            RequireClosed(); NoLinks(Root);
            var state = Read(StatePath);
            if (state == null || (string)state.Attribute("key") != ReleaseIdentity.PublicKey)
                throw new IOException("Missing or incompatible installation ownership record.");
            if ((bool)state.Attribute("trustOwned")) RemoveOwnedTrust();
            if (OurRegistration() && MatchesOwnedRegistration(state.Element("registration"), SnapshotRegistration())) Registry.CurrentUser.DeleteSubKeyTree(Registration, false);
            File.Delete(StatePath);
        }
        static void CleanupUserData()
        {
            RequireClosed();
            DeleteTree(UserData);
        }
        static int Main(string[] args)
        {
            if (args.Length == 5 && args[0] == "relaunch-uninstall")
            {
                try { using (UninstallRelaunch.Start(Int32.Parse(args[1]), args[2], args[3], args[4] == "zh")) { } return 0; }
                catch (Exception e) { Console.Error.WriteLine(e.Message); return 1; }
            }
            if (args.Length == 3 && args[0] == "watch-log")
            {
                try { using (SetupLogWatcher.Start(Int32.Parse(args[1]), args[2])) { } return 0; }
                catch { return 1; } // Log finalization must never prevent installation or destroy the original log.
            }
            Chinese = args.Contains("zh");
            if (args.Length > 1 && args[1] != "zh" && args[0] != "verify")
                RetryLog = message => { try { File.AppendAllText(args[1] + ".trace", message + Environment.NewLine); } catch { } };
            try
            {
                if (args.Length == 0) return 2;
                switch (args[0])
                {
                    case "environment": CheckEnvironment(); break;
                    case "runtime": return RuntimePresent() ? 0 : 10;
                    case "config": Configuration.InitializeInstallation(); break;
                    case "runtime-installed": Configuration.RecordVstoRuntimeInstallation(); break;
                    case "check": Check(); break;
                    case "begin": Begin(); break;
                    case "apply": Apply(); break;
                    case "commit": Commit(); break;
                    case "rollback": Rollback(); break;
                    case "uninstall": Uninstall(); break;
                    case "cleanup-user-data": CleanupUserData(); break;
                    case "closed": RequireClosed(); break;
                    case "verify": VerifyManifest(args[1]); break;
                    default: return 2;
                }
                return 0;
            }
            catch (Exception e)
            {
                RetryLog(args[0] + " failed: " + e);
                string message = (e.InnerException ?? e).Message;
                if (args.Length > 1 && args[1] != "zh" && args[0] != "verify") File.WriteAllText(args[1], message);
                Console.Error.WriteLine(message);
                return 1;
            }
        }
    }
}
