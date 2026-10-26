using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using WordLens.Core;
using WordLens.Setup;

internal static class ConfigurationTests
{
    static void Check(bool condition, string name)
    {
        if (!condition) throw new Exception(name);
        Console.WriteLine("PASS " + name);
    }
    static Process Child(string arguments)
    {
        return Process.Start(new ProcessStartInfo(Assembly.GetExecutingAssembly().Location, arguments)
            { UseShellExecute = false, CreateNoWindow = true });
    }
    internal static bool TryRunChild(string[] args)
    {
        if (args.Length == 4 && args[0] == "--log-parent")
        {
            using (var stream = new FileStream(args[1], FileMode.Create, FileAccess.Write, FileShare.Read))
            using (var writer = new StreamWriter(stream))
            {
                writer.WriteLine("Log opened."); writer.Flush();
                var deadline = DateTime.UtcNow.AddSeconds(20);
                while (!File.Exists(args[2]) && DateTime.UtcNow < deadline) Thread.Sleep(20);
                if (!File.Exists(args[2])) Environment.Exit(90);
                writer.WriteLine("Log closed.");
            }
            Environment.Exit(Int32.Parse(args[3]));
            return true;
        }
        if (args.Length == 2 && args[0] == "--config-language")
        {
            var configuration = new AppConfiguration(args[1]);
            for (int i = 0; i < 30; i++) configuration.SetLanguage(i % 2 == 0 ? "en" : "zh-CN");
            return true;
        }
        return false;
    }
    internal static void Run(string root)
    {
        string directory = Path.Combine(root, "配置 tests");
        Directory.CreateDirectory(directory);
        var configuration = new AppConfiguration(Path.Combine(directory, "config.ini"));
        Check(configuration.Language == "auto" && !File.Exists(configuration.FilePath), "read missing configuration without creating it");
        configuration.InitializeInstallation();
        Check(configuration.Language == "auto" && !configuration.VstoRuntimeInstalledByWordLens, "first installation creates default fields");
        byte[] bytes = File.ReadAllBytes(configuration.FilePath);
        Check(bytes.Length > 2 && bytes[0] == 255 && bytes[1] == 254, "new INI uses Unicode BOM");
        File.AppendAllText(configuration.FilePath, "\r\n[Future]\r\nvalue=保留\r\n", Encoding.Unicode);
        configuration.SetLanguage("zh-CN");
        configuration.RecordVstoRuntimeInstallation();
        configuration.EnsureDefaults();
        Check(new AppConfiguration(configuration.FilePath).Language == "zh-CN" && configuration.VstoRuntimeInstalledByWordLens,
            "default initialization preserves language and recorded runtime installation");
        configuration.SetLanguage("en");
        Check(configuration.VstoRuntimeInstalledByWordLens && File.ReadAllText(configuration.FilePath).Contains("value=保留"),
            "language update preserves runtime flag and unknown Unicode fields");
        configuration.InitializeInstallation();
        Check(!configuration.VstoRuntimeInstalledByWordLens && configuration.Language == "en" &&
            File.ReadAllText(configuration.FilePath).Contains("value=保留"),
            "new installation resets runtime flag while preserving language and unknown fields");
        configuration.RecordVstoRuntimeInstallation();
        Check(configuration.VstoRuntimeInstalledByWordLens, "runtime installed during current installation sets flag to true");
        configuration.InitializeInstallation();
        Check(!configuration.VstoRuntimeInstalledByWordLens, "installation without runtime installation leaves flag false");
        var partial = new AppConfiguration(Path.Combine(directory, "partial.ini"));
        File.WriteAllText(partial.FilePath, "[General]\r\nlanguage=invalid\r\n[Future]\r\nvalue=kept\r\n", Encoding.Unicode);
        partial.EnsureDefaults();
        Check(partial.Language == "auto" && !partial.VstoRuntimeInstalledByWordLens &&
            File.ReadAllText(partial.FilePath).Contains("language=invalid"), "missing fields filled and invalid language reads as auto without overwriting existing values");
        var blocked = new AppConfiguration(directory);
        bool failed = false;
        try { blocked.EnsureDefaults(); } catch (IOException) { failed = true; } catch (UnauthorizedAccessException) { failed = true; }
        Check(failed, "unwritable configuration reports failure");
        using (var child = Child("--config-language \"" + configuration.FilePath + "\""))
        {
            for (int i = 0; i < 30; i++) configuration.RecordVstoRuntimeInstallation();
            Check(child.WaitForExit(20000) && child.ExitCode == 0, "concurrent language writer completes");
        }
        Check(configuration.Language == "zh-CN" && configuration.VstoRuntimeInstalledByWordLens,
            "cross-process field updates preserve both values");
        foreach (int exitCode in new[] { 0, 1, 2 }) LogTest(directory, exitCode);
        bool rejected = false;
        try { using (SetupLogWatcher.Start(Process.GetCurrentProcess().Id, Path.Combine(directory, "custom.txt"))) { } }
        catch (ArgumentException) { rejected = true; }
        Check(rejected, "watcher rejects non-default log filenames");
    }
    static void LogTest(string root, int exitCode)
    {
        string directory = Path.Combine(root, "log " + exitCode);
        Directory.CreateDirectory(directory);
        string source = Path.Combine(directory, "Setup Log 2026-10-26 #001.txt");
        string target = Path.Combine(directory, "WordLens Setup Log 2026-10-26 #001.txt");
        string gate = Path.Combine(directory, "exit gate");
        File.WriteAllText(target, "existing log");
        using (var parent = Child("--log-parent \"" + source + "\" \"" + gate + "\" " + exitCode))
        {
            var deadline = DateTime.UtcNow.AddSeconds(10);
            while (!File.Exists(source) && DateTime.UtcNow < deadline) Thread.Sleep(20);
            Check(File.Exists(source), "log parent started " + exitCode);
            using (var watcher = SetupLogWatcher.Start(parent.Id, source))
            {
                // Even before the watcher starts waiting, the writer's handle prevents an early rename.
                Check(File.Exists(source), "log remains at original path while installation runs " + exitCode);
                File.WriteAllText(gate, "exit");
                Check(parent.WaitForExit(10000) && parent.ExitCode == exitCode, "installation exit scenario " + exitCode);
                Check(watcher.WaitForExit(20000), "log watcher exits " + exitCode);
            }
        }
        string renamed = Path.Combine(directory, "WordLens Setup Log 2026-10-26 #001 (1).txt");
        Check(!File.Exists(source) && File.Exists(renamed) && File.ReadAllText(renamed).Contains("Log closed."),
            "renamed log includes final line after installation exit " + exitCode);
        Check(File.ReadAllText(target) == "existing log", "log name collision preserves existing log " + exitCode);
    }
}
