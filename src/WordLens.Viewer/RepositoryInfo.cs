using System;
using System.Reflection;
using System.Text.RegularExpressions;

namespace WordLens.Viewer {
    internal static class RepositoryInfo {
        internal static readonly string ToolTip = ReadToolTip();

        private static string ReadToolTip() {
            var assembly = typeof(RepositoryInfo).Assembly;
            string commit = null;
            foreach (AssemblyMetadataAttribute attribute in assembly.GetCustomAttributes(typeof(AssemblyMetadataAttribute), false)) {
                if (attribute.Key == "WordLensInstallerCommit") {
                    commit = attribute.Value;
                    break;
                }
            }
            return FormatToolTip(assembly.GetName().Version.ToString(3), commit);
        }

        internal static string FormatToolTip(string version, string commit) {
            string text = "WordLens v" + version;
            if (commit != null && Regex.IsMatch(commit, @"\A(?:[0-9a-fA-F]{40}|[0-9a-fA-F]{64})\z")) {
                text += Environment.NewLine + "Commit: " + commit.Substring(0, 7).ToLowerInvariant();
            }
            return text;
        }
    }
}