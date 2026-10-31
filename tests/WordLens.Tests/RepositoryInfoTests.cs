using System;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void RepositoryToolTipTests() {
            const string original = "WordLens v1.2.3";
            foreach (string commit in new[] { null, "", "abcdef0", new string('a', 39), new string('a', 41), new string('g', 40), new string('a', 40) + "\n" }) {
                Check(RepositoryInfo.FormatToolTip("1.2.3", commit) == original, "Missing or invalid commit preserves original tooltip");
            }
            foreach (int length in new[] { 40, 64 }) {
                Check(RepositoryInfo.FormatToolTip("1.2.3", "ABCDEF01" + new string('2', length - 8)) ==
                    original + Environment.NewLine + "Commit: abcdef0", "Commit uses exactly seven lowercase characters");
            }
        }
    }
}