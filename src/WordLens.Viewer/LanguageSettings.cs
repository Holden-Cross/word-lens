using System;
using System.Globalization;
using System.IO;
using WordLens.Core;

namespace WordLens.Viewer {
    public static class LanguageSettings {
        public static string SettingsPath => AppConfiguration.DefaultPath;
        public static CultureInfo Match(CultureInfo culture) => CultureInfo.GetCultureInfo(
            culture.Name == "zh-CN" || culture.Name == "zh-SG" || culture.Name == "zh-Hans" ? "zh-CN" : "en");
        public static string Read() {
            try {
                return new AppConfiguration().Language;
            }
            catch (IOException) { return "auto"; }
            catch (UnauthorizedAccessException) { return "auto"; }
        }
        public static void Write(string value) {
            new AppConfiguration().SetLanguage(value);
        }
    }
}