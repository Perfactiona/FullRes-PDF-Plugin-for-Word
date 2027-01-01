using System;
using Microsoft.Win32;

namespace FullResLocale {
    // Shared by the Word COM add-in and its standalone uninstall dialog.
    internal static class Preferences {
        const string Key = @"Software\FullResWord\Preferences";
        public static bool IsChinese { get; private set; }

        static Preferences() {
            try {
                using (var key = Registry.CurrentUser.OpenSubKey(Key)) {
                    IsChinese = String.Equals(key?.GetValue("Language") as string,
                                              "zh-CN", StringComparison.OrdinalIgnoreCase);
                }
            } catch {
                // No preference, or the user's registry cannot be read.
                IsChinese = false;
            }
        }

        public static string T(string en, string zh) => IsChinese ? zh : en;

        public static void Switch() {
            bool next = !IsChinese;
            using (var key = Registry.CurrentUser.CreateSubKey(Key)) {
                if (key == null) throw new InvalidOperationException(T(
                    "Could not save your language preference.", "无法保存语言偏好。"));
                key.SetValue("Language", next ? "zh-CN" : "en", RegistryValueKind.String);
            }
            IsChinese = next;
        }
    }
}
