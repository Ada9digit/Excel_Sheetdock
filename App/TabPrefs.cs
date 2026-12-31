using Microsoft.Win32;

namespace SheetDock
{
    /// <summary>
    /// Remembers whether the user chose to hide Excel's sheet tabs. Default: tabs stay visible, so a
    /// workbook can never reach another computer with its tabs hidden unless the user asked to hide them.
    /// </summary>
    internal static class TabPrefs
    {
        private const string KeyPath = @"Software\SheetDock";
        private const string ValueName = "HideSheetTabs";
        private static bool? _hide;

        public static bool Hide
        {
            get
            {
                if (_hide.HasValue) return _hide.Value;
                bool hide = false;
                try
                {
                    using (var key = Registry.CurrentUser.OpenSubKey(KeyPath))
                        hide = key?.GetValue(ValueName) is int i && i == 1;
                }
                catch { }
                _hide = hide;
                return hide;
            }
            set
            {
                _hide = value;
                try
                {
                    using (var key = Registry.CurrentUser.CreateSubKey(KeyPath))
                        key?.SetValue(ValueName, value ? 1 : 0, RegistryValueKind.DWord);
                }
                catch { }
            }
        }
    }
}
