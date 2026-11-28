// TabSettings.cs
// Original clean-room code for the "Office Tabs" add-in.
// Tiny per-user settings store backed by the registry:
//   HKCU\Software\OfficeTabsAddin
// Values: TabBarPosition ("Top" or "Bottom"), TabBarVisible (1/0).

using System;
using Microsoft.Win32;

namespace OfficeTabsAddin
{
    public enum TabBarPosition
    {
        Top = 0,
        Bottom = 1
    }

    public sealed class TabSettings
    {
        private const string KeyPath = @"Software\OfficeTabsAddin";

        public TabBarPosition Position { get; set; }
        public bool Visible { get; set; }

        public TabSettings()
        {
            Position = TabBarPosition.Top;
            Visible = true;
        }

        public static TabSettings Load()
        {
            var settings = new TabSettings();
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(KeyPath, false))
                {
                    if (key != null)
                    {
                        object pos = key.GetValue("TabBarPosition");
                        if (pos != null && string.Equals(Convert.ToString(pos), "Bottom", StringComparison.OrdinalIgnoreCase))
                        {
                            settings.Position = TabBarPosition.Bottom;
                        }

                        object vis = key.GetValue("TabBarVisible");
                        if (vis != null)
                        {
                            settings.Visible = Convert.ToInt32(vis) != 0;
                        }
                    }
                }
            }
            catch (Exception)
            {
                // Defaults are fine when the key does not exist yet.
            }
            return settings;
        }

        public void Save()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.CreateSubKey(KeyPath))
                {
                    if (key != null)
                    {
                        key.SetValue("TabBarPosition", Position == TabBarPosition.Bottom ? "Bottom" : "Top", RegistryValueKind.String);
                        key.SetValue("TabBarVisible", Visible ? 1 : 0, RegistryValueKind.DWord);
                    }
                }
            }
            catch (Exception)
            {
                // Settings are a convenience; never fail the add-in over them.
            }
        }
    }
}
