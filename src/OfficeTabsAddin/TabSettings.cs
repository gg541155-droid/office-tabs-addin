// TabSettings.cs
// Original clean-room code for the "Office Tabs" add-in.
// Tiny per-user settings store backed by the registry:
//   HKCU\Software\OfficeTabsAddin
// Values: TabBarPosition ("Top" or "Bottom"), TabBarVisible (1/0).

using System;
using System.Collections.Generic;
using Microsoft.Win32;

namespace OfficeTabsAddin
{
    public enum TabBarPosition
    {
        Top = 0,
        Bottom = 1
    }

    /// <summary>v2: tab look — New (taller, two-line titles) or Classic (compact, single-line).</summary>
    public enum TabStyle
    {
        New = 0,
        Classic = 1
    }

    /// <summary>v2: where the embedded bar sits — below the ribbon (like the reference product) or above it.</summary>
    public enum BarPlacement
    {
        BelowRibbon = 0,
        AboveRibbon = 1
    }

    public sealed class TabSettings
    {
        private const string KeyPath = @"Software\OfficeTabsAddin";

        public TabBarPosition Position { get; set; }
        public bool Visible { get; set; }

        // v2 additions (persisted alongside the values above).
        public TabStyle Style { get; set; }
        public BarPlacement Placement { get; set; }
        public int MaxTabWidth { get; set; }
        public bool ColorCoding { get; set; }
        public bool GroupingEnabled { get; set; }

        // v2.1 live-spec additions.
        /// <summary>True single-window mode: hide inactive document windows (Excel/Word).</summary>
        public bool SingleWindow { get; set; }
        /// <summary>Warn before closing the visible window while hidden tabs exist.</summary>
        public bool WarnOnCloseMultiple { get; set; }
        /// <summary>Wrap tab titles to two lines in New style.</summary>
        public bool WrapTabText { get; set; }
        /// <summary>Active-tab colour preset name: Default/Blue/Green/Orange/Purple/Red.</summary>
        public string SelectedTabColorName { get; set; }

        /// <summary>
        /// v2 document groups: document key (full path) -> group name.
        /// Persisted in the registry as one multi-line string
        /// "DocGroups" with "key&lt;TAB&gt;group" lines.
        /// </summary>
        public Dictionary<string, string> DocGroups { get; private set; }

        public TabSettings()
        {
            Position = TabBarPosition.Top;
            Visible = true;
            Style = TabStyle.New;
            Placement = BarPlacement.BelowRibbon;
            MaxTabWidth = 250;
            ColorCoding = true;
            GroupingEnabled = true;
            SingleWindow = true;
            WarnOnCloseMultiple = true;
            WrapTabText = true;
            SelectedTabColorName = "Default";
            DocGroups = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        /// <summary>Returns the group name for a document key, or "" when ungrouped.</summary>
        public string GetGroup(string docKey)
        {
            if (string.IsNullOrEmpty(docKey)) return string.Empty;
            string group;
            return DocGroups.TryGetValue(docKey, out group) && group != null ? group : string.Empty;
        }

        /// <summary>Assigns a document to a group ("" / null removes the assignment).</summary>
        public void SetGroup(string docKey, string group)
        {
            if (string.IsNullOrEmpty(docKey)) return;
            if (string.IsNullOrEmpty(group))
            {
                DocGroups.Remove(docKey);
            }
            else
            {
                DocGroups[docKey] = group.Trim();
            }
        }

        /// <summary>Distinct group names currently in use, sorted.</summary>
        public List<string> GetGroupNames()
        {
            var names = new List<string>();
            foreach (string g in DocGroups.Values)
            {
                if (!string.IsNullOrEmpty(g) && !names.Contains(g)) names.Add(g);
            }
            names.Sort(StringComparer.OrdinalIgnoreCase);
            return names;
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

                        object style = key.GetValue("TabStyle");
                        if (style != null && string.Equals(Convert.ToString(style), "Classic", StringComparison.OrdinalIgnoreCase))
                        {
                            settings.Style = TabStyle.Classic;
                        }

                        object placement = key.GetValue("BarPlacement");
                        if (placement != null && string.Equals(Convert.ToString(placement), "AboveRibbon", StringComparison.OrdinalIgnoreCase))
                        {
                            settings.Placement = BarPlacement.AboveRibbon;
                        }

                        object maxWidth = key.GetValue("MaxTabWidth");
                        if (maxWidth != null)
                        {
                            int w = Convert.ToInt32(maxWidth);
                            if (w >= 84 && w <= 500) settings.MaxTabWidth = w;
                        }

                        object color = key.GetValue("ColorCoding");
                        if (color != null) settings.ColorCoding = Convert.ToInt32(color) != 0;

                        object grouping = key.GetValue("GroupingEnabled");
                        if (grouping != null) settings.GroupingEnabled = Convert.ToInt32(grouping) != 0;

                        object single = key.GetValue("SingleWindow");
                        if (single != null) settings.SingleWindow = Convert.ToInt32(single) != 0;

                        object warn = key.GetValue("WarnOnCloseMultiple");
                        if (warn != null) settings.WarnOnCloseMultiple = Convert.ToInt32(warn) != 0;

                        object wrap = key.GetValue("WrapTabText");
                        if (wrap != null) settings.WrapTabText = Convert.ToInt32(wrap) != 0;

                        object selColor = key.GetValue("SelectedTabColor");
                        if (selColor != null) settings.SelectedTabColorName = Convert.ToString(selColor);

                        object groups = key.GetValue("DocGroups");
                        if (groups != null)
                        {
                            string[] lines = Convert.ToString(groups).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
                            foreach (string line in lines)
                            {
                                int tab = line.IndexOf('\t');
                                if (tab > 0 && tab < line.Length - 1)
                                {
                                    settings.DocGroups[line.Substring(0, tab)] = line.Substring(tab + 1);
                                }
                            }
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
                        key.SetValue("TabStyle", Style == TabStyle.Classic ? "Classic" : "New", RegistryValueKind.String);
                        key.SetValue("BarPlacement", Placement == BarPlacement.AboveRibbon ? "AboveRibbon" : "BelowRibbon", RegistryValueKind.String);
                        key.SetValue("MaxTabWidth", MaxTabWidth, RegistryValueKind.DWord);
                        key.SetValue("ColorCoding", ColorCoding ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("GroupingEnabled", GroupingEnabled ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("SingleWindow", SingleWindow ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("WarnOnCloseMultiple", WarnOnCloseMultiple ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("WrapTabText", WrapTabText ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("SelectedTabColor", SelectedTabColorName ?? "Default", RegistryValueKind.String);

                        var lines = new List<string>();
                        foreach (KeyValuePair<string, string> pair in DocGroups)
                        {
                            if (!string.IsNullOrEmpty(pair.Key) && !string.IsNullOrEmpty(pair.Value))
                            {
                                lines.Add(pair.Key + "\t" + pair.Value);
                            }
                        }
                        key.SetValue("DocGroups", string.Join("\n", lines.ToArray()), RegistryValueKind.String);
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
