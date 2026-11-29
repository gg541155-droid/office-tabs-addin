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

    /// <summary>v2.2: overflow behaviour of the tab strip (mirrors the reference product's Layout option).</summary>
    public enum TabLayoutMode
    {
        Compression = 0,
        MultiLine = 1
    }

    /// <summary>v2.2: tab SHAPE variants (the reference product's ribbon Style dropdown), separate from New/Classic.</summary>
    public enum TabShape
    {
        Edge = 0,        // slanted trapezoid — the v2 look
        Chrome = 1,      // rounded-top tab ("Imitate Chrome")
        RightAngle = 2,  // plain rectangle
        LeftRounded = 3, // rounded corners on the left side
        RightRounded = 4, // rounded corners on the right side
        Rounded = 5      // v2.3: rounded-corner rectangle with a small gap between
                         // tabs — the reference product's New-style "Imitate Edge"
                         // look (Edge-browser-like). The default from v2.3 on.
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

        // v2.2 additions (Options dialog "General & Position" / "Style & Color").
        public bool DoubleClickClose { get; set; }
        public bool MiddleClickClose { get; set; }
        public bool DragTabs { get; set; }
        public bool BoldActiveTab { get; set; }
        public bool ShowIconOnTab { get; set; }
        public bool AltNSelect { get; set; }
        public bool CtrlQToggle { get; set; }
        public TabLayoutMode LayoutMode { get; set; }
        /// <summary>Max tab width expressed in characters (reference default 85).</summary>
        public int MaxTabWidthChars { get; set; }
        /// <summary>Fixed tab width in px; 0 = off (reference default 150 when enabled).</summary>
        public int FixedTabWidth { get; set; }
        public int TabFontSize { get; set; }
        public bool CustomizeColors { get; set; }
        /// <summary>Custom selected-tab colour as ARGB int; 0 = unset.</summary>
        public int SelectedColorArgb { get; set; }
        /// <summary>Custom normal-tab colour as ARGB int; 0 = unset.</summary>
        public int NormalColorArgb { get; set; }

        /// <summary>v2.2: tab shape variant (Edge/Chrome/RightAngle/LeftRounded/RightRounded).</summary>
        public TabShape Shape { get; set; }
        /// <summary>v2.2 "More Options": auto-hide the bar while only one document is open.</summary>
        public bool HideWhenSingleTab { get; set; }
        /// <summary>v2.2 "More Options": double-click on empty bar area creates a new document.</summary>
        public bool DoubleClickBarNew { get; set; }

        /// <summary>v2.2: locked documents (full paths). A locked tab cannot be closed.</summary>
        public HashSet<string> LockedDocs { get; private set; }

        /// <summary>v2.2: per-document tab colour overrides: full path -> ARGB int.</summary>
        public Dictionary<string, int> TabColors { get; private set; }

        /// <summary>v2.2: detached documents (full paths) whose windows stay separate (never hidden).</summary>
        public HashSet<string> DetachedDocs { get; private set; }

        // v2.3 additions.
        /// <summary>v2.3: pinned documents (full paths). Pinned tabs render compact at the start of the bar.</summary>
        public HashSet<string> PinnedDocs { get; private set; }

        /// <summary>v2.3: recently closed document paths, most recent first (cap 15). Ctrl+Shift+T reopens the top.</summary>
        public List<string> ClosedDocs { get; private set; }

        /// <summary>v2.3: paths open at the last refresh — the session-restore source list.</summary>
        public List<string> OpenDocPaths { get; set; }

        /// <summary>v2.3: "Restore open files on startup" option (default OFF).</summary>
        public bool RestoreOnStartup { get; set; }

        /// <summary>
        /// v2.3 internal: true when the previous session ended through a
        /// clean shutdown path (set on shutdown, cleared as soon as a
        /// restore has run) — the crash-loop guard for session restore.
        /// </summary>
        public bool SessionEndedCleanly { get; set; }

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
            // v2.3: automatic per-file color-coding is OPT-IN — default
            // OFF for new installs (neutral tabs). A saved value, when
            // present, is respected (see Load).
            ColorCoding = false;
            GroupingEnabled = true;
            SingleWindow = true;
            WarnOnCloseMultiple = true;
            WrapTabText = true;
            SelectedTabColorName = "Default";
            DocGroups = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            DoubleClickClose = true;
            MiddleClickClose = true;
            DragTabs = true;
            BoldActiveTab = true;
            ShowIconOnTab = true;
            AltNSelect = false;
            CtrlQToggle = true;
            LayoutMode = TabLayoutMode.Compression;
            MaxTabWidthChars = 85;
            FixedTabWidth = 0;
            TabFontSize = 9;
            CustomizeColors = false;
            SelectedColorArgb = 0;
            NormalColorArgb = 0;
            LockedDocs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            TabColors = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            DetachedDocs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // v2.3: the reference product's New-style rounded-rectangle
            // tab is the default shape; the v2 trapezoid stays selectable.
            Shape = TabShape.Rounded;
            HideWhenSingleTab = false;
            DoubleClickBarNew = true;

            PinnedDocs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ClosedDocs = new List<string>();
            OpenDocPaths = new List<string>();
            RestoreOnStartup = false;
            SessionEndedCleanly = false;
        }

        public bool IsPinned(string docKey)
        {
            return !string.IsNullOrEmpty(docKey) && PinnedDocs.Contains(docKey);
        }

        public void SetPinned(string docKey, bool pinned)
        {
            if (string.IsNullOrEmpty(docKey)) return;
            if (pinned) PinnedDocs.Add(docKey); else PinnedDocs.Remove(docKey);
        }

        /// <summary>Pushes a closed document path onto the recently-closed stack (most recent first, cap 15, deduped).</summary>
        public void PushClosed(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            ClosedDocs.RemoveAll(p => string.Equals(p, path, StringComparison.OrdinalIgnoreCase));
            ClosedDocs.Insert(0, path);
            while (ClosedDocs.Count > 15) ClosedDocs.RemoveAt(ClosedDocs.Count - 1);
        }

        /// <summary>Removes and returns the most recently closed path, or null when the stack is empty.</summary>
        public string PopClosed()
        {
            if (ClosedDocs.Count == 0) return null;
            string top = ClosedDocs[0];
            ClosedDocs.RemoveAt(0);
            return top;
        }

        public bool IsLocked(string docKey)
        {
            return !string.IsNullOrEmpty(docKey) && LockedDocs.Contains(docKey);
        }

        public void SetLocked(string docKey, bool locked)
        {
            if (string.IsNullOrEmpty(docKey)) return;
            if (locked) LockedDocs.Add(docKey); else LockedDocs.Remove(docKey);
        }

        public bool IsDetached(string docKey)
        {
            return !string.IsNullOrEmpty(docKey) && DetachedDocs.Contains(docKey);
        }

        public void SetDetached(string docKey, bool detached)
        {
            if (string.IsNullOrEmpty(docKey)) return;
            if (detached) DetachedDocs.Add(docKey); else DetachedDocs.Remove(docKey);
        }

        /// <summary>Per-tab colour override as ARGB, or 0 when the tab uses automatic colour-coding.</summary>
        public int GetTabColor(string docKey)
        {
            int argb;
            return !string.IsNullOrEmpty(docKey) && TabColors.TryGetValue(docKey, out argb) ? argb : 0;
        }

        public void SetTabColor(string docKey, int argb)
        {
            if (string.IsNullOrEmpty(docKey)) return;
            if (argb == 0) TabColors.Remove(docKey); else TabColors[docKey] = argb;
        }

        /// <summary>Moves every per-path record (group, lock, colour, detached) from an old path to a new one (Rename).</summary>
        public void RemapKey(string oldKey, string newKey)
        {
            if (string.IsNullOrEmpty(oldKey) || string.IsNullOrEmpty(newKey)) return;
            string group;
            if (DocGroups.TryGetValue(oldKey, out group)) { DocGroups.Remove(oldKey); DocGroups[newKey] = group; }
            int argb;
            if (TabColors.TryGetValue(oldKey, out argb)) { TabColors.Remove(oldKey); TabColors[newKey] = argb; }
            if (LockedDocs.Remove(oldKey)) LockedDocs.Add(newKey);
            if (DetachedDocs.Remove(oldKey)) DetachedDocs.Add(newKey);
            if (PinnedDocs.Remove(oldKey)) PinnedDocs.Add(newKey);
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

                        // v2.2 values.
                        settings.DoubleClickClose = ReadBool(key, "DoubleClickClose", settings.DoubleClickClose);
                        settings.MiddleClickClose = ReadBool(key, "MiddleClickClose", settings.MiddleClickClose);
                        settings.DragTabs = ReadBool(key, "DragTabs", settings.DragTabs);
                        settings.BoldActiveTab = ReadBool(key, "BoldActiveTab", settings.BoldActiveTab);
                        settings.ShowIconOnTab = ReadBool(key, "ShowIconOnTab", settings.ShowIconOnTab);
                        settings.AltNSelect = ReadBool(key, "AltNSelect", settings.AltNSelect);
                        settings.CtrlQToggle = ReadBool(key, "CtrlQToggle", settings.CtrlQToggle);
                        settings.CustomizeColors = ReadBool(key, "CustomizeColors", settings.CustomizeColors);

                        object layout = key.GetValue("LayoutMode");
                        if (layout != null && string.Equals(Convert.ToString(layout), "MultiLine", StringComparison.OrdinalIgnoreCase))
                        {
                            settings.LayoutMode = TabLayoutMode.MultiLine;
                        }

                        object shape = key.GetValue("TabShape");
                        if (shape != null)
                        {
                            TabShape parsedShape;
                            if (Enum.TryParse(Convert.ToString(shape), true, out parsedShape))
                                settings.Shape = parsedShape;

                            // v2.3 one-time migration: "Edge" (the slanted
                            // trapezoid) was the v2.2 DEFAULT, and Save()
                            // persisted it even when the user never chose a
                            // shape — so a saved "Edge" most plausibly
                            // means "never chose". Migrate exactly that
                            // value to the new Rounded default once; any
                            // other explicitly picked shape is respected.
                            if (key.GetValue("ShapeMigratedV23") == null
                                && settings.Shape == TabShape.Edge)
                            {
                                settings.Shape = TabShape.Rounded;
                            }
                        }
                        settings.HideWhenSingleTab = ReadBool(key, "HideWhenSingleTab", settings.HideWhenSingleTab);
                        settings.DoubleClickBarNew = ReadBool(key, "DoubleClickBarNew", settings.DoubleClickBarNew);

                        settings.MaxTabWidthChars = ReadInt(key, "MaxTabWidthChars", settings.MaxTabWidthChars, 10, 300);
                        settings.FixedTabWidth = ReadInt(key, "FixedTabWidth", settings.FixedTabWidth, 0, 600);
                        settings.TabFontSize = ReadInt(key, "TabFontSize", settings.TabFontSize, 7, 14);
                        settings.SelectedColorArgb = ReadInt(key, "SelectedColorArgb", 0, int.MinValue, int.MaxValue);
                        settings.NormalColorArgb = ReadInt(key, "NormalColorArgb", 0, int.MinValue, int.MaxValue);

                        object locked = key.GetValue("LockedDocs");
                        if (locked != null)
                        {
                            foreach (string line in Convert.ToString(locked).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                                settings.LockedDocs.Add(line.Trim());
                        }
                        object detached = key.GetValue("DetachedDocs");
                        if (detached != null)
                        {
                            foreach (string line in Convert.ToString(detached).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                                settings.DetachedDocs.Add(line.Trim());
                        }
                        object tabColors = key.GetValue("TabColors");
                        if (tabColors != null)
                        {
                            foreach (string line in Convert.ToString(tabColors).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                            {
                                int tab = line.LastIndexOf('\t');
                                int argb;
                                if (tab > 0 && tab < line.Length - 1 && int.TryParse(line.Substring(tab + 1), out argb))
                                {
                                    settings.TabColors[line.Substring(0, tab)] = argb;
                                }
                            }
                        }

                        // v2.3 values.
                        object pinned = key.GetValue("PinnedDocs");
                        if (pinned != null)
                        {
                            foreach (string line in Convert.ToString(pinned).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                                settings.PinnedDocs.Add(line.Trim());
                        }
                        object closed = key.GetValue("ClosedDocs");
                        if (closed != null)
                        {
                            foreach (string line in Convert.ToString(closed).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                            {
                                string p = line.Trim();
                                if (p.Length > 0 && !settings.ClosedDocs.Contains(p)) settings.ClosedDocs.Add(p);
                            }
                            while (settings.ClosedDocs.Count > 15) settings.ClosedDocs.RemoveAt(settings.ClosedDocs.Count - 1);
                        }
                        object openPaths = key.GetValue("OpenDocs");
                        if (openPaths != null)
                        {
                            foreach (string line in Convert.ToString(openPaths).Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries))
                            {
                                string p = line.Trim();
                                if (p.Length > 0) settings.OpenDocPaths.Add(p);
                            }
                        }
                        settings.RestoreOnStartup = ReadBool(key, "RestoreOnStartup", settings.RestoreOnStartup);
                        settings.SessionEndedCleanly = ReadBool(key, "SessionEndedCleanly", settings.SessionEndedCleanly);
                    }
                }
            }
            catch (Exception)
            {
                // Defaults are fine when the key does not exist yet.
            }
            return settings;
        }

        private static bool ReadBool(RegistryKey key, string name, bool fallback)
        {
            object value = key.GetValue(name);
            return value != null ? Convert.ToInt32(value) != 0 : fallback;
        }

        private static int ReadInt(RegistryKey key, string name, int fallback, int min, int max)
        {
            object value = key.GetValue(name);
            if (value == null) return fallback;
            int parsed = Convert.ToInt32(value);
            if (parsed < min) return min;
            if (parsed > max) return max;
            return parsed;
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

                        // v2.2 values.
                        key.SetValue("DoubleClickClose", DoubleClickClose ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("MiddleClickClose", MiddleClickClose ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("DragTabs", DragTabs ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("BoldActiveTab", BoldActiveTab ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("ShowIconOnTab", ShowIconOnTab ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("AltNSelect", AltNSelect ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("CtrlQToggle", CtrlQToggle ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("CustomizeColors", CustomizeColors ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("LayoutMode", LayoutMode == TabLayoutMode.MultiLine ? "MultiLine" : "Compression", RegistryValueKind.String);
                        key.SetValue("TabShape", Shape.ToString(), RegistryValueKind.String);
                        key.SetValue("HideWhenSingleTab", HideWhenSingleTab ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("DoubleClickBarNew", DoubleClickBarNew ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("MaxTabWidthChars", MaxTabWidthChars, RegistryValueKind.DWord);
                        key.SetValue("FixedTabWidth", FixedTabWidth, RegistryValueKind.DWord);
                        key.SetValue("TabFontSize", TabFontSize, RegistryValueKind.DWord);
                        key.SetValue("SelectedColorArgb", SelectedColorArgb, RegistryValueKind.DWord);
                        key.SetValue("NormalColorArgb", NormalColorArgb, RegistryValueKind.DWord);
                        key.SetValue("LockedDocs", string.Join("\n", new List<string>(LockedDocs).ToArray()), RegistryValueKind.String);
                        key.SetValue("DetachedDocs", string.Join("\n", new List<string>(DetachedDocs).ToArray()), RegistryValueKind.String);

                        var colorLines = new List<string>();
                        foreach (KeyValuePair<string, int> pair in TabColors)
                        {
                            if (!string.IsNullOrEmpty(pair.Key) && pair.Value != 0)
                                colorLines.Add(pair.Key + "\t" + pair.Value.ToString());
                        }
                        key.SetValue("TabColors", string.Join("\n", colorLines.ToArray()), RegistryValueKind.String);

                        // v2.3 values. ShapeMigratedV23 is written on every
                        // save so the one-time shape migration in Load()
                        // can never fire twice.
                        key.SetValue("ShapeMigratedV23", 1, RegistryValueKind.DWord);
                        key.SetValue("PinnedDocs", string.Join("\n", new List<string>(PinnedDocs).ToArray()), RegistryValueKind.String);
                        key.SetValue("ClosedDocs", string.Join("\n", ClosedDocs.ToArray()), RegistryValueKind.String);
                        key.SetValue("OpenDocs", string.Join("\n", OpenDocPaths.ToArray()), RegistryValueKind.String);
                        key.SetValue("RestoreOnStartup", RestoreOnStartup ? 1 : 0, RegistryValueKind.DWord);
                        key.SetValue("SessionEndedCleanly", SessionEndedCleanly ? 1 : 0, RegistryValueKind.DWord);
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
