// TabBarForm.cs
// Original clean-room code for the "Office Tabs" add-in (v2).
//
// The tab bar form. v2 design (matching the reference product's shape):
//
//   EMBEDDED MODE (primary): the bar is SetParent-ed INTO the active
//   document's top-level host window as a child window, sitting BELOW
//   the ribbon and above the document area (EmbeddedDock shifts only
//   the document-area children down to make room; title bar and ribbon
//   are untouched). In Excel's SDI every workbook has its own window:
//   when the active workbook window changes, the bar detaches from the
//   old window (restoring its children) and attaches to the new one.
//
//   FLOATING MODE (fallback): if embedding or child-shifting fails for
//   a host/version, the bar falls back to the v1.1 behaviour — a
//   no-activation TopMost strip that follows the ACTIVE document
//   window. Which path is active is decided per host window in
//   DockToHost() and recorded in _mode.
//
// The bar itself: an owner-drawn TabStripControl (browser-style tabs,
// color accents, group label segments, drag-reorder, "+" new tab) plus
// a menu button at the far right (New / Save All / Close All / style /
// placement / Settings / Hide).

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public sealed class TabBarForm : Form
    {
        private enum DockMode { None, Embedded, Floating }

        private readonly HostAdapter _adapter;
        private readonly TabSettings _settings;
        private readonly TabStripControl _strip;
        private readonly Button _menuButton;
        private readonly EmbeddedDock _dock;
        private readonly List<string> _displayOrder = new List<string>();
        private List<DocItem> _orderedDocs = new List<DocItem>();
        private string _signature = string.Empty;

        private DockMode _mode = DockMode.None;
        private IntPtr _embeddedHost = IntPtr.Zero;
        private IntPtr _lastFloatingHost = IntPtr.Zero;
        private long _savedStyle;
        private long _savedExStyle;
        private bool _stylesSaved;

        public TabBarForm(HostAdapter adapter, TabSettings settings)
        {
            if (adapter == null) throw new ArgumentNullException("adapter");
            _adapter = adapter;
            _settings = settings ?? new TabSettings();
            _dock = new EmbeddedDock();

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Height = BarHeight;
            Width = 600;
            BackColor = Color.FromArgb(231, 231, 231);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);

            _strip = new TabStripControl();
            _strip.Dock = DockStyle.Fill;
            _strip.TabActivated += delegate (DocItem doc) { ActivateDocument(doc); };
            _strip.TabCloseRequested += delegate (DocItem doc) { OnCloseRequested(doc); };
            _strip.NewRequested += delegate { _adapter.CreateNew(); };
            _strip.TabContextMenuRequested += OnTabContextMenu;
            _strip.EmptyContextMenuRequested += delegate { ShowMainMenu(PointToClient(MousePosition)); };
            _strip.TabReordered += OnTabReordered;
            Controls.Add(_strip);

            _menuButton = new Button();
            _menuButton.Text = "≡";
            _menuButton.Dock = DockStyle.Right;
            _menuButton.Width = 34;
            _menuButton.FlatStyle = FlatStyle.Flat;
            _menuButton.FlatAppearance.BorderSize = 0;
            _menuButton.Font = new Font("Segoe UI", 12f, FontStyle.Bold);
            _menuButton.Click += delegate { ShowMainMenu(new Point(Width - 190, Height)); };
            Controls.Add(_menuButton);
            _menuButton.BringToFront();

            ApplyStripSettings();
        }

        /// <summary>Bar height depends on the tab style: New is taller, Classic compact.</summary>
        public int BarHeight
        {
            get { return _settings.Style == TabStyle.Classic ? 28 : 36; }
        }

        private void ApplyStripSettings()
        {
            if (_strip.MaxTabWidth != _settings.MaxTabWidth) _strip.MaxTabWidth = _settings.MaxTabWidth;
            _strip.Classic = _settings.Style == TabStyle.Classic;
            _strip.ColorCoding = _settings.ColorCoding;
            _strip.WrapText = _settings.WrapTabText;
            _strip.SelectedTabColor = ParseSelectedTabColor();
            if (Height != BarHeight) Height = BarHeight;
        }

        /// <summary>Called after settings change (ribbon / settings dialog): re-applies style and forces a re-attach so height/placement changes take effect.</summary>
        public void ApplySettings()
        {
            ApplyStripSettings();
            if (_mode == DockMode.Embedded) DetachEmbedded();
            RefreshTabs(true);
        }

        public void ShowSettingsDialog()
        {
            using (var dialog = new SettingsForm(_settings))
            {
                if (dialog.ShowDialog() == DialogResult.OK)
                {
                    ApplySettings();
                }
            }
        }

        /// <summary>Show/Hide from the ribbon toggle. Hiding detaches the embedded bar and restores the host's children.</summary>
        public void SetBarVisible(bool visible)
        {
            _settings.Visible = visible;
            _settings.Save();
            if (!visible)
            {
                if (_mode == DockMode.Embedded) DetachEmbedded();
                _mode = DockMode.None;
                Hide();
            }
            // When shown again, the Connect timer re-docks on its next tick.
        }

        /// <summary>Maps the persisted Selected Tab Color preset name to a colour (Empty = host default / tab accent).</summary>
        private Color ParseSelectedTabColor()
        {
            switch ((_settings.SelectedTabColorName ?? "Default").Trim().ToLowerInvariant())
            {
                case "blue": return Color.FromArgb(31, 119, 180);
                case "green": return Color.FromArgb(44, 160, 44);
                case "orange": return Color.FromArgb(255, 127, 14);
                case "purple": return Color.FromArgb(148, 103, 189);
                case "red": return Color.FromArgb(214, 39, 40);
                default: return Color.Empty;
            }
        }

        /// <summary>
        /// Tab switch in true single-window mode: show the target
        /// document's window first, activate it, then refresh — the
        /// refresh hides the previously visible window and the Connect
        /// timer re-attaches this bar to the newly visible window.
        /// </summary>
        private void ActivateDocument(DocItem doc)
        {
            _adapter.SetWindowVisible(doc, true);
            _adapter.Activate(doc);
            RefreshTabs(true);
        }

        /// <summary>
        /// Close click on a tab. When the ACTIVE tab is closed while
        /// other (hidden) tabs exist, the reference product asks first —
        /// see ShowCloseReminder. Other closes go straight through.
        /// </summary>
        private void OnCloseRequested(DocItem doc)
        {
            if (_settings.WarnOnCloseMultiple && _settings.SingleWindow
                && doc.IsActive && _orderedDocs.Count > 1
                && (_adapter.Kind == HostKind.Excel || _adapter.Kind == HostKind.Word))
            {
                CloseReminderResult result = ShowCloseReminder();
                if (result == CloseReminderResult.CloseAll) { CloseAll(); return; }
                if (result == CloseReminderResult.Cancel) return;
                // CloseActive falls through to the plain close below.
            }
            _adapter.Close(doc);
        }

        /// <summary>Shows the close-windows reminder and persists "don't warn again" when ticked.</summary>
        private CloseReminderResult ShowCloseReminder()
        {
            using (var dialog = new CloseReminderForm())
            {
                dialog.ShowDialog();
                if (dialog.DontWarnAgain)
                {
                    _settings.WarnOnCloseMultiple = false;
                    _settings.Save();
                }
                return dialog.Result;
            }
        }

        /// <summary>
        /// Close All with the reminder first (used by the bar menus and
        /// the ribbon). With one document, or the warning disabled, it
        /// closes everything immediately.
        /// </summary>
        public void CloseAllWithReminder()
        {
            if (_settings.WarnOnCloseMultiple && _orderedDocs.Count > 1)
            {
                CloseReminderResult result = ShowCloseReminder();
                if (result == CloseReminderResult.Cancel) return;
                if (result == CloseReminderResult.CloseActive)
                {
                    DocItem active = _orderedDocs.FirstOrDefault(d => d.IsActive);
                    if (active != null) _adapter.Close(active);
                    return;
                }
            }
            CloseAll();
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            RefreshTabs(true);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            // Never leave a host window with shifted children behind,
            // and never leave a document window hidden (safety rule of
            // single-window mode).
            if (_mode == DockMode.Embedded) DetachEmbedded();
            try { _adapter.UnhideAll(); } catch (Exception) { /* shutting down anyway */ }
            base.OnFormClosed(e);
        }

        // ------------------------------------------------------------------
        // No-activation behaviour (floating mode; harmless when embedded)
        // ------------------------------------------------------------------

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        private const int WS_EX_NOACTIVATE = 0x08000000;

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WS_EX_NOACTIVATE;
                return cp;
            }
        }

        // ------------------------------------------------------------------
        // Tabs: ordering, grouping, menus
        // ------------------------------------------------------------------

        public void RefreshTabs(bool force)
        {
            List<DocItem> docs = _adapter.GetDocuments();

            // Reconcile the manual (drag) order with the live list.
            var keys = new HashSet<string>(docs.Select(d => d.Key), StringComparer.OrdinalIgnoreCase);
            _displayOrder.RemoveAll(k => !keys.Contains(k));
            foreach (DocItem d in docs)
            {
                if (!_displayOrder.Contains(d.Key, StringComparer.OrdinalIgnoreCase)) _displayOrder.Add(d.Key);
            }

            List<DocItem> ordered = docs
                .OrderBy(d => _displayOrder.FindIndex(k => string.Equals(k, d.Key, StringComparison.OrdinalIgnoreCase)))
                .ToList();

            if (_settings.GroupingEnabled)
            {
                // Grouped segments first (alphabetical), ungrouped last;
                // stable sort keeps the drag order inside each group.
                ordered = ordered
                    .OrderBy(d => string.IsNullOrEmpty(_settings.GetGroup(d.Key)) ? 1 : 0)
                    .ThenBy(d => _settings.GetGroup(d.Key), StringComparer.OrdinalIgnoreCase)
                    .ToList();
            }
            _orderedDocs = ordered;

            var parts = new List<string>();
            foreach (DocItem d in ordered) parts.Add(d.Key + "|" + (d.IsActive ? "1" : "0") + "|" + (d.IsModified ? "M" : "") + "|" + _settings.GetGroup(d.Key));
            string signature = string.Join(";", parts.ToArray());
            if (!force && string.Equals(signature, _signature, StringComparison.Ordinal)) return;
            _signature = signature;

            var visuals = new List<TabVisual>();
            string previousGroup = null;
            foreach (DocItem doc in ordered)
            {
                string group = _settings.GroupingEnabled ? _settings.GetGroup(doc.Key) : string.Empty;
                visuals.Add(new TabVisual
                {
                    Doc = doc,
                    Accent = TabStripControl.AccentFor(doc.Title),
                    Group = group,
                    GroupLabel = !string.IsNullOrEmpty(group) && group != previousGroup ? group : null
                });
                previousGroup = group;
            }
            ApplyStripSettings();
            _strip.SetTabs(visuals);

            // True single-window mode (Excel/Word): only the ACTIVE
            // document's window stays visible; every other open
            // document's window is hidden. The bar lives on the visible
            // window. PowerPoint keeps activation-only behaviour.
            // Safety: Connect unhides everything on startup (recovery)
            // and on shutdown/disconnect, so a hidden window can never
            // be orphaned by this add-in.
            if (_settings.SingleWindow && (_adapter.Kind == HostKind.Excel || _adapter.Kind == HostKind.Word))
            {
                foreach (DocItem doc in ordered)
                {
                    _adapter.SetWindowVisible(doc, doc.IsActive);
                }
            }
        }

        private void OnTabReordered(int from, int to)
        {
            if (from < 0 || to < 0 || from >= _orderedDocs.Count || to >= _orderedDocs.Count) return;
            string fromKey = _orderedDocs[from].Key;
            string toKey = _orderedDocs[to].Key;
            int fromOrder = _displayOrder.FindIndex(k => string.Equals(k, fromKey, StringComparison.OrdinalIgnoreCase));
            int toOrder = _displayOrder.FindIndex(k => string.Equals(k, toKey, StringComparison.OrdinalIgnoreCase));
            if (fromOrder < 0 || toOrder < 0) return;
            _displayOrder.RemoveAt(fromOrder);
            _displayOrder.Insert(toOrder, fromKey);
            RefreshTabs(true);
        }

        private void OnTabContextMenu(DocItem doc, Point location)
        {
            ContextMenuStrip menu = BuildTabMenu(doc);
            menu.Show(_strip, location);
        }

        private ContextMenuStrip BuildTabMenu(DocItem doc)
        {
            var menu = new ContextMenuStrip();

            var closeItem = new ToolStripMenuItem("Close");
            closeItem.Click += delegate { _adapter.Close(doc); };
            menu.Items.Add(closeItem);

            var closeOthersItem = new ToolStripMenuItem("Close Others");
            closeOthersItem.Click += delegate { CloseOthers(doc); };
            menu.Items.Add(closeOthersItem);

            var closeAllItem = new ToolStripMenuItem("Close All");
            closeAllItem.Click += delegate { CloseAllWithReminder(); };
            menu.Items.Add(closeAllItem);

            menu.Items.Add(new ToolStripSeparator());

            var saveItem = new ToolStripMenuItem("Save");
            saveItem.Click += delegate { _adapter.Save(doc); };
            menu.Items.Add(saveItem);

            var saveAllItem = new ToolStripMenuItem("Save All");
            saveAllItem.Click += delegate { _adapter.SaveAll(); };
            menu.Items.Add(saveAllItem);

            if (_settings.GroupingEnabled)
            {
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add(BuildGroupMenu(doc));
            }

            return menu;
        }

        private ToolStripMenuItem BuildGroupMenu(DocItem doc)
        {
            var root = new ToolStripMenuItem("Move to Group");
            string current = _settings.GetGroup(doc.Key);

            var noneItem = new ToolStripMenuItem("(No group)");
            noneItem.Checked = string.IsNullOrEmpty(current);
            noneItem.Click += delegate { _settings.SetGroup(doc.Key, string.Empty); _settings.Save(); RefreshTabs(true); };
            root.DropDownItems.Add(noneItem);

            foreach (string name in _settings.GetGroupNames())
            {
                string captured = name;
                var item = new ToolStripMenuItem(captured);
                item.Checked = string.Equals(current, captured, StringComparison.OrdinalIgnoreCase);
                item.Click += delegate { _settings.SetGroup(doc.Key, captured); _settings.Save(); RefreshTabs(true); };
                root.DropDownItems.Add(item);
            }

            root.DropDownItems.Add(new ToolStripSeparator());
            var newItem = new ToolStripMenuItem("New Group…");
            newItem.Click += delegate
            {
                string name = PromptForGroupName();
                if (!string.IsNullOrEmpty(name))
                {
                    _settings.SetGroup(doc.Key, name);
                    _settings.Save();
                    RefreshTabs(true);
                }
            };
            root.DropDownItems.Add(newItem);

            return root;
        }

        private string PromptForGroupName()
        {
            using (var dialog = new Form())
            {
                dialog.Text = "New Group";
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.StartPosition = FormStartPosition.CenterScreen;
                dialog.ClientSize = new Size(280, 110);

                var label = new Label { Text = "Group name:", Left = 12, Top = 12, Width = 250 };
                var box = new TextBox { Left = 12, Top = 36, Width = 256 };
                var ok = new Button { Text = "OK", Left = 112, Top = 70, Width = 75, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Cancel", Left = 193, Top = 70, Width = 75, DialogResult = DialogResult.Cancel };
                dialog.Controls.Add(label);
                dialog.Controls.Add(box);
                dialog.Controls.Add(ok);
                dialog.Controls.Add(cancel);
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;

                return dialog.ShowDialog() == DialogResult.OK ? box.Text.Trim() : null;
            }
        }

        private void ShowMainMenu(Point location)
        {
            var menu = new ContextMenuStrip();

            var newItem = new ToolStripMenuItem("New");
            newItem.Click += delegate { _adapter.CreateNew(); };
            menu.Items.Add(newItem);

            var saveAllItem = new ToolStripMenuItem("Save All");
            saveAllItem.Click += delegate { _adapter.SaveAll(); };
            menu.Items.Add(saveAllItem);

            var closeAllItem = new ToolStripMenuItem("Close All");
            closeAllItem.Click += delegate { CloseAllWithReminder(); };
            menu.Items.Add(closeAllItem);

            menu.Items.Add(new ToolStripSeparator());

            var styleNew = new ToolStripMenuItem("Style: New");
            styleNew.Checked = _settings.Style == TabStyle.New;
            styleNew.Click += delegate { _settings.Style = TabStyle.New; _settings.Save(); ApplySettings(); };
            menu.Items.Add(styleNew);

            var styleClassic = new ToolStripMenuItem("Style: Classic");
            styleClassic.Checked = _settings.Style == TabStyle.Classic;
            styleClassic.Click += delegate { _settings.Style = TabStyle.Classic; _settings.Save(); ApplySettings(); };
            menu.Items.Add(styleClassic);

            var belowItem = new ToolStripMenuItem("Bar Below Ribbon");
            belowItem.Checked = _settings.Placement == BarPlacement.BelowRibbon;
            belowItem.Click += delegate { _settings.Placement = BarPlacement.BelowRibbon; _settings.Save(); ApplySettings(); };
            menu.Items.Add(belowItem);

            var aboveItem = new ToolStripMenuItem("Bar Above Ribbon");
            aboveItem.Checked = _settings.Placement == BarPlacement.AboveRibbon;
            aboveItem.Click += delegate { _settings.Placement = BarPlacement.AboveRibbon; _settings.Save(); ApplySettings(); };
            menu.Items.Add(aboveItem);

            menu.Items.Add(new ToolStripSeparator());

            var settingsItem = new ToolStripMenuItem("Settings…");
            settingsItem.Click += delegate { ShowSettingsDialog(); };
            menu.Items.Add(settingsItem);

            var hideItem = new ToolStripMenuItem("Hide Tab Bar");
            hideItem.Click += delegate { SetBarVisible(false); };
            menu.Items.Add(hideItem);

            menu.Show(this, location);
        }

        private void CloseOthers(DocItem keep)
        {
            foreach (DocItem doc in _adapter.GetDocuments())
            {
                if (!string.Equals(doc.Key, keep.Key, StringComparison.OrdinalIgnoreCase))
                {
                    _adapter.Close(doc);
                }
            }
            _adapter.Activate(keep);
        }

        private void CloseAll()
        {
            List<DocItem> docs = _adapter.GetDocuments();
            foreach (DocItem doc in docs)
            {
                _adapter.Close(doc);
            }
        }

        /// <summary>Cycles activation to the next (or previous) document. Used by Ctrl+Tab handling in Connect.</summary>
        public void Cycle(bool forward)
        {
            List<DocItem> docs = _orderedDocs.Count > 0 ? _orderedDocs : _adapter.GetDocuments();
            if (docs.Count == 0) return;

            int activeIndex = -1;
            for (int i = 0; i < docs.Count; i++)
            {
                if (docs[i].IsActive) { activeIndex = i; break; }
            }
            if (activeIndex < 0) activeIndex = 0;

            int next = forward
                ? (activeIndex + 1) % docs.Count
                : (activeIndex - 1 + docs.Count) % docs.Count;
            _adapter.Activate(docs[next]);
        }

        // ------------------------------------------------------------------
        // Docking orchestration (called from the Connect timer, 150 ms)
        // ------------------------------------------------------------------

        /// <summary>
        /// Docks the bar to the given ACTIVE document window. Tries
        /// EMBEDDED mode first; falls back to FLOATING for this window
        /// when embedding fails. Handles active-window changes by
        /// detaching (with restore) from the previous window.
        /// </summary>
        public void DockToHost(IntPtr hostHandle)
        {
            if (!_settings.Visible)
            {
                if (_mode == DockMode.Embedded) DetachEmbedded();
                _mode = DockMode.None;
                Hide();
                return;
            }
            if (hostHandle == IntPtr.Zero || !IsWindow(hostHandle))
            {
                if (_mode == DockMode.Embedded) DetachEmbedded();
                _mode = DockMode.None;
                Hide();
                return;
            }

            if (_mode == DockMode.Embedded)
            {
                if (_embeddedHost == hostHandle)
                {
                    _dock.Maintain(Handle);
                    PositionEmbedded();
                    return;
                }
                DetachEmbedded(); // active window changed: restore the old one first
            }

            if (TryAttachEmbedded(hostHandle))
            {
                PositionEmbedded();
                return;
            }

            DockFloating(hostHandle);
        }

        // ---------------- Embedded mode ----------------

        private bool TryAttachEmbedded(IntPtr host)
        {
            try
            {
                IntPtr myHandle = Handle; // force handle creation
                if (!_dock.Attach(host, BarHeight, myHandle, _settings.Placement == BarPlacement.AboveRibbon))
                {
                    return false;
                }

                if (!_stylesSaved)
                {
                    _savedStyle = GetStyle(myHandle);
                    _savedExStyle = GetExStyle(myHandle);
                    _stylesSaved = true;
                }

                long style = _savedStyle;
                style &= ~WS_POPUP & ~WS_CAPTION & ~WS_THICKFRAME & ~WS_MINIMIZEBOX & ~WS_MAXIMIZEBOX & ~WS_SYSMENU;
                style |= WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;
                SetStyle(myHandle, style);

                SetParent(myHandle, host);
                if (GetParent(myHandle) != host)
                {
                    // Roll back: unshift the children, restore the style.
                    _dock.Restore();
                    SetStyle(myHandle, _savedStyle);
                    return false;
                }

                _mode = DockMode.Embedded;
                _embeddedHost = host;
                if (!Visible) Show();
                return true;
            }
            catch (Exception)
            {
                try { _dock.Restore(); } catch (Exception) { /* best effort */ }
                return false;
            }
        }

        private void DetachEmbedded()
        {
            if (_mode != DockMode.Embedded) return;
            try
            {
                IntPtr myHandle = Handle;
                SetParent(myHandle, IntPtr.Zero);
                if (_stylesSaved) SetStyle(myHandle, _savedStyle);
            }
            catch (Exception) { /* Host may already be gone. */ }
            try { _dock.Restore(); } catch (Exception) { /* best effort */ }
            _mode = DockMode.None;
            _embeddedHost = IntPtr.Zero;
        }

        private void PositionEmbedded()
        {
            int width = _dock.HostClientWidth;
            if (width <= 0) return;
            if (!Visible) Show();
            SetWindowPos(Handle, HWND_TOP, 0, _dock.BarY, width, BarHeight, SWP_NOACTIVATE | SWP_SHOWWINDOW);
        }

        // ---------------- Floating fallback (v1.1 behaviour) ----------------

        private void DockFloating(IntPtr hostHandle)
        {
            _mode = DockMode.Floating;
            bool handleChanged = hostHandle != _lastFloatingHost;

            if (!IsWindowVisible(hostHandle) || IsIconic(hostHandle))
            {
                // Do not hide just because the previously tracked window
                // was minimized when another window of the same host
                // process is now in the foreground.
                if (ForegroundBelongsToSameProcess(hostHandle)) return;
                Hide();
                return;
            }

            RECT rect;
            if (!GetWindowRect(hostHandle, out rect))
            {
                if (ForegroundBelongsToSameProcess(hostHandle)) return;
                Hide();
                return;
            }

            int width = rect.Right - rect.Left;
            if (width <= 0) { Hide(); return; }

            int top = _settings.Position == TabBarPosition.Bottom
                ? rect.Bottom - BarHeight
                : rect.Top;

            if (!Visible) Show(); // ShowWithoutActivation: never steals focus
            if (handleChanged || Left != rect.Left || Top != top || Width != width || Height != BarHeight)
            {
                SetBounds(rect.Left, top, width, BarHeight);
            }
            TopMost = true;
            SetWindowPos(Handle, HWND_TOPMOST, rect.Left, top, width, BarHeight,
                SWP_NOACTIVATE | SWP_SHOWWINDOW);

            _lastFloatingHost = hostHandle;
        }

        private static bool ForegroundBelongsToSameProcess(IntPtr hostHandle)
        {
            try
            {
                IntPtr foreground = GetForegroundWindow();
                if (foreground == IntPtr.Zero || hostHandle == IntPtr.Zero) return false;
                uint foregroundPid, hostPid;
                GetWindowThreadProcessId(foreground, out foregroundPid);
                GetWindowThreadProcessId(hostHandle, out hostPid);
                return foregroundPid != 0 && foregroundPid == hostPid;
            }
            catch (Exception) { return false; }
        }

        // ---------------- Win32 ----------------

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        private const long WS_POPUP = unchecked((long)0x80000000);
        private const long WS_CHILD = 0x40000000L;
        private const long WS_VISIBLE = 0x10000000L;
        private const long WS_CLIPSIBLINGS = 0x04000000L;
        private const long WS_CAPTION = 0x00C00000L;
        private const long WS_THICKFRAME = 0x00040000L;
        private const long WS_MINIMIZEBOX = 0x00020000L;
        private const long WS_MAXIMIZEBOX = 0x00010000L;
        private const long WS_SYSMENU = 0x00080000L;

        private const int GWL_STYLE = -16;
        private const int GWL_EXSTYLE = -20;

        private static readonly IntPtr HWND_TOP = IntPtr.Zero;
        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_SHOWWINDOW = 0x0040;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int x, int y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetParent(IntPtr hWndChild, IntPtr hWndNewParent);

        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll", EntryPoint = "GetWindowLong")]
        private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "SetWindowLong")]
        private static extern int SetWindowLong32(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtr")]
        private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        private static long GetStyle(IntPtr hWnd)
        {
            return IntPtr.Size == 8 ? GetWindowLongPtr64(hWnd, GWL_STYLE).ToInt64() : GetWindowLong32(hWnd, GWL_STYLE);
        }

        private static long GetExStyle(IntPtr hWnd)
        {
            return IntPtr.Size == 8 ? GetWindowLongPtr64(hWnd, GWL_EXSTYLE).ToInt64() : GetWindowLong32(hWnd, GWL_EXSTYLE);
        }

        private static void SetStyle(IntPtr hWnd, long style)
        {
            if (IntPtr.Size == 8) SetWindowLongPtr64(hWnd, GWL_STYLE, new IntPtr(style));
            else SetWindowLong32(hWnd, GWL_STYLE, (int)style);
        }
    }
}
