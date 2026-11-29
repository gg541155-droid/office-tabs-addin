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
        private readonly Button _searchButton; // v2.3: tab search, far left of the bar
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

        // v2.2 state.
        private int _currentBarHeight;
        private bool _activeDetached;
        private bool _singleHidden;
        private FavoritesFile _favorites;

        /// <summary>Raised after any favorites change so Connect can refresh the ribbon menus.</summary>
        public event Action FavoritesChanged;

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

            _currentBarHeight = _settings.Style == TabStyle.Classic ? 28 : 36;

            _strip = new TabStripControl();
            _strip.Dock = DockStyle.Fill;
            _strip.TabActivated += delegate (DocItem doc) { ActivateDocument(doc); };
            _strip.TabCloseRequested += delegate (DocItem doc) { OnCloseRequested(doc); };
            _strip.TabDoubleClicked += delegate (DocItem doc) { if (_settings.DoubleClickClose) OnCloseRequested(doc); };
            _strip.EmptyDoubleClicked += delegate { if (_settings.DoubleClickBarNew) _adapter.CreateNew(); };
            _strip.HeightChangedNeeded += OnStripHeightChanged;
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
            // v2.2 live spec: the ☰ button opens the DOCUMENT LIST (open
            // documents, active one checked) — not a command menu. The
            // command menu lives on right-click of empty bar area only.
            _menuButton.Click += delegate { ShowDocumentList(); };
            Controls.Add(_menuButton);
            _menuButton.BringToFront();

            // v2.3: tab search button at the FAR LEFT of the bar.
            _searchButton = new Button();
            _searchButton.Text = "🔍";
            _searchButton.Dock = DockStyle.Left;
            _searchButton.Width = 30;
            _searchButton.FlatStyle = FlatStyle.Flat;
            _searchButton.FlatAppearance.BorderSize = 0;
            _searchButton.BackColor = BackColor;
            _searchButton.Font = new Font("Segoe UI Symbol", 10f);
            _searchButton.TabStop = false;
            _searchButton.Click += delegate { ShowSearchPopup(); };
            Controls.Add(_searchButton);
            _searchButton.BringToFront();

            ApplyStripSettings();
        }

        /// <summary>
        /// Current bar height. Base height comes from the tab style
        /// (New taller, Classic compact); in Multi-line layout the strip
        /// reports a taller NeededHeight and the bar grows with it (the
        /// embedded child-shift follows via re-attach).
        /// </summary>
        public int BarHeight
        {
            get { return _currentBarHeight; }
        }

        private void OnStripHeightChanged()
        {
            int needed = _strip.NeededHeight;
            if (needed <= 0) return;
            if (needed == _currentBarHeight) return;
            _currentBarHeight = needed;
            if (Height != needed) Height = needed;
            // Re-attach so EmbeddedDock re-shifts the document area by
            // the new height on the next Connect timer tick.
            if (_mode == DockMode.Embedded) DetachEmbedded();
        }

        private void ApplyStripSettings()
        {
            if (_strip.MaxTabWidth != _settings.MaxTabWidth) _strip.MaxTabWidth = _settings.MaxTabWidth;
            _strip.Classic = _settings.Style == TabStyle.Classic;
            _strip.ColorCoding = _settings.ColorCoding;
            _strip.WrapText = _settings.WrapTabText;
            _strip.Shape = _settings.Shape;
            _strip.LayoutMode = _settings.LayoutMode;
            _strip.MaxTabWidthChars = _settings.MaxTabWidthChars;
            _strip.FixedTabWidth = _settings.FixedTabWidth;
            _strip.BoldActive = _settings.BoldActiveTab;
            _strip.ShowIcon = _settings.ShowIconOnTab;
            _strip.MiddleClickEnabled = _settings.MiddleClickClose;
            _strip.DragEnabled = _settings.DragTabs;
            _strip.NormalTabColor = _settings.CustomizeColors && _settings.NormalColorArgb != 0
                ? Color.FromArgb(_settings.NormalColorArgb) : Color.Empty;
            _strip.SelectedTabColor = _settings.CustomizeColors && _settings.SelectedColorArgb != 0
                ? Color.FromArgb(_settings.SelectedColorArgb) : ParseSelectedTabColor();
            float fontSize = _settings.TabFontSize > 0 ? _settings.TabFontSize : 9f;
            if (Math.Abs(_strip.Font.Size - fontSize) > 0.01f)
            {
                _strip.Font = new Font("Segoe UI", fontSize, FontStyle.Regular, GraphicsUnit.Point);
            }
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

        // ------------------------------------------------------------------
        // v2.3: tab search popup (the 🔍 button at the far left of the
        // bar) and the Favorites manager (the ribbon's static replacement
        // for the v2.2 dynamic menus).
        // ------------------------------------------------------------------

        private void ShowSearchPopup()
        {
            List<DocItem> docs = _orderedDocs.Count > 0 ? new List<DocItem>(_orderedDocs) : _adapter.GetDocuments();
            if (docs.Count == 0) return;
            using (var popup = new TabSearchForm(docs))
            {
                popup.Location = PointToScreen(new Point(0, Height));
                if (popup.ShowDialog(this) == DialogResult.OK && popup.Selected != null)
                {
                    ActivateDocument(popup.Selected);
                }
            }
        }

        /// <summary>Opens the Favorites manager dialog (ribbon "Manage Favorites…").</summary>
        public void ShowFavoritesManager()
        {
            using (var dialog = new FavoritesManagerForm(this))
            {
                dialog.ShowDialog(this);
            }
        }

        /// <summary>Creates a new (empty) favorites group in a scope, prompting for the name.</summary>
        public void FavNewGroup(string scope)
        {
            string name = InputDialog.Prompt(this, "New Group", "Group name:",
                FavoritesStore.NextDefaultGroupName(Favorites, scope));
            if (string.IsNullOrEmpty(name)) return;
            FavoritesStore.GetOrCreateGroup(Favorites, scope, name.Trim());
            SaveFavorites();
        }

        /// <summary>Deletes a favorites group from a scope.</summary>
        public void FavDeleteGroup(string scope, string groupName)
        {
            List<FavGroupData> groups = FavoritesStore.GetGroups(Favorites, scope);
            FavGroupData group = FavoritesStore.FindGroup(Favorites, scope, groupName);
            if (group != null) groups.Remove(group);
            SaveFavorites();
        }

        /// <summary>Persists favorites after an external mutation (manager dialog).</summary>
        public void FavPersist()
        {
            SaveFavorites();
        }

        /// <summary>Show/Hide from the ribbon toggle. Hiding detaches the embedded bar and restores the host's children.</summary>
        public void SetBarVisible(bool visible)
        {
            _settings.Visible = visible;
            _settings.Save();
            if (!visible)
            {
                _strip.StopAnimation();
                if (_mode == DockMode.Embedded) DetachEmbedded();
                _mode = DockMode.None;
                Hide();
            }
            // When shown again, the next Connect pulse (host event or
            // watchdog) re-docks the bar.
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
        /// refresh hides the previously visible window and the re-dock
        /// (event / watchdog pulse) re-attaches this bar to the newly
        /// visible window.
        /// v2.3 smoothness: both windows the switch touches are frozen
        /// with WM_SETREDRAW across the whole operation so the user sees
        /// ONE repaint at the end instead of a show/activate/hide
        /// cascade, and the refresh is signature-checked (not forced).
        /// </summary>
        private void ActivateDocument(DocItem doc)
        {
            if (doc == null) return;
            IntPtr target = _adapter.GetDocumentWindowHandle(doc);
            IntPtr current = _embeddedHost;
            if (target != IntPtr.Zero) SendRedraw(target, false);
            if (current != IntPtr.Zero && current != target) SendRedraw(current, false);
            try
            {
                SetWindowVisibleCached(doc, true);
                _adapter.Activate(doc);
                RefreshTabs(false);
            }
            finally
            {
                if (target != IntPtr.Zero) { SendRedraw(target, true); RedrawWindowNow(target); }
                if (current != IntPtr.Zero && current != target) SendRedraw(current, true);
            }
        }

        // v2.3: last visibility state pushed to each document window —
        // RefreshTabs used to re-issue Window.Visible for EVERY document
        // on EVERY refresh (a COM round-trip + potential repaint each).
        private readonly Dictionary<string, bool> _visState = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

        private void SetWindowVisibleCached(DocItem doc, bool visible)
        {
            bool last;
            if (_visState.TryGetValue(doc.Key, out last) && last == visible) return;
            _adapter.SetWindowVisible(doc, visible);
            _visState[doc.Key] = visible;
        }

        /// <summary>
        /// Close click on a tab. When the ACTIVE tab is closed while
        /// other (hidden) tabs exist, the reference product asks first —
        /// see ShowCloseReminder. Other closes go straight through.
        /// </summary>
        private void OnCloseRequested(DocItem doc)
        {
            // v2.2 Lock: a locked tab cannot be closed by any path we
            // control (×, middle-click, double-click, Close menu item).
            if (doc != null && _settings.IsLocked(doc.Key)) return;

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

        /// <summary>Closes every document in the list except locked ones (v2.2 Lock semantics).</summary>
        private void CloseList(IEnumerable<DocItem> docs)
        {
            foreach (DocItem doc in docs)
            {
                if (_settings.IsLocked(doc.Key)) continue;
                // v2.3: pinned tabs survive bulk closes (Close Others /
                // Left / Right / All / Unlocked). A DIRECT close of the
                // pinned tab itself still works — pin is position, not
                // protection.
                if (_settings.IsPinned(doc.Key)) continue;
                _adapter.Close(doc);
            }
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
                    if (active != null) OnCloseRequested(active);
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
            _strip.StopAnimation(); // v2.3: no animation timer outlives the bar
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

            // v2.3: pinned documents float to the very START of the bar
            // (stable sort: group/drag order survives inside each class).
            ordered = ordered
                .OrderByDescending(d => _settings.IsPinned(d.Key) ? 1 : 0)
                .ToList();
            _orderedDocs = ordered;

            var parts = new List<string>();
            foreach (DocItem d in ordered)
            {
                parts.Add(d.Key + "|" + (d.IsActive ? "1" : "0") + "|" + (d.IsModified ? "M" : "")
                    + "|" + _settings.GetGroup(d.Key)
                    + "|" + (_settings.IsLocked(d.Key) ? "L" : "")
                    + "|" + _settings.GetTabColor(d.Key)
                    + "|" + (_settings.IsDetached(d.Key) ? "D" : "")
                    + "|" + (_settings.IsPinned(d.Key) ? "P" : ""));
            }
            string signature = string.Join(";", parts.ToArray());
            if (!force && string.Equals(signature, _signature, StringComparison.Ordinal)) return;
            _signature = signature;

            // v2.3: maintain the recently-closed stack + the persisted
            // open-paths list (session restore) from the same diff.
            TrackDocumentSetChanges(ordered);

            DocItem activeDoc = ordered.FirstOrDefault(d => d.IsActive);
            _activeDetached = activeDoc != null && _settings.IsDetached(activeDoc.Key);
            _singleHidden = _settings.HideWhenSingleTab && ordered.Count <= 1;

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
                    GroupLabel = !string.IsNullOrEmpty(group) && group != previousGroup ? group : null,
                    Locked = _settings.IsLocked(doc.Key),
                    ColorOverrideArgb = _settings.GetTabColor(doc.Key),
                    Pinned = _settings.IsPinned(doc.Key)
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
                    // v2.2: detached documents keep their own visible
                    // top-level window — the hider never touches them.
                    // v2.3: cached — the adapter is only called when the
                    // desired visibility actually CHANGED.
                    if (_settings.IsDetached(doc.Key))
                    {
                        SetWindowVisibleCached(doc, true);
                        continue;
                    }
                    SetWindowVisibleCached(doc, doc.IsActive);
                }
            }
            else
            {
                // Single-window off (or PowerPoint): drop the visibility
                // cache so a later toggle-on starts from ground truth.
                _visState.Clear();
            }
        }

        // ------------------------------------------------------------------
        // v2.3: recently-closed stack + session-restore bookkeeping.
        // A document that was in the previous refreshed set and is gone
        // now was closed — however it was closed (tab x, host close,
        // Close All) — so its saved path goes onto the closed stack.
        // ------------------------------------------------------------------

        private HashSet<string> _lastDocKeys;

        private void TrackDocumentSetChanges(List<DocItem> ordered)
        {
            var current = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (DocItem d in ordered) current.Add(d.Key);

            bool dirty = false;
            if (_lastDocKeys != null)
            {
                foreach (string key in _lastDocKeys)
                {
                    if (!current.Contains(key) && IsSavedPath(key))
                    {
                        _settings.PushClosed(key);
                        dirty = true;
                    }
                }
            }
            _lastDocKeys = current;

            var openPaths = new List<string>();
            foreach (DocItem d in ordered)
            {
                if (IsSavedPath(d.Key) && !openPaths.Contains(d.Key, StringComparer.OrdinalIgnoreCase))
                {
                    openPaths.Add(d.Key);
                }
            }
            if (!openPaths.SequenceEqual(_settings.OpenDocPaths, StringComparer.OrdinalIgnoreCase))
            {
                _settings.OpenDocPaths = openPaths;
                dirty = true;
            }
            if (dirty) _settings.Save();
        }

        /// <summary>
        /// Reopens the most recently closed document (Ctrl+Shift+T).
        /// Stack entries whose file no longer exists are dropped.
        /// Returns true when a document was reopened.
        /// </summary>
        public bool ReopenLastClosed()
        {
            while (_settings.ClosedDocs.Count > 0)
            {
                string path = _settings.PopClosed();
                _settings.Save();
                if (path != null && System.IO.File.Exists(path))
                {
                    _adapter.OpenFiles(new[] { path });
                    return true;
                }
            }
            return false;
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

        // ------------------------------------------------------------------
        // v2.2: full right-click tab menu (mirrors the reference product's
        // menu photographed by the user; Help/Register are their branding
        // and are intentionally skipped).
        // ------------------------------------------------------------------

        private static readonly Color[] TabColorPalette =
        {
            Color.FromArgb(214, 39, 40),   // red
            Color.FromArgb(255, 127, 14),  // orange
            Color.FromArgb(255, 193, 7),   // amber
            Color.FromArgb(44, 160, 44),   // green
            Color.FromArgb(23, 190, 207),  // teal
            Color.FromArgb(31, 119, 180),  // blue
            Color.FromArgb(148, 103, 189), // purple
            Color.FromArgb(227, 119, 194), // pink
            Color.FromArgb(140, 86, 75),   // brown
            Color.FromArgb(127, 127, 127)  // grey
        };

        private static readonly string[] TabColorNames =
        {
            "Red", "Orange", "Amber", "Green", "Teal", "Blue", "Purple", "Pink", "Brown", "Grey"
        };

        private ContextMenuStrip BuildTabMenu(DocItem doc)
        {
            var menu = new ContextMenuStrip();
            bool locked = _settings.IsLocked(doc.Key);
            bool saved = IsSavedPath(doc.Key);
            int index = _orderedDocs.FindIndex(d => string.Equals(d.Key, doc.Key, StringComparison.OrdinalIgnoreCase));

            var newItem = new ToolStripMenuItem("New");
            newItem.Click += delegate { _adapter.CreateNew(); };
            menu.Items.Add(newItem);

            var openItem = new ToolStripMenuItem("Open...");
            openItem.Click += delegate { OpenExisting(); };
            menu.Items.Add(openItem);

            menu.Items.Add(new ToolStripSeparator());

            var closeItem = new ToolStripMenuItem("Close");
            closeItem.Enabled = !locked;
            closeItem.Click += delegate { OnCloseRequested(doc); };
            menu.Items.Add(closeItem);

            var closeOthersItem = new ToolStripMenuItem("Close Other");
            closeOthersItem.Click += delegate { CloseOthers(doc); };
            menu.Items.Add(closeOthersItem);

            var closeLeftItem = new ToolStripMenuItem("Close Left");
            closeLeftItem.Enabled = index > 0;
            closeLeftItem.Click += delegate { CloseLeft(doc); };
            menu.Items.Add(closeLeftItem);

            var closeRightItem = new ToolStripMenuItem("Close Right");
            closeRightItem.Enabled = index >= 0 && index < _orderedDocs.Count - 1;
            closeRightItem.Click += delegate { CloseRight(doc); };
            menu.Items.Add(closeRightItem);

            var closeUnlockedItem = new ToolStripMenuItem("Close Unlocked");
            closeUnlockedItem.Click += delegate { CloseUnlocked(); };
            menu.Items.Add(closeUnlockedItem);

            var closeAllItem = new ToolStripMenuItem("Close All");
            closeAllItem.Click += delegate { CloseAllWithReminder(); };
            menu.Items.Add(closeAllItem);

            menu.Items.Add(new ToolStripSeparator());

            var saveItem = new ToolStripMenuItem("Save");
            saveItem.Click += delegate { _adapter.Save(doc); };
            menu.Items.Add(saveItem);

            var saveAsItem = new ToolStripMenuItem("Save As...");
            saveAsItem.Click += delegate { SaveAsDocument(doc); };
            menu.Items.Add(saveAsItem);

            var saveAllItem = new ToolStripMenuItem("Save All");
            saveAllItem.Click += delegate { _adapter.SaveAll(); };
            menu.Items.Add(saveAllItem);

            menu.Items.Add(new ToolStripSeparator());

            menu.Items.Add(BuildTabColorMenu(doc));

            var openFolderItem = new ToolStripMenuItem("Open Folder");
            openFolderItem.Enabled = saved;
            openFolderItem.Click += delegate { OpenFolder(doc); };
            menu.Items.Add(openFolderItem);

            var newWindowItem = new ToolStripMenuItem("New in New Window");
            newWindowItem.Click += delegate { NewInNewWindow(); };
            menu.Items.Add(newWindowItem);

            var openWindowItem = new ToolStripMenuItem("Open in New Window");
            openWindowItem.Click += delegate { DetachDocument(doc); };
            menu.Items.Add(openWindowItem);

            // Rename only makes sense for a saved, unmodified file
            // (greyed in the reference product otherwise, as in the
            // user's screenshot).
            var renameItem = new ToolStripMenuItem("Rename");
            renameItem.Enabled = saved && !doc.IsModified;
            renameItem.Click += delegate { RenameDocument(doc); };
            menu.Items.Add(renameItem);

            var lockItem = new ToolStripMenuItem("Lock");
            lockItem.Checked = locked;
            lockItem.CheckOnClick = false;
            lockItem.Click += delegate
            {
                _settings.SetLocked(doc.Key, !_settings.IsLocked(doc.Key));
                _settings.Save();
                RefreshTabs(true);
            };
            menu.Items.Add(lockItem);

            // v2.3: Pin / Unpin — pinned tabs sit compact at the bar
            // start and are skipped by bulk closes.
            bool pinned = _settings.IsPinned(doc.Key);
            var pinItem = new ToolStripMenuItem(pinned ? "Unpin Tab" : "Pin Tab");
            pinItem.Checked = pinned;
            pinItem.CheckOnClick = false;
            pinItem.Click += delegate
            {
                _settings.SetPinned(doc.Key, !_settings.IsPinned(doc.Key));
                _settings.Save();
                RefreshTabs(true);
            };
            menu.Items.Add(pinItem);

            if (_settings.GroupingEnabled)
            {
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add(BuildGroupMenu(doc));
            }

            menu.Items.Add(new ToolStripSeparator());

            var optionsItem = new ToolStripMenuItem("Options...");
            optionsItem.Click += delegate { ShowSettingsDialog(); };
            menu.Items.Add(optionsItem);

            var exitItem = new ToolStripMenuItem("Exit " + _adapter.HostDisplayName);
            exitItem.Click += delegate { _adapter.Quit(); };
            menu.Items.Add(exitItem);

            return menu;
        }

        private ToolStripMenuItem BuildTabColorMenu(DocItem doc)
        {
            var root = new ToolStripMenuItem("Tab Color");
            int current = _settings.GetTabColor(doc.Key);

            var autoItem = new ToolStripMenuItem("Automatic");
            autoItem.Checked = current == 0;
            autoItem.Click += delegate
            {
                _settings.SetTabColor(doc.Key, 0);
                _settings.Save();
                RefreshTabs(true);
            };
            root.DropDownItems.Add(autoItem);
            root.DropDownItems.Add(new ToolStripSeparator());

            for (int i = 0; i < TabColorPalette.Length; i++)
            {
                Color color = TabColorPalette[i];
                string name = TabColorNames[i];
                var item = new ToolStripMenuItem(name);
                item.Checked = current == color.ToArgb();
                // Small colour swatch drawn from the preset itself.
                var swatch = new Bitmap(12, 12);
                using (Graphics g = Graphics.FromImage(swatch)) g.Clear(color);
                item.Image = swatch;
                int argb = color.ToArgb();
                item.Click += delegate
                {
                    _settings.SetTabColor(doc.Key, argb);
                    _settings.Save();
                    RefreshTabs(true);
                };
                root.DropDownItems.Add(item);
            }
            return root;
        }

        private static bool IsSavedPath(string key)
        {
            if (string.IsNullOrEmpty(key)) return false;
            try { return System.IO.Path.IsPathRooted(key) && System.IO.File.Exists(key); }
            catch (Exception) { return false; }
        }

        /// <summary>Open... : the host's own multi-select open dialog where available, else a WinForms dialog.</summary>
        private void OpenExisting()
        {
            List<string> paths = null;
            try { paths = _adapter.PickFilesWithHostDialog(); } catch (Exception) { paths = null; }
            if (paths == null)
            {
                using (var dialog = new OpenFileDialog())
                {
                    dialog.Multiselect = true;
                    dialog.Title = "Open";
                    string exts = string.Join(";", _adapter.HostExtensions.Select(e => "*" + e).ToArray());
                    dialog.Filter = _adapter.HostDisplayName + " files|" + exts + "|All files|*.*";
                    if (dialog.ShowDialog() != DialogResult.OK) return;
                    paths = new List<string>(dialog.FileNames);
                }
            }
            if (paths.Count > 0) _adapter.OpenFiles(paths);
        }

        private void SaveAsDocument(DocItem doc)
        {
            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Save As";
                string exts = string.Join(";", _adapter.HostExtensions.Select(e => "*" + e).ToArray());
                dialog.Filter = _adapter.HostDisplayName + " files|" + exts + "|All files|*.*";
                if (IsSavedPath(doc.Key))
                {
                    dialog.InitialDirectory = System.IO.Path.GetDirectoryName(doc.Key);
                    dialog.FileName = System.IO.Path.GetFileName(doc.Key);
                }
                else
                {
                    dialog.FileName = doc.Title;
                }
                if (dialog.ShowDialog() != DialogResult.OK) return;
                _adapter.SaveAs(doc, dialog.FileName);
                RefreshTabs(true);
            }
        }

        private void OpenFolder(DocItem doc)
        {
            if (!IsSavedPath(doc.Key)) return;
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + doc.Key + "\"");
            }
            catch (Exception) { /* Explorer unavailable: nothing sensible to fall back to. */ }
        }

        /// <summary>
        /// Rename (v2.2 spec D): only for a saved, unmodified document —
        /// close it, rename the file on disk, reopen it, and carry the
        /// per-path records (group / colour / lock / detached) over to
        /// the new path.
        /// </summary>
        private void RenameDocument(DocItem doc)
        {
            if (!IsSavedPath(doc.Key) || doc.IsModified) return;
            string directory = System.IO.Path.GetDirectoryName(doc.Key);
            string oldName = System.IO.Path.GetFileNameWithoutExtension(doc.Key);
            string extension = System.IO.Path.GetExtension(doc.Key);

            string newName = InputDialog.Prompt(this, "Rename", "New file name (without extension):", oldName);
            if (string.IsNullOrEmpty(newName)) return;
            newName = newName.Trim();
            foreach (char c in System.IO.Path.GetInvalidFileNameChars())
            {
                newName = newName.Replace(c.ToString(), string.Empty);
            }
            if (newName.Length == 0 || string.Equals(newName, oldName, StringComparison.OrdinalIgnoreCase)) return;

            string newPath = System.IO.Path.Combine(directory, newName + extension);
            if (System.IO.File.Exists(newPath))
            {
                MessageBox.Show(this, "A file with that name already exists.", "Rename",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string oldPath = doc.Key;
            try
            {
                _adapter.Close(doc);
                System.IO.File.Move(oldPath, newPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Rename failed: " + ex.Message, "Rename",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            _settings.RemapKey(oldPath, newPath);
            _settings.Save();
            _adapter.OpenFiles(new[] { newPath });
            RefreshTabs(true);
        }

        /// <summary>
        /// "Open in New Window" (v2.2 spec E, best-effort): the document
        /// keeps its own native top-level window — it is unhidden, marked
        /// detached so the single-window hider never hides it, and while
        /// it is the active document this bar stays away (DockToHost).
        /// </summary>
        private void DetachDocument(DocItem doc)
        {
            if (doc == null || !IsSavedPath(doc.Key)) return;
            _settings.SetDetached(doc.Key, true);
            _settings.Save();
            _adapter.SetWindowVisible(doc, true);
            _adapter.Activate(doc);
            RefreshTabs(true);
        }

        private void NewInNewWindow()
        {
            _adapter.CreateNew();
            // The new document becomes active; mark it detached on the
            // next refresh cycle once its key is known.
            var timer = new Timer { Interval = 400 };
            timer.Tick += delegate
            {
                timer.Stop();
                timer.Dispose();
                DocItem active = _adapter.GetDocuments().FirstOrDefault(d => d.IsActive);
                if (active != null)
                {
                    _settings.SetDetached(active.Key, true);
                    _settings.Save();
                    RefreshTabs(true);
                }
            };
            timer.Start();
        }

        // ------------------------------------------------------------------
        // v2.2: ☰ document list + shortcut helpers
        // ------------------------------------------------------------------

        /// <summary>
        /// The ☰ button's menu: just the open documents' names with a
        /// check on the active one; clicking a name switches to it
        /// (exactly the reference product's behaviour).
        /// </summary>
        private void ShowDocumentList()
        {
            var menu = new ContextMenuStrip();
            List<DocItem> docs = _orderedDocs.Count > 0 ? _orderedDocs : _adapter.GetDocuments();
            foreach (DocItem doc in docs)
            {
                DocItem captured = doc;
                string label = doc.Title + (doc.IsModified ? " *" : string.Empty);
                var item = new ToolStripMenuItem(label);
                item.Checked = doc.IsActive;
                item.Click += delegate { ActivateDocument(captured); };
                menu.Items.Add(item);
            }
            if (menu.Items.Count == 0)
            {
                var empty = new ToolStripMenuItem("(No documents open)");
                empty.Enabled = false;
                menu.Items.Add(empty);
            }
            menu.Show(this, new Point(Width - 220, Height));
        }

        /// <summary>Alt+1..Alt+9 handler target (called from Connect's keyboard hook).</summary>
        public void SelectTabByIndex(int zeroBasedIndex)
        {
            if (zeroBasedIndex < 0 || zeroBasedIndex >= _orderedDocs.Count) return;
            ActivateDocument(_orderedDocs[zeroBasedIndex]);
        }

        /// <summary>Ctrl+Q handler target (called from Connect's keyboard hook).</summary>
        public void ToggleBarFromShortcut()
        {
            SetBarVisible(!_settings.Visible);
        }

        // ------------------------------------------------------------------
        // v2.2 spec I: Favorites (light). Two scopes: this host's scope
        // (e.g. "Excel") and the shared "Office" scope. Storage is the
        // JSON file managed by FavoritesStore.
        // ------------------------------------------------------------------

        /// <summary>The favorites store, loaded lazily and shared with the ribbon callbacks.</summary>
        public FavoritesFile Favorites
        {
            get
            {
                if (_favorites == null) _favorites = FavoritesStore.Load();
                return _favorites;
            }
        }

        /// <summary>Scope key for this host's own favorites (matches the group naming in the ribbon).</summary>
        public string HostScope
        {
            get { return _adapter.Kind.ToString(); }
        }

        private void SaveFavorites()
        {
            FavoritesStore.Save(Favorites);
            if (FavoritesChanged != null) FavoritesChanged();
        }

        private static List<string> SavedDocPaths(IEnumerable<DocItem> docs)
        {
            var paths = new List<string>();
            foreach (DocItem d in docs)
            {
                if (IsSavedPath(d.Key) && !paths.Contains(d.Key, StringComparer.OrdinalIgnoreCase)) paths.Add(d.Key);
            }
            return paths;
        }

        /// <summary>Picks (or creates) the target group for an "Add" operation in a scope.</summary>
        private FavGroupData PickTargetGroup(string scope, string scopeLabel)
        {
            List<FavGroupData> groups = FavoritesStore.GetGroups(Favorites, scope);
            if (groups.Count == 0)
            {
                return FavoritesStore.GetOrCreateGroup(Favorites, scope, FavoritesStore.NextDefaultGroupName(Favorites, scope));
            }
            if (groups.Count == 1) return groups[0];
            var names = groups.Select(g => g.Name).ToList();
            string picked = GroupPickerForm.Pick(this, "Add to " + scopeLabel + " Favorites", names);
            if (picked == null) return null;
            return FavoritesStore.FindGroup(Favorites, scope, picked);
        }

        /// <summary>Ribbon "Add to Favorites": add the active document to a group in the scope.</summary>
        public void FavAddActive(string scope, string scopeLabel)
        {
            DocItem active = _orderedDocs.FirstOrDefault(d => d.IsActive);
            if (active == null || !IsSavedPath(active.Key))
            {
                MessageBox.Show(this, "The active document has not been saved yet.", "Favorites",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            FavGroupData group = PickTargetGroup(scope, scopeLabel);
            if (group == null) return;
            FavoritesStore.AddFile(group, active.Key);
            SaveFavorites();
        }

        /// <summary>Ribbon "Add to Favorites": add every open (saved) document to a group in the scope.</summary>
        public void FavAddAll(string scope, string scopeLabel)
        {
            List<string> paths = SavedDocPaths(_adapter.GetDocuments());
            if (paths.Count == 0)
            {
                MessageBox.Show(this, "No saved documents are open.", "Favorites",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            FavGroupData group = PickTargetGroup(scope, scopeLabel);
            if (group == null) return;
            foreach (string path in paths) FavoritesStore.AddFile(group, path);
            SaveFavorites();
        }

        /// <summary>One group-submenu action from the ribbon dynamic menus.</summary>
        public void FavGroupAction(string scope, string groupName, string action)
        {
            FavGroupData group = FavoritesStore.FindGroup(Favorites, scope, groupName);
            if (group == null && action != "add" && action != "addAll" && action != "addFiles")
            {
                return;
            }

            switch (action)
            {
                case "add":
                    {
                        DocItem active = _orderedDocs.FirstOrDefault(d => d.IsActive);
                        if (active == null || !IsSavedPath(active.Key))
                        {
                            MessageBox.Show(this, "The active document has not been saved yet.", "Favorites",
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        if (group == null) group = FavoritesStore.GetOrCreateGroup(Favorites, scope, groupName);
                        FavoritesStore.AddFile(group, active.Key);
                        SaveFavorites();
                        break;
                    }
                case "addAll":
                    {
                        if (group == null) group = FavoritesStore.GetOrCreateGroup(Favorites, scope, groupName);
                        foreach (string path in SavedDocPaths(_adapter.GetDocuments())) FavoritesStore.AddFile(group, path);
                        SaveFavorites();
                        break;
                    }
                case "addFiles":
                    {
                        using (var dialog = new OpenFileDialog())
                        {
                            dialog.Multiselect = true;
                            dialog.Title = "Add Files to this Group";
                            string exts = string.Join(";", _adapter.HostExtensions.Select(e => "*" + e).ToArray());
                            dialog.Filter = _adapter.HostDisplayName + " files|" + exts + "|All files|*.*";
                            if (dialog.ShowDialog() != DialogResult.OK) return;
                            if (group == null) group = FavoritesStore.GetOrCreateGroup(Favorites, scope, groupName);
                            foreach (string path in dialog.FileNames) FavoritesStore.AddFile(group, path);
                            SaveFavorites();
                        }
                        break;
                    }
                case "open":
                    {
                        // Office-scope groups may hold other hosts' files:
                        // open only files this host can open.
                        var mine = group.Files
                            .Where(p => _adapter.HostExtensions.Contains(
                                System.IO.Path.GetExtension(p) ?? string.Empty, StringComparer.OrdinalIgnoreCase))
                            .ToList();
                        if (mine.Count > 0) _adapter.OpenFiles(mine);
                        break;
                    }
                case "close":
                    {
                        var targets = _adapter.GetDocuments()
                            .Where(d => group.Files.Contains(d.Key, StringComparer.OrdinalIgnoreCase))
                            .ToList();
                        CloseList(targets);
                        break;
                    }
                case "save":
                    {
                        foreach (DocItem d in _adapter.GetDocuments())
                        {
                            if (group.Files.Contains(d.Key, StringComparer.OrdinalIgnoreCase)) _adapter.Save(d);
                        }
                        break;
                    }
                case "organize":
                    {
                        using (var dialog = new OrganizeGroupForm(group))
                        {
                            dialog.ShowDialog(this);
                            if (dialog.Deleted)
                            {
                                FavoritesStore.GetGroups(Favorites, scope).Remove(group);
                                SaveFavorites();
                            }
                            else if (dialog.Changed)
                            {
                                SaveFavorites();
                            }
                        }
                        break;
                    }
            }
        }

        /// <summary>Backup menu: export one scope to a JSON file chosen by the user.</summary>
        public void FavExport(string scope, string scopeLabel)
        {
            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Export " + scopeLabel + " Favorites";
                dialog.Filter = "Favorites JSON|*.json|All files|*.*";
                dialog.FileName = scopeLabel.Replace(" ", string.Empty) + "Favorites.json";
                if (dialog.ShowDialog() != DialogResult.OK) return;
                FavoritesStore.ExportScope(Favorites, scope, dialog.FileName);
            }
        }

        /// <summary>Backup menu: import a favorites JSON file, merging into the current store.</summary>
        public void FavImport()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Import Favorites";
                dialog.Filter = "Favorites JSON|*.json|All files|*.*";
                if (dialog.ShowDialog() != DialogResult.OK) return;
                int added = FavoritesStore.ImportMerge(Favorites, dialog.FileName);
                SaveFavorites();
                MessageBox.Show(this, "Imported " + added + " group(s).", "Favorites",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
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

            // v2.3: Recently Closed (this bar empty-area menu only).
            var recentItem = new ToolStripMenuItem("Recently Closed");
            if (_settings.ClosedDocs.Count == 0)
            {
                var none = new ToolStripMenuItem("(None)");
                none.Enabled = false;
                recentItem.DropDownItems.Add(none);
            }
            else
            {
                foreach (string path in _settings.ClosedDocs)
                {
                    string captured = path;
                    var item = new ToolStripMenuItem(System.IO.Path.GetFileName(path));
                    item.Click += delegate
                    {
                        _settings.ClosedDocs.RemoveAll(p => string.Equals(p, captured, StringComparison.OrdinalIgnoreCase));
                        _settings.Save();
                        if (System.IO.File.Exists(captured)) _adapter.OpenFiles(new[] { captured });
                    };
                    recentItem.DropDownItems.Add(item);
                }
            }
            menu.Items.Add(recentItem);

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
            CloseList(_adapter.GetDocuments()
                .Where(d => !string.Equals(d.Key, keep.Key, StringComparison.OrdinalIgnoreCase)));
            _adapter.Activate(keep);
        }

        private void CloseLeft(DocItem doc)
        {
            int index = _orderedDocs.FindIndex(d => string.Equals(d.Key, doc.Key, StringComparison.OrdinalIgnoreCase));
            if (index <= 0) return;
            CloseList(_orderedDocs.Take(index).ToList());
        }

        private void CloseRight(DocItem doc)
        {
            int index = _orderedDocs.FindIndex(d => string.Equals(d.Key, doc.Key, StringComparison.OrdinalIgnoreCase));
            if (index < 0) return;
            CloseList(_orderedDocs.Skip(index + 1).ToList());
        }

        private void CloseUnlocked()
        {
            CloseList(_adapter.GetDocuments());
        }

        private void CloseAll()
        {
            CloseList(_adapter.GetDocuments());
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
            if (next != activeIndex)
            {
                ActivateDocument(docs[next]); // v2.3: same smooth switch path as a tab click
            }
        }

        // ------------------------------------------------------------------
        // Docking orchestration (called from Connect: host events in
        // event mode, the watchdog timer otherwise)
        // ------------------------------------------------------------------

        /// <summary>
        /// Docks the bar to the given ACTIVE document window. Tries
        /// EMBEDDED mode first; falls back to FLOATING for this window
        /// when embedding fails. Handles active-window changes by
        /// detaching (with restore) from the previous window.
        /// </summary>
        public void DockToHost(IntPtr hostHandle)
        {
            // v2.2: bar stays away when the user hid it, when the active
            // document is detached ("Open in New Window" — it keeps its
            // own native window with no bar), or when "Hide tab bar when
            // there is one tab" applies.
            if (!_settings.Visible || _activeDetached || _singleHidden)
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
            }

            // v2.3: freeze redraw on the incoming window across the
            // detach-from-old + embed-into-new sequence so the child
            // re-shift never paints halfway (the visible "heaviness"
            // when switching). Restored exactly once in the finally.
            SendRedraw(hostHandle, false);
            try
            {
                if (_mode == DockMode.Embedded)
                {
                    DetachEmbedded(); // active window changed: restore the old one first
                }
                if (TryAttachEmbedded(hostHandle))
                {
                    PositionEmbedded();
                    return;
                }
            }
            finally
            {
                SendRedraw(hostHandle, true);
                RedrawWindowNow(hostHandle);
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
            _strip.StopAnimation(); // v2.3: animation belongs to the attached window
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

        // v2.3 redraw locking (WM_SETREDRAW) — SendMessageTimeout with
        // ABORTIFHUNG so a busy host window can never hang the add-in.
        private const int WM_SETREDRAW = 0x000B;
        private const int SMTO_ABORTIFHUNG = 0x0002;
        private const int SMTO_BLOCK = 0x0001;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SendMessageTimeout(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam, int flags, int timeoutMs, out IntPtr result);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool RedrawWindow(IntPtr hWnd, IntPtr lprcUpdate, IntPtr hrgnUpdate, int flags);

        private const int RDW_INVALIDATE = 0x0001;
        private const int RDW_ERASE = 0x0004;
        private const int RDW_FRAME = 0x0400;
        private const int RDW_ALLCHILDREN = 0x0080;
        private const int RDW_UPDATENOW = 0x0100;

        /// <summary>Turns a window's painting off/on without ever blocking on a hung host window.</summary>
        private static void SendRedraw(IntPtr hwnd, bool on)
        {
            if (hwnd == IntPtr.Zero) return;
            try
            {
                IntPtr ignored;
                SendMessageTimeout(hwnd, WM_SETREDRAW, on ? (IntPtr)1 : IntPtr.Zero, IntPtr.Zero,
                    SMTO_ABORTIFHUNG | SMTO_BLOCK, 100, out ignored);
            }
            catch (Exception) { /* Redraw locking is best-effort polish. */ }
        }

        /// <summary>Forces one full repaint of a window (after redraw is turned back on).</summary>
        private static void RedrawWindowNow(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            try
            {
                RedrawWindow(hwnd, IntPtr.Zero, IntPtr.Zero,
                    RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN | RDW_UPDATENOW);
            }
            catch (Exception) { /* Best effort. */ }
        }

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

    /// <summary>
    /// v2.3 tab search popup: filter box + list of the open documents.
    /// Typing filters, Enter switches to the selection, Esc closes.
    /// </summary>
    internal sealed class TabSearchForm : Form
    {
        private readonly List<DocItem> _all;
        private readonly List<DocItem> _shown = new List<DocItem>();
        private readonly TextBox _filter;
        private readonly ListBox _list;

        public DocItem Selected { get; private set; }

        public TabSearchForm(List<DocItem> docs)
        {
            _all = docs ?? new List<DocItem>();

            Text = "Search Tabs";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            ClientSize = new Size(320, 300);
            Font = new Font("Segoe UI", 9f);
            KeyPreview = true;

            _filter = new TextBox { Left = 8, Top = 8, Width = 304 };
            _filter.TextChanged += delegate { Refill(); };
            Controls.Add(_filter);

            _list = new ListBox { Left = 8, Top = 38, Width = 304, Height = 224, IntegralHeight = false };
            _list.DoubleClick += delegate { AcceptSelection(); };
            Controls.Add(_list);

            Refill();
            ActiveControl = _filter;
        }

        private void Refill()
        {
            string needle = (_filter.Text ?? string.Empty).Trim();
            _shown.Clear();
            _list.Items.Clear();
            foreach (DocItem doc in _all)
            {
                if (needle.Length == 0 || doc.Title.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    _shown.Add(doc);
                    _list.Items.Add(doc.IsActive ? "● " + doc.Title : doc.Title);
                }
            }
            if (_list.Items.Count > 0) _list.SelectedIndex = 0;
        }

        private void AcceptSelection()
        {
            int index = _list.SelectedIndex;
            if (index < 0 || index >= _shown.Count) return;
            Selected = _shown[index];
            DialogResult = DialogResult.OK;
            Close();
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Enter)
            {
                AcceptSelection();
                return true;
            }
            if (keyData == Keys.Escape)
            {
                DialogResult = DialogResult.Cancel;
                Close();
                return true;
            }
            if (keyData == Keys.Down && ActiveControl == _filter && _list.Items.Count > 0)
            {
                _list.Focus();
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }
}
