// TabBarForm.cs
// Original clean-room code for the "Office Tabs" add-in.
//
// The tab bar form — v2.3.1 PER-FRAME VIEW.
//
// Up to v2.3 a single instance of this form MIGRATED between document
// windows (detach from the old window, restore its shifted children,
// embed into the new one on every switch). That migration was the
// switch lag, and the inner-window hiding behind it produced the
// grey/blank windows the user filmed.
//
// Now the TabBarCoordinator creates ONE instance of this form PER
// host top-level frame window. The bar embeds into its frame exactly
// ONCE (EmbeddedDock shifts only the document-area children below the
// ribbon) and never moves again; it is disposed when its document
// closes. All shared state and all document actions live in the
// coordinator — this form only renders the strip for its frame and
// forwards user gestures to the coordinator.
//
// FLOATING MODE remains the per-frame fallback: if embedding into a
// frame fails, that frame's bar floats over its own frame instead.
//
// The bar itself: an owner-drawn TabStripControl (browser-style tabs,
// group label segments, drag-reorder, "+" new tab), a 🔍 search
// button at the far left (v2.3) and a ☰ button at the far right that
// opens the DOCUMENT LIST (v2.2 live spec; the command menu lives on
// right-click of empty bar area).

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public sealed class TabBarForm : Form
    {
        private enum DockMode { None, Embedded, Floating }

        private readonly TabBarCoordinator _coord;
        private readonly HostAdapter _adapter;   // shared reference (coordinator's adapter)
        private readonly TabSettings _settings;  // shared reference (coordinator's settings)
        private readonly IntPtr _frame;          // the ONE frame this bar belongs to

        private readonly TabStripControl _strip;
        private readonly Button _menuButton;
        private readonly EmbeddedDock _dock;

        private DockMode _mode = DockMode.None;
        private long _savedStyle;
        private bool _stylesSaved;
        private int _currentBarHeight;

        // v2.3.3 BAR-GEOMETRY INVARIANT: the expected rect of this
        // bar inside its frame, recorded by PositionEmbedded at every
        // intentional layout pass (attach, resize follow, height
        // change). EmbeddedDock.Maintain guards the DOCUMENT
        // children's positions, but until now nothing guarded the
        // BAR's own rect: the same host re-layout that provably moves
        // the document child (see the "Dock invariant" log entries)
        // can move/resize/cover the bar itself, and the bar then
        // visually vanishes or jumps while the log stays silent —
        // consistent with the user's "bar appears and disappears"
        // film, whose session log shows NO hide/dispose/suspend from
        // our side. VerifyBarGeometry (below) closes that hole.
        private int _expectedBarY = -1;   // -1 = never positioned yet
        private int _expectedBarHeight;
        private int _barGeometryCorrections;

        public TabBarForm(TabBarCoordinator coordinator, IntPtr frameHandle)
        {
            if (coordinator == null) throw new ArgumentNullException("coordinator");
            _coord = coordinator;
            _adapter = coordinator.Adapter;
            _settings = coordinator.Settings;
            _frame = frameHandle;
            _dock = new EmbeddedDock();

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Height = BarHeight;
            Width = 600;
            BackColor = Color.FromArgb(240, 240, 240);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);

            _currentBarHeight = _settings.Style == TabStyle.Classic ? 28 : 36;

            _strip = new TabStripControl();
            _strip.HostAccent = AccentFor(_adapter.Kind);
            _strip.Dock = DockStyle.Fill;
            _strip.TabActivated += delegate (DocItem doc) { _coord.ActivateDocument(doc); };
            _strip.TabCloseRequested += delegate (DocItem doc) { _coord.OnCloseRequested(doc); };
            _strip.TabDoubleClicked += delegate (DocItem doc) { if (_settings.DoubleClickClose) _coord.OnCloseRequested(doc); };
            _strip.EmptyDoubleClicked += delegate { if (_settings.DoubleClickBarNew) _adapter.CreateNew(); };
            _strip.HeightChangedNeeded += OnStripHeightChanged;
            _strip.NewRequested += delegate { _adapter.CreateNew(); };
            _strip.TabContextMenuRequested += OnTabContextMenu;
            _strip.EmptyContextMenuRequested += delegate { ShowMainMenu(PointToClient(MousePosition)); };
            _strip.TabReordered += delegate (int from, int to) { _coord.OnTabReordered(from, to); };
            Controls.Add(_strip);

            _menuButton = new Button();
            _menuButton.Text = string.Empty;
            _menuButton.Dock = DockStyle.Right;
            _menuButton.Width = 34;
            _menuButton.FlatStyle = FlatStyle.Flat;
            _menuButton.FlatAppearance.BorderSize = 0;
            _menuButton.FlatAppearance.MouseOverBackColor = Color.FromArgb(230, 230, 230);
            _menuButton.FlatAppearance.MouseDownBackColor = Color.FromArgb(222, 222, 222);
            _menuButton.BackColor = Color.FromArgb(240, 240, 240);
            _menuButton.TabStop = false;
            _menuButton.Cursor = Cursors.Hand;
            // v2.4: three accent-coloured bars (reference "hamburger"), drawn by hand.
            _menuButton.Paint += delegate (object sender, PaintEventArgs pe)
            {
                pe.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                using (var pen = new Pen(_strip.HostAccent, 2f))
                {
                    int cx = _menuButton.Width / 2;
                    int cy = (_menuButton.Height - 1) / 2;
                    for (int i = -1; i <= 1; i++)
                        pe.Graphics.DrawLine(pen, cx - 9, cy + i * 6, cx + 9, cy + i * 6);
                }
            };
            // v2.2 live spec: the ☰ button opens the DOCUMENT LIST —
            // not a command menu. The command menu lives on right-click
            // of empty bar area only.
            _menuButton.Click += delegate { ShowDocumentList(); };
            Controls.Add(_menuButton);
            _menuButton.BringToFront();

            // v2.4: the 🔍 tab-search button was removed (the ☰ document list covers it).

            ApplyStripSettings();
        }

        /// <summary>Host accent used for the bar outline and the ☰ glyph (Excel green, Word blue, PowerPoint orange).</summary>
        private static Color AccentFor(HostKind kind)
        {
            switch (kind)
            {
                case HostKind.Word: return Color.FromArgb(43, 87, 154);
                case HostKind.PowerPoint: return Color.FromArgb(196, 62, 28);
                default: return Color.FromArgb(16, 124, 65);
            }
        }

        /// <summary>The frame this bar belongs to (fixed for the bar's lifetime).</summary>
        public IntPtr FrameHandle { get { return _frame; } }

        /// <summary>
        /// v2.3.2 self-heal probe (coordinator): is this bar actually
        /// window-visible right now? For an embedded bar IsWindowVisible
        /// walks the parent chain, so a bar inside a hidden frame reads
        /// as not visible — the coordinator only heals the ACTIVE
        /// frame's bar, whose frame is visible by definition. A bar
        /// whose handle was never created reads as not visible, and
        /// EnsureDocked (the heal action) forces creation.
        /// </summary>
        public bool IsBarVisible
        {
            get
            {
                try { return IsHandleCreated && IsWindowVisible(Handle); }
                catch (Exception) { return false; }
            }
        }

        /// <summary>The coordinator's current ordered document list (menus/search read it from here).</summary>
        private List<DocItem> OrderedDocs { get { return _coord.OrderedDocs; } }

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
            // Re-attach so EmbeddedDock re-shifts THIS frame's document
            // area by the new height.
            if (_mode == DockMode.Embedded) DetachDock("strip height changed to " + needed);
        }

        public void ApplyStripSettings()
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

        /// <summary>Pushes the shared tab visuals into this bar's strip (called by the coordinator).</summary>
        public void RenderTabs(List<TabVisual> visuals)
        {
            ApplyStripSettings();
            _strip.SetTabs(visuals);
        }

        /// <summary>Settings changed: re-dock with the new height/placement on the next maintain.</summary>
        public void Redock()
        {
            if (_mode == DockMode.Embedded) DetachDock("settings re-dock (ApplySettings)");
        }

        /// <summary>
        /// Full teardown of this bar (coordinator-driven): stop the
        /// animation, restore this frame's shifted children, close.
        /// Global duties (unhiding frames/documents) belong to the
        /// coordinator / Connect, NOT to a single bar.
        /// </summary>
        public void DisposeBar()
        {
            try { _strip.StopAnimation(); } catch (Exception) { /* shutting down anyway */ }
            DetachDock("bar disposed by coordinator");
            try { Close(); } catch (Exception) { /* frame may already be gone */ }
            try { Dispose(); } catch (Exception) { /* shutting down anyway */ }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            // Never leave THIS frame with shifted children behind.
            try { _strip.StopAnimation(); } catch (Exception) { /* shutting down anyway */ }
            DetachDock("form closed");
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
        // Search popup + document list (view-only; actions delegate)
        // ------------------------------------------------------------------

        private void ShowSearchPopup()
        {
            List<DocItem> docs = OrderedDocs.Count > 0 ? new List<DocItem>(OrderedDocs) : _adapter.GetDocuments();
            if (docs.Count == 0) return;
            using (var popup = new TabSearchForm(docs))
            {
                popup.Location = PointToScreen(new Point(0, Height));
                if (popup.ShowDialog(this) == DialogResult.OK && popup.Selected != null)
                {
                    _coord.ActivateDocument(popup.Selected);
                }
            }
        }

        /// <summary>
        /// The ☰ button's menu: just the open documents' names with a
        /// check on the active one; clicking a name switches to it
        /// (exactly the reference product's behaviour).
        /// </summary>
        private void ShowDocumentList()
        {
            var menu = new ContextMenuStrip();
            List<DocItem> docs = OrderedDocs.Count > 0 ? OrderedDocs : _adapter.GetDocuments();
            foreach (DocItem doc in docs)
            {
                DocItem captured = doc;
                string label = doc.Title + (doc.IsModified ? " *" : string.Empty);
                var item = new ToolStripMenuItem(label);
                item.Checked = doc.IsActive;
                item.Click += delegate { _coord.ActivateDocument(captured); };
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

        // ------------------------------------------------------------------
        // Tab context menu (v2.2 full menu; actions delegate to the
        // coordinator, per-path settings toggles refresh through it)
        // ------------------------------------------------------------------

        private void OnTabContextMenu(DocItem doc, Point location)
        {
            ContextMenuStrip menu = BuildTabMenu(doc);
            menu.Show(_strip, location);
        }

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
            bool saved = TabBarCoordinator.IsSavedPath(doc.Key);
            int index = OrderedDocs.FindIndex(d => string.Equals(d.Key, doc.Key, StringComparison.OrdinalIgnoreCase));

            var newItem = new ToolStripMenuItem("New");
            newItem.Click += delegate { _adapter.CreateNew(); };
            menu.Items.Add(newItem);

            var openItem = new ToolStripMenuItem("Open...");
            openItem.Click += delegate { _coord.OpenExisting(); };
            menu.Items.Add(openItem);

            menu.Items.Add(new ToolStripSeparator());

            var closeItem = new ToolStripMenuItem("Close");
            closeItem.Enabled = !locked;
            closeItem.Click += delegate { _coord.OnCloseRequested(doc); };
            menu.Items.Add(closeItem);

            var closeOthersItem = new ToolStripMenuItem("Close Other");
            closeOthersItem.Click += delegate { _coord.CloseOthers(doc); };
            menu.Items.Add(closeOthersItem);

            var closeLeftItem = new ToolStripMenuItem("Close Left");
            closeLeftItem.Enabled = index > 0;
            closeLeftItem.Click += delegate { _coord.CloseLeft(doc); };
            menu.Items.Add(closeLeftItem);

            var closeRightItem = new ToolStripMenuItem("Close Right");
            closeRightItem.Enabled = index >= 0 && index < OrderedDocs.Count - 1;
            closeRightItem.Click += delegate { _coord.CloseRight(doc); };
            menu.Items.Add(closeRightItem);

            var closeUnlockedItem = new ToolStripMenuItem("Close Unlocked");
            closeUnlockedItem.Click += delegate { _coord.CloseUnlocked(); };
            menu.Items.Add(closeUnlockedItem);

            var closeAllItem = new ToolStripMenuItem("Close All");
            closeAllItem.Click += delegate { _coord.CloseAllWithReminder(); };
            menu.Items.Add(closeAllItem);

            menu.Items.Add(new ToolStripSeparator());

            var saveItem = new ToolStripMenuItem("Save");
            saveItem.Click += delegate { _adapter.Save(doc); };
            menu.Items.Add(saveItem);

            var saveAsItem = new ToolStripMenuItem("Save As...");
            saveAsItem.Click += delegate { _coord.SaveAsDocument(doc); };
            menu.Items.Add(saveAsItem);

            var saveAllItem = new ToolStripMenuItem("Save All");
            saveAllItem.Click += delegate { _adapter.SaveAll(); };
            menu.Items.Add(saveAllItem);

            menu.Items.Add(new ToolStripSeparator());

            menu.Items.Add(BuildTabColorMenu(doc));

            var openFolderItem = new ToolStripMenuItem("Open Folder");
            openFolderItem.Enabled = saved;
            openFolderItem.Click += delegate { _coord.OpenFolder(doc); };
            menu.Items.Add(openFolderItem);

            var newWindowItem = new ToolStripMenuItem("New in New Window");
            newWindowItem.Click += delegate { _coord.NewInNewWindow(); };
            menu.Items.Add(newWindowItem);

            var openWindowItem = new ToolStripMenuItem("Open in New Window");
            openWindowItem.Click += delegate { _coord.DetachDocument(doc); };
            menu.Items.Add(openWindowItem);

            // Rename only makes sense for a saved, unmodified file
            // (greyed in the reference product otherwise).
            var renameItem = new ToolStripMenuItem("Rename");
            renameItem.Enabled = saved && !doc.IsModified;
            renameItem.Click += delegate { _coord.RenameDocument(doc); };
            menu.Items.Add(renameItem);

            var lockItem = new ToolStripMenuItem("Lock");
            lockItem.Checked = locked;
            lockItem.CheckOnClick = false;
            lockItem.Click += delegate
            {
                _settings.SetLocked(doc.Key, !_settings.IsLocked(doc.Key));
                _settings.Save();
                _coord.RefreshTabs(true);
            };
            menu.Items.Add(lockItem);

            // Pin / Unpin — pinned tabs sit compact at the bar start
            // and are skipped by bulk closes.
            bool pinned = _settings.IsPinned(doc.Key);
            var pinItem = new ToolStripMenuItem(pinned ? "Unpin Tab" : "Pin Tab");
            pinItem.Checked = pinned;
            pinItem.CheckOnClick = false;
            pinItem.Click += delegate
            {
                _settings.SetPinned(doc.Key, !_settings.IsPinned(doc.Key));
                _settings.Save();
                _coord.RefreshTabs(true);
            };
            menu.Items.Add(pinItem);

            if (_settings.GroupingEnabled)
            {
                menu.Items.Add(new ToolStripSeparator());
                menu.Items.Add(BuildGroupMenu(doc));
            }

            menu.Items.Add(new ToolStripSeparator());

            var optionsItem = new ToolStripMenuItem("Options...");
            optionsItem.Click += delegate { _coord.ShowSettingsDialog(this); };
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
                _coord.RefreshTabs(true);
            };
            root.DropDownItems.Add(autoItem);
            root.DropDownItems.Add(new ToolStripSeparator());

            for (int i = 0; i < TabColorPalette.Length; i++)
            {
                Color color = TabColorPalette[i];
                string name = TabColorNames[i];
                var item = new ToolStripMenuItem(name);
                item.Checked = current == color.ToArgb();
                var swatch = new Bitmap(12, 12);
                using (Graphics g = Graphics.FromImage(swatch)) g.Clear(color);
                item.Image = swatch;
                int argb = color.ToArgb();
                item.Click += delegate
                {
                    _settings.SetTabColor(doc.Key, argb);
                    _settings.Save();
                    _coord.RefreshTabs(true);
                };
                root.DropDownItems.Add(item);
            }
            return root;
        }

        private ToolStripMenuItem BuildGroupMenu(DocItem doc)
        {
            var root = new ToolStripMenuItem("Move to Group");
            string current = _settings.GetGroup(doc.Key);

            var noneItem = new ToolStripMenuItem("(No group)");
            noneItem.Checked = string.IsNullOrEmpty(current);
            noneItem.Click += delegate { _settings.SetGroup(doc.Key, string.Empty); _settings.Save(); _coord.RefreshTabs(true); };
            root.DropDownItems.Add(noneItem);

            foreach (string name in _settings.GetGroupNames())
            {
                string captured = name;
                var item = new ToolStripMenuItem(captured);
                item.Checked = string.Equals(current, captured, StringComparison.OrdinalIgnoreCase);
                item.Click += delegate { _settings.SetGroup(doc.Key, captured); _settings.Save(); _coord.RefreshTabs(true); };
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
                    _coord.RefreshTabs(true);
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
            closeAllItem.Click += delegate { _coord.CloseAllWithReminder(); };
            menu.Items.Add(closeAllItem);

            menu.Items.Add(new ToolStripSeparator());

            var styleNew = new ToolStripMenuItem("Style: New");
            styleNew.Checked = _settings.Style == TabStyle.New;
            styleNew.Click += delegate { _settings.Style = TabStyle.New; _settings.Save(); _coord.ApplySettings(); };
            menu.Items.Add(styleNew);

            var styleClassic = new ToolStripMenuItem("Style: Classic");
            styleClassic.Checked = _settings.Style == TabStyle.Classic;
            styleClassic.Click += delegate { _settings.Style = TabStyle.Classic; _settings.Save(); _coord.ApplySettings(); };
            menu.Items.Add(styleClassic);

            var belowItem = new ToolStripMenuItem("Bar Below Ribbon");
            belowItem.Checked = _settings.Placement == BarPlacement.BelowRibbon;
            belowItem.Click += delegate { _settings.Placement = BarPlacement.BelowRibbon; _settings.Save(); _coord.ApplySettings(); };
            menu.Items.Add(belowItem);

            var aboveItem = new ToolStripMenuItem("Bar Above Ribbon");
            aboveItem.Checked = _settings.Placement == BarPlacement.AboveRibbon;
            aboveItem.Click += delegate { _settings.Placement = BarPlacement.AboveRibbon; _settings.Save(); _coord.ApplySettings(); };
            menu.Items.Add(aboveItem);

            menu.Items.Add(new ToolStripSeparator());

            // Recently Closed (this bar empty-area menu only).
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
                    item.Click += delegate { _coord.ReopenClosedPath(captured); };
                    recentItem.DropDownItems.Add(item);
                }
            }
            menu.Items.Add(recentItem);

            var settingsItem = new ToolStripMenuItem("Settings…");
            settingsItem.Click += delegate { _coord.ShowSettingsDialog(this); };
            menu.Items.Add(settingsItem);

            var hideItem = new ToolStripMenuItem("Hide Tab Bar");
            hideItem.Click += delegate { _coord.SetBarVisible(false); };
            menu.Items.Add(hideItem);

            menu.Show(this, location);
        }

        // ------------------------------------------------------------------
        // Docking for THIS bar's frame (called by the coordinator)
        // ------------------------------------------------------------------

        /// <summary>
        /// Embeds the bar into its frame (once), or positions the
        /// floating fallback. After a first successful embed the frame
        /// is force-repainted in full — the embed shifts the document
        /// children, and the host does not repaint them on its own
        /// (the v2.3 grey-screen defect).
        /// </summary>
        public void EnsureDocked()
        {
            if (_frame == IntPtr.Zero || !IsWindow(_frame)) return;
            if (_mode == DockMode.Embedded)
            {
                PositionEmbedded();
                return;
            }
            if (_mode == DockMode.Floating)
            {
                DockFloating();
                return;
            }
            if (TryAttachEmbedded())
            {
                if (_embedRetries > 0)
                {
                    RibbonLog.Write("Embed succeeded after " + _embedRetries
                        + " postponed attempt(s), frame 0x" + _frame.ToString("X"));
                }
                _embedRetries = 0;
                PositionEmbedded();
                TabBarCoordinator.ForceRepaint(_frame);
                return;
            }

            // v2.5.2: a failed embed used to mean "floating strip for good".
            // The floating strip is a separate top-level window drawn over the
            // frame's TITLE BAR (the video: a second tab row above the ribbon
            // tabs that never goes away while the real bar flickers below).
            // Passing host states (minimized, no ribbon yet, Backstage) now
            // postpone the embed — MaintainDock calls us again every pulse —
            // and only a permanent failure, or ~2 minutes of retries, falls back.
            if (_dock.AttachFailureIsTransient && _embedRetries < 120)
            {
                // v2.5.4 (merged from Claude's v2.5.3 fix): a frame the user is
                // not looking at (inactive tab, hidden with SW_HIDE, or
                // minimized) must not use up the retry budget — live log
                // 1 Dec 14:27: an inactive frame hit #40 while hidden, and
                // after ~120 pulses it would have fallen back to the floating
                // strip for good. The count starts when the frame is on screen.
                bool onScreen = false;
                try { onScreen = IsWindowVisible(_frame) && !IsIconic(_frame); } catch (Exception) { }
                if (!onScreen) return;
                _embedRetries++;
                try { if (Visible) Hide(); } catch (Exception) { }
                if (_embedRetries == 1 || (_embedRetries % 20) == 0)
                {
                    RibbonLog.Write("Embed postponed (" + _dock.LastAttachFailure + "), frame 0x"
                        + _frame.ToString("X") + "; retrying instead of the floating strip (#" + _embedRetries + ")");
                }
                return;
            }
            RibbonLog.Write("Bar fell back to the floating strip (" + _dock.LastAttachFailure
                + "), frame 0x" + _frame.ToString("X"));
            _mode = DockMode.Floating;
            DockFloating();
        }

        private int _embedRetries;

        /// <summary>v2.3.9: fast guard tick — runs the full upkeep only when the dock's cheap probe sees the host moved something.</summary>
        public void FastGuard()
        {
            if (_mode != DockMode.Embedded) return;
            if (_frame == IntPtr.Zero || !IsWindow(_frame)) return;
            SampleEditState();
            if (SyncBackstage()) return;
            _dock.WatchFormulaBar();
            if (!_dock.IsAttached || _dock.QuickDeviationCheck()) MaintainDock();
        }

        // v2.5.1: the bar used to stay on top of File > Print / Open
        // (Backstage), covering the page title. Hide it while Backstage is
        // open and show it again right after.
        private bool _hiddenForBackstage;

        private bool SyncBackstage()
        {
            bool bs = _dock.RefreshHostState(Handle);
            if (bs)
            {
                if (!_hiddenForBackstage)
                {
                    _hiddenForBackstage = true;
                    try { if (Visible) Hide(); } catch (Exception) { }
                    RibbonLog.Write("Bar hidden while Backstage (File menu) is open, frame 0x" + _frame.ToString("X"));
                }
                return true;
            }
            if (_hiddenForBackstage)
            {
                _hiddenForBackstage = false;
                try { PositionEmbedded(); } catch (Exception) { }
                RibbonLog.Write("Bar shown again after Backstage, frame 0x" + _frame.ToString("X"));
            }
            return false;
        }

        // v2.4.5: a failed Reattach leaves the dock detached while this bar
        // is still in Embedded mode; nothing ever re-attached it (live log
        // 30 Nov: a frame's hooks vanished mid-session with no line, and the
        // formula bar stayed hidden under the tab bar). Retry, throttled.
        private int _recoverTick;
        private int _recoverFails;

        private void TryRecoverDock()
        {
            int now = Environment.TickCount;
            if (_recoverTick != 0 && unchecked(now - _recoverTick) < 1500) return;
            _recoverTick = now;
            try
            {
                if (!IsWindowVisible(_frame) || IsIconic(_frame)) return;
                if (_dock.Attach(_frame, BarHeight, Handle, _settings.Placement == BarPlacement.AboveRibbon))
                {
                    RibbonLog.Write("Dock: recovered frame 0x" + _frame.ToString("X")
                        + " (re-attached after a failed re-layout, failed attempts=" + _recoverFails + ")");
                    _recoverFails = 0;
                    PositionEmbedded();
                    TabBarCoordinator.ForceRepaint(_frame);
                }
                else
                {
                    _recoverFails++;
                    if (_recoverFails == 1 || (_recoverFails % 20) == 0)
                    {
                        RibbonLog.Write("Dock: recovery attempt failed (#" + _recoverFails
                            + "), frame 0x" + _frame.ToString("X") + " (" + _dock.LastAttachFailure + ")");
                    }
                }
            }
            catch (Exception) { /* next tick retries */ }
        }

        private bool _correctionDeferred;
        private int _geoWarWindowStart;
        private int _geoWarCount;
        private bool _reembedRequested;

        // True when this frame (or a window inside it) is in the foreground.
        private bool FrameIsForeground()
        {
            try
            {
                IntPtr fg = GetForegroundWindow();
                if (fg == IntPtr.Zero) return false;
                return fg == _frame || IsChild(_frame, fg);
            }
            catch (Exception) { return true; } // on doubt, behave as before
        }

        /// <summary>Per-pulse upkeep for this bar's dock (resize tracking / floating follow).</summary>
        public void MaintainDock()
        {
            if (_frame == IntPtr.Zero || !IsWindow(_frame)) return;
            // v2.5.5: no shifting or repositioning at all while a formula
            // entry is live in the host — see EditGate.
            if (EditGate.Active)
            {
                // v2.5.7: remember that the host may have re-laid out this
                // frame while we were hands-off — but do not snap the
                // geometry back the moment the gate releases. The gate also
                // engages on brief caret blips during ordinary navigation,
                // and correcting on every release bounced the sheet area up
                // and down and hid/showed the formula bar (the v2.5.6
                // flicker). The correction is deferred until this frame is
                // in the foreground, where it lands inside a natural redraw.
                _correctionDeferred = true;
                return;
            }
            if (_correctionDeferred)
            {
                if (!FrameIsForeground()) return; // stay deferred; frame not visible
                _correctionDeferred = false;
                RibbonLog.Write("Edit-guard: deferred geometry correction applied (frame now foreground), frame 0x" +
                    _frame.ToString("X"));
            }
            if (_mode == DockMode.Embedded)
            {
                if (_reembedRequested)
                {
                    // v2.5.8: VerifyBarGeometry detected a correction war.
                    // One decisive rebuild from the host's current layout
                    // replaces endless rect snapping (see VerifyBarGeometry).
                    _reembedRequested = false;
                    _geoWarCount = 0;
                    _geoWarWindowStart = 0;
                    DetachDock("geometry war self-heal (full re-embed)");
                    return; // next pulse re-embeds via EnsureDocked
                }
                if (!_dock.IsAttached)
                {
                    TryRecoverDock();
                    return;
                }
                if (SyncBackstage()) return;
                _dock.Maintain(Handle);
                VerifyBarGeometry();
                PositionEmbedded();
            }
            else if (_mode == DockMode.Floating)
            {
                DockFloating();
            }
            else
            {
                EnsureDocked();
            }
        }

        // ---------------- Embedded mode ----------------

        private bool TryAttachEmbedded()
        {
            try
            {
                IntPtr myHandle = Handle; // force handle creation
                if (!_dock.Attach(_frame, BarHeight, myHandle, _settings.Placement == BarPlacement.AboveRibbon))
                {
                    return false;
                }

                if (!_stylesSaved)
                {
                    _savedStyle = GetStyle(myHandle);
                    _stylesSaved = true;
                }

                long style = _savedStyle;
                style &= ~WS_POPUP & ~WS_CAPTION & ~WS_THICKFRAME & ~WS_MINIMIZEBOX & ~WS_MAXIMIZEBOX & ~WS_SYSMENU;
                style |= WS_CHILD | WS_VISIBLE | WS_CLIPSIBLINGS;
                SetStyle(myHandle, style);

                SetParent(myHandle, _frame);
                if (GetParent(myHandle) != _frame)
                {
                    // Roll back: unshift the children, restore the style.
                    _dock.Restore();
                    SetStyle(myHandle, _savedStyle);
                    return false;
                }

                _mode = DockMode.Embedded;
                if (!Visible) Show();
                return true;
            }
            catch (Exception)
            {
                try { _dock.Restore(); } catch (Exception) { /* best effort */ }
                return false;
            }
        }

        private void DetachDock(string reason)
        {
            if (_mode != DockMode.Embedded) return;
            // v2.5.3: always say WHY the bar left its frame. Before this,
            // a detach wrote no line at all, so the log could not prove
            // what sent an embedded bar back to the embed-retry loop
            // (live log 1 Dec 14:27: two frames postponed with no cause).
            RibbonLog.Write("Bar detached (" + reason + "), frame 0x" + _frame.ToString("X"));
            try { _strip.StopAnimation(); } catch (Exception) { /* shutting down anyway */ }
            try
            {
                IntPtr myHandle = Handle;
                SetParent(myHandle, IntPtr.Zero);
                if (_stylesSaved) SetStyle(myHandle, _savedStyle);
            }
            catch (Exception) { /* Host may already be gone. */ }
            try { _dock.Restore(); } catch (Exception) { /* best effort */ }
            _mode = DockMode.None;
        }

        private void PositionEmbedded()
        {
            int width = _dock.HostClientWidth;
            if (width <= 0) return;
            if (!Visible) Show();
            SetWindowPos(Handle, HWND_TOP, 0, _dock.BarY, width, BarHeight, SWP_NOACTIVATE | SWP_SHOWWINDOW);
            // v2.3.3: every intentional layout pass re-records the
            // expected bar geometry from the values just applied —
            // VerifyBarGeometry restores THIS rect, never a stale one.
            _expectedBarY = _dock.BarY;
            _expectedBarHeight = BarHeight;
        }

        /// <summary>
        /// v2.3.3 BAR-GEOMETRY INVARIANT (the document children had
        /// one since v2.3.2; the bar itself did not): the bar must sit
        /// at (0, recorded BarY) inside its frame, at the frame's
        /// current client width and its current intended height, and
        /// must be window-visible whenever its frame is. Runs on every
        /// MaintainDock; the check is one GetWindowRect on the bar
        /// plus one on the frame's client origin. A deviation &gt;
        /// 2 px (or invisibility under a visible frame) restores the
        /// rect via PositionEmbedded and is counted/logged like the
        /// dock invariant (at 1 and every 25). Legitimate changes
        /// never fight it: when the dock's BarY moved with the host's
        /// top-docked area, or the bar's own height changed (tab
        /// wrap/multi-line, style change), the recorded expectation
        /// no longer matches the CURRENT intended values and the
        /// check stands down — PositionEmbedded re-records the new
        /// expectation in the same pass.
        /// </summary>
        private void VerifyBarGeometry()
        {
            if (_mode != DockMode.Embedded) return;
            if (_expectedBarY < 0) return; // never positioned yet
            if (_expectedBarY != _dock.BarY || _expectedBarHeight != BarHeight) return;
            try
            {
                var origin = new POINT { X = 0, Y = 0 };
                if (!ClientToScreen(_frame, ref origin)) return;
                RECT wr;
                if (!GetWindowRect(Handle, out wr)) return;

                int x = wr.Left - origin.X;
                int y = wr.Top - origin.Y;
                int w = wr.Right - wr.Left;
                int h = wr.Bottom - wr.Top;
                int expectedWidth = _dock.HostClientWidth;

                bool deviated =
                    Math.Abs(x) > 2
                    || Math.Abs(y - _expectedBarY) > 2
                    || Math.Abs(h - _expectedBarHeight) > 2
                    || (expectedWidth > 0 && Math.Abs(w - expectedWidth) > 2);

                // Invisible while the frame is visible (and this bar
                // is not user-suspended — a suspended bar is disposed,
                // never merely hidden, so a live embedded bar under a
                // visible frame must be visible).
                if (!deviated && IsWindowVisible(_frame) && !IsWindowVisible(Handle))
                {
                    deviated = true;
                }
                if (!deviated) return;

                // v2.5.8 WAR-BREAKER: if the host keeps moving the bar
                // (live log 2 Dec: 50 restorations in ~75 s after a
                // Backstage visit, the tab strip visibly jumping the
                // whole time), snapping the rect back forever IS the
                // flicker. After 10 restorations inside 10 s, stop
                // snapping and let MaintainDock do ONE full re-embed
                // from the host's current layout instead.
                int geoNow = Environment.TickCount;
                if (_geoWarWindowStart == 0 || unchecked(geoNow - _geoWarWindowStart) > 10000)
                {
                    _geoWarWindowStart = geoNow;
                    _geoWarCount = 0;
                }
                _geoWarCount++;
                if (_geoWarCount > 10)
                {
                    if (!_reembedRequested)
                    {
                        _reembedRequested = true;
                        RibbonLog.Write("Bar geometry: correction war detected (" + _geoWarCount
                            + " restores in 10s) — requesting full re-embed, frame 0x" + _frame.ToString("X"));
                    }
                    return;
                }

                PositionEmbedded(); // restores position/size/visibility + re-records

                _barGeometryCorrections++;
                if (_barGeometryCorrections == 1 || (_barGeometryCorrections % 25) == 0)
                {
                    RibbonLog.Write("Bar geometry: restored bar rect after host re-layout (corrections="
                        + _barGeometryCorrections + "), frame 0x" + _frame.ToString("X"));
                }
            }
            catch (Exception) { /* Next pulse retries. */ }
        }

        // ---------------- Floating fallback ----------------

        private void DockFloating()
        {
            if (_frame == IntPtr.Zero || !IsWindow(_frame)) { Hide(); return; }

            if (!IsWindowVisible(_frame) || IsIconic(_frame))
            {
                // Do not hide just because this frame was minimized
                // when another window of the same host process is now
                // in the foreground.
                if (ForegroundBelongsToSameProcess(_frame)) return;
                Hide();
                return;
            }

            RECT rect;
            if (!GetWindowRect(_frame, out rect))
            {
                if (ForegroundBelongsToSameProcess(_frame)) return;
                Hide();
                return;
            }

            int width = rect.Right - rect.Left;
            if (width <= 0) { Hide(); return; }

            int top = _settings.Position == TabBarPosition.Bottom
                ? rect.Bottom - BarHeight
                : rect.Top;

            if (!Visible) Show(); // ShowWithoutActivation: never steals focus
            TopMost = true;
            SetWindowPos(Handle, HWND_TOPMOST, rect.Left, top, width, BarHeight,
                SWP_NOACTIVATE | SWP_SHOWWINDOW);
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

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

        [DllImport("user32.dll")]
        private static extern bool ClientToScreen(IntPtr hWnd, ref POINT lpPoint);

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
        private static extern bool IsChild(IntPtr hWndParent, IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        // v2.5.5: formula-entry sampling for the shared EditGate. While the
        // user builds a formula, keyboard focus sits in the host UI thread's
        // formula input (EXCEL<), name box (EXCEL;) or in-cell editor
        // (EDTBX) — and it STAYS there during point mode, while the mouse
        // points into another workbook. Any of those classes = entry live.
        [StructLayout(LayoutKind.Sequential)]
        private struct GUITHREADINFO
        {
            public int cbSize;
            public int flags;
            public IntPtr hwndActive;
            public IntPtr hwndFocus;
            public IntPtr hwndCapture;
            public IntPtr hwndMenuOwner;
            public IntPtr hwndMoveSize;
            public IntPtr hwndCaret;
            public RECT rcCaret;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO lpgui);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        // v2.5.6: the coordinator calls this for EVERY frame on its guard
        // tick — during point mode the entry lives in the frame the user
        // has already switched away from, so active-frame-only sampling
        // (v2.5.5) released the gate mid-entry and never logged at all.
        public void SampleEditGateOnly()
        {
            if (_frame == IntPtr.Zero || !IsWindow(_frame)) return;
            SampleEditState();
        }

        private string _lastSampleSig;
        private int _sampleCount;

        // Three signals, any one means a formula entry is live:
        //  1) keyboard focus in the formula input (EXCEL<), the name box
        //     (EXCEL;) or the in-cell editor (EDTBX)
        //  2) a caret window exists in the host UI thread (text editing)
        //  3) an in-cell edit control (EDTBX) exists under this frame —
        //     this one persists for the WHOLE entry, even after the user
        //     switches to another workbook to point and focus has moved on.
        // The signature is logged whenever it changes, so the log shows
        // exactly what the host looks like during an entry.
        private void SampleEditState()
        {
            try
            {
                string focusCls = "";
                bool caret = false;
                uint pid;
                uint tid = GetWindowThreadProcessId(_frame, out pid);
                if (tid != 0)
                {
                    GUITHREADINFO gui = new GUITHREADINFO();
                    gui.cbSize = Marshal.SizeOf(typeof(GUITHREADINFO));
                    if (GetGUIThreadInfo(tid, ref gui))
                    {
                        caret = gui.hwndCaret != IntPtr.Zero;
                        if (gui.hwndFocus != IntPtr.Zero)
                        {
                            var sb = new StringBuilder(32);
                            if (GetClassName(gui.hwndFocus, sb, sb.Capacity) > 0) focusCls = sb.ToString();
                        }
                    }
                }
                bool focusEdit = focusCls == "EXCEL<" || focusCls == "EXCEL;" || focusCls == "EDTBX";
                bool edtb = false;
                if ((++_sampleCount % 5) == 0 || focusEdit || caret) edtb = FrameHasEditControl();
                bool editing = focusEdit || caret || edtb;
                string sig = "focus=" + focusCls + " caret=" + (caret ? "1" : "0") + " edtb=" + (edtb ? "1" : "0");
                if (sig != _lastSampleSig)
                {
                    _lastSampleSig = sig;
                    RibbonLog.Write("Edit-guard sample: frame 0x" + _frame.ToString("X") + " " + sig + (editing ? " (EDITING)" : ""));
                }
                EditGate.NoteSample(editing);
            }
            catch (Exception) { }
        }

        private bool FrameHasEditControl()
        {
            bool found = false;
            try
            {
                EnumChildWindows(_frame, delegate (IntPtr child, IntPtr lParam)
                {
                    var sb = new StringBuilder(16);
                    if (GetClassName(child, sb, sb.Capacity) > 0 && sb.ToString() == "EDTBX") { found = true; return false; }
                    return true;
                }, IntPtr.Zero);
            }
            catch (Exception) { }
            return found;
        }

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

        private static void SetStyle(IntPtr hWnd, long style)
        {
            if (IntPtr.Size == 8) SetWindowLongPtr64(hWnd, GWL_STYLE, new IntPtr(style));
            else SetWindowLong32(hWnd, GWL_STYLE, (int)style);
        }
    }

    /// <summary>
    /// Tab search popup: filter box + list of the open documents.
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
