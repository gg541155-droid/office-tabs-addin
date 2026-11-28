// TabBarForm.cs
// Original clean-room code for the "Office Tabs" add-in.
//
// A borderless WinForms strip that behaves like a browser tab bar:
//   * one tab per open document of the host application
//   * click a tab        -> activate that document
//   * "x" on a tab       -> close that document
//   * middle-click a tab -> close that document
//   * "+" button, or double-click empty bar space -> new document
//   * right-click a tab  -> Close / Close Others / Close All / Save / Save All
//   * right-click empty space -> New / Save All / Close All /
//                                Tab bar at Top / Tab bar at Bottom / Hide tab bar
//
// The form is NOT parented into the Office window. Connect.cs polls the
// host window rectangle and calls DockToHost() so the strip follows the
// host. Truly re-parenting Office document windows into one frame
// (SetParent / WS_CHILD) is intentionally deferred: see STUDY.md.

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public sealed class TabBarForm : Form
    {
        private const int BarHeight = 30;
        private const int TabMaxWidth = 220;
        private const int TabMinWidth = 90;

        private readonly HostAdapter _adapter;
        private readonly TabSettings _settings;
        private readonly FlowLayoutPanel _panel;
        private readonly Button _newButton;
        private readonly Dictionary<string, Button> _tabButtons;
        private string _signature; // cheap change detection for the document list

        public TabBarForm(HostAdapter adapter, TabSettings settings)
        {
            if (adapter == null) throw new ArgumentNullException("adapter");
            _adapter = adapter;
            _settings = settings ?? new TabSettings();
            _tabButtons = new Dictionary<string, Button>(StringComparer.OrdinalIgnoreCase);
            _signature = string.Empty;

            // Borderless strip, never in the taskbar, never stealing activation
            // more than necessary.
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Height = BarHeight;
            Width = 600;
            BackColor = Color.FromArgb(240, 240, 240);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);

            _panel = new FlowLayoutPanel();
            _panel.Dock = DockStyle.Fill;
            _panel.FlowDirection = FlowDirection.LeftToRight;
            _panel.WrapContents = false;
            _panel.AutoScroll = true;
            _panel.BackColor = BackColor;
            _panel.Padding = new Padding(2, 2, 2, 0);
            _panel.DoubleClick += OnBarDoubleClick;
            Controls.Add(_panel);

            _newButton = new Button();
            _newButton.Text = "+";
            _newButton.Width = 30;
            _newButton.Height = 24;
            _newButton.Margin = new Padding(2, 1, 0, 0);
            _newButton.FlatStyle = FlatStyle.Flat;
            _newButton.Click += delegate { _adapter.CreateNew(); };
            _newButton.DoubleClick += delegate { _adapter.CreateNew(); };

            DoubleClick += OnBarDoubleClick;
        }

        private ToolTip _toolTip;

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            _toolTip = new ToolTip();
            _toolTip.SetToolTip(_newButton, "New document");
            RefreshTabs(true);
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (_toolTip != null)
            {
                _toolTip.Dispose();
                _toolTip = null;
            }
            base.OnFormClosed(e);
        }

        /// <summary>Rebuilds the tabs when the host's document list changed.</summary>
        public void RefreshTabs(bool force)
        {
            List<DocItem> docs = _adapter.GetDocuments();

            var parts = new List<string>();
            foreach (DocItem d in docs)
            {
                parts.Add(d.Key + "|" + (d.IsActive ? "1" : "0"));
            }
            string signature = string.Join(";", parts.ToArray());
            if (!force && string.Equals(signature, _signature, StringComparison.Ordinal))
            {
                return;
            }
            _signature = signature;

            _panel.SuspendLayout();
            try
            {
                // Dispose the old tab holders (but never the shared "+" button).
                var oldControls = new List<Control>();
                foreach (Control c in _panel.Controls) oldControls.Add(c);
                _panel.Controls.Clear();
                foreach (Control c in oldControls)
                {
                    if (!ReferenceEquals(c, _newButton)) c.Dispose();
                }
                _tabButtons.Clear();

                foreach (DocItem doc in docs)
                {
                    _panel.Controls.Add(BuildTab(doc));
                }
                _panel.Controls.Add(_newButton);
            }
            finally
            {
                _panel.ResumeLayout();
            }
        }

        private Control BuildTab(DocItem doc)
        {
            var holder = new Panel();
            holder.Width = Math.Max(TabMinWidth, Math.Min(TabMaxWidth, 40 + doc.Title.Length * 7));
            holder.Height = 26;
            holder.Margin = new Padding(1, 0, 1, 0);
            holder.BackColor = doc.IsActive ? Color.White : Color.FromArgb(218, 218, 218);

            var title = new Button();
            title.Dock = DockStyle.Fill;
            title.FlatStyle = FlatStyle.Flat;
            title.FlatAppearance.BorderSize = 0;
            title.BackColor = holder.BackColor;
            title.TextAlign = ContentAlignment.MiddleLeft;
            title.Text = doc.Title;
            title.Tag = doc;
            title.MouseDown += OnTabMouseDown;
            title.Click += delegate { _adapter.Activate(doc); };
            title.ContextMenuStrip = BuildTabMenu(doc);
            if (_toolTip != null) _toolTip.SetToolTip(title, doc.Key);

            var close = new Button();
            close.Dock = DockStyle.Right;
            close.Width = 20;
            close.FlatStyle = FlatStyle.Flat;
            close.FlatAppearance.BorderSize = 0;
            close.BackColor = holder.BackColor;
            close.Text = "x";
            close.Font = new Font(Font.FontFamily, 8f);
            close.Tag = doc;
            close.Click += delegate { _adapter.Close(doc); };

            // WinForms docks the last-added control first, so adding the
            // title first and the close button second docks close to the
            // right and lets the title fill what remains.
            holder.Controls.Add(title);
            holder.Controls.Add(close);
            _tabButtons[doc.Key] = title;
            return holder;
        }

        private void OnTabMouseDown(object sender, MouseEventArgs e)
        {
            var button = sender as Button;
            if (button == null) return;
            var doc = button.Tag as DocItem;
            if (doc == null) return;

            if (e.Button == MouseButtons.Middle)
            {
                _adapter.Close(doc);
            }
        }

        private void OnBarDoubleClick(object sender, EventArgs e)
        {
            _adapter.CreateNew();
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
            closeAllItem.Click += delegate { CloseAll(); };
            menu.Items.Add(closeAllItem);

            menu.Items.Add(new ToolStripSeparator());

            var saveItem = new ToolStripMenuItem("Save");
            saveItem.Click += delegate { _adapter.Save(doc); };
            menu.Items.Add(saveItem);

            var saveAllItem = new ToolStripMenuItem("Save All");
            saveAllItem.Click += delegate { _adapter.SaveAll(); };
            menu.Items.Add(saveAllItem);

            return menu;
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
            // Snapshot first: closing changes the collection while we iterate.
            List<DocItem> docs = _adapter.GetDocuments();
            foreach (DocItem doc in docs)
            {
                _adapter.Close(doc);
            }
        }

        /// <summary>Cycles activation to the next (or previous) document. Used by Ctrl+Tab handling.</summary>
        public void Cycle(bool forward)
        {
            List<DocItem> docs = _adapter.GetDocuments();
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
        // Docking: follow the host's main window rectangle.
        // ------------------------------------------------------------------

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        /// <summary>
        /// Positions the strip along the top (or bottom) edge of the host
        /// window. Called from a polling timer in Connect.cs (150 ms), which
        /// is simple and robust compared to subclassing the host window.
        /// </summary>
        public void DockToHost(IntPtr hostHandle)
        {
            if (hostHandle == IntPtr.Zero) { Hide(); return; }
            if (!IsWindowVisible(hostHandle) || IsIconic(hostHandle)) { Hide(); return; }

            RECT rect;
            if (!GetWindowRect(hostHandle, out rect)) { Hide(); return; }

            int width = rect.Right - rect.Left;
            if (width <= 0) { Hide(); return; }

            int top = _settings.Position == TabBarPosition.Bottom
                ? rect.Bottom - BarHeight
                : rect.Top;

            if (!Visible) Show();
            if (Left != rect.Left || Top != top || Width != width)
            {
                SetBounds(rect.Left, top, width, BarHeight);
            }
            TopMost = true; // stay above the host; we only exist while it does
        }
    }
}
