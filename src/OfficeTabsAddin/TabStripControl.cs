// TabStripControl.cs
// Original clean-room code for the "Office Tabs" add-in (v2).
//
// Owner-drawn browser-style tab strip:
//   * slanted-edge tabs (trapezoid with softened top corners), drawn with
//     System.Drawing only — as close to the browser / Office Tab look as
//     WinForms owner-draw reasonably allows
//   * each tab: a stable color accent (bottom strip + dot, hashed from the
//     file name from a fixed palette), the file name, and a close "x"
//   * the ACTIVE tab gets a stronger tint of its accent color, inactive
//     tabs a much lighter tint
//   * a "+" new-tab hit area right after the last tab
//   * optional group label segments: the first tab of a named group is
//     preceded by a small colored label chip with the group name
//   * drag-and-drop reordering inside the strip (plain mouse events:
//     press a tab, drag horizontally, drop — the tab order changes)
//
// The control knows nothing about COM: TabBarForm feeds it TabVisual
// items and reacts to the events below.

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    /// <summary>One tab as the strip draws it.</summary>
    public sealed class TabVisual
    {
        public DocItem Doc { get; set; }
        public Color Accent { get; set; }
        public string Group { get; set; }        // "" when ungrouped
        public string GroupLabel { get; set; }   // non-null only on the first tab of a group segment
    }

    public sealed class TabStripControl : Control
    {
        public const int StripHeight = 30;

        private const int TabMinWidth = 84;
        private int _maxTabWidth = 250;

        /// <summary>Maximum tab width in px (settings; default 250 like the reference product).</summary>
        public int MaxTabWidth
        {
            get { return _maxTabWidth; }
            set { _maxTabWidth = Math.Max(TabMinWidth, value); BuildLayout(); Invalidate(); }
        }

        /// <summary>Classic style: compact single-line tabs. New style (false): taller, two-line titles allowed.</summary>
        public bool Classic { get; set; }

        /// <summary>Color-coded tabs on/off (settings). Off = one neutral accent for every tab.</summary>
        public bool ColorCoding { get; set; }

        private Color EffectiveAccent(TabVisual tab)
        {
            return ColorCoding ? tab.Accent : Color.FromArgb(95, 120, 150);
        }

        /// <summary>Wrap titles to two lines in New style (settings / ribbon toggle).</summary>
        public bool WrapText { get; set; }

        /// <summary>Optional override colour for the ACTIVE tab (Color.Empty = use the tab's own accent).</summary>
        public Color SelectedTabColor { get; set; }

        /// <summary>
        /// Title as drawn, with the modified indicator: New style shows
        /// "• " before the name, Classic style shows "*" after it
        /// (matching the reference product's two looks).
        /// </summary>
        private string DisplayTitle(TabVisual tab)
        {
            string title = tab.Doc != null ? tab.Doc.Title : string.Empty;
            bool modified = tab.Doc != null && tab.Doc.IsModified;
            if (!modified) return title;
            return Classic ? title + "*" : "• " + title;
        }
        private const int Slant = 11;      // horizontal slant of the tab edges
        private const int CloseSize = 16;  // close "x" hit box
        private const int PlusWidth = 30;

        private List<TabVisual> _tabs = new List<TabVisual>();

        // Layout results, rebuilt on every SetTabs / resize.
        private sealed class HitRegion
        {
            public Rectangle Bounds;
            public int TabIndex;      // -1 for the "+" area
            public bool IsClose;
            public bool IsPlus;
        }

        private readonly List<HitRegion> _regions = new List<HitRegion>();
        private readonly List<Rectangle> _tabRects = new List<Rectangle>();

        // Drag-reorder state.
        private int _dragIndex = -1;
        private int _dragStartX;
        private int _dragCurrentX;
        private bool _dragging;

        public event Action<DocItem> TabActivated;
        public event Action<DocItem> TabCloseRequested;
        public event Action NewRequested;
        public event Action<DocItem, Point> TabContextMenuRequested;
        public event Action EmptyContextMenuRequested;
        public event Action<int, int> TabReordered;

        public TabStripControl()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Height = StripHeight;
            ColorCoding = true;
            WrapText = true;
            SelectedTabColor = Color.Empty;
            BackColor = Color.FromArgb(231, 231, 231);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
        }

        /// <summary>Stable accent color for a document title (fixed palette, FNV-1a hash).</summary>
        public static Color AccentFor(string title)
        {
            Color[] palette =
            {
                Color.FromArgb(31, 119, 180),   // blue
                Color.FromArgb(44, 160, 44),    // green
                Color.FromArgb(255, 127, 14),   // orange
                Color.FromArgb(148, 103, 189),  // purple
                Color.FromArgb(23, 160, 160),   // teal
                Color.FromArgb(214, 39, 40),    // red
                Color.FromArgb(188, 120, 60),   // brown
                Color.FromArgb(227, 119, 194),  // pink
                Color.FromArgb(90, 130, 200),   // steel blue
                Color.FromArgb(120, 170, 60)    // lime green
            };
            string s = title ?? string.Empty;
            uint hash = 2166136261u;
            foreach (char c in s)
            {
                hash ^= c;
                hash *= 16777619u;
            }
            return palette[(int)(hash % (uint)palette.Length)];
        }

        /// <summary>Blends a color towards white. amount 0 = color itself, 1 = white.</summary>
        private static Color Tint(Color color, double whiteAmount)
        {
            int r = (int)(color.R + (255 - color.R) * whiteAmount);
            int g = (int)(color.G + (255 - color.G) * whiteAmount);
            int b = (int)(color.B + (255 - color.B) * whiteAmount);
            return Color.FromArgb(r, g, b);
        }

        public void SetTabs(List<TabVisual> tabs)
        {
            _tabs = tabs ?? new List<TabVisual>();
            BuildLayout();
            Invalidate();
        }

        // ------------------------------------------------------------------
        // Layout
        // ------------------------------------------------------------------

        private void BuildLayout()
        {
            _regions.Clear();
            _tabRects.Clear();

            int x = 4;
            int top = Classic ? 2 : 3;
            int height = Height - top;

            for (int i = 0; i < _tabs.Count; i++)
            {
                TabVisual tab = _tabs[i];

                if (!string.IsNullOrEmpty(tab.GroupLabel))
                {
                    int labelWidth = Math.Max(34, TextRenderer.MeasureText(tab.GroupLabel, Font).Width + 14);
                    _regions.Add(new HitRegion
                    {
                        Bounds = new Rectangle(x, top + 4, labelWidth, height - 8),
                        TabIndex = i,
                        IsClose = false,
                        IsPlus = false
                    });
                    x += labelWidth + 2;
                }

                int width = TabWidth(DisplayTitle(tab));
                var rect = new Rectangle(x, top, width, height);
                _tabRects.Add(rect);
                _regions.Add(new HitRegion { Bounds = rect, TabIndex = i, IsClose = false, IsPlus = false });
                _regions.Add(new HitRegion { Bounds = CloseRect(rect), TabIndex = i, IsClose = true, IsPlus = false });
                x += width - 6; // tabs overlap slightly, browser-style
            }

            _regions.Add(new HitRegion
            {
                Bounds = new Rectangle(x + 2, top, PlusWidth, height),
                TabIndex = -1,
                IsClose = false,
                IsPlus = true
            });
        }

        private int TabWidth(string title)
        {
            int textWidth = TextRenderer.MeasureText(title ?? string.Empty, Font).Width;
            int width = textWidth + 52; // dot + padding + close box
            return Math.Max(TabMinWidth, Math.Min(_maxTabWidth, width));
        }

        private static Rectangle CloseRect(Rectangle tabRect)
        {
            return new Rectangle(tabRect.Right - CloseSize - 8, tabRect.Top + (tabRect.Height - CloseSize) / 2, CloseSize, CloseSize);
        }

        // ------------------------------------------------------------------
        // Painting
        // ------------------------------------------------------------------

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(BackColor);

            // Baseline under the tabs.
            using (var pen = new Pen(Color.FromArgb(176, 176, 176)))
            {
                g.DrawLine(pen, 0, Height - 1, Width, Height - 1);
            }

            // Group label chips first (they sit behind the tab row baseline).
            foreach (HitRegion region in _regions)
            {
                if (region.IsPlus || region.IsClose) continue;
                if (region.TabIndex < 0 || region.TabIndex >= _tabs.Count) continue;
                TabVisual tab = _tabs[region.TabIndex];
                bool isTabRect = _tabRects.Count > region.TabIndex && region.Bounds == _tabRects[region.TabIndex];
                if (!isTabRect && !string.IsNullOrEmpty(tab.GroupLabel))
                {
                    DrawGroupLabel(g, region.Bounds, tab);
                }
            }

            // Inactive tabs first, active tab last (on top).
            for (int pass = 0; pass < 2; pass++)
            {
                for (int i = 0; i < _tabs.Count; i++)
                {
                    bool active = _tabs[i].Doc != null && _tabs[i].Doc.IsActive;
                    if (pass == 0 && active) continue;
                    if (pass == 1 && !active) continue;
                    DrawTab(g, i);
                }
            }

            DrawPlus(g);
        }

        private void DrawGroupLabel(Graphics g, Rectangle rect, TabVisual tab)
        {
            using (var path = RoundedRect(rect, 4))
            using (var brush = new SolidBrush(Tint(EffectiveAccent(tab), 0.25)))
            {
                g.FillPath(brush, path);
            }
            TextRenderer.DrawText(g, tab.GroupLabel, Font, rect, Color.White,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }

        private void DrawTab(Graphics g, int index)
        {
            TabVisual tab = _tabs[index];
            Rectangle rect = _tabRects[index];
            if (_dragging && index == _dragIndex)
            {
                int shift = _dragCurrentX - _dragStartX;
                rect = new Rectangle(rect.Left + shift, rect.Top, rect.Width, rect.Height);
            }

            bool active = tab.Doc != null && tab.Doc.IsActive;
            Color accent = (active && SelectedTabColor != Color.Empty) ? SelectedTabColor : EffectiveAccent(tab);
            Color fill = active ? Tint(accent, 0.45) : Tint(EffectiveAccent(tab), 0.86);
            if (active) fill = Color.FromArgb(Math.Min(255, fill.R + 10), fill.G, fill.B);

            using (GraphicsPath path = TabPath(rect, active))
            using (var brush = new SolidBrush(fill))
            using (var pen = new Pen(active ? Color.FromArgb(120, 120, 120) : Color.FromArgb(178, 178, 178)))
            {
                g.FillPath(brush, path);
                g.DrawPath(pen, path);
            }

            // Accent strip along the bottom of the tab + dot before the title.
            Rectangle strip = new Rectangle(rect.Left + Slant / 2, rect.Bottom - 3, rect.Width - Slant, 3);
            using (var brush = new SolidBrush(accent))
            {
                g.FillRectangle(brush, strip);
                g.FillEllipse(brush, rect.Left + Slant + 2, rect.Top + (rect.Height - 8) / 2, 8, 8);
            }

            // Title.
            Rectangle textRect = new Rectangle(rect.Left + Slant + 14, rect.Top, rect.Width - Slant - CloseSize - 22, rect.Height - 3);
            TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix;
            flags |= (Classic || !WrapText) ? TextFormatFlags.EndEllipsis : TextFormatFlags.WordBreak;
            TextRenderer.DrawText(g, DisplayTitle(tab), Font, textRect,
                Color.FromArgb(30, 30, 30), flags);

            // Close "x".
            Rectangle close = CloseRect(rect);
            using (var pen = new Pen(Color.FromArgb(90, 90, 90), 1.4f))
            {
                int pad = 4;
                g.DrawLine(pen, close.Left + pad, close.Top + pad, close.Right - pad, close.Bottom - pad);
                g.DrawLine(pen, close.Right - pad, close.Top + pad, close.Left + pad, close.Bottom - pad);
            }
        }

        private void DrawPlus(Graphics g)
        {
            foreach (HitRegion region in _regions)
            {
                if (!region.IsPlus) continue;
                Rectangle r = region.Bounds;
                using (var pen = new Pen(Color.FromArgb(80, 80, 80), 1.8f))
                {
                    int cx = r.Left + r.Width / 2;
                    int cy = r.Top + r.Height / 2;
                    g.DrawLine(pen, cx - 6, cy, cx + 6, cy);
                    g.DrawLine(pen, cx, cy - 6, cx, cy + 6);
                }
            }
        }

        private static GraphicsPath TabPath(Rectangle rect, bool active)
        {
            int top = active ? rect.Top : rect.Top + 2;
            var path = new GraphicsPath();
            // Slanted trapezoid with slightly rounded top corners.
            path.AddLine(rect.Left, rect.Bottom, rect.Left + Slant, top + 3);
            path.AddArc(rect.Left + Slant, top, 8, 6, 180, 90);
            path.AddLine(rect.Left + Slant + 4, top, rect.Right - Slant - 4, top);
            path.AddArc(rect.Right - Slant - 8, top, 8, 6, 270, 90);
            path.AddLine(rect.Right, rect.Bottom, rect.Left, rect.Bottom);
            path.CloseFigure();
            return path;
        }

        private static GraphicsPath RoundedRect(Rectangle rect, int radius)
        {
            var path = new GraphicsPath();
            int d = radius * 2;
            path.AddArc(rect.Left, rect.Top, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Top, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.Left, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        // ------------------------------------------------------------------
        // Mouse: activate / close / new / context menus / drag-reorder
        // ------------------------------------------------------------------

        private HitRegion HitTest(Point point, bool closeOnly)
        {
            // Close regions take priority; scan in reverse so the active
            // (topmost drawn) tab wins overlaps.
            for (int i = _regions.Count - 1; i >= 0; i--)
            {
                HitRegion r = _regions[i];
                if (closeOnly && !r.IsClose) continue;
                if (!closeOnly && r.IsClose) continue;
                if (r.Bounds.Contains(point)) return r;
            }
            return null;
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Middle)
            {
                HitRegion hit = HitTest(e.Location, false);
                if (hit != null && !hit.IsPlus && hit.TabIndex >= 0 && TabCloseRequested != null)
                {
                    TabCloseRequested(_tabs[hit.TabIndex].Doc);
                }
                return;
            }
            if (e.Button == MouseButtons.Right)
            {
                HitRegion hit = HitTest(e.Location, false);
                if (hit != null && !hit.IsPlus && hit.TabIndex >= 0)
                {
                    if (TabContextMenuRequested != null) TabContextMenuRequested(_tabs[hit.TabIndex].Doc, e.Location);
                }
                else if (EmptyContextMenuRequested != null)
                {
                    EmptyContextMenuRequested();
                }
                return;
            }
            if (e.Button == MouseButtons.Left)
            {
                HitRegion close = HitTest(e.Location, true);
                if (close != null && close.TabIndex >= 0)
                {
                    if (TabCloseRequested != null) TabCloseRequested(_tabs[close.TabIndex].Doc);
                    return;
                }
                HitRegion hit = HitTest(e.Location, false);
                if (hit != null && hit.IsPlus)
                {
                    if (NewRequested != null) NewRequested();
                    return;
                }
                if (hit != null && hit.TabIndex >= 0)
                {
                    _dragIndex = hit.TabIndex;
                    _dragStartX = e.X;
                    _dragCurrentX = e.X;
                    _dragging = false;
                }
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragIndex >= 0 && e.Button == MouseButtons.Left)
            {
                _dragCurrentX = e.X;
                if (Math.Abs(e.X - _dragStartX) > 6) _dragging = true;
                if (_dragging) Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button != MouseButtons.Left || _dragIndex < 0) return;

            int from = _dragIndex;
            _dragIndex = -1;

            if (_dragging)
            {
                _dragging = false;
                // Target index = tab whose rect now contains the pointer
                // (or the nearest by center distance).
                int to = from;
                for (int i = 0; i < _tabRects.Count; i++)
                {
                    if (e.X >= _tabRects[i].Left && e.X <= _tabRects[i].Right) { to = i; break; }
                    if (e.X > _tabRects[i].Right) to = i;
                }
                Invalidate();
                if (to != from && TabReordered != null) TabReordered(from, to);
            }
            else
            {
                HitRegion hit = HitTest(e.Location, false);
                if (hit != null && hit.TabIndex == from && TabActivated != null)
                {
                    TabActivated(_tabs[from].Doc);
                }
            }
        }

        protected override void OnDoubleClick(EventArgs e)
        {
            base.OnDoubleClick(e);
            // Double-click on empty strip space creates a new document.
            Point point = PointToClient(MousePosition);
            HitRegion hit = HitTest(point, false);
            if (hit == null && NewRequested != null) NewRequested();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            BuildLayout();
        }
    }
}
