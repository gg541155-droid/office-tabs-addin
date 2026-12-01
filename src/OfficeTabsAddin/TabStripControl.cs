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

        // v2.2 additions.
        public bool Locked { get; set; }         // locked tabs show a padlock and cannot be closed
        public int ColorOverrideArgb { get; set; } // per-tab colour override; 0 = automatic accent

        // v2.3 additions.
        public bool Pinned { get; set; }         // pinned tabs render compact (icon + x) at the bar start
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

        // ---------------- v2.2 layout / behaviour options ----------------

        /// <summary>Overflow behaviour: Compression (shrink tabs to fit one row) or MultiLine (wrap to more rows).</summary>
        public TabLayoutMode LayoutMode { get; set; }

        /// <summary>Display cap for tab titles, in characters (0 = no cap).</summary>
        public int MaxTabWidthChars { get; set; }

        /// <summary>Fixed tab width in px; 0 = natural width.</summary>
        public int FixedTabWidth { get; set; }

        /// <summary>Draw the active tab's title in bold.</summary>
        public bool BoldActive { get; set; }

        /// <summary>Draw the accent dot ("icon") before the title.</summary>
        public bool ShowIcon { get; set; }

        /// <summary>Middle-click on a tab closes it.</summary>
        public bool MiddleClickEnabled { get; set; }

        /// <summary>Tabs can be drag-reordered.</summary>
        public bool DragEnabled { get; set; }

        /// <summary>Base colour for inactive tabs when the user customizes tab colours (Empty = per-tab accents).</summary>
        public Color NormalTabColor { get; set; }

        private TabShape _shape = TabShape.Rounded;

        /// <summary>Tab shape variant (v2.2): Edge / Chrome / RightAngle / LeftRounded / RightRounded.</summary>
        public TabShape Shape
        {
            get { return _shape; }
            set { _shape = value; Invalidate(); }
        }

        /// <summary>The host application's accent colour (Excel green / Word blue / PowerPoint orange). Drives the outline and menu glyph of the Imitate-Edge look.</summary>
        public Color HostAccent { get; set; }

        /// <summary>
        /// v2.4 "Imitate Edge" look, measured from the reference
        /// screenshots: #F0F0F0 bar, #E6E6E6 active tab with a 1 px
        /// accent-tinted outline, 6 px rounded top corners and concave
        /// 6 px flares into the baseline, bold #303030 title centred
        /// in the tab, thin grey close x, white outlined "+" button.
        /// New style + Rounded shape (the default).
        /// </summary>
        private bool Imitate { get { return !Classic && _shape == TabShape.Rounded; } }

        private static readonly Color BarGrey = Color.FromArgb(240, 240, 240);
        private static readonly Color ActiveFill = Color.FromArgb(230, 230, 230);

        private Color OutlineColor
        {
            get
            {
                // The reference outline (152,195,171) is the Excel green
                // at 39 % over the bar grey; the same blend per host.
                Color a = HostAccent.IsEmpty ? Color.FromArgb(16, 124, 65) : HostAccent;
                return Color.FromArgb(
                    (int)(240 + (a.R - 240) * 0.39),
                    (int)(240 + (a.G - 240) * 0.39),
                    (int)(240 + (a.B - 240) * 0.39));
            }
        }

        /// <summary>Total height the strip needs with the current tabs (grows in MultiLine mode).</summary>
        public int NeededHeight { get; private set; }

        /// <summary>Raised when NeededHeight changes so the form can resize (embedded shift follows).</summary>
        public event Action HeightChangedNeeded;

        private Color EffectiveAccent(TabVisual tab)
        {
            if (tab.ColorOverrideArgb != 0) return Color.FromArgb(tab.ColorOverrideArgb);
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
            if (MaxTabWidthChars > 0 && title.Length > MaxTabWidthChars)
            {
                title = title.Substring(0, MaxTabWidthChars) + "…";
            }
            bool modified = tab.Doc != null && tab.Doc.IsModified;
            if (!modified) return title;
            return Classic ? title + "*" : "• " + title;
        }
        private const int Slant = 11;      // horizontal slant of the tab edges
        private const int CloseSize = 16;  // close "x" hit box
        private const int PlusWidth = 30;

        /// <summary>
        /// Horizontal advance correction between neighbouring tabs:
        /// classic shapes overlap by 6 px (browser-style); the Rounded
        /// shape (v2.3 default) instead leaves a 3 px GAP between tabs,
        /// like the reference product's New-style bar.
        /// </summary>
        private int Overlap
        {
            get { return _shape == TabShape.Rounded ? (Imitate ? -6 : -3) : 6; }
        }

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

        // v2.3 switch animation: when the ACTIVE document changes, a
        // highlight slides from the old tab's rect to the new one's over
        // ~160 ms (ease-out cubic), driven by a WinForms timer owned by
        // this control — no threads, and StopAnimation()/Dispose end it
        // cleanly when the bar detaches or closes.
        private Timer _animTimer;
        private DateTime _animStartUtc;
        private Rectangle _animFrom;
        private Rectangle _animTo;
        private bool _animating;
        private string _lastActiveKey;
        private string _lastKeysSignature = string.Empty;
        private const int AnimDurationMs = 160;

        // v2.3 lighter painting: constant pens created once and disposed
        // with the control instead of being allocated on every Paint.
        private readonly Pen _penBaseline = new Pen(Color.FromArgb(176, 176, 176));
        private readonly Pen _penBorderActive = new Pen(Color.FromArgb(120, 120, 120));
        private readonly Pen _penBorderInactive = new Pen(Color.FromArgb(178, 178, 178));
        private readonly Pen _penClose = new Pen(Color.FromArgb(90, 90, 90), 1.4f);
        private readonly Pen _penPlus = new Pen(Color.FromArgb(80, 80, 80), 1.8f);
        private readonly Pen _penLock = new Pen(Color.FromArgb(90, 90, 90), 1.3f);
        private readonly SolidBrush _brushLock = new SolidBrush(Color.FromArgb(90, 90, 90));

        /// <summary>Stops the switch animation immediately (bar detach / hide / close).</summary>
        public void StopAnimation()
        {
            _animating = false;
            if (_animTimer != null)
            {
                _animTimer.Stop();
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                StopAnimation();
                if (_animTimer != null) { _animTimer.Dispose(); _animTimer = null; }
                _penBaseline.Dispose();
                _penBorderActive.Dispose();
                _penBorderInactive.Dispose();
                _penClose.Dispose();
                _penPlus.Dispose();
                _penLock.Dispose();
                _brushLock.Dispose();
                if (_boldFont != null) { _boldFont.Dispose(); _boldFont = null; }
            }
            base.Dispose(disposing);
        }

        public event Action<DocItem> TabActivated;
        public event Action<DocItem> TabCloseRequested;
        public event Action<DocItem> TabDoubleClicked;
        public event Action EmptyDoubleClicked;
        public event Action NewRequested;
        public event Action<DocItem, Point> TabContextMenuRequested;
        public event Action EmptyContextMenuRequested;
        public event Action<int, int> TabReordered;

        public TabStripControl()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            DoubleBuffered = true; // v2.3 lighter painting (same styles, stated explicitly)
            Height = StripHeight;
            ColorCoding = false; // v2.3: opt-in; TabBarForm applies the saved setting right after
            WrapText = true;
            SelectedTabColor = Color.Empty;
            LayoutMode = TabLayoutMode.Compression;
            MaxTabWidthChars = 85;
            FixedTabWidth = 0;
            BoldActive = true;
            ShowIcon = true;
            MiddleClickEnabled = true;
            DragEnabled = true;
            NormalTabColor = Color.Empty;
            NeededHeight = StripHeight;
            BackColor = Color.FromArgb(240, 240, 240);
            HostAccent = Color.FromArgb(16, 124, 65);
            Font = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
        }

        private Font _boldFont;

        private Font BoldVariant
        {
            get
            {
                if (_boldFont == null || _boldFont.FontFamily != Font.FontFamily || _boldFont.Size != Font.Size)
                {
                    if (_boldFont != null) _boldFont.Dispose();
                    _boldFont = new Font(Font, FontStyle.Bold);
                }
                return _boldFont;
            }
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
            // Capture the outgoing active tab (key + rect) BEFORE the
            // swap: the switch animation needs somewhere to slide FROM.
            string prevActiveKey = _lastActiveKey;
            Rectangle prevActiveRect = Rectangle.Empty;
            if (prevActiveKey != null)
            {
                for (int i = 0; i < _tabs.Count && i < _tabRects.Count; i++)
                {
                    if (_tabs[i].Doc != null && string.Equals(_tabs[i].Doc.Key, prevActiveKey, StringComparison.OrdinalIgnoreCase))
                    {
                        prevActiveRect = _tabRects[i];
                        break;
                    }
                }
            }

            _tabs = tabs ?? new List<TabVisual>();
            BuildLayout();

            // New active tab + the ordered-key signature (for partial
            // invalidation when ONLY the active tab changed).
            string newActiveKey = null;
            Rectangle newActiveRect = Rectangle.Empty;
            var keyParts = new List<string>();
            for (int i = 0; i < _tabs.Count; i++)
            {
                string key = _tabs[i].Doc != null ? _tabs[i].Doc.Key : string.Empty;
                keyParts.Add(key);
                if (_tabs[i].Doc != null && _tabs[i].Doc.IsActive && i < _tabRects.Count)
                {
                    newActiveKey = key;
                    newActiveRect = _tabRects[i];
                }
            }
            string keysSignature = string.Join(";", keyParts.ToArray());
            bool sameTabSet = string.Equals(keysSignature, _lastKeysSignature, StringComparison.Ordinal);
            _lastKeysSignature = keysSignature;
            _lastActiveKey = newActiveKey;

            bool activeChanged = prevActiveKey != null && newActiveKey != null
                && !string.Equals(prevActiveKey, newActiveKey, StringComparison.OrdinalIgnoreCase);

            if (activeChanged && !Imitate && !prevActiveRect.IsEmpty && !newActiveRect.IsEmpty && IsHandleCreated && Visible)
            {
                StartAnimation(prevActiveRect, newActiveRect);
            }

            if (sameTabSet && !_animating)
            {
                // v2.3 lighter painting: only the two affected tabs repaint.
                if (!prevActiveRect.IsEmpty) Invalidate(prevActiveRect);
                if (!newActiveRect.IsEmpty) Invalidate(newActiveRect);
                if (prevActiveRect.IsEmpty && newActiveRect.IsEmpty) Invalidate();
            }
            else
            {
                Invalidate();
            }
        }

        private void StartAnimation(Rectangle from, Rectangle to)
        {
            _animFrom = from;
            _animTo = to;
            _animStartUtc = DateTime.UtcNow;
            _animating = true;
            if (_animTimer == null)
            {
                _animTimer = new Timer();
                _animTimer.Interval = 15;
                _animTimer.Tick += OnAnimTick;
            }
            _animTimer.Start();
            Invalidate(Rectangle.Union(from, to));
        }

        private void OnAnimTick(object sender, EventArgs e)
        {
            double t = (DateTime.UtcNow - _animStartUtc).TotalMilliseconds / AnimDurationMs;
            if (t >= 1.0)
            {
                StopAnimation();
                Invalidate(_animTo);
                return;
            }
            Invalidate(Rectangle.Union(_animFrom, _animTo));
        }

        /// <summary>The interpolated highlight rect for the current animation frame (ease-out cubic).</summary>
        private Rectangle AnimRect()
        {
            double t = (DateTime.UtcNow - _animStartUtc).TotalMilliseconds / AnimDurationMs;
            if (t < 0) t = 0;
            if (t > 1) t = 1;
            double eased = 1.0 - Math.Pow(1.0 - t, 3.0);
            int x = _animFrom.X + (int)((_animTo.X - _animFrom.X) * eased);
            int w = _animFrom.Width + (int)((_animTo.Width - _animFrom.Width) * eased);
            return new Rectangle(x, _animTo.Y, w, _animTo.Height);
        }

        // ------------------------------------------------------------------
        // Layout
        // ------------------------------------------------------------------

        private int RowHeight
        {
            get { return Classic ? 26 : 33; }
        }

        private int TopPad
        {
            get { return (Classic || Imitate) ? 2 : 3; }
        }

        private void BuildLayout()
        {
            _regions.Clear();
            _tabRects.Clear();

            int avail = Math.Max(200, Width - 8);
            int topPad = TopPad;
            int rowHeight = RowHeight;

            // Natural widths first (labels are never compressed).
            var tabWidths = new List<int>();
            var labelWidths = new List<int>();
            int labelsTotal = 0;
            int tabsTotal = 0;
            for (int i = 0; i < _tabs.Count; i++)
            {
                TabVisual tab = _tabs[i];
                int labelWidth = 0;
                if (!string.IsNullOrEmpty(tab.GroupLabel))
                {
                    labelWidth = Math.Max(34, TextRenderer.MeasureText(tab.GroupLabel, Font).Width + 14);
                    labelsTotal += labelWidth + 2;
                }
                labelWidths.Add(labelWidth);
                int w = TabWidth(tab);
                tabWidths.Add(w);
                tabsTotal += w - Overlap; // tabs overlap slightly (or gap, for Rounded)
            }

            // Compression: shrink every tab proportionally so the single
            // row fits (floor 60 px) — the reference product's default.
            if (LayoutMode == TabLayoutMode.Compression && _tabs.Count > 0)
            {
                int needed = labelsTotal + tabsTotal + PlusWidth + 6;
                if (needed > avail && tabsTotal > 0)
                {
                    double factor = (double)Math.Max(60 * _tabs.Count, avail - labelsTotal - PlusWidth - 6) / tabsTotal;
                    if (factor < 1.0)
                    {
                        for (int i = 0; i < tabWidths.Count; i++)
                        {
                            if (_tabs[i].Pinned) continue; // pinned tabs keep their fixed compact width
                            tabWidths[i] = Math.Max(60, (int)((tabWidths[i] - Overlap) * factor) + Overlap);
                        }
                    }
                }
            }

            int x = Imitate ? 10 : 4;
            int row = 0;
            for (int i = 0; i < _tabs.Count; i++)
            {
                TabVisual tab = _tabs[i];
                int y = topPad + row * rowHeight;

                if (labelWidths[i] > 0)
                {
                    if (LayoutMode == TabLayoutMode.MultiLine && x > 4 && x + labelWidths[i] + tabWidths[i] > avail) { row++; x = 4; y = topPad + row * rowHeight; }
                    _regions.Add(new HitRegion
                    {
                        Bounds = new Rectangle(x, y + 4, labelWidths[i], rowHeight - 8),
                        TabIndex = i,
                        IsClose = false,
                        IsPlus = false
                    });
                    x += labelWidths[i] + 2;
                }

                if (LayoutMode == TabLayoutMode.MultiLine && x > 4 && x + tabWidths[i] > avail) { row++; x = 4; y = topPad + row * rowHeight; }

                var rect = new Rectangle(x, y, tabWidths[i], rowHeight);
                _tabRects.Add(rect);
                _regions.Add(new HitRegion { Bounds = rect, TabIndex = i, IsClose = false, IsPlus = false });
                _regions.Add(new HitRegion { Bounds = CloseRect(rect), TabIndex = i, IsClose = true, IsPlus = false });
                x += tabWidths[i] - Overlap;
            }

            _regions.Add(new HitRegion
            {
                Bounds = Imitate
                    ? new Rectangle(x + 2, topPad + row * rowHeight + 8, 24, 19)
                    : new Rectangle(x + 2, topPad + row * rowHeight, PlusWidth, rowHeight),
                TabIndex = -1,
                IsClose = false,
                IsPlus = true
            });

            int neededHeight = topPad + (row + 1) * rowHeight + 1;
            if (neededHeight != NeededHeight)
            {
                NeededHeight = neededHeight;
                if (HeightChangedNeeded != null) HeightChangedNeeded();
            }
        }

        private int TabWidth(TabVisual tab)
        {
            // v2.3: pinned tabs are compact — icon + close box only.
            if (tab.Pinned) return 44;
            if (FixedTabWidth > 0) return Math.Max(60, FixedTabWidth);
            // v2.4: the reference's default tab width is 300 px (shrinks only when the row is full).
            if (Imitate) return 300;
            string title = DisplayTitle(tab);
            Font measureFont = (BoldActive && tab.Doc != null && tab.Doc.IsActive) ? BoldVariant : Font;
            int textWidth = TextRenderer.MeasureText(title ?? string.Empty, measureFont).Width;
            int width = textWidth + 52; // dot + padding + close box
            if (tab.Locked) width += 16;
            if (!ShowIcon) width -= 12;
            return Math.Max(TabMinWidth, Math.Min(_maxTabWidth, width));
        }

        private Rectangle CloseRect(Rectangle tabRect)
        {
            // v2.4: in the reference photo the x sits ~19 px (at 300 px tab width) from the tab's right edge.
            if (Imitate)
                return new Rectangle(tabRect.Right - CloseSize - 11, tabRect.Top + (tabRect.Height - CloseSize) / 2, CloseSize, CloseSize);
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
            if (Imitate)
            {
                using (var basePen = new Pen(OutlineColor, 1f))
                    g.DrawLine(basePen, 0, Height - 0.5f, Width, Height - 0.5f);
            }
            else
            {
                g.DrawLine(_penBaseline, 0, Height - 1, Width, Height - 1);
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

            // v2.3 switch animation: a translucent highlight + accent
            // underline sliding from the old tab to the new one.
            if (_animating)
            {
                Rectangle r = AnimRect();
                Color accent = Color.FromArgb(95, 120, 150);
                for (int i = 0; i < _tabs.Count; i++)
                {
                    if (_tabs[i].Doc != null && _tabs[i].Doc.IsActive)
                    {
                        accent = (_tabs[i].ColorOverrideArgb != 0 || ColorCoding)
                            ? EffectiveAccent(_tabs[i]) : accent;
                        break;
                    }
                }
                using (var path = TabPath(r, true))
                using (var fill = new SolidBrush(Color.FromArgb(60, accent)))
                using (var outline = new Pen(Color.FromArgb(170, accent), 1.4f))
                {
                    g.FillPath(fill, path);
                    g.DrawPath(outline, path);
                }
                using (var brush = new SolidBrush(accent))
                {
                    g.FillRectangle(brush, r.Left + 4, r.Bottom - 3, Math.Max(0, r.Width - 8), 3);
                }
            }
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
            if (Imitate)
            {
                DrawTabImitate(g, rect, tab, active);
                return;
            }
            Color accent = (active && SelectedTabColor != Color.Empty) ? SelectedTabColor : EffectiveAccent(tab);

            // v2.3: accent-tinted fills only when colour is actually in
            // play (color-coding on, a per-tab override, or a selected-
            // tab preset). Otherwise tabs are NEUTRAL — flat muted grey
            // inactive, near-white active — and the accent survives only
            // as the underline strip + dot below.
            Color fill;
            if (active)
            {
                if (SelectedTabColor != Color.Empty)
                {
                    fill = Tint(SelectedTabColor, 0.45);
                    fill = Color.FromArgb(Math.Min(255, fill.R + 10), fill.G, fill.B);
                }
                else if (ColorCoding || tab.ColorOverrideArgb != 0)
                {
                    fill = Tint(EffectiveAccent(tab), 0.45);
                    fill = Color.FromArgb(Math.Min(255, fill.R + 10), fill.G, fill.B);
                }
                else if (NormalTabColor != Color.Empty)
                {
                    fill = Tint(NormalTabColor, 0.35);
                }
                else
                {
                    fill = Color.FromArgb(249, 249, 249);
                }
            }
            else if (NormalTabColor != Color.Empty)
            {
                fill = Tint(NormalTabColor, 0.78);
            }
            else if (ColorCoding || tab.ColorOverrideArgb != 0)
            {
                fill = Tint(EffectiveAccent(tab), 0.86);
            }
            else
            {
                fill = Color.FromArgb(224, 224, 224);
            }

            using (GraphicsPath path = TabPath(rect, active))
            using (var brush = new SolidBrush(fill))
            {
                g.FillPath(brush, path);
                g.DrawPath(active ? _penBorderActive : _penBorderInactive, path);
            }

            // Rounded shape + active tab: paint over the bottom border
            // segment so the tab visually merges with the content area.
            if (active && _shape == TabShape.Rounded)
            {
                using (var brush = new SolidBrush(fill))
                {
                    g.FillRectangle(brush, rect.Left + 5, rect.Bottom - 1, Math.Max(0, rect.Width - 10), 1);
                }
            }

            int pad = _shape == TabShape.Rounded ? 9 : Slant;

            // Accent strip along the bottom of the tab + dot before the title.
            Rectangle strip = new Rectangle(rect.Left + pad / 2, rect.Bottom - 3, rect.Width - pad, 3);
            using (var brush = new SolidBrush(accent))
            {
                g.FillRectangle(brush, strip);
                if (ShowIcon)
                {
                    g.FillEllipse(brush, rect.Left + pad + 2, rect.Top + (rect.Height - 8) / 2, 8, 8);
                }
            }

            // Title (bold for the active tab when the option is on).
            // Pinned tabs are icon-only — no title at all.
            if (!tab.Pinned)
            {
                int textLeft = rect.Left + pad + (ShowIcon ? 14 : 4);
                int textWidth = rect.Width - pad - CloseSize - 22 - (ShowIcon ? 0 : 10) - (tab.Locked ? 16 : 0);
                Rectangle textRect = new Rectangle(textLeft, rect.Top, Math.Max(0, textWidth), rect.Height - 3);
                TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix;
                flags |= (Classic || !WrapText) ? TextFormatFlags.EndEllipsis : TextFormatFlags.WordBreak;
                TextRenderer.DrawText(g, DisplayTitle(tab), (active && BoldActive) ? BoldVariant : Font, textRect,
                    Color.FromArgb(30, 30, 30), flags);
            }

            // Padlock for locked tabs, just left of the close "x"
            // (skipped on pinned tabs — no room in 44 px).
            if (tab.Locked && !tab.Pinned)
            {
                int lockCx = rect.Right - CloseSize - 18;
                int lockCy = rect.Top + rect.Height / 2;
                g.DrawArc(_penLock, lockCx - 3, lockCy - 7, 6, 7, 180, 180);
                g.FillRectangle(_brushLock, lockCx - 5, lockCy - 1, 10, 8);
            }

            // Close "x".
            Rectangle close = CloseRect(rect);
            int cpad = 4;
            g.DrawLine(_penClose, close.Left + cpad, close.Top + cpad, close.Right - cpad, close.Bottom - cpad);
            g.DrawLine(_penClose, close.Right - cpad, close.Top + cpad, close.Left + cpad, close.Bottom - cpad);
        }

        private void DrawPlus(Graphics g)
        {
            foreach (HitRegion region in _regions)
            {
                if (!region.IsPlus) continue;
                Rectangle r = region.Bounds;
                if (Imitate)
                {
                    DrawPlusImitate(g, r);
                    continue;
                }
                int cx = r.Left + r.Width / 2;
                int cy = r.Top + r.Height / 2;
                g.DrawLine(_penPlus, cx - 6, cy, cx + 6, cy);
                g.DrawLine(_penPlus, cx, cy - 6, cx, cy + 6);
            }
        }

        /// <summary>v2.4: the reference "Imitate Edge" tab (see the Imitate property).</summary>
        private void DrawTabImitate(Graphics g, Rectangle rect, TabVisual tab, bool active)
        {
            float R = 6f;
            float B = Height - 0.5f;          // baseline pixel row (crisp 1 px line)
            float x0 = rect.Left + 0.5f;
            float x1 = rect.Right - 0.5f;
            float top = rect.Top + 0.5f;

            if (active)
            {
                using (var open = new GraphicsPath())
                {
                    open.AddArc(x0 - 2 * R, B - 2 * R, 2 * R, 2 * R, 90, -90);   // concave flare, left
                    open.AddLine(x0, B - R, x0, top + R);
                    open.AddArc(x0, top, 2 * R, 2 * R, 180, 90);                  // top-left corner
                    open.AddLine(x0 + R, top, x1 - R, top);
                    open.AddArc(x1 - 2 * R, top, 2 * R, 2 * R, 270, 90);          // top-right corner
                    open.AddLine(x1, top + R, x1, B - R);
                    open.AddArc(x1, B - 2 * R, 2 * R, 2 * R, 180, -90);           // concave flare, right

                    using (var fillPath = (GraphicsPath)open.Clone())
                    {
                        fillPath.AddLine(x1 + R, B, x1 + R, Height);
                        fillPath.AddLine(x1 + R, Height, x0 - R, Height);
                        fillPath.CloseFigure();
                        using (var brush = new SolidBrush(ActiveFill))
                            g.FillPath(brush, fillPath);
                    }
                    using (var pen = new Pen(OutlineColor, 1f))
                        g.DrawPath(pen, open);
                }
            }

            int textBottom = (int)B;
            Color textColor = active ? Color.FromArgb(48, 48, 48) : Color.FromArgb(70, 70, 70);

            if (!tab.Pinned)
            {
                int lockW = tab.Locked ? 16 : 0;
                var textRect = new Rectangle(rect.Left + 24, rect.Top, Math.Max(0, rect.Width - 24 - 42 - lockW), textBottom - rect.Top);
                TextRenderer.DrawText(g, DisplayTitle(tab), (active && BoldActive) ? BoldVariant : Font, textRect, textColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis);
            }
            else
            {
                string title = tab.Doc != null ? tab.Doc.Title : string.Empty;
                string letter = string.IsNullOrEmpty(title) ? "?" : title.Substring(0, 1).ToUpperInvariant();
                var letterRect = new Rectangle(rect.Left + 4, rect.Top, Math.Max(0, rect.Width - 8 - CloseSize), textBottom - rect.Top);
                TextRenderer.DrawText(g, letter, BoldVariant, letterRect, textColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }

            if (tab.Locked && !tab.Pinned)
            {
                int lockCx = rect.Right - CloseSize - 18;
                int lockCy = rect.Top + (textBottom - rect.Top) / 2;
                g.DrawArc(_penLock, lockCx - 3, lockCy - 7, 6, 7, 180, 180);
                g.FillRectangle(_brushLock, lockCx - 5, lockCy - 1, 10, 8);
            }

            Rectangle close = CloseRect(rect);
            int cpad = 4;
            using (var pen = new Pen(Color.FromArgb(105, 105, 105), 1.2f))
            {
                g.DrawLine(pen, close.Left + cpad, close.Top + cpad, close.Right - cpad, close.Bottom - cpad);
                g.DrawLine(pen, close.Right - cpad, close.Top + cpad, close.Left + cpad, close.Bottom - cpad);
            }
        }

        /// <summary>v2.4: white outlined button with a hollow plus (reference "+").</summary>
        private void DrawPlusImitate(Graphics g, Rectangle r)
        {
            var btn = new Rectangle(r.Left, r.Top, 23, 17);
            using (GraphicsPath path = RoundedRect(btn, 3))
            using (var fill = new SolidBrush(Color.White))
            using (var border = new Pen(Color.FromArgb(165, 182, 199), 1f))
            {
                g.FillPath(fill, path);
                g.DrawPath(border, path);
            }
            float cx = btn.Left + btn.Width / 2f, cy = btn.Top + btn.Height / 2f, arm = 5f, th = 2f;
            PointF[] pts =
            {
                new PointF(cx - th, cy - arm), new PointF(cx + th, cy - arm), new PointF(cx + th, cy - th),
                new PointF(cx + arm, cy - th), new PointF(cx + arm, cy + th), new PointF(cx + th, cy + th),
                new PointF(cx + th, cy + arm), new PointF(cx - th, cy + arm), new PointF(cx - th, cy + th),
                new PointF(cx - arm, cy + th), new PointF(cx - arm, cy - th), new PointF(cx - th, cy - th)
            };
            using (var iconFill = new SolidBrush(Color.White))
            using (var iconPen = new Pen(Color.FromArgb(48, 48, 48), 1f))
            {
                g.FillPolygon(iconFill, pts);
                g.DrawPolygon(iconPen, pts);
            }
        }

        private GraphicsPath TabPath(Rectangle rect, bool active)
        {
            int top = active ? rect.Top : rect.Top + 2;
            int bottom = rect.Bottom;
            int h = bottom - top;
            var path = new GraphicsPath();

            switch (_shape)
            {
                case TabShape.RightAngle:
                    // Plain rectangle.
                    path.AddRectangle(new Rectangle(rect.Left, top, rect.Width, h));
                    break;

                case TabShape.Chrome:
                    // Rounded-top tab: generous top corners, straight sides
                    // that flare slightly into the baseline.
                    path.AddArc(rect.Left + 2, top, 14, 10, 180, 90);
                    path.AddLine(rect.Left + 9, top, rect.Right - 9, top);
                    path.AddArc(rect.Right - 16, top, 14, 10, 270, 90);
                    path.AddLine(rect.Right - 2, top + 5, rect.Right - 2, bottom);
                    path.AddLine(rect.Right - 2, bottom, rect.Left + 2, bottom);
                    path.CloseFigure();
                    break;

                case TabShape.LeftRounded:
                    // Rounded corners on the left side, square right side.
                    path.AddArc(rect.Left, top, 12, 10, 180, 90);
                    path.AddLine(rect.Left + 6, top, rect.Right, top);
                    path.AddLine(rect.Right, top, rect.Right, bottom);
                    path.AddLine(rect.Right, bottom, rect.Left + 3, bottom);
                    path.AddArc(rect.Left, bottom - 10, 12, 10, 90, 90);
                    path.CloseFigure();
                    break;

                case TabShape.RightRounded:
                    // Rounded corners on the right side, square left side.
                    path.AddLine(rect.Left, bottom, rect.Left, top);
                    path.AddLine(rect.Left, top, rect.Right - 6, top);
                    path.AddArc(rect.Right - 12, top, 12, 10, 270, 90);
                    path.AddLine(rect.Right, top + 5, rect.Right, bottom - 5);
                    path.AddArc(rect.Right - 12, bottom - 10, 12, 10, 0, 90);
                    path.AddLine(rect.Right - 6, bottom, rect.Left, bottom);
                    path.CloseFigure();
                    break;

                case TabShape.Rounded:
                    // v2.3 default: rounded-corner rectangle (all four
                    // corners radius 6), Edge-browser-like; tabs sit apart
                    // with a small gap (see Overlap).
                    using (GraphicsPath rounded = RoundedRect(new Rectangle(rect.Left, top, rect.Width, h), 6))
                    {
                        path.AddPath(rounded, false);
                    }
                    break;

                default: // TabShape.Edge — slanted trapezoid, slightly rounded top corners.
                    path.AddLine(rect.Left, bottom, rect.Left + Slant, top + 3);
                    path.AddArc(rect.Left + Slant, top, 8, 6, 180, 90);
                    path.AddLine(rect.Left + Slant + 4, top, rect.Right - Slant - 4, top);
                    path.AddArc(rect.Right - Slant - 8, top, 8, 6, 270, 90);
                    path.AddLine(rect.Right, bottom, rect.Left, bottom);
                    path.CloseFigure();
                    break;
            }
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
                if (!MiddleClickEnabled) return;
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
                if (DragEnabled && Math.Abs(e.X - _dragStartX) > 6) _dragging = true;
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
            Point point = PointToClient(MousePosition);
            HitRegion hit = HitTest(point, false);
            if (hit != null && !hit.IsPlus && hit.TabIndex >= 0)
            {
                // Double-click ON a tab: the form decides (option: close it).
                if (TabDoubleClicked != null) TabDoubleClicked(_tabs[hit.TabIndex].Doc);
            }
            else if (hit == null && EmptyDoubleClicked != null)
            {
                // Double-click on empty strip space: the form decides
                // (option "Double-click tab bar to create a new document").
                EmptyDoubleClicked();
            }
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            BuildLayout();
        }
    }
}
