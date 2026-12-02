// EmbeddedDock.cs
// Original clean-room code for the "Office Tabs" add-in (v2).
//
// The child-window shifter behind EMBEDDED mode. The reference product
// places its tab bar BELOW the ribbon and above the document area, and
// that is what we do:
//
//   * The host window's title bar is non-client area — never touched.
//   * The ribbon / command bars are direct child windows docked at the
//     top of the client area (their top edge is ~0). They are NOT moved.
//   * Only the DOCUMENT-AREA child window(s) — the large child that
//     starts right under those top-docked bars — are shifted down by
//     the bar height, and the bar is parented into the host at
//     y = ribbonBottom (the bottom edge of the top-docked children).
//   * With Placement = AboveRibbon the bar instead goes to y = 0 and
//     ALL direct children (ribbon included) shift down.
//
// Identification heuristic (no host-specific class names are hardcoded):
//   ribbonBottom = max bottom edge of direct children whose top <= 4 px
//   document children = children starting at/after ribbonBottom, minus
//     small bottom bars (height < 40 hugging the client bottom, i.e.
//     status bars), keeping at least the largest child by area.
//
// Attach records each shifted child's original rect + the host client
// size; Maintain() (called from the 150 ms polling timer — this is how
// host resizes and ribbon collapse/expand are tracked without
// subclassing) reapplies the layout when size or ribbonBottom changes;
// Restore() puts everything back with offset 0.
//
// Layout rule per child (original rect, host client W0,H0 then and
// W,H now, offset D = bar height or 0):
//   x unchanged; y = orig y + D;
//   width  += (W - W0) if the child touched the right edge;
//   height += (H - H0) - D if the child touched the bottom edge.
//
// Everything is exception-guarded and returns false on failure so the
// caller can fall back to the floating strip instead of leaving the
// host window shifted.

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeTabsAddin
{
    internal sealed class EmbeddedDock
    {
        private sealed class ChildInfo
        {
            public IntPtr Hwnd;
            public int X, Y, Width, Height;
            public bool RightAnchored, BottomAnchored;
        }

        private readonly List<ChildInfo> _docChildren = new List<ChildInfo>();
        private IntPtr _host = IntPtr.Zero;
        private int _origClientWidth, _origClientHeight;
        private int _lastClientWidth, _lastClientHeight;
        private int _barHeight;
        private bool _aboveRibbon;
        private int _maintainCalls;

        // v2.3.2: number of times Maintain() had to re-apply the shift
        // because the host moved a document child back up under the
        // bar (see the invariant in Maintain). Logged as a count only.
        private int _corrections;

        // v2.3: per-host layout cache. Switching between two document
        // windows re-attaches the bar again and again; when a window was
        // already shifted once and nothing about it changed (same client
        // size, same bar height/placement, children still in their
        // recorded places), Attach reuses the recorded layout instead of
        // re-enumerating and re-deciding everything. Restore() keeps the
        // cache; any validation mismatch falls back to the full path.
        private sealed class CachedLayout
        {
            public List<ChildInfo> Children;
            public int BarY;
            public int ClientWidth, ClientHeight;
            public int BarHeight;
            public bool AboveRibbon;
        }

        private readonly Dictionary<IntPtr, CachedLayout> _layoutCache = new Dictionary<IntPtr, CachedLayout>();

        public bool IsAttached { get { return _host != IntPtr.Zero; } }
        public IntPtr Host { get { return _host; } }

        /// <summary>Y position of the bar inside the host client area (ribbon bottom, or 0 above the ribbon).</summary>
        public int BarY { get; private set; }

        // ---------------- Win32 ----------------

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X, Y; }

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool ClientToScreen(IntPtr hWnd, ref POINT lpPoint);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter,
            int x, int y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr hWnd);

        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_NOSIZE = 0x0001;

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsIconic(IntPtr hWnd);

        /// <summary>v2.4.8: true while the top-level frame is minimized (its client area is 0x0).</summary>
        internal static bool IsMinimized(IntPtr hwnd)
        {
            try { return hwnd != IntPtr.Zero && IsIconic(hwnd); }
            catch (Exception) { return false; }
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title);

        // ---------------- Formula-bar watch (v2.4.6) ----------------
        // Live report (30 Nov): the FIRST tab opened loses its formula bar,
        // the sheet sits directly under the tab bar (so the bar is not merely
        // covered — it is gone). This logs the exact moment the formula-bar
        // windows ("EXCEL;" name box, "EXCEL<" formula edit) change visibility
        // in a frame, with what the dock looked like at that moment, so the
        // cause (Excel itself vs. us) can be read from ribbon.log.
        private int _fbState = -1;       // -1 unknown, 0 hidden, 1 visible
        private int _fbTick;

        public void WatchFormulaBar()
        {
            if (!IsAttached) return;
            int now = Environment.TickCount;
            if (_fbTick != 0 && unchecked(now - _fbTick) < 250) return;
            _fbTick = now;
            try
            {
                if (!IsWindow(_host) || !IsWindowVisible(_host)) return;
                IntPtr nameBox = FindWindowEx(_host, IntPtr.Zero, "EXCEL;", null);
                IntPtr fx = FindWindowEx(_host, IntPtr.Zero, "EXCEL<", null);
                bool nbVis = nameBox != IntPtr.Zero && IsWindowVisible(nameBox);
                bool fxVis = fx != IntPtr.Zero && IsWindowVisible(fx);
                int state = (nbVis || fxVis) ? 1 : 0;
                if (_fbState != state)
                {
                    int y = -1;
                    RECT wr;
                    var origin = new POINT { X = 0, Y = 0 };
                    IntPtr probe = fx != IntPtr.Zero ? fx : nameBox;
                    if (probe != IntPtr.Zero && ClientToScreen(_host, ref origin) && GetWindowRect(probe, out wr))
                        y = wr.Top - origin.Y;
                    RibbonLog.Write("Formula bar " + (_fbState < 0 ? "baseline: " : "CHANGED: ")
                        + (state == 1 ? "visible" : "HIDDEN")
                        + " in frame 0x" + _host.ToString("X")
                        + " (nameBox=" + (nameBox == IntPtr.Zero ? "missing" : (nbVis ? "vis" : "hidden"))
                        + ", fx=" + (fx == IntPtr.Zero ? "missing" : (fxVis ? "vis" : "hidden"))
                        + ", y=" + y + ", barY=" + BarY + ", barHeight=" + _barHeight
                        + ", shifted=" + _docChildren.Count + ", maintainCalls=" + _maintainCalls + ")");
                    _fbState = state;
                }
            }
            catch (Exception) { /* diagnostics only */ }
        }
        private const uint SWP_NOMOVE = 0x0002;

        // ---------------- Pre-emptive move interception (v2.4.3) ----------------
        //
        // Typing in a cell makes Excel re-lay out its formula bar / sheet
        // windows and put them back at THEIR natural Y — under our tab
        // bar. Until v2.4.2 we corrected that AFTER the move (guard timer,
        // 40 ms): the window visibly jumped up and back (the "tremor").
        // Here the shifted child windows are subclassed and every
        // WM_WINDOWPOSCHANGING that would put one at its recorded
        // UNshifted Y is rewritten to the shifted Y before it applies, so
        // the window never leaves its place. The old timer/maintain path
        // stays as the safety net for anything not recognised here.
        //
        // Safety rules: our own SetWindowPos calls bypass the rewrite
        // (_bypass); moves that are size-only or already at the shifted Y
        // are untouched; any failure disables the feature (timer guard
        // only); a file %AppData%\OfficeTabsAddin\no-intercept is a kill
        // switch; all hooks are removed on Restore / shutdown.

        private const uint WM_WINDOWPOSCHANGING = 0x0046;
        private const uint WM_NCDESTROY = 0x0082;

        [StructLayout(LayoutKind.Sequential)]
        private struct WINDOWPOS
        {
            public IntPtr hwnd;
            public IntPtr hwndInsertAfter;
            public int x, y, cx, cy;
            public uint flags;
        }

        private delegate IntPtr SubclassProc(IntPtr hWnd, uint uMsg, IntPtr wParam, IntPtr lParam,
            UIntPtr uIdSubclass, UIntPtr dwRefData);

        [DllImport("comctl32.dll", EntryPoint = "SetWindowSubclass")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetWindowSubclass(IntPtr hWnd, SubclassProc pfnSubclass,
            UIntPtr uIdSubclass, UIntPtr dwRefData);

        [DllImport("comctl32.dll", EntryPoint = "RemoveWindowSubclass")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool RemoveWindowSubclass(IntPtr hWnd, SubclassProc pfnSubclass, UIntPtr uIdSubclass);

        [DllImport("comctl32.dll", EntryPoint = "DefSubclassProc")]
        private static extern IntPtr DefSubclassProc(IntPtr hWnd, uint uMsg, IntPtr wParam, IntPtr lParam);

        // Must outlive every subclass: a static field pins the delegate.
        private static readonly SubclassProc _subclassProc = SubclassProcImpl;
        private static readonly Dictionary<IntPtr, EmbeddedDock> _hooked = new Dictionary<IntPtr, EmbeddedDock>();
        private static int _bypass;          // >0 while WE move children
        private static bool _interceptOff;   // unavailable or killed
        private static bool _interceptChecked;
        private static long _intercepted;
        private static long _hooksAdded;     // v2.4.4: leak accounting for the shutdown summary
        private static long _hooksRemoved;
        private static bool _summaryLogged;

        private static IntPtr SubclassProcImpl(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam,
            UIntPtr id, UIntPtr refData)
        {
            try
            {
                if (msg == WM_WINDOWPOSCHANGING)
                {
                    EmbeddedDock owner;
                    if (_hooked.TryGetValue(hWnd, out owner)) owner.RewriteWindowPos(hWnd, lParam);
                }
                else if (msg == WM_NCDESTROY)
                {
                    if (_hooked.Remove(hWnd)) _hooksRemoved++;
                    RemoveWindowSubclass(hWnd, _subclassProc, id);
                }
            }
            catch (Exception) { /* never throw into the host's window procedure */ }
            return DefSubclassProc(hWnd, msg, wParam, lParam);
        }

        private static bool InterceptDisabled()
        {
            if (_interceptChecked) return _interceptOff;
            _interceptChecked = true;
            try
            {
                string marker = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "OfficeTabsAddin", "no-intercept");
                if (System.IO.File.Exists(marker))
                {
                    _interceptOff = true;
                    RibbonLog.Write("WindowPos intercept: disabled by no-intercept marker file (timer guard only)");
                }
            }
            catch (Exception) { /* default: enabled */ }
            return _interceptOff;
        }

        /// <summary>Subclasses the shifted children (idempotent) and drops hooks for windows no longer tracked.</summary>
        private void HookChildren()
        {
            if (InterceptDisabled()) return;
            try
            {
                var keep = new HashSet<IntPtr>();
                foreach (ChildInfo c in _docChildren) keep.Add(c.Hwnd);
                var stale = new List<IntPtr>();
                foreach (KeyValuePair<IntPtr, EmbeddedDock> kv in _hooked)
                {
                    if (kv.Value == this && !keep.Contains(kv.Key)) stale.Add(kv.Key);
                }
                foreach (IntPtr h in stale) UnhookWindow(h);

                int added = 0;
                foreach (ChildInfo c in _docChildren)
                {
                    if (!IsWindow(c.Hwnd)) continue;
                    if (_hooked.ContainsKey(c.Hwnd)) { _hooked[c.Hwnd] = this; continue; }
                    if (SetWindowSubclass(c.Hwnd, _subclassProc, new UIntPtr(1), UIntPtr.Zero))
                    {
                        _hooked[c.Hwnd] = this;
                        added++;
                        _hooksAdded++;
                    }
                }
                if (added > 0)
                {
                    RibbonLog.Write("WindowPos intercept: hooked " + added + " window(s) of host 0x"
                        + _host.ToString("X") + " (total " + _hooked.Count + ")");
                }
            }
            catch (Exception ex)
            {
                _interceptOff = true;
                RibbonLog.Write("WindowPos intercept unavailable (" + ex.GetType().Name + "); timer guard only");
            }
        }

        private static void UnhookWindow(IntPtr hwnd)
        {
            try
            {
                if (IsWindow(hwnd)) RemoveWindowSubclass(hwnd, _subclassProc, new UIntPtr(1));
            }
            catch (Exception) { /* window or comctl32 gone */ }
            if (_hooked.Remove(hwnd)) _hooksRemoved++;
        }

        private void UnhookChildren()
        {
            var mine = new List<IntPtr>();
            foreach (KeyValuePair<IntPtr, EmbeddedDock> kv in _hooked)
            {
                if (kv.Value == this) mine.Add(kv.Key);
            }
            foreach (IntPtr h in mine) UnhookWindow(h);
        }

        /// <summary>Removes every hook of every dock (add-in shutdown: no subclass may outlive the DLL).</summary>
        internal static void UnhookAll()
        {
            int registered = _hooked.Count;
            var all = new List<IntPtr>(_hooked.Keys);
            foreach (IntPtr h in all) UnhookWindow(h);

            // v2.4.4: one line at shutdown makes leaks and the real number
            // of rewritten moves visible. Healthy: "left after cleanup" = 0
            // and added - removed = 0 (removed includes this cleanup).
            if (!_summaryLogged || registered > 0)
            {
                _summaryLogged = true;
                RibbonLog.Write("WindowPos intercept summary: rewrote " + _intercepted
                    + " host move(s) in total; hooks added=" + _hooksAdded
                    + ", removed=" + _hooksRemoved
                    + " (" + registered + " still registered at shutdown, "
                    + _hooked.Count + " left after cleanup)");
            }
        }

        /// <summary>
        /// Runs inside the child's WM_WINDOWPOSCHANGING. Only the
        /// "host puts the window back at its natural (unshifted) Y" case
        /// is rewritten; everything else is left to Maintain.
        /// </summary>
        private void RewriteWindowPos(IntPtr hwnd, IntPtr lParam)
        {
            // v2.5.8: the intercept stays ON during formula entries. The
            // v2.5.5 gate turned it off whenever the edit gate was active —
            // but the gate is active for most of active work (caret blips
            // plus the release grace), so Excel's re-layouts applied
            // unshifted for long stretches and Maintain snapped them back
            // on release: the v2.4.2 "tremor" returned (live video + log,
            // 2 Dec). This rewrite only VETOES an un-shift move — it
            // initiates no move, calls no COM, and keeps the status quo —
            // while the entry protections that act (Maintain stand-down,
            // the quiet switch) stay gated exactly as in v2.5.6/2.5.7.
            if (_bypass > 0 || !IsAttached || _aboveRibbon || _barHeight <= 0) return;
            ChildInfo c = null;
            foreach (ChildInfo d in _docChildren)
            {
                if (d.Hwnd == hwnd) { c = d; break; }
            }
            if (c == null) return;

            WINDOWPOS wp = (WINDOWPOS)Marshal.PtrToStructure(lParam, typeof(WINDOWPOS));
            if ((wp.flags & SWP_NOMOVE) != 0) return;            // size-only change
            if (Math.Abs(wp.y - c.Y) > 2) return;                // not "back to the unshifted Y"

            wp.y = c.Y + _barHeight;
            if (c.BottomAnchored && (wp.flags & SWP_NOSIZE) == 0)
            {
                // v2.4.9: the top edge moves DOWN by the bar height, the bottom
                // edge must stay where Excel put it. v2.4.3-2.4.8 only reduced
                // the height when Excel's cy matched an expected value within
                // 2 px; any other cy (seen after opening 3 files + printing)
                // left the window 36 px too tall, burying the sheet tabs and
                // the horizontal scroll bar under the status bar — and the
                // deviation probes only looked at Y, so nothing corrected it.
                // Skip only if cy is ALREADY the shifted height.
                RECT client;
                int clientH = GetClientRect(_host, out client) ? client.Bottom - client.Top : _lastClientHeight;
                int shiftedExpected = c.Height + (clientH - _origClientHeight) - _barHeight;
                if (Math.Abs(wp.cy - shiftedExpected) > 2)
                {
                    wp.cy -= _barHeight;
                    if (wp.cy < 0) wp.cy = 0;
                }
            }
            Marshal.StructureToPtr(wp, lParam, false);

            _intercepted++;
            if (_intercepted == 1 || (_intercepted % 200) == 0)
            {
                RibbonLog.Write("WindowPos intercept: rewrote " + _intercepted
                    + " host move(s) before they applied");
            }
        }

        // ---------------- Enumeration ----------------

        private sealed class ChildRect
        {
            public IntPtr Hwnd;
            public int X, Y, Width, Height;
            public bool Visible; // the child's OWN WS_VISIBLE flag (v2.3.6)
            public int Bottom { get { return Y + Height; } }
            public int Right { get { return X + Width; } }
            public long Area { get { return (long)Width * Height; } }
        }

        private static List<ChildRect> EnumerateDirectChildren(IntPtr host, IntPtr exclude)
        {
            var result = new List<ChildRect>();
            RECT client;
            if (!GetClientRect(host, out client)) return result;
            var origin = new POINT { X = 0, Y = 0 };
            if (!ClientToScreen(host, ref origin)) return result;

            EnumChildWindows(host, delegate (IntPtr child, IntPtr lParam)
            {
                try
                {
                    if (child == exclude) return true;
                    if (GetParent(child) != host) return true;
                    RECT wr;
                    if (!GetWindowRect(child, out wr)) return true;
                    int w = wr.Right - wr.Left;
                    int h = wr.Bottom - wr.Top;
                    if (w <= 0 || h <= 0) return true;
                    result.Add(new ChildRect
                    {
                        Hwnd = child,
                        X = wr.Left - origin.X,
                        Y = wr.Top - origin.Y,
                        Width = w,
                        Height = h,
                        Visible = OwnVisible(child)
                    });
                }
                catch (Exception) { /* Skip a child that misbehaves. */ }
                return true;
            }, IntPtr.Zero);
            return result;
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")]
        private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")]
        private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

        private const int GWL_STYLE = -16;
        private const long WS_VISIBLE = 0x10000000L;

        /// <summary>
        /// The window's OWN visible flag (WS_VISIBLE), independent of its
        /// parent: IsWindowVisible is false for every child of a frame we
        /// hid (an inactive document), which would make Attach see an
        /// empty window. v2.3.6.
        /// </summary>
        private static bool OwnVisible(IntPtr hwnd)
        {
            try
            {
                long style = IntPtr.Size == 8
                    ? GetWindowLongPtr64(hwnd, GWL_STYLE).ToInt64()
                    : GetWindowLong32(hwnd, GWL_STYLE);
                return (style & WS_VISIBLE) != 0;
            }
            catch (Exception) { return true; }
        }

        /// <summary>
        /// v2.3.5 DIAGNOSTIC: logs the host frame's direct children
        /// (class, rect, visibility) and, for the top-docked ones, THEIR
        /// children too. The tab bar must sit under the ribbon and ABOVE
        /// the formula bar in Excel; the live video showed it landing
        /// BELOW the formula bar, and the right fix depends on which
        /// window owns the formula bar — which only this dump reveals.
        /// Runs once per layout (cache miss), never per pulse.
        /// </summary>
        private static void LogWindowTree(IntPtr host, List<ChildRect> children, int ribbonBottom)
        {
            // v2.3.7: once per host window — the dump is ~12 log-file
            // writes on the UI thread and the structure never changes.
            if (!_treeLogged.Add(host)) return;
            try
            {
                RibbonLog.Write("Dock tree: ribbonBottom=" + ribbonBottom + " children=" + children.Count);
                foreach (ChildRect c in children)
                {
                    RibbonLog.Write("  child " + ClassOf(c.Hwnd) + " y=" + c.Y + " h=" + c.Height
                        + " x=" + c.X + " w=" + c.Width + " vis=" + IsWindowVisible(c.Hwnd));
                    if (c.Y > 4) continue;
                    var sub = EnumerateDirectChildren(c.Hwnd, IntPtr.Zero);
                    int shown = 0;
                    foreach (ChildRect g in sub)
                    {
                        if (++shown > 12) break;
                        RibbonLog.Write("    grandchild " + ClassOf(g.Hwnd) + " y=" + g.Y + " h=" + g.Height
                            + " x=" + g.X + " w=" + g.Width + " vis=" + IsWindowVisible(g.Hwnd));
                    }
                }
            }
            catch (Exception) { /* Diagnostics must never affect layout. */ }
        }

        private static readonly HashSet<IntPtr> _treeLogged = new HashSet<IntPtr>();

        private static string ClassOf(IntPtr hwnd)
        {
            var sb = new StringBuilder(64);
            try { GetClassName(hwnd, sb, sb.Capacity); } catch (Exception) { }
            return sb.ToString();
        }

        private static int ComputeRibbonBottom(List<ChildRect> children, int clientHeight)
        {
            int bottom = 0;
            foreach (ChildRect c in children)
            {
                // v2.5.0: File > Print / Open / Options (Backstage) puts a
                // full-height window at y=0. It was counted as "the ribbon"
                // (live log 1 Dec 12:53 and 08:32: barY=728, formula bar
                // y=764), the layout was rebuilt around it and the sheet
                // tabs / horizontal scroll bar ended up under the status
                // bar. A real ribbon is never that tall.
                if (clientHeight > 0 && (c.Bottom - c.Y) >= clientHeight * 0.8) continue;
                // v2.3.6: hidden helper panes (Excel keeps invisible
                // 100 px "MsoWorkPane" windows at y=0) made the ribbon
                // look 100 px tall instead of 64 and left the formula
                // bar above/under the tab bar. Only visible children count.
                if (!c.Visible) continue;
                if (c.Y <= 4 && c.Bottom > bottom) bottom = c.Bottom;
            }
            return bottom;
        }

        /// <summary>
        /// v2.3.6 selection of the children that must move down for the
        /// bar: EVERY visible child that starts at/below the ribbon
        /// (formula bar, name box, sheet area, side panes) except small
        /// status-bar-like strips hugging the bottom. bottomEdge is the
        /// top of those strips (or the client bottom) — a child that
        /// reaches it is "bottom anchored" and shrinks by the bar height,
        /// so the sheet area no longer overlaps the status bar.
        /// </summary>
        private static List<ChildRect> SelectShift(List<ChildRect> children, int clientHeight,
            int ribbonBottom, out int bottomEdge)
        {
            bottomEdge = clientHeight;
            foreach (ChildRect c in children)
            {
                if (c.Visible && c.Bottom >= clientHeight - 2 && c.Height < 40 && c.Y < bottomEdge)
                    bottomEdge = c.Y;
            }
            var shift = new List<ChildRect>();
            foreach (ChildRect c in children)
            {
                if (!c.Visible) continue;
                if (c.Y < ribbonBottom - 2) continue;
                if (c.Bottom >= clientHeight - 2 && c.Height < 40) continue;
                shift.Add(c);
            }
            return shift;
        }

        // ---------------- Attach / Maintain / Restore ----------------

        /// <summary>
        /// Records and shifts the document-area children down by barHeight.
        /// Returns false (nothing shifted) when the host has no usable
        /// document child — caller falls back to the floating strip.
        /// </summary>
        // v2.4.7: why the last Attach returned false (shown in the log).
        private string _attachFail = "";

        // v2.5.1: File > Print / Open / Options (Backstage) is a visible,
        // (almost) full-height child at the top of the frame. Detected
        // POSITIVELY (never "no ribbon" alone: an auto-hidden ribbon must
        // not hide the bar). The bar hides itself while it is true.
        internal bool BackstageActive { get; private set; }
        private int _bsTick;

        internal bool RefreshHostState(IntPtr exclude)
        {
            if (!IsAttached || _aboveRibbon) { BackstageActive = false; return false; }
            int now = Environment.TickCount;
            if (_bsTick != 0 && unchecked(now - _bsTick) < 200) return BackstageActive;
            _bsTick = now;
            try
            {
                if (!IsWindow(_host) || !IsWindowVisible(_host)) { BackstageActive = false; return false; }
                RECT c;
                if (!GetClientRect(_host, out c)) return BackstageActive;
                int h = c.Bottom - c.Top;
                if (h <= 0) { BackstageActive = false; return false; }
                bool found = false;
                foreach (ChildRect r in EnumerateDirectChildren(_host, exclude))
                {
                    if (r.Visible && r.Y <= 4 && (r.Bottom - r.Y) >= h * 0.8) { found = true; break; }
                }
                BackstageActive = found;
            }
            catch (Exception) { /* keep the previous answer */ }
            return BackstageActive;
        }
        private bool _transientLogged;   // v2.5.0: one log line per Backstage episode
        internal string LastAttachFailure { get { return _attachFail; } }

        // v2.5.2: true when the last Attach failure is a passing host state
        // (minimized, no ribbon yet / Backstage, layout not ready) — the bar
        // must retry, NOT fall back to the floating strip for good.
        private bool _attachFailTransient;
        internal bool AttachFailureIsTransient { get { return _attachFailTransient; } }

        public bool Attach(IntPtr host, int barHeight, IntPtr exclude, bool aboveRibbon)
        {
            _attachFail = "";
            _attachFailTransient = false;
            if (host == IntPtr.Zero || !IsWindow(host)) { _attachFail = "host window invalid"; return false; }
            try
            {
                RECT client;
                if (!GetClientRect(host, out client)) { _attachFail = "GetClientRect failed"; _attachFailTransient = true; return false; }
                int clientWidth = client.Right - client.Left;
                int clientHeight = client.Bottom - client.Top;
                if (clientWidth <= 0 || clientHeight <= 0)
                {
                    _attachFailTransient = true;
                    _attachFail = "empty client area " + clientWidth + "x" + clientHeight + " (window minimized?)";
                    return false;
                }

                // v2.3 fast path: reuse the recorded layout for this
                // window when it is provably unchanged.
                if (TryUseCachedLayout(host, barHeight, aboveRibbon, clientWidth, clientHeight))
                {
                    Apply(barHeight);
                    return true;
                }

                List<ChildRect> children = EnumerateDirectChildren(host, exclude);
                if (children.Count == 0) { _attachFail = "no direct child windows"; _attachFailTransient = true; return false; }

                int ribbonBottom = aboveRibbon ? 0 : ComputeRibbonBottom(children, clientHeight);
                if (!aboveRibbon && ribbonBottom <= 0)
                {
                    _attachFailTransient = true;
                    _attachFail = "no ribbon visible (Backstage / print preview?)";
                    return false;
                }
                LogWindowTree(host, children, ribbonBottom);

                // Pick the children to shift.
                var shift = new List<ChildRect>();
                int bottomEdge = clientHeight;
                if (aboveRibbon)
                {
                    shift.AddRange(children);
                }
                else
                {
                    shift = SelectShift(children, clientHeight, ribbonBottom, out bottomEdge);
                }
                if (shift.Count == 0)
                {
                    _attachFailTransient = true;
                    _attachFail = "no document children to shift (children=" + children.Count
                        + ", ribbonBottom=" + ribbonBottom + ", client " + clientWidth + "x" + clientHeight + ")";
                    return false;
                }

                _docChildren.Clear();
                foreach (ChildRect c in shift)
                {
                    _docChildren.Add(new ChildInfo
                    {
                        Hwnd = c.Hwnd,
                        X = c.X,
                        Y = c.Y,
                        Width = c.Width,
                        Height = c.Height,
                        RightAnchored = c.Right >= clientWidth - 2,
                        BottomAnchored = c.Bottom >= bottomEdge - 2
                    });
                }

                _host = host;
                _barHeight = barHeight;
                _aboveRibbon = aboveRibbon;
                BarY = ribbonBottom;
                _origClientWidth = clientWidth;
                _origClientHeight = clientHeight;
                _lastClientWidth = clientWidth;
                _lastClientHeight = clientHeight;

                StoreCache(host, ribbonBottom, clientWidth, clientHeight, barHeight, aboveRibbon);

                Apply(barHeight);
                return true;
            }
            catch (Exception ex)
            {
                _attachFail = "exception " + ex.GetType().Name;
                _host = IntPtr.Zero;
                _docChildren.Clear();
                return false;
            }
        }

        // ---------------- Layout cache (v2.3) ----------------

        private void StoreCache(IntPtr host, int barY, int clientWidth, int clientHeight, int barHeight, bool aboveRibbon)
        {
            var copy = new List<ChildInfo>();
            foreach (ChildInfo c in _docChildren)
            {
                copy.Add(new ChildInfo
                {
                    Hwnd = c.Hwnd,
                    X = c.X,
                    Y = c.Y,
                    Width = c.Width,
                    Height = c.Height,
                    RightAnchored = c.RightAnchored,
                    BottomAnchored = c.BottomAnchored
                });
            }
            if (_layoutCache.Count > 16) _layoutCache.Clear();
            _layoutCache[host] = new CachedLayout
            {
                Children = copy,
                BarY = barY,
                ClientWidth = clientWidth,
                ClientHeight = clientHeight,
                BarHeight = barHeight,
                AboveRibbon = aboveRibbon
            };
        }

        /// <summary>
        /// Validates and adopts the cached layout for a host window.
        /// Every recorded child must still exist, still be a direct child
        /// of the host, and still sit at its recorded Y (unshifted, after
        /// a Restore) or at recorded Y + barHeight (still shifted). Any
        /// doubt returns false and the caller does the full enumeration.
        /// </summary>
        private bool TryUseCachedLayout(IntPtr host, int barHeight, bool aboveRibbon, int clientWidth, int clientHeight)
        {
            CachedLayout cached;
            if (!_layoutCache.TryGetValue(host, out cached)) return false;
            if (cached.BarHeight != barHeight || cached.AboveRibbon != aboveRibbon) return false;
            if (cached.ClientWidth != clientWidth || cached.ClientHeight != clientHeight) return false;
            if (cached.Children.Count == 0) return false;

            var origin = new POINT { X = 0, Y = 0 };
            if (!ClientToScreen(host, ref origin)) return false;

            foreach (ChildInfo c in cached.Children)
            {
                if (!IsWindow(c.Hwnd)) return false;
                if (GetParent(c.Hwnd) != host) return false;
                RECT wr;
                if (!GetWindowRect(c.Hwnd, out wr)) return false;
                int y = wr.Top - origin.Y;
                if (y != c.Y && y != c.Y + barHeight) return false;
            }

            _docChildren.Clear();
            foreach (ChildInfo c in cached.Children)
            {
                _docChildren.Add(new ChildInfo
                {
                    Hwnd = c.Hwnd,
                    X = c.X,
                    Y = c.Y,
                    Width = c.Width,
                    Height = c.Height,
                    RightAnchored = c.RightAnchored,
                    BottomAnchored = c.BottomAnchored
                });
            }
            _host = host;
            _barHeight = barHeight;
            _aboveRibbon = aboveRibbon;
            BarY = cached.BarY;
            _origClientWidth = clientWidth;
            _origClientHeight = clientHeight;
            _lastClientWidth = clientWidth;
            _lastClientHeight = clientHeight;
            return true;
        }

        /// <summary>
        /// Re-applies the shift when the host client size or the ribbon
        /// height changed. Call every timer tick while attached.
        /// exclude = the tab bar handle (so it is not counted as a
        /// top-docked child when recomputing the ribbon bottom).
        /// v2.3: cheap by default — the per-tick cost is one GetClientRect;
        /// the full child enumeration (for ribbon-height changes, e.g.
        /// ribbon collapse) runs only when the size changed or every
        /// 10th call (~1.5 s at the old cadence, ~15 s at watchdog
        /// cadence is fine because size changes are caught immediately).
        /// </summary>
        public void Maintain(IntPtr exclude)
        {
            if (!IsAttached) return;
            try
            {
                if (!IsWindow(_host)) return;
                // v2.3.7: a frame we hid (inactive document) has stale,
                // never-laid-out geometry; maintaining it made v2.3.6
                // rebuild its layout every second (live log: a
                // "Dock tree" pair per switch). Maintain only visible frames.
                if (!IsWindowVisible(_host)) return;
                RECT client;
                if (!GetClientRect(_host, out client)) return;
                int w = client.Right - client.Left;
                int h = client.Bottom - client.Top;
                // v2.4.8: a MINIMIZED frame has a 0x0 client area. The live log
                // (30 Nov 15:21) showed Maintain treating that as a resize and
                // rebuilding the layout every 15 s — "re-attach FAILED (empty
                // client area 0x0 (window minimized?))" — and, before v2.4.7's
                // rollback, leaving the formula bar under the tab bar after
                // minimize/restore. Leave the recorded layout untouched.
                if (w <= 0 || h <= 0) return;

                bool sizeChanged = w != _lastClientWidth || h != _lastClientHeight;
                _maintainCalls++;

                // v2.3.2 POSITION INVARIANT (the "row 1 hides under
                // the bar" defect): every shifted document child must
                // sit exactly at recorded Y + barHeight. Excel re-lays
                // out its children on scroll-to-top / activation /
                // resize / formula-bar changes and can move the
                // document child back UP under the bar; the old code
                // only re-applied on size or ribbon-height changes, so
                // the overlap persisted. The check itself is cheap —
                // one GetWindowRect per recorded child (usually one) —
                // and runs on every (already throttled) Maintain; only
                // a real deviation triggers a corrective Apply (a
                // single SetWindowPos per child, no repaint storm).
                bool deviated = false;
                var origin = new POINT { X = 0, Y = 0 };
                if (ClientToScreen(_host, ref origin))
                {
                    foreach (ChildInfo c in _docChildren)
                    {
                        if (!IsWindow(c.Hwnd)) continue;
                        RECT wr;
                        if (!GetWindowRect(c.Hwnd, out wr)) continue;
                        int actualY = wr.Top - origin.Y;
                        if (Math.Abs(actualY - (c.Y + _barHeight)) > 2) { deviated = true; break; }
                        if (c.BottomAnchored
                            && (wr.Bottom - origin.Y) > c.Y + c.Height + (h - _origClientHeight) + 2) { deviated = true; break; }
                    }
                }

                if (!sizeChanged && !deviated && (_maintainCalls % 10) != 0) return;

                // v2.3.6: the set of visible children below the ribbon
                // changed (formula bar hidden/shown, a task pane opened).
                // The recorded layout is stale — un-shift what we moved
                // and rebuild it from the host's current layout.
                if (!_aboveRibbon && (deviated || (_maintainCalls % 10) == 0) && ShiftSetChanged(exclude, h))
                {
                    Reattach(exclude);
                    return;
                }

                int ribbonBottom = BarY;
                if (!_aboveRibbon)
                {
                    ribbonBottom = ComputeRibbonBottom(EnumerateDirectChildren(_host, exclude), h);
                    if (ribbonBottom <= 0)
                    {
                        // v2.5.0: transient host state (Backstage etc.): keep
                        // the recorded layout, never rebuild around it.
                        if (!_transientLogged)
                        {
                            _transientLogged = true;
                            RibbonLog.Write("Dock: no ribbon visible in frame 0x" + _host.ToString("X")
                                + " (Backstage / print preview?); layout left untouched");
                        }
                        return;
                    }
                    _transientLogged = false;
                }

                // The top-docked area changed height (formula bar
                // expanded/collapsed, ribbon collapse): the document
                // children's NATURAL tops (and, for bottom-anchored
                // children, heights) move with it, so shift the
                // recorded layout by the same delta before re-applying
                // — otherwise we would fight the host's new layout
                // with stale coordinates. Only the document children
                // are in _docChildren: the formula bar and its
                // container are never shifted (Attach's selection
                // excludes them), so they can never be pushed down
                // over the document.
                int delta = ribbonBottom - BarY;
                if (delta != 0)
                {
                    foreach (ChildInfo c in _docChildren)
                    {
                        c.Y += delta;
                        if (c.BottomAnchored)
                        {
                            c.Height -= delta;
                            if (c.Height < 0) c.Height = 0;
                        }
                    }
                    BarY = ribbonBottom;
                    _layoutCache.Remove(_host);
                }

                if (!sizeChanged && !deviated && delta == 0) return;
                _lastClientWidth = w;
                _lastClientHeight = h;
                Apply(_barHeight);

                if (deviated && delta == 0)
                {
                    _corrections++;
                    if (_corrections == 1 || (_corrections % 25) == 0)
                    {
                        RibbonLog.Write("Dock invariant: re-applied document shift after host re-layout (corrections="
                            + _corrections + ")");
                    }
                }
            }
            catch (Exception) { /* Next tick retries. */ }
        }

        /// <summary>
        /// v2.3.9 FAST PROBE: true when the host has moved/resized any
        /// shifted child or its own client area since our last layout —
        /// e.g. Excel re-laying out the formula bar when a cell enters
        /// edit mode. One GetWindowRect per recorded child (3-4 calls);
        /// cheap enough to run every ~40 ms on the active frame, which
        /// is what makes the correction near-instant instead of waiting
        /// for the 1.5 s watchdog.
        /// </summary>
        public bool QuickDeviationCheck()
        {
            if (!IsAttached) return false;
            try
            {
                if (!IsWindow(_host) || !IsWindowVisible(_host)) return false;
                RECT client;
                if (!GetClientRect(_host, out client)) return false;
                if (client.Right - client.Left <= 0 || client.Bottom - client.Top <= 0) return false; // v2.4.8: minimized
                if (client.Right - client.Left != _lastClientWidth
                    || client.Bottom - client.Top != _lastClientHeight) return true;
                var origin = new POINT { X = 0, Y = 0 };
                if (!ClientToScreen(_host, ref origin)) return false;
                foreach (ChildInfo c in _docChildren)
                {
                    if (!IsWindow(c.Hwnd)) continue;
                    RECT wr;
                    if (!GetWindowRect(c.Hwnd, out wr)) continue;
                    if (Math.Abs((wr.Top - origin.Y) - (c.Y + _barHeight)) > 2) return true;
                    // v2.4.9: a bottom-anchored window running past its expected
                    // bottom hides the sheet tabs / scroll bar under the status bar.
                    if (c.BottomAnchored
                        && (wr.Bottom - origin.Y) > c.Y + c.Height + (client.Bottom - client.Top - _origClientHeight) + 2) return true;
                }
            }
            catch (Exception) { /* next tick */ }
            return false;
        }

        /// <summary>
        /// v2.4.2: true while the host shows its normal chrome (a visible
        /// top-docked child = the ribbon). False in transient host states
        /// such as Excel's Backstage view (File &gt; Options): the ribbon and
        /// sheet area are hidden there, and the bar must NOT be "healed"
        /// or re-laid-out on top of it (the live log showed five
        /// self-heal re-docks in six seconds while the Options dialog was open).
        /// </summary>
        public static bool HasVisibleTopDocked(IntPtr host, IntPtr exclude)
        {
            try
            {
                if (host == IntPtr.Zero || !IsWindow(host)) return false;
                RECT hc;
                int hh = GetClientRect(host, out hc) ? hc.Bottom - hc.Top : 0;
                return ComputeRibbonBottom(EnumerateDirectChildren(host, exclude), hh) > 0;
            }
            catch (Exception) { return true; }
        }

        private bool ShiftSetChanged(IntPtr exclude, int clientHeight)
        {
            try
            {
                List<ChildRect> children = EnumerateDirectChildren(_host, exclude);
                int rb = ComputeRibbonBottom(children, clientHeight);
                if (rb <= 0) return false; // transient host state (Backstage etc.): keep the recorded layout
                int edge;
                List<ChildRect> now = SelectShift(children, clientHeight, rb, out edge);
                if (now.Count == 0) return false;
                if (now.Count != _docChildren.Count) return true;
                foreach (ChildRect c in now)
                {
                    bool found = false;
                    foreach (ChildInfo d in _docChildren)
                    {
                        if (d.Hwnd == c.Hwnd) { found = true; break; }
                    }
                    if (!found) return true;
                }
                return false;
            }
            catch (Exception) { return false; }
        }

        /// <summary>Moves back only the children still sitting at their shifted place, then runs the full Attach again.</summary>
        private void Reattach(IntPtr exclude)
        {
            IntPtr host = _host;
            int bar = _barHeight;
            bool above = _aboveRibbon;
            // v2.4.7: keep the previous layout so a failed rebuild can be rolled back.
            var savedChildren = new List<ChildInfo>(_docChildren);
            int savedBarY = BarY;
            int savedOrigW = _origClientWidth, savedOrigH = _origClientHeight;
            int savedLastW = _lastClientWidth, savedLastH = _lastClientHeight;
            try
            {
                var origin = new POINT { X = 0, Y = 0 };
                if (ClientToScreen(host, ref origin))
                {
                    foreach (ChildInfo c in _docChildren)
                    {
                        if (!IsWindow(c.Hwnd)) continue;
                        RECT wr;
                        if (!GetWindowRect(c.Hwnd, out wr)) continue;
                        int actualY = wr.Top - origin.Y;
                        if (Math.Abs(actualY - (c.Y + bar)) > 2) continue; // host already moved it
                        int height = wr.Bottom - wr.Top;
                        if (c.BottomAnchored) height += bar;
                        _bypass++;
                        try
                        {
                            SetWindowPos(c.Hwnd, IntPtr.Zero, wr.Left - origin.X, actualY - bar,
                                wr.Right - wr.Left, height, SWP_NOZORDER | SWP_NOACTIVATE);
                        }
                        finally { _bypass--; }
                    }
                }
            }
            catch (Exception) { /* Attach below rebuilds from whatever is there. */ }
            UnhookChildren();
            _fbState = -1;
            _layoutCache.Remove(host);
            _docChildren.Clear();
            _host = IntPtr.Zero;
            if (!Attach(host, bar, exclude, above))
            {
                // v2.4.5 logged this; v2.4.7 ROLLS BACK: the children were
                // just un-shifted (formula bar and sheet back under the tab
                // bar), so put the previous layout straight back instead of
                // waiting for the bar's recovery retry. Live log 30 Nov
                // 15:04: the FIRST frame's rebuild failed, 32 s uncovered.
                string why = _attachFail;
                _docChildren.Clear();
                _docChildren.AddRange(savedChildren);
                _host = host;
                _barHeight = bar;
                _aboveRibbon = above;
                BarY = savedBarY;
                _origClientWidth = savedOrigW; _origClientHeight = savedOrigH;
                _lastClientWidth = savedLastW; _lastClientHeight = savedLastH;
                try { Apply(bar); } catch (Exception) { /* next Maintain retries */ }
                RibbonLog.Write("Dock: re-attach FAILED for host 0x" + host.ToString("X")
                    + " (" + why + "); rolled back to the previous layout");
            }
        }

        /// <summary>Current host client width (0 when not attached).</summary>
        public int HostClientWidth
        {
            get
            {
                if (!IsAttached) return 0;
                try
                {
                    RECT client;
                    if (GetClientRect(_host, out client)) return client.Right - client.Left;
                }
                catch (Exception) { /* fall through */ }
                return 0;
            }
        }

        /// <summary>Restores every shifted child to its (size-adjusted) original layout and forgets the host.</summary>
        public void Restore()
        {
            if (!IsAttached) return;
            try { Apply(0); }
            catch (Exception) { /* Host may already be gone. */ }
            UnhookChildren();
            _host = IntPtr.Zero;
            _docChildren.Clear();
        }

        private void Apply(int offsetY)
        {
            int deltaW = _lastClientWidth - _origClientWidth;
            int deltaH = _lastClientHeight - _origClientHeight;
            if (offsetY != 0) HookChildren();
            foreach (ChildInfo child in _docChildren)
            {
                try
                {
                    if (!IsWindow(child.Hwnd)) continue;
                    int width = child.Width + (child.RightAnchored ? deltaW : 0);
                    int height = child.Height + (child.BottomAnchored ? deltaH - offsetY : 0);
                    if (width < 0) width = 0;
                    if (height < 0) height = 0;
                    _bypass++;
                    try
                    {
                        SetWindowPos(child.Hwnd, IntPtr.Zero, child.X, child.Y + offsetY,
                            width, height, SWP_NOZORDER | SWP_NOACTIVATE);
                    }
                    finally { _bypass--; }
                }
                catch (Exception) { /* Skip a child that vanished. */ }
            }
        }
    }
}
