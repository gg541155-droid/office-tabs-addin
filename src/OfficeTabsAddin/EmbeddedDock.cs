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

        // ---------------- Enumeration ----------------

        private sealed class ChildRect
        {
            public IntPtr Hwnd;
            public int X, Y, Width, Height;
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
                        Height = h
                    });
                }
                catch (Exception) { /* Skip a child that misbehaves. */ }
                return true;
            }, IntPtr.Zero);
            return result;
        }

        private static int ComputeRibbonBottom(List<ChildRect> children)
        {
            int bottom = 0;
            foreach (ChildRect c in children)
            {
                if (c.Y <= 4 && c.Bottom > bottom) bottom = c.Bottom;
            }
            return bottom;
        }

        // ---------------- Attach / Maintain / Restore ----------------

        /// <summary>
        /// Records and shifts the document-area children down by barHeight.
        /// Returns false (nothing shifted) when the host has no usable
        /// document child — caller falls back to the floating strip.
        /// </summary>
        public bool Attach(IntPtr host, int barHeight, IntPtr exclude, bool aboveRibbon)
        {
            if (host == IntPtr.Zero || !IsWindow(host)) return false;
            try
            {
                RECT client;
                if (!GetClientRect(host, out client)) return false;
                int clientWidth = client.Right - client.Left;
                int clientHeight = client.Bottom - client.Top;
                if (clientWidth <= 0 || clientHeight <= 0) return false;

                // v2.3 fast path: reuse the recorded layout for this
                // window when it is provably unchanged.
                if (TryUseCachedLayout(host, barHeight, aboveRibbon, clientWidth, clientHeight))
                {
                    Apply(barHeight);
                    return true;
                }

                List<ChildRect> children = EnumerateDirectChildren(host, exclude);
                if (children.Count == 0) return false;

                int ribbonBottom = aboveRibbon ? 0 : ComputeRibbonBottom(children);

                // Pick the children to shift.
                var shift = new List<ChildRect>();
                if (aboveRibbon)
                {
                    shift.AddRange(children);
                }
                else
                {
                    ChildRect largest = null;
                    foreach (ChildRect c in children)
                    {
                        if (c.Y < ribbonBottom - 2) continue;
                        bool smallBottomBar = c.Bottom >= clientHeight - 2 && c.Height < 40;
                        if (smallBottomBar) continue;
                        if (largest == null || c.Area > largest.Area) largest = c;
                        if (c.Height >= (clientHeight - ribbonBottom) / 2) shift.Add(c);
                    }
                    if (largest != null && !shift.Contains(largest)) shift.Add(largest);
                }
                if (shift.Count == 0) return false;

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
                        BottomAnchored = c.Bottom >= clientHeight - 2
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
            catch (Exception)
            {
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
                RECT client;
                if (!GetClientRect(_host, out client)) return;
                int w = client.Right - client.Left;
                int h = client.Bottom - client.Top;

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
                    }
                }

                if (!sizeChanged && !deviated && (_maintainCalls % 10) != 0) return;

                int ribbonBottom = BarY;
                if (!_aboveRibbon)
                {
                    ribbonBottom = ComputeRibbonBottom(EnumerateDirectChildren(_host, exclude));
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
            _host = IntPtr.Zero;
            _docChildren.Clear();
        }

        private void Apply(int offsetY)
        {
            int deltaW = _lastClientWidth - _origClientWidth;
            int deltaH = _lastClientHeight - _origClientHeight;
            foreach (ChildInfo child in _docChildren)
            {
                try
                {
                    if (!IsWindow(child.Hwnd)) continue;
                    int width = child.Width + (child.RightAnchored ? deltaW : 0);
                    int height = child.Height + (child.BottomAnchored ? deltaH - offsetY : 0);
                    if (width < 0) width = 0;
                    if (height < 0) height = 0;
                    SetWindowPos(child.Hwnd, IntPtr.Zero, child.X, child.Y + offsetY,
                        width, height, SWP_NOZORDER | SWP_NOACTIVATE);
                }
                catch (Exception) { /* Skip a child that vanished. */ }
            }
        }
    }
}
