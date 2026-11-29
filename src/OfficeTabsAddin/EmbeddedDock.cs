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

        /// <summary>
        /// Re-applies the shift when the host client size or the ribbon
        /// height changed. Call every timer tick while attached.
        /// exclude = the tab bar handle (so it is not counted as a
        /// top-docked child when recomputing the ribbon bottom).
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

                int ribbonBottom = BarY;
                if (!_aboveRibbon)
                {
                    ribbonBottom = ComputeRibbonBottom(EnumerateDirectChildren(_host, exclude));
                }

                if (w == _lastClientWidth && h == _lastClientHeight && ribbonBottom == BarY) return;
                _lastClientWidth = w;
                _lastClientHeight = h;
                BarY = ribbonBottom;
                Apply(_barHeight);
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
