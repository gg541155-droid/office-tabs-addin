// Connect.cs
// Original clean-room code for the "Office Tabs" add-in.
//
// Shared COM add-in entry point. Office loads this class because the
// registry (written by Install.ps1 / RegAsm) points the ProgId
// "OfficeTabsAddin.Connect" at this class, with LoadBehavior = 3 under
//   HKCU\Software\Microsoft\Office\<Excel|Word>\Addins / <PowerPoint>\Addins
//
// Lifecycle (IDTExtensibility2):
//   OnConnection      -> remember the host Application, build adapter + tab bar
//   OnStartupComplete -> start the docking/refresh timer and the Ctrl+Tab hook
//   OnBeginShutdown / OnDisconnection -> stop everything, release COM objects
//
// TODO (v2, intentionally deferred - see craft-study/STUDY.md):
// True single-frame behaviour would re-parent each document window under
// one frame window with SetParent/WS_CHILD. That is fragile across Office
// versions, so v1 docks a tab strip on the host window and activates the
// real document windows instead.

using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Win32;

namespace OfficeTabsAddin
{
    [ComVisible(true)]
    [Guid("540D1B64-046E-41C5-84C0-A5F1D0A3DAFF")]
    [ProgId("OfficeTabsAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class Connect : IDTExtensibility2
    {
        private object _application;
        private HostAdapter _adapter;
        private TabSettings _settings;
        private TabBarForm _tabBar;
        private Timer _timer;
        private int _tickCount;
        private IntPtr _lastDockHandle = IntPtr.Zero;

        // Low-level keyboard hook state (for Ctrl+Tab / Ctrl+Shift+Tab).
        private IntPtr _hookHandle;
        private LowLevelKeyboardProc _hookProc; // keep the delegate alive

        public Connect()
        {
        }

        // ------------------------------------------------------------------
        // IDTExtensibility2
        // ------------------------------------------------------------------

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            _application = application;
            _settings = TabSettings.Load();
            _adapter = new HostAdapter(application);

            if (_adapter.Kind == HostKind.Unknown)
            {
                return; // Not a host we support; stay inert.
            }

            _tabBar = new TabBarForm(_adapter, _settings);
            if (_settings.Visible)
            {
                _tabBar.Show();
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            StopTimerAndHook();

            if (_tabBar != null)
            {
                try { _tabBar.Close(); } catch (Exception) { /* shutting down anyway */ }
                _tabBar.Dispose();
                _tabBar = null;
            }

            if (_adapter != null)
            {
                _adapter.Release();
                _adapter = null;
            }

            _application = null;
        }

        public void OnAddInsUpdate(ref Array custom)
        {
            // Nothing to do: there are no companion add-ins to react to.
        }

        public void OnStartupComplete(ref Array custom)
        {
            if (_adapter == null || _adapter.Kind == HostKind.Unknown) return;

            _timer = new Timer();
            _timer.Interval = 150; // polling interval for docking (documented trade-off)
            _timer.Tick += OnTimerTick;
            _timer.Start();

            InstallKeyboardHook();
        }

        public void OnBeginShutdown(ref Array custom)
        {
            StopTimerAndHook();
        }

        // ------------------------------------------------------------------
        // Timer: dock the strip to the host window, refresh tabs periodically
        // ------------------------------------------------------------------

        private void OnTimerTick(object sender, EventArgs e)
        {
            if (_tabBar == null || _adapter == null) return;
            try
            {
                _tickCount++;

                // v1.1: dock to the ACTIVE document's own window (SDI hosts
                // give every workbook/document its own top-level window);
                // Application.Hwnd is only a fallback. Tab clicks call
                // Activate() on another document, so the very next tick
                // re-docks to the newly active window via this same path —
                // RefreshTabs/Cycle go through Activate() too.
                IntPtr handle = _adapter.GetActiveDocumentWindowHandle();
                if (handle == IntPtr.Zero) handle = _adapter.GetHostWindowHandle();
                _tabBar.DockToHost(handle);

                bool windowChanged = handle != IntPtr.Zero && handle != _lastDockHandle;
                if (handle != IntPtr.Zero) _lastDockHandle = handle;

                // Refresh the document list roughly every 750 ms (5 ticks),
                // plus immediately when the active window changed, plus the
                // signature check inside RefreshTabs keeps it cheap.
                if (_tickCount % 5 == 0 || windowChanged)
                {
                    _tabBar.RefreshTabs(false);
                }
            }
            catch (Exception)
            {
                // A transient COM error must never crash the host.
            }
        }

        private void StopTimerAndHook()
        {
            if (_timer != null)
            {
                _timer.Stop();
                _timer.Tick -= OnTimerTick;
                _timer.Dispose();
                _timer = null;
            }
            UninstallKeyboardHook();
        }

        // ------------------------------------------------------------------
        // Ctrl+Tab / Ctrl+Shift+Tab via a low-level keyboard hook.
        // The host owns keyboard focus, so the tab bar form itself would
        // never see these keys; a WH_KEYBOARD_LL hook is the standard way
        // for an in-process add-in to observe them.
        // ------------------------------------------------------------------

        private const int WH_KEYBOARD_LL = 13;
        private const int WM_KEYDOWN = 0x0100;
        private const int WM_SYSKEYDOWN = 0x0104;
        private const int VK_TAB = 0x09;
        private const int VK_CONTROL = 0x11;
        private const int VK_SHIFT = 0x10;

        private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        private void InstallKeyboardHook()
        {
            if (_hookHandle != IntPtr.Zero) return;
            _hookProc = HookCallback;
            _hookHandle = SetWindowsHookEx(WH_KEYBOARD_LL, _hookProc, GetModuleHandle(null), 0);
        }

        private void UninstallKeyboardHook()
        {
            if (_hookHandle != IntPtr.Zero)
            {
                UnhookWindowsHookEx(_hookHandle);
                _hookHandle = IntPtr.Zero;
            }
            _hookProc = null;
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && (wParam.ToInt32() == WM_KEYDOWN || wParam.ToInt32() == WM_SYSKEYDOWN))
                {
                    int vkCode = Marshal.ReadInt32(lParam);
                    bool ctrlDown = (GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0;
                    if (vkCode == VK_TAB && ctrlDown && _tabBar != null)
                    {
                        bool shiftDown = (GetAsyncKeyState(VK_SHIFT) & 0x8000) != 0;
                        _tabBar.Cycle(!shiftDown);
                        return new IntPtr(1); // handled: swallow the keystroke
                    }
                }
            }
            catch (Exception)
            {
                // Never break the host's keyboard processing.
            }
            return CallNextHookEx(_hookHandle, nCode, wParam, lParam);
        }

        // ------------------------------------------------------------------
        // COM registration helpers.
        // RegAsm creates the CLSID/InprocServer32 keys from the attributes
        // above; these callbacks additionally write the per-host Office
        // Addins keys with LoadBehavior = 3 when registration runs in the
        // current user's context. Install.ps1 writes the same keys, so the
        // add-in still loads if RegAsm ran elevated for another user.
        // ------------------------------------------------------------------

        private static readonly string[] HostNames = { "Excel", "Word", "PowerPoint" };

        [ComRegisterFunction]
        public static void RegisterServer(Type type)
        {
            try
            {
                foreach (string host in HostNames)
                {
                    string path = @"Software\Microsoft\Office\" + host + @"\Addins\OfficeTabsAddin.Connect";
                    using (RegistryKey key = Registry.CurrentUser.CreateSubKey(path))
                    {
                        if (key == null) continue;
                        key.SetValue("FriendlyName", "Office Tabs", RegistryValueKind.String);
                        key.SetValue("Description", "Browser-style tabs for Office documents (original clean-room add-in).", RegistryValueKind.String);
                        key.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                        key.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
                    }
                }
            }
            catch (Exception)
            {
                // Install.ps1 performs the same registration as a fallback.
            }
        }

        [ComUnregisterFunction]
        public static void UnregisterServer(Type type)
        {
            try
            {
                foreach (string host in HostNames)
                {
                    string path = @"Software\Microsoft\Office\" + host + @"\Addins";
                    Registry.CurrentUser.DeleteSubKeyTree(path + @"\OfficeTabsAddin.Connect", false);
                }
            }
            catch (Exception)
            {
                // Uninstall.ps1 performs the same cleanup as a fallback.
            }
        }
    }
}
