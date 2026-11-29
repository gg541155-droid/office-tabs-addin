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
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Win32;

namespace OfficeTabsAddin
{
    [ComVisible(true)]
    [Guid("540D1B64-046E-41C5-84C0-A5F1D0A3DAFF")]
    [ProgId("OfficeTabsAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _application;
        private HostAdapter _adapter;
        private TabSettings _settings;
        private TabBarForm _tabBar;
        private Timer _timer;
        private int _tickCount;
        private IntPtr _lastDockHandle = IntPtr.Zero;
        private IRibbonUI _ribbonUi;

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
            _tabBar.FavoritesChanged += delegate { InvalidateRibbon(); };
            if (_settings.Visible)
            {
                _tabBar.Show();
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            StopTimerAndHook();

            // Safety: never leave a document window hidden behind us.
            try { if (_adapter != null) _adapter.UnhideAll(); } catch (Exception) { /* shutting down anyway */ }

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

        // ------------------------------------------------------------------
        // IRibbonExtensibility (v2): our own "Office Tabs" ribbon tab.
        // The ribbon is only a control surface over the same state the
        // tab bar uses (_settings / _tabBar / _adapter). If a host does
        // not load the customUI, the tab bar remains fully functional.
        // ------------------------------------------------------------------

        public string GetCustomUI(string RibbonID)
        {
            return RibbonXml;
        }

        private const string RibbonXml =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\" onLoad=\"Ribbon_OnLoad\">" +
            "<ribbon><tabs>" +
            "<tab id=\"OfficeTabsTab\" label=\"Office Tabs\" insertAfterMso=\"TabHome\">" +
            "<group id=\"OfficeTabsBarGroup\" label=\"Tab Bar\">" +
            "<toggleButton id=\"btnToggleBar\" label=\"Show Tab Bar\" size=\"large\" imageMso=\"HappyFace\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_ToggleBar\" />" +
            "<button id=\"btnNewDoc\" label=\"New Document\" size=\"large\" imageMso=\"FileNew\" onAction=\"Ribbon_New\" />" +
            "<button id=\"btnSaveAll\" label=\"Save All\" size=\"large\" imageMso=\"FileSave\" onAction=\"Ribbon_SaveAll\" />" +
            "<button id=\"btnCloseAll\" label=\"Close All\" size=\"large\" imageMso=\"FileClose\" onAction=\"Ribbon_CloseAll\" />" +
            "</group>" +
            "<group id=\"OfficeTabsLookGroup\" label=\"Look &amp; Position\">" +
            "<toggleButton id=\"btnStyleNew\" label=\"New Style\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_StyleNew\" />" +
            "<toggleButton id=\"btnStyleClassic\" label=\"Classic Style\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_StyleClassic\" />" +
            "<toggleButton id=\"btnAboveRibbon\" label=\"Bar Above Ribbon\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Placement\" />" +
            "<toggleButton id=\"btnWrapText\" label=\"Wrap Tab Text\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_WrapText\" />" +
            "<toggleButton id=\"btnReminder\" label=\"Close Windows Reminder\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Reminder\" />" +
            "<editBox id=\"edtTabWidth\" label=\"Tab Width\" getText=\"Ribbon_GetTabWidth\" onChange=\"Ribbon_TabWidthChanged\" />" +
            "<menu id=\"mnuTabColor\" label=\"Selected Tab Color\">" +
            "<button id=\"btnColorDefault\" label=\"Default\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorBlue\" label=\"Blue\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorGreen\" label=\"Green\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorOrange\" label=\"Orange\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorPurple\" label=\"Purple\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorRed\" label=\"Red\" onAction=\"Ribbon_SetColor\" />" +
            "</menu>" +
            "<menu id=\"mnuTabShape\" label=\"Tab Shape\">" +
            "<toggleButton id=\"btnShape0\" label=\"Imitate Edge\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape1\" label=\"Imitate Chrome\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape2\" label=\"Right Angle\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape3\" label=\"Left Rounded\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape4\" label=\"Right Rounded\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "</menu>" +
            "<button id=\"btnSettings\" label=\"Settings / About\" imageMso=\"FileProperties\" onAction=\"Ribbon_Settings\" />" +
            "</group>" +
            "<group id=\"OfficeTabsFavGroup\" label=\"Favorites\">" +
            "<dynamicMenu id=\"mnuAddFavorites\" label=\"Add to Favorites\" size=\"large\" imageMso=\"Favorites\" getContent=\"Ribbon_FavAddContent\" />" +
            "<dynamicMenu id=\"mnuMyHostFavorites\" label=\"My Favorites\" size=\"large\" getLabel=\"Ribbon_FavHostLabel\" getContent=\"Ribbon_FavHostContent\" />" +
            "<dynamicMenu id=\"mnuMyOfficeFavorites\" label=\"My Office Favorites\" size=\"large\" getContent=\"Ribbon_FavOfficeContent\" />" +
            "<menu id=\"mnuBackup\" label=\"Backup\">" +
            "<button id=\"btnExportHostFav\" label=\"Export Host Favorites\" getLabel=\"Ribbon_FavExportHostLabel\" onAction=\"Ribbon_FavExportHost\" />" +
            "<button id=\"btnExportOfficeFav\" label=\"Export Office Favorites\" onAction=\"Ribbon_FavExportOffice\" />" +
            "<button id=\"btnImportFav\" label=\"Import Favorites\" onAction=\"Ribbon_FavImport\" />" +
            "</menu>" +
            "</group>" +
            "</tab>" +
            "</tabs></ribbon></customUI>";

        public void Ribbon_OnLoad(IRibbonUI ribbonUi)
        {
            _ribbonUi = ribbonUi;
        }

        public bool Ribbon_GetPressed(IRibbonControl control)
        {
            if (_settings == null) return false;
            switch (control.Id)
            {
                case "btnToggleBar": return _settings.Visible;
                case "btnStyleNew": return _settings.Style == TabStyle.New;
                case "btnStyleClassic": return _settings.Style == TabStyle.Classic;
                case "btnAboveRibbon": return _settings.Placement == BarPlacement.AboveRibbon;
                case "btnWrapText": return _settings.WrapTabText;
                case "btnReminder": return _settings.WarnOnCloseMultiple;
                case "btnShape0": return _settings.Shape == TabShape.Edge;
                case "btnShape1": return _settings.Shape == TabShape.Chrome;
                case "btnShape2": return _settings.Shape == TabShape.RightAngle;
                case "btnShape3": return _settings.Shape == TabShape.LeftRounded;
                case "btnShape4": return _settings.Shape == TabShape.RightRounded;
                default: return false;
            }
        }

        public void Ribbon_ToggleBar(IRibbonControl control, bool pressed)
        {
            if (_tabBar != null) _tabBar.SetBarVisible(pressed);
            else if (_settings != null) { _settings.Visible = pressed; _settings.Save(); }
        }

        public void Ribbon_New(IRibbonControl control)
        {
            if (_adapter != null) _adapter.CreateNew();
        }

        public void Ribbon_SaveAll(IRibbonControl control)
        {
            if (_adapter != null) _adapter.SaveAll();
        }

        public void Ribbon_CloseAll(IRibbonControl control)
        {
            if (_tabBar != null) { _tabBar.CloseAllWithReminder(); return; }
            if (_adapter == null) return;
            foreach (DocItem doc in _adapter.GetDocuments()) _adapter.Close(doc);
        }

        public void Ribbon_StyleNew(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.Style = TabStyle.New;
            _settings.Save();
            if (_tabBar != null) _tabBar.ApplySettings();
            InvalidateRibbon();
        }

        public void Ribbon_StyleClassic(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.Style = TabStyle.Classic;
            _settings.Save();
            if (_tabBar != null) _tabBar.ApplySettings();
            InvalidateRibbon();
        }

        public void Ribbon_Placement(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            // Toggle pressed = Above Ribbon; unpressed = Below Ribbon (default).
            _settings.Placement = pressed ? BarPlacement.AboveRibbon : BarPlacement.BelowRibbon;
            _settings.Save();
            if (_tabBar != null) _tabBar.ApplySettings();
            InvalidateRibbon();
        }

        public void Ribbon_Settings(IRibbonControl control)
        {
            if (_tabBar != null) _tabBar.ShowSettingsDialog();
            InvalidateRibbon();
        }

        public void Ribbon_WrapText(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.WrapTabText = pressed;
            _settings.Save();
            if (_tabBar != null) _tabBar.ApplySettings();
        }

        public void Ribbon_Reminder(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.WarnOnCloseMultiple = pressed;
            _settings.Save();
        }

        public string Ribbon_GetTabWidth(IRibbonControl control)
        {
            return _settings != null ? _settings.MaxTabWidth.ToString() : "250";
        }

        public void Ribbon_TabWidthChanged(IRibbonControl control, string text)
        {
            if (_settings == null) return;
            int width;
            if (int.TryParse(text, out width))
            {
                if (width < 84) width = 84;
                if (width > 500) width = 500;
                _settings.MaxTabWidth = width;
                _settings.Save();
                if (_tabBar != null) _tabBar.ApplySettings();
            }
            InvalidateRibbon();
        }

        public void Ribbon_SetColor(IRibbonControl control)
        {
            if (_settings == null) return;
            switch (control.Id)
            {
                case "btnColorBlue": _settings.SelectedTabColorName = "Blue"; break;
                case "btnColorGreen": _settings.SelectedTabColorName = "Green"; break;
                case "btnColorOrange": _settings.SelectedTabColorName = "Orange"; break;
                case "btnColorPurple": _settings.SelectedTabColorName = "Purple"; break;
                case "btnColorRed": _settings.SelectedTabColorName = "Red"; break;
                default: _settings.SelectedTabColorName = "Default"; break;
            }
            _settings.Save();
            if (_tabBar != null) _tabBar.ApplySettings();
        }

        public void Ribbon_Shape(IRibbonControl control, bool pressed)
        {
            if (_settings == null || !pressed) { InvalidateRibbon(); return; }
            switch (control.Id)
            {
                case "btnShape1": _settings.Shape = TabShape.Chrome; break;
                case "btnShape2": _settings.Shape = TabShape.RightAngle; break;
                case "btnShape3": _settings.Shape = TabShape.LeftRounded; break;
                case "btnShape4": _settings.Shape = TabShape.RightRounded; break;
                default: _settings.Shape = TabShape.Edge; break;
            }
            _settings.Save();
            if (_tabBar != null) _tabBar.ApplySettings();
            InvalidateRibbon();
        }

        // ------------------------------------------------------------------
        // v2.2 spec I: Favorites ribbon surface (dynamic menus).
        // Group buttons carry index-encoded ids (favH_g{i}_<action> /
        // favO_g{i}_<action>); the action handler resolves the index
        // back to the group name in the store.
        // ------------------------------------------------------------------

        private string HostLabel()
        {
            return _adapter != null ? _adapter.HostDisplayName : "Host";
        }

        private static string XmlEscape(string text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            return text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;")
                       .Replace("\"", "&quot;").Replace("'", "&apos;");
        }

        public string Ribbon_FavHostLabel(IRibbonControl control)
        {
            return "My " + HostLabel() + " Favorites";
        }

        public string Ribbon_FavExportHostLabel(IRibbonControl control)
        {
            return "Export " + HostLabel() + " Favorites";
        }

        public string Ribbon_FavAddContent(IRibbonControl control)
        {
            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\">");
            sb.Append("<button id=\"favAddHost\" label=\"Add to ").Append(XmlEscape(HostLabel())).Append(" Favorites\" onAction=\"Ribbon_FavAdd\" />");
            sb.Append("<button id=\"favAddHostAll\" label=\"Add All to ").Append(XmlEscape(HostLabel())).Append(" Favorites\" onAction=\"Ribbon_FavAdd\" />");
            sb.Append("<button id=\"favAddOffice\" label=\"Add to Office Favorites\" onAction=\"Ribbon_FavAdd\" />");
            sb.Append("<button id=\"favAddOfficeAll\" label=\"Add All to Office Favorites\" onAction=\"Ribbon_FavAdd\" />");
            sb.Append("</menu>");
            return sb.ToString();
        }

        public string Ribbon_FavHostContent(IRibbonControl control)
        {
            return _tabBar != null ? BuildFavGroupsMenuXml(_tabBar.HostScope, "favH") : BuildFavGroupsMenuXml(null, "favH");
        }

        public string Ribbon_FavOfficeContent(IRibbonControl control)
        {
            return BuildFavGroupsMenuXml(FavoritesStore.OfficeScope, "favO");
        }

        private string BuildFavGroupsMenuXml(string scope, string prefix)
        {
            var sb = new StringBuilder();
            sb.Append("<menu xmlns=\"http://schemas.microsoft.com/office/2006/01/customui\">");
            List<FavGroupData> groups = scope != null && _tabBar != null
                ? FavoritesStore.GetGroups(_tabBar.Favorites, scope)
                : new List<FavGroupData>();
            if (groups.Count == 0)
            {
                sb.Append("<button id=\"").Append(prefix).Append("_none\" label=\"(No groups yet)\" enabled=\"false\" />");
            }
            for (int i = 0; i < groups.Count; i++)
            {
                string g = prefix + "_g" + i;
                sb.Append("<menu id=\"").Append(g).Append("\" label=\"").Append(XmlEscape(groups[i].Name)).Append("\">");
                sb.Append("<button id=\"").Append(g).Append("_add\" label=\"Add to this Group\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("<button id=\"").Append(g).Append("_addAll\" label=\"Add All to this Group\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("<button id=\"").Append(g).Append("_addFiles\" label=\"Add Files to this Group...\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("<separator id=\"").Append(g).Append("_sep1\" />");
                sb.Append("<button id=\"").Append(g).Append("_open\" label=\"Open this Group\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("<button id=\"").Append(g).Append("_close\" label=\"Close this Group\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("<button id=\"").Append(g).Append("_save\" label=\"Save this Group\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("<separator id=\"").Append(g).Append("_sep2\" />");
                sb.Append("<button id=\"").Append(g).Append("_organize\" label=\"Organize this Group\" onAction=\"Ribbon_FavGroupAction\" />");
                sb.Append("</menu>");
            }
            sb.Append("</menu>");
            return sb.ToString();
        }

        public void Ribbon_FavAdd(IRibbonControl control)
        {
            if (_tabBar == null) return;
            switch (control.Id)
            {
                case "favAddHost": _tabBar.FavAddActive(_tabBar.HostScope, HostLabel()); break;
                case "favAddHostAll": _tabBar.FavAddAll(_tabBar.HostScope, HostLabel()); break;
                case "favAddOffice": _tabBar.FavAddActive(FavoritesStore.OfficeScope, "Office"); break;
                case "favAddOfficeAll": _tabBar.FavAddAll(FavoritesStore.OfficeScope, "Office"); break;
            }
        }

        public void Ribbon_FavGroupAction(IRibbonControl control)
        {
            if (_tabBar == null || control == null || string.IsNullOrEmpty(control.Id)) return;
            // id shape: favH_g{index}_{action} / favO_g{index}_{action}
            string[] parts = control.Id.Split('_');
            if (parts.Length != 3) return;
            string scope = parts[0] == "favO" ? FavoritesStore.OfficeScope : _tabBar.HostScope;
            int index;
            if (!parts[1].StartsWith("g") || !int.TryParse(parts[1].Substring(1), out index)) return;
            List<FavGroupData> groups = FavoritesStore.GetGroups(_tabBar.Favorites, scope);
            if (index < 0 || index >= groups.Count) return;
            _tabBar.FavGroupAction(scope, groups[index].Name, parts[2]);
        }

        public void Ribbon_FavExportHost(IRibbonControl control)
        {
            if (_tabBar != null) _tabBar.FavExport(_tabBar.HostScope, HostLabel());
        }

        public void Ribbon_FavExportOffice(IRibbonControl control)
        {
            if (_tabBar != null) _tabBar.FavExport(FavoritesStore.OfficeScope, "Office");
        }

        public void Ribbon_FavImport(IRibbonControl control)
        {
            if (_tabBar != null) _tabBar.FavImport();
        }

        private void InvalidateRibbon()
        {
            try { if (_ribbonUi != null) _ribbonUi.Invalidate(); }
            catch (Exception) { /* Ribbon may already be gone. */ }
        }

        public void OnStartupComplete(ref Array custom)
        {
            if (_adapter == null || _adapter.Kind == HostKind.Unknown) return;

            // Recovery (v2.1 single-window safety): if a previous add-in
            // session crashed while document windows were hidden, unhide
            // everything first so no window stays orphaned.
            try { _adapter.UnhideAll(); } catch (Exception) { /* best effort */ }

            _timer = new Timer();
            _timer.Interval = 150; // polling interval for docking (documented trade-off)
            _timer.Tick += OnTimerTick;
            _timer.Start();

            InstallKeyboardHook();
        }

        public void OnBeginShutdown(ref Array custom)
        {
            StopTimerAndHook();

            // Safety: restore visibility of all document windows before
            // the host goes away.
            try { if (_adapter != null) _adapter.UnhideAll(); } catch (Exception) { /* shutting down anyway */ }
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
        private const int VK_MENU = 0x12;
        private const int VK_Q = 0x51;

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

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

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

        /// <summary>
        /// The LL hook sees keystrokes for the WHOLE system; only react
        /// when the foreground window belongs to this host process.
        /// </summary>
        private bool ForegroundIsHostProcess()
        {
            try
            {
                IntPtr foreground = GetForegroundWindow();
                if (foreground == IntPtr.Zero) return false;
                uint pid;
                GetWindowThreadProcessId(foreground, out pid);
                return pid != 0 && pid == (uint)Process.GetCurrentProcess().Id;
            }
            catch (Exception) { return false; }
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && (wParam.ToInt32() == WM_KEYDOWN || wParam.ToInt32() == WM_SYSKEYDOWN)
                    && _tabBar != null && _settings != null && ForegroundIsHostProcess())
                {
                    int vkCode = Marshal.ReadInt32(lParam);
                    bool ctrlDown = (GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0;
                    bool altDown = (GetAsyncKeyState(VK_MENU) & 0x8000) != 0;

                    if (vkCode == VK_TAB && ctrlDown)
                    {
                        bool shiftDown = (GetAsyncKeyState(VK_SHIFT) & 0x8000) != 0;
                        _tabBar.Cycle(!shiftDown);
                        return new IntPtr(1); // handled: swallow the keystroke
                    }

                    // v2.2: Ctrl+Q toggles the tab bar.
                    if (vkCode == VK_Q && ctrlDown && !altDown && _settings.CtrlQToggle)
                    {
                        _tabBar.ToggleBarFromShortcut();
                        InvalidateRibbon();
                        return new IntPtr(1);
                    }

                    // v2.2: Alt+1..Alt+9 selects tab N.
                    if (altDown && !ctrlDown && _settings.AltNSelect && vkCode >= 0x31 && vkCode <= 0x39)
                    {
                        _tabBar.SelectTabByIndex(vkCode - 0x31);
                        return new IntPtr(1);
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
