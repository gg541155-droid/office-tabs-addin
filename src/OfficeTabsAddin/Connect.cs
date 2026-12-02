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
// v2.3 notes:
//   * The tab bar is EMBEDDED into the active document window below
//     the ribbon (EmbeddedDock shifts the window's content children);
//     single-window mode hides the other documents' windows.
//   * The engine is EVENT-DRIVEN (HostEvents) with a slow watchdog
//     timer; if event subscription fails entirely it falls back to the
//     old 150 ms polling automatically.
//   * The ribbon customUI is intentionally STATIC-only (see RibbonXml).
//
// v2.3.1 notes:
//   * TabBarCoordinator replaces the single migrating bar: ONE bar per
//     host top-level frame, embedded once, never moved. Single-window
//     mode hides inactive documents at FRAME level (SW_HIDE), so the
//     host has exactly one taskbar entry and no window can ever come
//     forward unpainted. Connect only pulses the coordinator.
//
// v2.3.2 notes:
//   * Pulses are COALESCED (250 ms spacing for the first 10 s after
//     startup, 100 ms after, one trailing execution queued) so open/
//     activate event bursts no longer storm the host UI thread.
//   * The startup recovery enumerations + session restore are deferred
//     to +500 ms after OnStartupComplete (they competed with the
//     host's first paint — part of the grey-on-open defect).
//   * RibbonLog gained a [+ms] timing clock reset at OnConnection.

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
    // v2.3 RIBBON FIX: this was ClassInterfaceType.None in v2.2. With
    // None, the class exposes NO IDispatch members of its own, so when
    // Office resolves the customUI callbacks (onLoad, onAction,
    // getPressed, ...) BY NAME through IDispatch it cannot reach the
    // public Ribbon_* methods — and Office silently discards the whole
    // customUI (the tab bar kept working; only the ribbon tab vanished,
    // exactly what the user saw live). AutoDispatch publishes the
    // public methods on a dispatch class interface so name-based
    // callback resolution works. IDTExtensibility2 and
    // IRibbonExtensibility are still implemented as real interfaces and
    // are reached by QueryInterface as before.
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private object _application;
        private HostAdapter _adapter;
        private TabSettings _settings;
        private TabBarCoordinator _bars;
        private Timer _timer;
        private int _tickCount;
        private IntPtr _lastDockHandle = IntPtr.Zero;
        private IRibbonUI _ribbonUi;

        // v2.3 event-driven engine state.
        private HostEventSink _events;
        private bool _eventsActive;

        // v2.3.2 pulse coalescing + deferred startup state.
        // Pulses (host events + watchdog ticks) no longer run the
        // coordinator directly: they REQUEST a pulse, and requests are
        // coalesced — at most one execution per 250 ms during the
        // first 10 s after startup (100 ms thereafter), with a single
        // trailing execution queued instead of dropping requests. The
        // switch path never comes through here (ActivateDocument calls
        // the coordinator directly), so instant switching is unaffected.
        private readonly Stopwatch _clock = new Stopwatch();
        private long _startupCompleteMs = -1;
        private long _lastPulseMs = -100000;
        private bool _pulseTrailing;
        private Timer _trailingTimer;
        private Timer _guardTimer; // v2.3.9 fast layout guard (~40 ms, active frame only)

        // v2.4: WinEvent hook on window LOCATION changes in this process.
        // The moment Excel moves its formula bar / sheet area (cell enters
        // edit mode) the callback runs the cheap deviation probe and
        // corrects it BEFORE the next paint (out-of-context events are
        // delivered ahead of WM_PAINT), so the jump is not drawn at all.
        private delegate void WinEventProc(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time);

        [DllImport("user32.dll")]
        private static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc,
            WinEventProc proc, uint idProcess, uint idThread, uint flags);

        [DllImport("user32.dll")]
        private static extern bool UnhookWinEvent(IntPtr hook);

        private IntPtr _locationHook = IntPtr.Zero;
        private WinEventProc _locationProc;
        private Timer _startupTimer;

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
            // v2.3.2 timing log: the clock starts here; every lifecycle
            // entry until the first embed is [+ms]-prefixed.
            RibbonLog.ResetClock();
            RibbonLog.WriteTimed("OnConnection start, addin v" + System.Reflection.Assembly.GetExecutingAssembly().GetName().Version);
            _clock.Restart();

            _application = application;
            // OnConnection keeps ONLY the settings load (allowed file
            // I/O). Everything heavy — recovery enumerations, session
            // restore — is deferred to OnStartupComplete + 500 ms so
            // the host's first paint is never starved by us (H2).
            _settings = TabSettings.Load();
            _adapter = new HostAdapter(application);
            RibbonLog.WriteTimed("OnConnection end, host=" + _adapter.Kind);

            if (_adapter.Kind == HostKind.Unknown)
            {
                return; // Not a host we support; stay inert.
            }

            // v2.3.1: the coordinator creates one bar per host frame on
            // the first pulse; nothing is shown from here directly.
            _bars = new TabBarCoordinator(_adapter, _settings);
            _bars.FavoritesChanged += delegate { InvalidateRibbon(); };
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            // A disconnect through any normal path counts as a clean end
            // for the session-restore guard (a hard crash never gets here).
            MarkSessionEndedCleanly();
            StopTimerAndHook();

            // Safety: never leave a document window hidden behind us —
            // neither a frame we SW_HIDden nor a COM-hidden inner window.
            if (_bars != null)
            {
                try { _bars.Shutdown(); } catch (Exception) { /* shutting down anyway */ }
                _bars = null;
            }
            // v2.4.3: no window subclass may outlive this DLL.
            try { EmbeddedDock.UnhookAll(); } catch (Exception) { /* shutting down anyway */ }
            try { if (_adapter != null) _adapter.UnhideAll(); } catch (Exception) { /* shutting down anyway */ }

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
        // tab bars use (_settings / _bars / _adapter). If a host does
        // not load the customUI, the tab bar remains fully functional.
        // ------------------------------------------------------------------

        public string GetCustomUI(string RibbonID)
        {
            // v2.3 diagnostic + safety net: log every call (RibbonID per
            // host: Microsoft.Excel.Workbook, Microsoft.Word.Document,
            // Microsoft.PowerPoint.Presentation) and NEVER throw — the
            // same static XML is returned for every host.
            RibbonLog.Write("GetCustomUI called, RibbonID=" + (RibbonID ?? "(null)"));
            try
            {
                return RibbonXml;
            }
            catch (Exception ex)
            {
                RibbonLog.Write("GetCustomUI failed: " + ex.GetType().Name + ": " + ex.Message);
                return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"/>";
            }
        }

        // v2.3: MINIMAL, STATIC-ONLY customUI on the 2009/07 namespace.
        // A single invalid control or callback signature makes Office
        // silently drop the WHOLE customUI, so this XML uses only the
        // most textbook shapes: buttons and toggleButtons with the three
        // canonical callback signatures — onAction(IRibbonControl),
        // onAction(IRibbonControl, bool), getPressed(IRibbonControl).
        // Deliberately REMOVED versus v2.2 (function preserved elsewhere):
        //   * Tab Width editBox (getText/onChange) — the same setting
        //     lives in Options → "Max tab width (px cap)".
        //   * Favorites dynamicMenus (getContent/getLabel) — replaced by
        //     static Add buttons below + "Manage Favorites…" opening
        //     FavoritesManagerForm for group open/close/save/organize.
        private const string RibbonXml =
            "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"Ribbon_OnLoad\">" +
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
            "<menu id=\"mnuTabColor\" label=\"Selected Tab Color\">" +
            "<button id=\"btnColorDefault\" label=\"Default\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorBlue\" label=\"Blue\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorGreen\" label=\"Green\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorOrange\" label=\"Orange\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorPurple\" label=\"Purple\" onAction=\"Ribbon_SetColor\" />" +
            "<button id=\"btnColorRed\" label=\"Red\" onAction=\"Ribbon_SetColor\" />" +
            "</menu>" +
            "<menu id=\"mnuTabShape\" label=\"Tab Shape\">" +
            "<toggleButton id=\"btnShape5\" label=\"Edge (Rounded)\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape0\" label=\"Slanted Edge\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape1\" label=\"Imitate Chrome\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape2\" label=\"Right Angle\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape3\" label=\"Left Rounded\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "<toggleButton id=\"btnShape4\" label=\"Right Rounded\" getPressed=\"Ribbon_GetPressed\" onAction=\"Ribbon_Shape\" />" +
            "</menu>" +
            "<button id=\"btnSettings\" label=\"Settings / About\" imageMso=\"FileProperties\" onAction=\"Ribbon_Settings\" />" +
            "</group>" +
            "<group id=\"OfficeTabsFavGroup\" label=\"Favorites\">" +
            "<menu id=\"mnuAddFavorites\" label=\"Add to Favorites\" size=\"large\" imageMso=\"Favorites\">" +
            "<button id=\"btnFavAddHost\" label=\"Add Active (This App)\" onAction=\"Ribbon_FavAddStatic\" />" +
            "<button id=\"btnFavAddHostAll\" label=\"Add All (This App)\" onAction=\"Ribbon_FavAddStatic\" />" +
            "<button id=\"btnFavAddOffice\" label=\"Add Active (Office)\" onAction=\"Ribbon_FavAddStatic\" />" +
            "<button id=\"btnFavAddOfficeAll\" label=\"Add All (Office)\" onAction=\"Ribbon_FavAddStatic\" />" +
            "</menu>" +
            "<button id=\"btnFavManage\" label=\"Manage Favorites…\" size=\"large\" onAction=\"Ribbon_FavManage\" />" +
            "<menu id=\"mnuBackup\" label=\"Backup\">" +
            "<button id=\"btnExportHostFav\" label=\"Export This App's Favorites\" onAction=\"Ribbon_FavExportHost\" />" +
            "<button id=\"btnExportOfficeFav\" label=\"Export Office Favorites\" onAction=\"Ribbon_FavExportOffice\" />" +
            "<button id=\"btnImportFav\" label=\"Import Favorites\" onAction=\"Ribbon_FavImport\" />" +
            "</menu>" +
            "</group>" +
            "</tab>" +
            "</tabs></ribbon></customUI>";

        public void Ribbon_OnLoad(IRibbonUI ribbonUi)
        {
            _ribbonUi = ribbonUi;
            RibbonLog.Write("Ribbon_OnLoad");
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
                case "btnShape5": return _settings.Shape == TabShape.Rounded;
                case "btnShape1": return _settings.Shape == TabShape.Chrome;
                case "btnShape2": return _settings.Shape == TabShape.RightAngle;
                case "btnShape3": return _settings.Shape == TabShape.LeftRounded;
                case "btnShape4": return _settings.Shape == TabShape.RightRounded;
                default: return false;
            }
        }

        public void Ribbon_ToggleBar(IRibbonControl control, bool pressed)
        {
            if (_bars != null) _bars.SetBarVisible(pressed);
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
            if (_bars != null) { _bars.CloseAllWithReminder(); return; }
            if (_adapter == null) return;
            foreach (DocItem doc in _adapter.GetDocuments()) _adapter.Close(doc);
        }

        public void Ribbon_StyleNew(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.Style = TabStyle.New;
            _settings.Save();
            if (_bars != null) _bars.ApplySettings();
            InvalidateRibbon();
        }

        public void Ribbon_StyleClassic(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.Style = TabStyle.Classic;
            _settings.Save();
            if (_bars != null) _bars.ApplySettings();
            InvalidateRibbon();
        }

        public void Ribbon_Placement(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            // Toggle pressed = Above Ribbon; unpressed = Below Ribbon (default).
            _settings.Placement = pressed ? BarPlacement.AboveRibbon : BarPlacement.BelowRibbon;
            _settings.Save();
            if (_bars != null) _bars.ApplySettings();
            InvalidateRibbon();
        }

        public void Ribbon_Settings(IRibbonControl control)
        {
            if (_bars != null) _bars.ShowSettingsDialog(null);
            InvalidateRibbon();
        }

        public void Ribbon_WrapText(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.WrapTabText = pressed;
            _settings.Save();
            if (_bars != null) _bars.ApplySettings();
        }

        public void Ribbon_Reminder(IRibbonControl control, bool pressed)
        {
            if (_settings == null) return;
            _settings.WarnOnCloseMultiple = pressed;
            _settings.Save();
        }

        // v2.3: the Tab Width editBox callbacks were removed with the
        // editBox itself (see RibbonXml) — the setting lives in Options.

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
            if (_bars != null) _bars.ApplySettings();
        }

        public void Ribbon_Shape(IRibbonControl control, bool pressed)
        {
            if (_settings == null || !pressed) { InvalidateRibbon(); return; }
            switch (control.Id)
            {
                case "btnShape5": _settings.Shape = TabShape.Rounded; break;
                case "btnShape1": _settings.Shape = TabShape.Chrome; break;
                case "btnShape2": _settings.Shape = TabShape.RightAngle; break;
                case "btnShape3": _settings.Shape = TabShape.LeftRounded; break;
                case "btnShape4": _settings.Shape = TabShape.RightRounded; break;
                default: _settings.Shape = TabShape.Edge; break;
            }
            _settings.Save();
            if (_bars != null) _bars.ApplySettings();
            InvalidateRibbon();
        }

        // ------------------------------------------------------------------
        // Favorites ribbon surface. v2.2 used dynamicMenu getContent
        // callbacks (and one schema-invalid enabled="false" attribute
        // in the generated XML); v2.3 is static-only: four plain Add
        // buttons, a Manage button opening FavoritesManagerForm (group
        // open/close/save/add-files/organize/new/delete live there),
        // and the Backup menu. All callbacks are plain onAction.
        // ------------------------------------------------------------------

        private string HostLabel()
        {
            return _adapter != null ? _adapter.HostDisplayName : "Host";
        }

        public void Ribbon_FavAddStatic(IRibbonControl control)
        {
            if (_bars == null) return;
            switch (control.Id)
            {
                case "btnFavAddHost": _bars.FavAddActive(_bars.HostScope, HostLabel()); break;
                case "btnFavAddHostAll": _bars.FavAddAll(_bars.HostScope, HostLabel()); break;
                case "btnFavAddOffice": _bars.FavAddActive(FavoritesStore.OfficeScope, "Office"); break;
                case "btnFavAddOfficeAll": _bars.FavAddAll(FavoritesStore.OfficeScope, "Office"); break;
            }
        }

        public void Ribbon_FavManage(IRibbonControl control)
        {
            if (_bars != null) _bars.ShowFavoritesManager(null);
        }

        public void Ribbon_FavExportHost(IRibbonControl control)
        {
            if (_bars != null) _bars.FavExport(_bars.HostScope, HostLabel());
        }

        public void Ribbon_FavExportOffice(IRibbonControl control)
        {
            if (_bars != null) _bars.FavExport(FavoritesStore.OfficeScope, "Office");
        }

        public void Ribbon_FavImport(IRibbonControl control)
        {
            if (_bars != null) _bars.FavImport();
        }

        private void InvalidateRibbon()
        {
            try { if (_ribbonUi != null) _ribbonUi.Invalidate(); }
            catch (Exception) { /* Ribbon may already be gone. */ }
        }

        public void OnStartupComplete(ref Array custom)
        {
            if (_adapter == null || _adapter.Kind == HostKind.Unknown) return;
            RibbonLog.WriteTimed("OnStartupComplete");
            _startupCompleteMs = _clock.ElapsedMilliseconds;

            // v2.3.2: the recovery enumerations and session restore
            // used to run HERE, synchronously — two full document
            // enumerations (UnhideAll + RecoverFrames) plus file opens,
            // all competing with the host's first paint (H2, a
            // contributor to the grey-on-open defect). They now run on
            // a one-shot +500 ms timer, after the engine is live; the
            // coordinator's own per-pulse visibility logic is safe in
            // the meantime (it only ever hides frames that are visible
            // right now, and always keeps the active document's frame
            // shown + repainted).
            _startupTimer = new Timer();
            _startupTimer.Interval = 500;
            _startupTimer.Tick += OnStartupDeferred;
            _startupTimer.Start();

            // v2.3 EVENT-DRIVEN ENGINE: subscribe to the host's own
            // Application events; every event runs one Pulse (refresh +
            // re-dock). The timer is demoted to a 1500 ms watchdog that
            // only repairs what an event might have missed (its refresh
            // is signature-checked, so an idle watchdog costs ~nothing).
            // If NO subscription sticks, fall back AUTOMATICALLY to the
            // v2.2 polling cadence (150 ms) — the add-in is never dead.
            _eventsActive = false;
            try
            {
                _events = new HostEventSink(_application, _adapter.Kind, OnHostEvent);
                _eventsActive = _events.Subscribe() > 0;
                RibbonLog.Write("Event engine: " + (_eventsActive
                    ? "subscribed (" + _events.SubscribedCount + " events, " + _adapter.Kind + ")"
                    : "no subscriptions — polling fallback"));
            }
            catch (Exception ex)
            {
                _eventsActive = false;
                RibbonLog.Write("Event engine failed, polling fallback: " + ex.GetType().Name);
            }

            _timer = new Timer();
            _timer.Interval = _eventsActive ? 1500 : 150;
            _timer.Tick += OnTimerTick;
            _timer.Start();

            // v2.3.9: typing in a cell makes Excel re-lay out its formula
            // bar (it jumps up under the tab bar). Host events do not
            // fire for that, so the correction used to wait for the
            // 1.5 s watchdog — the user filmed the formula bar "closing
            // upward and coming back". A cheap probe every 40 ms fixes
            // it within a frame or two.
            _guardTimer = new Timer();
            _guardTimer.Interval = 40;
            _guardTimer.Tick += OnGuardTick;
            _guardTimer.Start();

            try
            {
                _locationProc = OnLocationChanged; // kept in a field: must outlive the hook
                // EVENT_OBJECT_LOCATIONCHANGE = 0x800B, WINEVENT_OUTOFCONTEXT = 0.
                _locationHook = SetWinEventHook(0x800B, 0x800B, IntPtr.Zero, _locationProc, HostPid, 0, 0);
                RibbonLog.Write("Location hook: " + (_locationHook != IntPtr.Zero ? "installed" : "failed (timer guard only)"));
            }
            catch (Exception)
            {
                _locationHook = IntPtr.Zero;
            }

            InstallKeyboardHook();
            RibbonLog.WriteTimed("Engine started (events=" + _eventsActive + ")");

            // v2.3.3 IMMEDIATE FIRST FRAME: a document opened during
            // host startup fires WorkbookOpen BEFORE this engine
            // exists, so no event will ever announce it to us — and
            // in the user's ribbon.log the frame was only picked up
            // by a later throttled pulse ("First frame seen" at
            // +2559 ms, bar visible ~3.1 s after launch, which he
            // filmed as the bar "appearing and disappearing"). Run
            // ONE full reconcile right now, bypassing the pulse
            // throttle, so an already-open document's frame is seen
            // at once; normal coalescing resumes from here.
            RibbonLog.WriteTimed("Immediate reconcile at engine start");
            ExecutePulse();
        }

        /// <summary>
        /// v2.3.2 one-shot deferred startup work (+500 ms): the two
        /// recovery enumerations and the session restore that used to
        /// block OnStartupComplete. Runs once, then disposes itself.
        /// </summary>
        private void OnStartupDeferred(object sender, EventArgs e)
        {
            if (_startupTimer != null)
            {
                _startupTimer.Stop();
                _startupTimer.Tick -= OnStartupDeferred;
                _startupTimer.Dispose();
                _startupTimer = null;
            }
            RibbonLog.WriteTimed("Deferred startup recovery begin");

            // Recovery (v2.1 single-window safety): if a previous add-in
            // session crashed while document windows were hidden, unhide
            // everything first so no window stays orphaned.
            try { if (_adapter != null) _adapter.UnhideAll(); } catch (Exception) { /* best effort */ }

            // v2.3.1: same recovery at FRAME level — if a previous
            // session died while frames were SW_HIDden, show them again
            // (the coordinator's mode logic re-hides the inactive ones
            // as designed; nothing stays stranded).
            try { if (_bars != null) _bars.RecoverFrames(); } catch (Exception) { /* best effort */ }

            // v2.3: session restore (opt-in, default OFF) — reopen the
            // files that were open at the last CLEAN shutdown.
            TrySessionRestore();

            RibbonLog.WriteTimed("Deferred startup recovery end");
            RequestPulse();
        }

        /// <summary>
        /// v2.3 session restore. Runs only when the user enabled
        /// "Restore open files on startup" AND the previous session
        /// ended cleanly. The clean flag is consumed BEFORE opening
        /// anything, so a crash during restore can never loop.
        /// </summary>
        private void TrySessionRestore()
        {
            try
            {
                if (_settings == null || _adapter == null) return;
                bool restore = _settings.RestoreOnStartup;
                bool clean = _settings.SessionEndedCleanly;
                var paths = new List<string>(_settings.OpenDocPaths);

                if (_settings.SessionEndedCleanly)
                {
                    _settings.SessionEndedCleanly = false;
                    _settings.Save();
                }

                if (!restore || !clean || paths.Count == 0) return;
                var existing = new List<string>();
                foreach (string path in paths)
                {
                    if (System.IO.File.Exists(path)) existing.Add(path);
                }
                if (existing.Count > 0) _adapter.OpenFiles(existing);
            }
            catch (Exception) { /* Restore is strictly best-effort. */ }
        }

        private void MarkSessionEndedCleanly()
        {
            try
            {
                if (_settings != null)
                {
                    _settings.SessionEndedCleanly = true;
                    _settings.Save();
                }
            }
            catch (Exception) { /* shutting down anyway */ }
        }

        public void OnBeginShutdown(ref Array custom)
        {
            MarkSessionEndedCleanly();
            StopTimerAndHook();

            // Safety: restore visibility of all document windows before
            // the host goes away — frames first (v2.3.1), then the
            // legacy COM inner windows.
            try { if (_bars != null) _bars.UnhideAllFrames(); } catch (Exception) { /* shutting down anyway */ }
            try { EmbeddedDock.UnhookAll(); } catch (Exception) { /* shutting down anyway */ }
            try { if (_adapter != null) _adapter.UnhideAll(); } catch (Exception) { /* shutting down anyway */ }
        }

        // ------------------------------------------------------------------
        // Pulse: one dock + refresh cycle. Driven by host events in
        // event mode, by the watchdog timer (1500 ms) as a safety net,
        // or by 150 ms polling when event subscription failed entirely.
        // ------------------------------------------------------------------

        private void OnHostEvent()
        {
            // v2.3.3: frame/bar CREATION bypasses the pulse throttle.
            // The coalescing in RequestPulse exists to throttle the
            // heavy tab-list refresh during open/activate bursts —
            // but a NEW frame's bar must be created the moment its
            // open/activate event lands, not up to a throttle window
            // (plus watchdog cadence) later. The coordinator's
            // structural pass (frame resolution + visibility + bar
            // creation/maintenance, no render) is light enough to run
            // unthrottled on every host event; the full refresh still
            // goes through RequestPulse as before.
            // v2.3.4: when a full pulse may run right now, run ONLY that
            // (it already includes the structural pass) instead of the
            // structural pass followed by a second full enumeration of
            // every document through late-bound COM. The separate light
            // pass is kept only for the throttled case.
            if (_bars == null || _adapter == null) return;
            long nowMs = _clock.ElapsedMilliseconds;
            if (nowMs - _lastPulseMs >= MinPulseIntervalMs(nowMs))
            {
                _pulseTrailing = false;
                ExecutePulse();
                return;
            }
            try { _bars.ReconcileStructure(); }
            catch (Exception) { /* A transient COM error must never crash the host. */ }
            RequestPulse();
        }

        private void OnLocationChanged(IntPtr hook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint thread, uint time)
        {
            if (idObject != 0 || hwnd == IntPtr.Zero) return; // OBJID_WINDOW only (skips caret/cursor noise)
            try { if (_bars != null) _bars.FastGuard(); }
            catch (Exception) { /* never break the host UI thread */ }
        }

        private void OnGuardTick(object sender, EventArgs e)
        {
            try { if (_bars != null) _bars.FastGuard(); }
            catch (Exception) { /* never break the host UI thread */ }
        }

        private void OnTimerTick(object sender, EventArgs e)
        {
            RequestPulse();
        }

        /// <summary>Minimum spacing between pulse executions: 250 ms during the first 10 s after startup, 100 ms after.</summary>
        private long MinPulseIntervalMs(long nowMs)
        {
            bool inStartupWindow = _startupCompleteMs >= 0 && (nowMs - _startupCompleteMs) < 10000;
            return inStartupWindow ? 250 : 100;
        }

        /// <summary>
        /// v2.3.2 coalescing entry point for every pulse source (host
        /// events, watchdog, polling fallback). Executes immediately
        /// when the minimum spacing has elapsed; otherwise marks ONE
        /// trailing execution, which a short-lived 50 ms timer runs as
        /// soon as the spacing allows — requests are never dropped and
        /// never storm the host UI thread during open/activate bursts.
        /// </summary>
        private void RequestPulse()
        {
            if (_bars == null || _adapter == null) return;
            long now = _clock.ElapsedMilliseconds;
            if (now - _lastPulseMs >= MinPulseIntervalMs(now))
            {
                _pulseTrailing = false;
                ExecutePulse();
                return;
            }
            if (!_pulseTrailing)
            {
                _pulseTrailing = true;
                if (_trailingTimer == null)
                {
                    _trailingTimer = new Timer();
                    _trailingTimer.Interval = 50;
                    _trailingTimer.Tick += OnTrailingTick;
                }
                if (!_trailingTimer.Enabled) _trailingTimer.Start();
            }
        }

        private void OnTrailingTick(object sender, EventArgs e)
        {
            if (!_pulseTrailing)
            {
                if (_trailingTimer != null) _trailingTimer.Stop();
                return;
            }
            long now = _clock.ElapsedMilliseconds;
            if (now - _lastPulseMs >= MinPulseIntervalMs(now))
            {
                _pulseTrailing = false;
                if (_trailingTimer != null) _trailingTimer.Stop();
                ExecutePulse();
            }
        }

        private void ExecutePulse()
        {
            if (_bars == null || _adapter == null) return;
            _lastPulseMs = _clock.ElapsedMilliseconds;
            try
            {
                _tickCount++;

                // v2.3.1: the coordinator resolves every document's
                // frame itself; the active-window handle computed here
                // is only a hint.
                IntPtr handle = _adapter.GetActiveDocumentWindowHandle();
                if (handle == IntPtr.Zero) handle = _adapter.GetHostWindowHandle();
                if (handle != IntPtr.Zero) _lastDockHandle = handle;

                _bars.Pulse(handle);
            }
            catch (Exception)
            {
                // A transient COM error must never crash the host.
            }
        }

        private void StopTimerAndHook()
        {
            if (_events != null)
            {
                try { _events.Unsubscribe(); } catch (Exception) { /* host is going away */ }
                _events = null;
            }
            _eventsActive = false;

            if (_timer != null)
            {
                _timer.Stop();
                _timer.Tick -= OnTimerTick;
                _timer.Dispose();
                _timer = null;
            }
            if (_locationHook != IntPtr.Zero)
            {
                try { UnhookWinEvent(_locationHook); } catch (Exception) { /* host going away */ }
                _locationHook = IntPtr.Zero;
                _locationProc = null;
            }
            if (_guardTimer != null)
            {
                _guardTimer.Stop();
                _guardTimer.Tick -= OnGuardTick;
                _guardTimer.Dispose();
                _guardTimer = null;
            }
            if (_trailingTimer != null)
            {
                _trailingTimer.Stop();
                _trailingTimer.Tick -= OnTrailingTick;
                _trailingTimer.Dispose();
                _trailingTimer = null;
            }
            if (_startupTimer != null)
            {
                _startupTimer.Stop();
                _startupTimer.Tick -= OnStartupDeferred;
                _startupTimer.Dispose();
                _startupTimer = null;
            }
            _pulseTrailing = false;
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
        private const int VK_T = 0x54;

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
        // v2.3.4: resolved ONCE. The LL hook runs on the host UI thread
        // for EVERY keystroke in the system; allocating a Process object
        // per key (v2.3.3) was a direct typing/switching slowdown.
        private static readonly uint HostPid = (uint)Process.GetCurrentProcess().Id;

        private bool ForegroundIsHostProcess()
        {
            try
            {
                IntPtr foreground = GetForegroundWindow();
                if (foreground == IntPtr.Zero) return false;
                uint pid;
                GetWindowThreadProcessId(foreground, out pid);
                return pid != 0 && pid == HostPid;
            }
            catch (Exception) { return false; }
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (nCode >= 0 && (wParam.ToInt32() == WM_KEYDOWN || wParam.ToInt32() == WM_SYSKEYDOWN)
                    && _bars != null && _settings != null && ForegroundIsHostProcess())
                {
                    int vkCode = Marshal.ReadInt32(lParam);
                    bool ctrlDown = (GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0;
                    bool altDown = (GetAsyncKeyState(VK_MENU) & 0x8000) != 0;

                    if (vkCode == VK_TAB && ctrlDown)
                    {
                        bool shiftDown = (GetAsyncKeyState(VK_SHIFT) & 0x8000) != 0;
                        _bars.Cycle(!shiftDown);
                        return new IntPtr(1); // handled: swallow the keystroke
                    }

                    // v2.3: Ctrl+Shift+T reopens the most recently closed tab.
                    if (vkCode == VK_T && ctrlDown && !altDown
                        && (GetAsyncKeyState(VK_SHIFT) & 0x8000) != 0)
                    {
                        _bars.ReopenLastClosed();
                        return new IntPtr(1);
                    }

                    // v2.2: Ctrl+Q toggles the tab bar.
                    if (vkCode == VK_Q && ctrlDown && !altDown && _settings.CtrlQToggle)
                    {
                        _bars.ToggleBarFromShortcut();
                        InvalidateRibbon();
                        return new IntPtr(1);
                    }

                    // v2.2: Alt+1..Alt+9 selects tab N.
                    if (altDown && !ctrlDown && _settings.AltNSelect && vkCode >= 0x31 && vkCode <= 0x39)
                    {
                        _bars.SelectTabByIndex(vkCode - 0x31);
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

    /// <summary>
    /// v2.3 diagnostic: appends one timestamped line per ribbon/engine
    /// lifecycle event to %AppData%\OfficeTabsAddin\ribbon.log, so a
    /// failed customUI load can be told apart from "GetCustomUI was
    /// never called at all" on the next live test.
    /// </summary>
    internal static class RibbonLog
    {
        // v2.3.2: monotonic clock for the timing log. Reset at
        // OnConnection; WriteTimed prefixes entries with [+ms] so a
        // live test shows exactly where the seconds go (the grey-on-
        // open defect was invisible without this).
        private static readonly Stopwatch Clock = new Stopwatch();

        public static void ResetClock()
        {
            Clock.Restart();
        }

        public static long ElapsedMs
        {
            get { return Clock.ElapsedMilliseconds; }
        }

        public static void WriteTimed(string message)
        {
            Write("[+" + Clock.ElapsedMilliseconds + " ms] " + message);
        }

        public static void Write(string message)
        {
            try
            {
                string dir = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "OfficeTabsAddin");
                System.IO.Directory.CreateDirectory(dir);
                System.IO.File.AppendAllText(
                    System.IO.Path.Combine(dir, "ribbon.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + message + Environment.NewLine,
                    System.Text.Encoding.UTF8);
            }
            catch (Exception)
            {
                // Diagnostics must never break the add-in.
            }
        }
    }
}
