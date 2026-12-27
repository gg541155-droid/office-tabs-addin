// TabBarCoordinator.cs
// Original clean-room code for the "Office Tabs" add-in (v2.3.1).
//
// THE PER-FRAME BAR COORDINATOR. Up to v2.3 there was ONE TabBarForm
// that MIGRATED between document windows: every tab switch detached
// it from the old window (restoring shifted children) and re-embedded
// it into the new one — the root cause of the switch lag, the flicker
// and the grey/blank document area the user filmed (a window whose
// inner document window had been COM-hidden could be brought forward
// permanently unpainted).
//
// v2.3.1 architecture:
//   * ONE TabBarForm PER host top-level frame window, created by this
//     coordinator when the frame first appears, embedded ONCE, and
//     disposed when its document closes. Bars never migrate, so a
//     switch performs NO docking work at all.
//   * FRAME-LEVEL single-window mode: visibility is managed on each
//     document's TOP-LEVEL frame (ShowWindow SW_HIDE / SW_SHOW), so a
//     hidden document has NO taskbar button and NO taskbar thumbnail
//     and cannot be Alt+Tab-ed to — the host shows exactly ONE
//     taskbar entry, like the reference product. Inner document
//     windows stay ALWAYS visible, so any window the user can bring
//     forward is always fully painted.
//   * The legacy COM inner-window hiding survives ONLY as a
//     per-document fallback for a document whose frame handle cannot
//     be resolved; the engaged mode is logged to ribbon.log.
//   * INSTANT SWITCH: SW_SHOW target frame -> COM-activate the
//     document -> SW_HIDE the previous frame -> force a full repaint
//     of the target. The strip's slide animation runs afterwards,
//     purely cosmetically, inside the now-visible bar.
//   * REPAINT GUARANTEE: after a bar first embeds into a frame, after
//     every frame show and after every switch, the frame and all its
//     children are force-repainted (RedrawWindow). No WM_SETREDRAW
//     freezing anywhere in this path (restore-in-finally bugs were
//     part of the grey-screen story).
//
// This class owns ALL shared state (document ordering, favorites,
// recently-closed stack, session bookkeeping) and every document
// action; TabBarForm is now a per-frame view that delegates to it.
// FavoritesManagerForm also delegates here (not to a single bar).
//
// v2.3.2: embeds and the extra repaints are DEFERRED (see the
// deferred-action queue below) — docking synchronously inside the
// open/activate pulse shifted the document child before the host's
// first paint and nothing repainted it afterwards (the grey screen
// the user filmed on every fresh open). Bar disposal gained a
// two-miss grace period and the active frame's bar is self-healed
// visible on every reconcile ("tabs disappear until I click").

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficeTabsAddin
{
    public sealed class TabBarCoordinator
    {
        private readonly HostAdapter _adapter;
        private readonly TabSettings _settings;

        // Per-frame bars, keyed by the frame's HWND.
        private readonly Dictionary<IntPtr, TabBarForm> _bars = new Dictionary<IntPtr, TabBarForm>();

        // Last resolved frame per document key (IntPtr.Zero = unresolved).
        private readonly Dictionary<string, IntPtr> _docFrames =
            new Dictionary<string, IntPtr>(StringComparer.OrdinalIgnoreCase);

        // Frames WE hid with SW_HIDE. Only these are ever re-shown by
        // us, and UnhideAllFrames() restores exactly this set — a
        // hidden frame can never be orphaned by the add-in.
        private readonly HashSet<IntPtr> _hiddenFrames = new HashSet<IntPtr>();

        // v2.5.11: frames whose TASKBAR BUTTON we removed with
        // ITaskbarList.DeleteTab while the frame itself must stay
        // visible (formula pointing keeps both frames shown, and a
        // visible frame normally owns a taskbar button/thumbnail —
        // the 27 Dec film: two Excel buttons flipping). Exactly one
        // frame keeps its button: the active/foreground one (plus
        // detached windows). Restored with AddTab when a frame
        // becomes the kept one, on UnhideAllFrames and when
        // single-window mode is off.
        private readonly HashSet<IntPtr> _taskbarHidden = new HashSet<IntPtr>();

        // Legacy COM fallback bookkeeping (frameless documents only).
        private readonly Dictionary<string, bool> _comVisState =
            new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _comHiddenDocs =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // Shared tab state (was per-form state in the single-bar era).
        private readonly List<string> _displayOrder = new List<string>();
        private List<DocItem> _orderedDocs = new List<DocItem>();
        private List<TabVisual> _visuals = new List<TabVisual>();
        private string _signature = string.Empty;
        private HashSet<string> _lastDocKeys;
        private FavoritesFile _favorites;
        private IntPtr _activeFrame = IntPtr.Zero;
        private bool _loggedFrameMode;
        private bool _loggedComMode;

        // ------------------------------------------------------------------
        // v2.3.2 deferred-action queue.
        //
        // THE GREY-ON-OPEN ROOT CAUSE (confirmed from source + the
        // user's film): the old flow embedded a new frame's bar
        // SYNCHRONOUSLY inside the open/activate pulse — EmbeddedDock
        // shifted the document child before Excel had done its own
        // first layout/paint, and the single ForceRepaint fired at
        // that same too-early instant. Afterwards NO code path ever
        // repainted the frame on a plain open (watchdog pulses only
        // did cheap dock maintenance; the visibility pass repaints
        // only frames it re-shows). Only the switch path repainted —
        // which is exactly why the user's data appeared the moment he
        // clicked our tab.
        //
        // Fix: embeds and the extra repaints are queued here and run
        // on a 50 ms WinForms timer, AFTER the host has painted:
        //   embed ~50 ms after a frame is first seen (retried until
        //     the frame actually has a document-area child; v2.3.3
        //     moved the first attempt from +300 ms to +50 ms — the
        //     HasLargeDirectChild gate + retries already protect
        //     against embedding too early, and the +300 ms head start
        //     made the bar appear ~3 s after launch in the user's
        //     ribbon.log, which read as "the bar comes and goes"),
        //   a second repaint +200 ms after each embed,
        //   a first-activation repaint +250 ms per frame,
        //   a new-document repaint +250 ms per new document key.
        // ------------------------------------------------------------------

        private sealed class DeferredAction
        {
            public long DueMs;
            public Action Run;
        }

        private readonly List<DeferredAction> _deferred = new List<DeferredAction>();
        private readonly Timer _deferTimer;
        private static readonly Stopwatch DeferClock = Stopwatch.StartNew();

        /// <summary>Per-frame embed lifecycle for the deferred embed.</summary>
        private sealed class FrameEmbedState
        {
            public long FirstSeenMs;
            public int Attempts;
            public bool EmbedPending;   // a deferred embed is queued / retrying
        }

        private readonly Dictionary<IntPtr, FrameEmbedState> _embedStates =
            new Dictionary<IntPtr, FrameEmbedState>();

        // Frames already logged as "first seen" (timing log).
        private readonly HashSet<IntPtr> _seenFrames = new HashSet<IntPtr>();

        // Frames that already got their first-activation repaint.
        private readonly HashSet<IntPtr> _activationRepainted = new HashSet<IntPtr>();

        // Consecutive reconciles in which a live bar's frame was NOT
        // wanted. A bar is disposed only after 2 consecutive misses
        // (or immediately when its frame window is dead): a transient
        // enumeration gap during host window transitions must not tear
        // a bar down — that flicker-disposal is a prime suspect for
        // the user's "tabs disappear until I click" report.
        private readonly Dictionary<IntPtr, int> _barMissCounts = new Dictionary<IntPtr, int>();

        private bool _barsSuspended;

        /// <summary>Raised after any favorites change so Connect can refresh the ribbon menus.</summary>
        public event Action FavoritesChanged;

        public TabBarCoordinator(HostAdapter adapter, TabSettings settings)
        {
            if (adapter == null) throw new ArgumentNullException("adapter");
            _adapter = adapter;
            _settings = settings ?? new TabSettings();

            _deferTimer = new Timer();
            _deferTimer.Interval = 50;
            _deferTimer.Tick += OnDeferTick;
        }

        // ---------------- Deferred queue plumbing ----------------

        private void Defer(int delayMs, Action run)
        {
            _deferred.Add(new DeferredAction
            {
                DueMs = DeferClock.ElapsedMilliseconds + delayMs,
                Run = run
            });
            if (!_deferTimer.Enabled) _deferTimer.Start();
        }

        private void OnDeferTick(object sender, EventArgs e)
        {
            if (_deferred.Count == 0)
            {
                _deferTimer.Stop();
                return;
            }
            long now = DeferClock.ElapsedMilliseconds;
            var due = new List<DeferredAction>();
            for (int i = _deferred.Count - 1; i >= 0; i--)
            {
                if (_deferred[i].DueMs <= now)
                {
                    due.Add(_deferred[i]);
                    _deferred.RemoveAt(i);
                }
            }
            due.Reverse();
            foreach (DeferredAction action in due)
            {
                try { action.Run(); }
                catch (Exception) { /* A deferred step must never break the host. */ }
            }
            if (_deferred.Count == 0) _deferTimer.Stop();
        }

        /// <summary>Queues a one-shot full repaint of a frame (dead frames are skipped at run time).</summary>
        private void DeferRepaint(IntPtr frame, int delayMs, string why)
        {
            if (frame == IntPtr.Zero) return;
            IntPtr captured = frame;
            string reason = why;
            Defer(delayMs, delegate
            {
                if (!FrameNative.IsWindow(captured)) return;
                ForceRepaint(captured);
                RibbonLog.WriteTimed("Repaint (" + reason + "), frame 0x" + captured.ToString("X"));
            });
        }

        public HostAdapter Adapter { get { return _adapter; } }
        public TabSettings Settings { get { return _settings; } }
        public List<DocItem> OrderedDocs { get { return _orderedDocs; } }

        /// <summary>Scope key for this host's own favorites.</summary>
        public string HostScope { get { return _adapter.Kind.ToString(); } }

        // ------------------------------------------------------------------
        // Pulse: one full reconcile cycle (documents -> frames ->
        // visibility -> bars -> strips). Driven by Connect exactly like
        // the old DockToHost + RefreshTabs pair, at the same cadence.
        // ------------------------------------------------------------------

        public void Pulse(IntPtr activeFrameHint)
        {
            UpdateDocuments(false);
        }

        /// <summary>Compatibility entry point for the old per-bar refresh calls.</summary>
        public void RefreshTabs(bool force)
        {
            UpdateDocuments(force);
        }

        private void UpdateDocuments(bool force)
        {
            List<DocItem> docs;
            try { docs = _adapter.GetDocuments(); }
            catch (Exception) { return; }

            ReconcileStructure(docs);
            RenderIfChanged(docs, force);
        }

        /// <summary>
        /// v2.3.3: the LIGHT structural pass — frame resolution,
        /// visibility, bar creation/disposal/maintenance — WITHOUT
        /// the (comparatively heavy) tab-list render. Connect calls
        /// this directly from the host-event handler, UNTHROTTLED:
        /// frame and bar CREATION must never wait for the pulse
        /// coalescing that throttles refreshes. The user's ribbon.log
        /// showed the cost of the old arrangement: the WorkbookOpen
        /// event fired before the engine started, and the already-open
        /// document's frame was only picked up by a later throttled
        /// pulse — "First frame seen" at +2559 ms, the bar visible
        /// ~3.1 s after launch. Only RenderIfChanged stays throttled.
        /// </summary>
        public void ReconcileStructure()
        {
            List<DocItem> docs;
            try { docs = _adapter.GetDocuments(); }
            catch (Exception) { return; }
            ReconcileStructure(docs);
        }

        private void ReconcileStructure(List<DocItem> docs)
        {
            ResolveFrames(docs);
            ApplyVisibility(docs);
            ReconcileBars(docs);
        }

        private IntPtr FrameOf(DocItem doc)
        {
            if (doc == null) return IntPtr.Zero;
            IntPtr frame;
            return _docFrames.TryGetValue(doc.Key, out frame) ? frame : IntPtr.Zero;
        }

        private DocItem DocForFrame(IntPtr frame)
        {
            if (frame == IntPtr.Zero) return null;
            foreach (DocItem doc in _orderedDocs)
            {
                if (FrameOf(doc) == frame) return doc;
            }
            return null;
        }

        /// <summary>The bar that should own dialogs right now: the active frame's bar, else any live bar, else null.</summary>
        private IWin32Window DialogOwner
        {
            get
            {
                TabBarForm bar;
                if (_activeFrame != IntPtr.Zero && _bars.TryGetValue(_activeFrame, out bar)) return bar;
                foreach (TabBarForm any in _bars.Values) return any;
                return null;
            }
        }

        // ------------------------------------------------------------------
        // Frame resolution
        // ------------------------------------------------------------------

        private void ResolveFrames(List<DocItem> docs)
        {
            _docFrames.Clear();
            var used = new HashSet<IntPtr>();
            foreach (DocItem doc in docs)
            {
                IntPtr frame = IntPtr.Zero;
                try { frame = _adapter.GetDocumentFrameHandle(doc); }
                catch (Exception) { frame = IntPtr.Zero; }

                // Two documents must never claim the same frame (can
                // only happen through the caption fallback): the second
                // one falls back to COM mode instead of fighting over it.
                if (frame != IntPtr.Zero && used.Contains(frame)) frame = IntPtr.Zero;
                if (frame != IntPtr.Zero) used.Add(frame);
                _docFrames[doc.Key] = frame;

                if (frame != IntPtr.Zero && !_loggedFrameMode)
                {
                    _loggedFrameMode = true;
                    RibbonLog.Write("Window mode: frame-level (SW_HIDE on top-level frames), host=" + _adapter.Kind);
                }
                if (frame == IntPtr.Zero && !_loggedComMode)
                {
                    _loggedComMode = true;
                    RibbonLog.Write("Window mode: COM inner-window fallback for at least one document, host=" + _adapter.Kind);
                }
            }

            IntPtr prevActiveFrame = _activeFrame;
            DocItem active = docs.FirstOrDefault(d => d.IsActive);
            _activeFrame = active != null ? FrameOf(active) : IntPtr.Zero;

            // v2.3.2 timing log: the first time each frame is seen.
            foreach (DocItem doc in docs)
            {
                IntPtr frame = FrameOf(doc);
                if (frame != IntPtr.Zero && _seenFrames.Add(frame))
                {
                    RibbonLog.WriteTimed("First frame seen: 0x" + frame.ToString("X") + " (" + doc.Title + ")");
                    // v2.5.8: a new document window opens cascaded / at its own
                    // size: make it match the window the user was working in.
                    if (prevActiveFrame != IntPtr.Zero && prevActiveFrame != frame
                        && FrameNative.SyncPlacement(prevActiveFrame, frame))
                        RibbonLog.Write("Window placement synced: new frame 0x" + frame.ToString("X")
                            + " now matches 0x" + prevActiveFrame.ToString("X"));
                }
            }
            _seenFrames.RemoveWhere(h => !FrameNative.IsWindow(h));

            // v2.3.2 first-activation repaint: the first time a frame
            // becomes the active frame, queue ONE full repaint ~250 ms
            // later — plain open + clicking the Excel window itself
            // must paint the data, not just clicking our tab.
            if (_activeFrame != IntPtr.Zero && _activationRepainted.Add(_activeFrame))
            {
                DeferRepaint(_activeFrame, 250, "first activation");
            }
            _activationRepainted.RemoveWhere(h => !FrameNative.IsWindow(h));
        }

        // ------------------------------------------------------------------
        // Visibility: frame-level primary, COM fallback per document
        // ------------------------------------------------------------------

        private bool FrameModeApplies
        {
            get
            {
                return _settings.SingleWindow
                    && (_adapter.Kind == HostKind.Excel || _adapter.Kind == HostKind.Word);
            }
        }

        // v2.5.4: while a formula is being typed / pointed at in Excel the
        // window machinery stands down. Live report (3 Dec): linking a cell
        // from Hassan to Youns looped forever — a tab click did SW_SHOW target,
        // a COM Activate that Excel rejects in edit mode, then SW_HIDE of the
        // EDITING frame; the next pass saw the old document still active and
        // flipped the frames back, every pulse, without ever completing.
        private bool FormulaEntryActive(List<DocItem> docs)
        {
            if (_adapter.Kind != HostKind.Excel) return false;
            IntPtr probe = _activeFrame;
            if (probe == IntPtr.Zero)
            {
                foreach (DocItem d in docs)
                {
                    IntPtr f = FrameOf(d);
                    if (f != IntPtr.Zero) { probe = f; break; }
                }
            }
            bool editing = FormulaEntryGuard.IsEditing(probe);
            // v2.5.11: settle window — after entry ends, wait for a
            // short quiet gap before hide/show passes resume, so
            // rapid detected/ended toggling (27 Dec log: transitions
            // every few seconds) cannot churn frames. This only
            // extends the stand-down; it never resumes earlier, so
            // cross-workbook links (v2.5.5) cannot regress.
            return editing || FormulaEntryGuard.JustEnded;
        }

        // v2.5.11: while formula entry pauses hide/show, the frames
        // stay visible by design — but only the foreground (or a
        // detached) frame may own a taskbar button. Taskbar-only
        // pass: touches no visibility, activation or placement.
        private void ApplyTaskbarOnly(List<DocItem> docs)
        {
            if (!FrameModeApplies) return;
            foreach (DocItem doc in docs)
            {
                IntPtr frame = FrameOf(doc);
                if (frame == IntPtr.Zero) continue;
                if (_settings.IsDetached(doc.Key) || FrameNative.IsForegroundFrame(frame))
                    RestoreTaskbarButton(frame);
                else
                    SuppressTaskbarButton(frame);
            }
            _taskbarHidden.RemoveWhere(h => !FrameNative.IsWindow(h));
        }

        // v2.5.13 settle state: foreground/active mismatch + minimize-group.
        private int _lastSettleActivateAt;
        private bool _activeWasIconic;
        private int _activeMinimizedAt;

        private void ApplyVisibility(List<DocItem> docs)
        {
            if (FormulaEntryActive(docs))
            {
                ApplyTaskbarOnly(docs);   // v2.5.11: buttons only, no hide/show mid-entry
                return;                   // v2.5.4: no hide / show passes mid-entry
            }
            bool frameMode = FrameModeApplies;
            bool anyActive = docs.Any(d => d.IsActive);

            // v2.5.13: track the active frame being minimized by the
            // user, so the frame Windows pops forward in its place is
            // recognised as part of the same minimize, not a switch.
            IntPtr activeFrameNow = _activeFrame;
            bool activeIconicNow = activeFrameNow != IntPtr.Zero
                && FrameNative.IsWindow(activeFrameNow) && FrameNative.IsIconic(activeFrameNow);
            if (activeIconicNow && !_activeWasIconic)
                _activeMinimizedAt = Environment.TickCount == 0 ? 1 : Environment.TickCount;
            _activeWasIconic = activeIconicNow;

            // v2.5.13 THE SETTLE (27 Dec film): after a quiet switch
            // the FOREGROUND frame is not the COM-active document, so
            // the pass below wants the editing frame visible and the
            // foreground one hidden — but HideFrame rightly refuses
            // the foreground window, and both frames stayed on screen
            // forever, overlapping at different sizes. Resolve the
            // mismatch at its root: the document the user is looking
            // at becomes the active document (COM), then the next
            // pass hides the other frame. Exception: within ~1.2 s
            // of the user minimizing the active frame, the popped-up
            // frame is hidden instead — minimize acts on the group.
            if (frameMode && anyActive)
            {
                IntPtr fg = FrameNative.ForegroundFrame();
                if (fg != IntPtr.Zero && fg != activeFrameNow
                    && FrameNative.IsWindowVisible(fg) && !FrameNative.IsIconic(fg))
                {
                    DocItem fgDoc = null;
                    foreach (DocItem d in docs)
                        if (FrameOf(d) == fg) { fgDoc = d; break; }
                    if (fgDoc != null && !fgDoc.IsActive && !_settings.IsDetached(fgDoc.Key))
                    {
                        int now = Environment.TickCount;
                        bool justMinimized = activeIconicNow && _activeMinimizedAt != 0
                            && unchecked(now - _activeMinimizedAt) < 1200;
                        if (justMinimized)
                        {
                            RibbonLog.Write("Minimize group: hiding popped-up frame 0x" + fg.ToString("X")
                                + " (active frame was just minimized)");
                            SuppressTaskbarButton(fg);
                            FrameNative.ShowWindow(fg, FrameNative.SW_HIDE);
                            _hiddenFrames.Add(fg);
                        }
                        else if (unchecked(now - _lastSettleActivateAt) >= 1500)
                        {
                            _lastSettleActivateAt = now == 0 ? 1 : now;
                            RibbonLog.Write("Settle: foreground frame 0x" + fg.ToString("X")
                                + " (" + fgDoc.Title + ") is not the active document; activating it");
                            try { _adapter.Activate(fgDoc); } catch (Exception) { }
                            return;   // next pulse settles visibility on fresh state
                        }
                    }
                }
            }

            // v2.5.7: the frame we are about to KEEP may be minimized (live
            // check 9 Dec 09:48: hassan 2 visible+minimized, Hassan hidden by
            // the pass that ended a pointing session -> the only window left
            // was a taskbar icon, "Excel went down"). If the frame to keep is
            // minimized, a visible, non-minimized frame (the one the user is
            // looking at) must not be hidden.
            bool keptIsMinimized = false;
            foreach (DocItem d0 in docs)
            {
                if (!d0.IsActive) continue;
                IntPtr f0 = FrameOf(d0);
                if (f0 != IntPtr.Zero && FrameNative.IsWindow(f0) && FrameNative.IsIconic(f0)) keptIsMinimized = true;
                break;
            }

            foreach (DocItem doc in docs)
            {
                IntPtr frame = FrameOf(doc);
                bool detached = _settings.IsDetached(doc.Key);

                if (frame != IntPtr.Zero)
                {
                    // Frame-managed document: its inner window must
                    // never stay COM-hidden (mode transition from a
                    // frameless past, or a pre-v2.3.1 session).
                    EnsureInnerVisible(doc);

                    if (frameMode)
                    {
                        // While NO document reports active (transient
                        // host states) hide nothing — a wrong hide here
                        // is exactly the "blank window" failure shape.
                        bool wantVisible = !anyActive || doc.IsActive || detached;
                        // v2.5.11: one taskbar button. The kept frame
                        // (active, detached, or — while none reports
                        // active — the foreground one) keeps its
                        // button; every other frame loses it even
                        // while it must stay visible.
                        bool keepButton = detached || doc.IsActive
                            || (!anyActive && FrameNative.IsForegroundFrame(frame));
                        if (keepButton) RestoreTaskbarButton(frame);
                        else SuppressTaskbarButton(frame);
                        if (wantVisible) ShowFrame(frame, false);
                        else if (keptIsMinimized && FrameNative.IsWindowVisible(frame) && !FrameNative.IsIconic(frame)
                                 && FrameNative.IsForegroundFrame(frame))
                        {
                            // v2.5.13: only the frame the user is
                            // actually looking at is kept (the settle
                            // above activates it); a merely-visible
                            // frame no longer pops up when the active
                            // window is minimized — minimize is group.
                            if (_keepVisibleLogged.Add(frame))
                                RibbonLog.Write("Keeping frame 0x" + frame.ToString("X")
                                    + " visible: it is the foreground window while the active frame is minimized");
                        }
                        else HideFrame(frame);
                    }
                    else
                    {
                        // Single-window off / PowerPoint: we never hide
                        // frames; restore any frame we hid earlier.
                        RestoreTaskbarButton(frame);
                        ShowFrame(frame, false);
                    }

                    // Startup/active recovery: the ACTIVE document's
                    // frame must be visible even if something outside
                    // our bookkeeping hid it.
                    if (doc.IsActive && !FrameNative.IsWindowVisible(frame))
                    {
                        FrameNative.ShowWindow(frame, FrameNative.SW_SHOW);
                        ForceRepaint(frame);
                    }
                }
                else if (frameMode)
                {
                    // Frameless document: legacy COM inner-window mode.
                    SetWindowVisibleCached(doc, detached || doc.IsActive);
                }
                else
                {
                    SetWindowVisibleCached(doc, true);
                }
            }

            // v2.5.13 one-window geometry: every non-detached frame
            // that is not the user's current window adopts the active
            // frame's exact placement (maximized state + rectangle),
            // so a kept-visible frame sits exactly behind the active
            // one and a hidden frame never reappears at a stale size.
            // The active/foreground frame itself is never moved, and
            // a minimized active frame syncs nothing.
            if (frameMode && anyActive && activeFrameNow != IntPtr.Zero
                && FrameNative.IsWindow(activeFrameNow) && !FrameNative.IsIconic(activeFrameNow)
                && FrameNative.IsWindowVisible(activeFrameNow))
            {
                foreach (DocItem doc in docs)
                {
                    if (doc.IsActive || _settings.IsDetached(doc.Key)) continue;
                    IntPtr frame = FrameOf(doc);
                    if (frame == IntPtr.Zero || frame == activeFrameNow) continue;
                    if (FrameNative.IsForegroundFrame(frame)) continue;
                    if (FrameNative.IsIconic(frame)) continue;   // never un-minimize by syncing
                    if (FrameNative.SyncPlacement(activeFrameNow, frame))
                        RibbonLog.Write("Window placement synced: frame 0x" + frame.ToString("X")
                            + " now matches active 0x" + activeFrameNow.ToString("X"));
                }
            }

            // Forget frames that died while hidden (their document is
            // gone; in SDI hosts the frame dies with the document).
            _hiddenFrames.RemoveWhere(h => !FrameNative.IsWindow(h));
            _taskbarHidden.RemoveWhere(h => !FrameNative.IsWindow(h));
        }

        // v2.5.11: taskbar-button bookkeeping. DeleteTab removes the
        // button/thumbnail without hiding the window; AddTab brings
        // it back. Both are no-ops when already in that state.
        private void SuppressTaskbarButton(IntPtr frame)
        {
            if (frame == IntPtr.Zero || !_taskbarHidden.Add(frame)) return;
            if (FrameNative.IsWindow(frame) && TaskbarNative.DeleteTab(frame))
                RibbonLog.Write("Taskbar button removed: frame 0x" + frame.ToString("X"));
        }

        private void RestoreTaskbarButton(IntPtr frame)
        {
            if (frame == IntPtr.Zero || !_taskbarHidden.Remove(frame)) return;
            if (FrameNative.IsWindow(frame) && TaskbarNative.AddTab(frame))
                RibbonLog.Write("Taskbar button restored: frame 0x" + frame.ToString("X"));
        }

        private readonly HashSet<IntPtr> _fgSkipLogged = new HashSet<IntPtr>();
        private readonly HashSet<IntPtr> _keepVisibleLogged = new HashSet<IntPtr>();

        private void HideFrame(IntPtr frame)
        {
            if (frame == IntPtr.Zero || _hiddenFrames.Contains(frame)) return;
            if (!FrameNative.IsWindow(frame)) return;
            if (!FrameNative.IsWindowVisible(frame)) return;

            // v2.5.5: never hide the window the user is working in. Live log
            // 6 Dec 17:21: after the 60 s formula-entry pause expired, a stale
            // "active document" from COM (Excel rejects COM in edit mode)
            // made the pass hide the FOREGROUND frame — Excel vanished to the
            // taskbar. The next pass hides it once the foreground has moved.
            if (FrameNative.IsForegroundFrame(frame))
            {
                if (_fgSkipLogged.Add(frame))
                    RibbonLog.Write("Hide skipped: frame 0x" + frame.ToString("X") + " is the foreground window");
                return;
            }

            if (FormulaEntryGuard.Recent)
                RibbonLog.Write("Hide frame 0x" + frame.ToString("X") + " (within 60 s of formula entry)");
            SuppressTaskbarButton(frame);
            FrameNative.ShowWindow(frame, FrameNative.SW_HIDE);
            _hiddenFrames.Add(frame);
        }

        /// <summary>Re-shows a frame ONLY if we hid it. activate=true is for the switch fast path.</summary>
        private bool ShowFrame(IntPtr frame, bool activate)
        {
            if (frame == IntPtr.Zero) return false;
            if (!_hiddenFrames.Remove(frame)) return false;
            if (!FrameNative.IsWindow(frame)) return false;
            if (FormulaEntryGuard.Recent)
                RibbonLog.Write("Show frame 0x" + frame.ToString("X") + " (within 60 s of formula entry)");
            FrameNative.ShowWindow(frame, activate ? FrameNative.SW_SHOW : FrameNative.SW_SHOWNA);
            ForceRepaint(frame);
            return true;
        }

        /// <summary>Restores EVERY frame we hid (shutdown / disconnect / bar hidden). Never leaves one behind.</summary>
        public void UnhideAllFrames()
        {
            foreach (IntPtr frame in new List<IntPtr>(_hiddenFrames))
            {
                try
                {
                    if (FrameNative.IsWindow(frame))
                    {
                        FrameNative.ShowWindow(frame, FrameNative.SW_SHOWNA);
                    }
                }
                catch (Exception) { /* Host may already be gone. */ }
            }
            _hiddenFrames.Clear();
            foreach (IntPtr frame in new List<IntPtr>(_taskbarHidden))
            {
                try { RestoreTaskbarButton(frame); }
                catch (Exception) { /* Host may already be gone. */ }
            }
        }

        /// <summary>
        /// One-time startup recovery (called from Connect's
        /// OnStartupComplete): if a previous add-in session died while
        /// frames were SW_HIDden, those frames belong to documents
        /// whose inner windows are COM-visible (we never hide inner
        /// windows in frame mode) — show them again; ApplyVisibility
        /// then re-hides the inactive ones per the mode rules.
        /// Workbooks the HOST keeps hidden (e.g. a personal macro
        /// workbook, COM-visible = false) are deliberately skipped.
        /// </summary>
        public void RecoverFrames()
        {
            try
            {
                foreach (DocItem doc in _adapter.GetDocuments())
                {
                    IntPtr frame = IntPtr.Zero;
                    try { frame = _adapter.GetDocumentFrameHandle(doc); }
                    catch (Exception) { frame = IntPtr.Zero; }
                    if (frame == IntPtr.Zero) continue;
                    if (FrameNative.IsWindowVisible(frame)) continue;
                    bool innerVisible;
                    try { innerVisible = _adapter.IsWindowVisible(doc); }
                    catch (Exception) { innerVisible = true; }
                    if (!innerVisible) continue;
                    FrameNative.ShowWindow(frame, FrameNative.SW_SHOWNA);
                    ForceRepaint(frame);
                }
            }
            catch (Exception) { /* Recovery is strictly best-effort. */ }
        }

        // ---------------- Legacy COM fallback ----------------

        private void SetWindowVisibleCached(DocItem doc, bool visible)
        {
            bool last;
            if (_comVisState.TryGetValue(doc.Key, out last) && last == visible) return;
            _adapter.SetWindowVisible(doc, visible);
            _comVisState[doc.Key] = visible;
            if (visible) _comHiddenDocs.Remove(doc.Key);
            else _comHiddenDocs.Add(doc.Key);
        }

        private void EnsureInnerVisible(DocItem doc)
        {
            if (doc == null || !_comHiddenDocs.Contains(doc.Key)) return;
            _adapter.SetWindowVisible(doc, true);
            _comVisState[doc.Key] = true;
            _comHiddenDocs.Remove(doc.Key);
        }

        // ------------------------------------------------------------------
        // Bars: one per frame
        // ------------------------------------------------------------------

        private void ReconcileBars(List<DocItem> docs)
        {
            bool suspended = !_settings.Visible
                || (_settings.HideWhenSingleTab && docs.Count <= 1);
            if (suspended)
            {
                if (!_barsSuspended)
                {
                    _barsSuspended = true;
                    RibbonLog.Write("Bars suspended: " + (!_settings.Visible
                        ? "tab bar hidden in settings"
                        : "single-tab auto-hide"));
                }
                SuspendAllBars("suspended");
                return;
            }
            if (_barsSuspended)
            {
                _barsSuspended = false;
                RibbonLog.Write("Bars resumed");
            }

            var wanted = new HashSet<IntPtr>();
            foreach (DocItem doc in docs)
            {
                // Detached documents keep their own native window with
                // no bar (v2.2 semantics, unchanged).
                if (_settings.IsDetached(doc.Key)) continue;
                IntPtr frame = FrameOf(doc);
                if (frame != IntPtr.Zero) wanted.Add(frame);
            }

            // Disposal with a grace period: a live frame that drops
            // out of `wanted` for ONE reconcile (transient enumeration
            // gap while the host shuffles windows) keeps its bar; only
            // a dead frame window, or two consecutive misses, dispose
            // it. Instant disposal on a transient gap is a prime
            // suspect for "the tabs disappear until I click".
            var dead = new List<IntPtr>();
            foreach (IntPtr frame in _bars.Keys)
            {
                if (wanted.Contains(frame))
                {
                    _barMissCounts.Remove(frame);
                    continue;
                }
                if (!FrameNative.IsWindow(frame))
                {
                    dead.Add(frame);
                    continue;
                }
                int misses;
                _barMissCounts.TryGetValue(frame, out misses);
                misses++;
                _barMissCounts[frame] = misses;
                if (misses >= 2) dead.Add(frame);
            }
            foreach (IntPtr frame in dead)
            {
                DisposeBar(frame, FrameNative.IsWindow(frame)
                    ? "frame not wanted for 2 consecutive reconciles"
                    : "frame window gone");
            }

            foreach (IntPtr frame in wanted)
            {
                if (_bars.ContainsKey(frame)) continue;

                // v2.3.2 DEFERRED EMBED: the bar is created now but
                // NOT docked synchronously — docking inside the open/
                // activate pulse shifts the document child before the
                // host's first paint (the grey screen). The embed is
                // queued and retried until the frame has a
                // document-area child; see TryDeferredEmbed.
                // v2.3.3: the first attempt runs at +50 ms (was
                // +300 ms) — the child gate + the 150 ms retry loop
                // already keep us from embedding too early, and the
                // target is a bar visible < 1 s after the frame
                // exists (the user's log showed ~3.1 s).
                var bar = new TabBarForm(this, frame);
                _bars[frame] = bar;
                var state = new FrameEmbedState
                {
                    FirstSeenMs = DeferClock.ElapsedMilliseconds,
                    Attempts = 0,
                    EmbedPending = true
                };
                _embedStates[frame] = state;
                RibbonLog.WriteTimed("Bar created, embed deferred, frame 0x" + frame.ToString("X"));
                IntPtr captured = frame;
                Defer(50, delegate { TryDeferredEmbed(captured); });
                if (_visuals.Count > 0) bar.RenderTabs(_visuals);
            }

            foreach (KeyValuePair<IntPtr, TabBarForm> pair in _bars)
            {
                // While an embed is pending, hands off: per-pulse
                // MaintainDock would short-circuit the deferral by
                // docking immediately (MaintainDock falls back to
                // EnsureDocked when undocked).
                FrameEmbedState state;
                if (_embedStates.TryGetValue(pair.Key, out state) && state.EmbedPending) continue;
                try { pair.Value.MaintainDock(); }
                catch (Exception) { /* Next pulse retries. */ }
            }

            SelfHealActiveBar();
        }

        /// <summary>
        /// The deferred embed itself. First attempt ~50 ms after a
        /// frame's bar was created (v2.3.3; was ~300 ms in v2.3.2);
        /// if the frame does not yet show a document-area
        /// child (the host is still laying the window out), retries
        /// every ~150 ms up to ~20 attempts and then embeds anyway
        /// (best effort). After a successful embed the frame gets the
        /// embed's own immediate repaint (inside EnsureDocked) PLUS a
        /// second full repaint queued +200 ms later, in case the host
        /// laid out after us.
        /// </summary>
        private void TryDeferredEmbed(IntPtr frame)
        {
            TabBarForm bar;
            FrameEmbedState state;
            if (!_bars.TryGetValue(frame, out bar)) return;               // disposed meanwhile
            if (!_embedStates.TryGetValue(frame, out state)) return;
            if (!state.EmbedPending) return;
            if (!FrameNative.IsWindow(frame))
            {
                state.EmbedPending = false;
                return;
            }

            state.Attempts++;
            bool ready = FrameNative.HasLargeDirectChild(frame, bar.Handle);
            if (!ready && state.Attempts < 20)
            {
                Defer(150, delegate { TryDeferredEmbed(frame); });
                return;
            }

            state.EmbedPending = false;
            try { bar.EnsureDocked(); }
            catch (Exception) { /* MaintainDock retries on later pulses. */ }
            RibbonLog.WriteTimed("Embed executed, frame 0x" + frame.ToString("X")
                + ", attempts=" + state.Attempts + (ready ? "" : " (best effort: no document child seen)"));
            DeferRepaint(frame, 200, "after embed");
        }

        /// <summary>
        /// INVARIANT (v2.3.2): every VISIBLE host frame always has its
        /// bar visible. The user filmed the tabs vanishing when he
        /// returned to a window, reappearing only after a click. Any
        /// path that hid/detached a bar without a guaranteed re-show
        /// is healed here on every reconcile: if the ACTIVE frame's
        /// bar is not window-visible (and no embed is pending for it),
        /// re-dock/re-show it and repaint the frame.
        /// </summary>
        /// <summary>v2.3.9: ~40 ms guard for the ACTIVE frame only (see EmbeddedDock.QuickDeviationCheck).</summary>
        public void FastGuard()
        {
            if (_activeFrame == IntPtr.Zero) return;
            TabBarForm bar;
            if (_bars.TryGetValue(_activeFrame, out bar)) bar.FastGuard();
        }

        private void SelfHealActiveBar()
        {
            if (_activeFrame == IntPtr.Zero) return;
            if (!FrameNative.IsWindow(_activeFrame)) return;
            if (!FrameNative.IsWindowVisible(_activeFrame)) return;
            if (EmbeddedDock.IsMinimized(_activeFrame)) return;   // v2.4.8: nothing to heal while minimized

            TabBarForm bar;
            if (!_bars.TryGetValue(_activeFrame, out bar)) return;
            FrameEmbedState state;
            if (_embedStates.TryGetValue(_activeFrame, out state) && state.EmbedPending) return;

            if (!bar.IsBarVisible)
            {
                // v2.4.2: not while the host is in Backstage / a transient state without its ribbon.
                if (!EmbeddedDock.HasVisibleTopDocked(_activeFrame, bar.Handle)) return;
                RibbonLog.Write("Bar self-heal: active frame's bar was not visible — re-docking, frame 0x"
                    + _activeFrame.ToString("X"));
                try { bar.EnsureDocked(); }
                catch (Exception) { /* Next pulse retries. */ }
                ForceRepaint(_activeFrame);
            }
        }

        private void DisposeBar(IntPtr frame, string reason)
        {
            TabBarForm bar;
            if (!_bars.TryGetValue(frame, out bar)) return;
            _bars.Remove(frame);
            _embedStates.Remove(frame);
            _barMissCounts.Remove(frame);
            RibbonLog.Write("Bar disposed (" + reason + "), frame 0x" + frame.ToString("X"));
            try { bar.DisposeBar(); }
            catch (Exception) { /* Frame may already be gone. */ }
        }

        private void SuspendAllBars(string reason)
        {
            foreach (IntPtr frame in new List<IntPtr>(_bars.Keys)) DisposeBar(frame, reason);
        }

        /// <summary>Full teardown for Connect's disconnect path: stop deferred work, restore all frames, dispose all bars.</summary>
        public void Shutdown()
        {
            try { _deferTimer.Stop(); } catch (Exception) { /* shutting down anyway */ }
            _deferred.Clear();
            UnhideAllFrames();
            SuspendAllBars("shutdown");
        }

        // ------------------------------------------------------------------
        // Rendering: ordering, signature, visuals — pushed to every bar
        // ------------------------------------------------------------------

        private void RenderIfChanged(List<DocItem> docs, bool force)
        {
            // Reconcile the manual (drag) order with the live list.
            var keys = new HashSet<string>(docs.Select(d => d.Key), StringComparer.OrdinalIgnoreCase);
            _displayOrder.RemoveAll(k => !keys.Contains(k));
            foreach (DocItem d in docs)
            {
                if (!_displayOrder.Contains(d.Key, StringComparer.OrdinalIgnoreCase)) _displayOrder.Add(d.Key);
            }

            List<DocItem> ordered = docs
                .OrderBy(d => _displayOrder.FindIndex(k => string.Equals(k, d.Key, StringComparison.OrdinalIgnoreCase)))
                .ToList();

            if (_settings.GroupingEnabled)
            {
                ordered = ordered
                    .OrderBy(d => string.IsNullOrEmpty(_settings.GetGroup(d.Key)) ? 1 : 0)
                    .ThenBy(d => _settings.GetGroup(d.Key), StringComparer.OrdinalIgnoreCase)
                    .ToList();
            }

            // Pinned documents float to the very start of the bar.
            ordered = ordered
                .OrderByDescending(d => _settings.IsPinned(d.Key) ? 1 : 0)
                .ToList();
            _orderedDocs = ordered;

            var parts = new List<string>();
            foreach (DocItem d in ordered)
            {
                parts.Add(d.Key + "|" + (d.IsActive ? "1" : "0") + "|" + (d.IsModified ? "M" : "")
                    + "|" + _settings.GetGroup(d.Key)
                    + "|" + (_settings.IsLocked(d.Key) ? "L" : "")
                    + "|" + _settings.GetTabColor(d.Key)
                    + "|" + (_settings.IsDetached(d.Key) ? "D" : "")
                    + "|" + (_settings.IsPinned(d.Key) ? "P" : ""));
            }
            string signature = string.Join(";", parts.ToArray());
            if (!force && string.Equals(signature, _signature, StringComparison.Ordinal)) return;
            _signature = signature;

            TrackDocumentSetChanges(ordered);

            var visuals = new List<TabVisual>();
            string previousGroup = null;
            foreach (DocItem doc in ordered)
            {
                string group = _settings.GroupingEnabled ? _settings.GetGroup(doc.Key) : string.Empty;
                visuals.Add(new TabVisual
                {
                    Doc = doc,
                    Accent = TabStripControl.AccentFor(doc.Title),
                    Group = group,
                    GroupLabel = !string.IsNullOrEmpty(group) && group != previousGroup ? group : null,
                    Locked = _settings.IsLocked(doc.Key),
                    ColorOverrideArgb = _settings.GetTabColor(doc.Key),
                    Pinned = _settings.IsPinned(doc.Key)
                });
                previousGroup = group;
            }
            _visuals = visuals;

            foreach (TabBarForm bar in _bars.Values)
            {
                try { bar.RenderTabs(_visuals); }
                catch (Exception) { /* A dying bar must not break the rest. */ }
            }
        }

        // ------------------------------------------------------------------
        // Recently-closed stack + session-restore bookkeeping
        // ------------------------------------------------------------------

        private void TrackDocumentSetChanges(List<DocItem> ordered)
        {
            var current = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (DocItem d in ordered) current.Add(d.Key);

            bool dirty = false;
            if (_lastDocKeys != null)
            {
                foreach (string key in _lastDocKeys)
                {
                    if (!current.Contains(key) && IsSavedPath(key))
                    {
                        _settings.PushClosed(key);
                        dirty = true;
                    }
                }

                // v2.3.2 new-document repaint: a previously unseen
                // document key means a file was just opened — possibly
                // into a frame Excel REUSED (no new frame, so no
                // deferred embed fires for it). Queue a full repaint
                // of its frame +250 ms out so a plain open paints even
                // in the reused-frame case.
                foreach (string key in current)
                {
                    if (_lastDocKeys.Contains(key)) continue;
                    IntPtr frame;
                    if (_docFrames.TryGetValue(key, out frame) && frame != IntPtr.Zero)
                    {
                        DeferRepaint(frame, 250, "new document");
                    }
                }
            }
            _lastDocKeys = current;

            var openPaths = new List<string>();
            foreach (DocItem d in ordered)
            {
                if (IsSavedPath(d.Key) && !openPaths.Contains(d.Key, StringComparer.OrdinalIgnoreCase))
                {
                    openPaths.Add(d.Key);
                }
            }
            if (!openPaths.SequenceEqual(_settings.OpenDocPaths, StringComparer.OrdinalIgnoreCase))
            {
                _settings.OpenDocPaths = openPaths;
                dirty = true;
            }
            if (dirty) _settings.Save();
        }

        /// <summary>Reopens the most recently closed document (Ctrl+Shift+T).</summary>
        public bool ReopenLastClosed()
        {
            while (_settings.ClosedDocs.Count > 0)
            {
                string path = _settings.PopClosed();
                _settings.Save();
                if (path != null && System.IO.File.Exists(path))
                {
                    _adapter.OpenFiles(new[] { path });
                    return true;
                }
            }
            return false;
        }

        /// <summary>Reopens one specific path from the Recently Closed menu.</summary>
        public void ReopenClosedPath(string path)
        {
            if (string.IsNullOrEmpty(path)) return;
            _settings.ClosedDocs.RemoveAll(p => string.Equals(p, path, StringComparison.OrdinalIgnoreCase));
            _settings.Save();
            if (System.IO.File.Exists(path)) _adapter.OpenFiles(new[] { path });
        }

        internal static bool IsSavedPath(string key)
        {
            if (string.IsNullOrEmpty(key)) return false;
            try { return System.IO.Path.IsPathRooted(key) && System.IO.File.Exists(key); }
            catch (Exception) { return false; }
        }

        // ------------------------------------------------------------------
        // THE SWITCH (v2.3.1 instant path)
        // ------------------------------------------------------------------

        /// <summary>
        /// Tab switch: SW_SHOW the target frame, COM-activate the
        /// document, SW_HIDE the previous frame, force-repaint the
        /// target — then one reconcile pass settles bookkeeping. No
        /// docking work, no redraw freezing: every frame already has
        /// its own embedded bar, and the strip's slide animation runs
        /// afterwards inside the now-visible bar when the refresh
        /// pushes the new active tab to it.
        /// </summary>
        public void ActivateDocument(DocItem doc)
        {
            if (doc == null) return;

            IntPtr target = IntPtr.Zero;
            try { target = _adapter.GetDocumentFrameHandle(doc); }
            catch (Exception) { target = IntPtr.Zero; }
            IntPtr previous = _activeFrame;

            // v2.5.4: mid-formula tab click = native switch only: bring the
            // target frame forward, keep the editing frame visible, skip the
            // COM Activate (rejected in edit mode) — Excel itself then points
            // at the other workbook and hands activation back on Enter.
            if (target != IntPtr.Zero && _adapter.Kind == HostKind.Excel
                && FormulaEntryGuard.RawSignal(target))
            {
                // v2.5.13: align BEFORE showing, so the target never
                // flashes at a stale size over the editing frame.
                if (previous != IntPtr.Zero && previous != target
                    && FrameNative.SyncPlacement(previous, target))
                    RibbonLog.Write("Window placement synced: frame 0x" + target.ToString("X") + " now matches 0x" + previous.ToString("X"));
                try { ShowFrame(target, true); } catch (Exception) { }
                // v2.5.11: both frames stay visible while pointing,
                // but only the one in front owns a taskbar button.
                RestoreTaskbarButton(target);
                if (previous != IntPtr.Zero && previous != target)
                {
                    DocItem prevDoc = DocForFrame(previous);
                    if (prevDoc == null || !_settings.IsDetached(prevDoc.Key))
                        SuppressTaskbarButton(previous);
                }
                // v2.5.6: a minimized target stays minimized after SW_SHOW /
                // SetForegroundWindow ("Excel went down to the taskbar").
                try { if (FrameNative.IsIconic(target)) FrameNative.ShowWindow(target, FrameNative.SW_RESTORE); } catch (Exception) { }
                try { FrameNative.SetForegroundWindow(target); } catch (Exception) { }
                // v2.5.13: the editing frame stays visible for the
                // link, but exactly behind the target — same rect,
                // nothing peeking out at a stale size.
                if (previous != IntPtr.Zero && previous != target)
                    FrameNative.SyncPlacement(target, previous);
                // v2.5.10: NO pointing session (v2.5.6-v2.5.9). It kept every
                // frame visible for up to 5 minutes (3 taskbar buttons, windows
                // piled up) and, with the alignment below, fought manual minimize.
                RibbonLog.Write("Formula entry: quiet switch to frame 0x" + target.ToString("X")
                    + " (editing frame 0x" + previous.ToString("X") + " stays visible behind it, no COM activation, signal="
                    + FormulaEntryGuard.LastSignal + ")");
                return;
            }

            if (target != IntPtr.Zero)
            {
                // v2.5.13: align before showing (no stale-size flash),
                // from the frame the user is leaving.
                if (previous != IntPtr.Zero && previous != target
                    && FrameNative.SyncPlacement(previous, target))
                    RibbonLog.Write("Window placement synced: frame 0x" + target.ToString("X") + " now matches 0x" + previous.ToString("X"));
                // v2.3.4: ShowFrame already repaints a frame it re-shows;
                // repaint again at the end only when it did not (a
                // second synchronous full repaint was pure switch lag).
                bool repainted = ShowFrame(target, true);
                RestoreTaskbarButton(target);
                // v2.5.7: an explicit tab click on a minimized frame restores it.
                try { if (FrameNative.IsIconic(target)) FrameNative.ShowWindow(target, FrameNative.SW_RESTORE); } catch (Exception) { }
                _adapter.Activate(doc);
                try { FrameNative.SetForegroundWindow(target); } catch (Exception) { }

                if (FrameModeApplies)
                {
                    // v2.5.13: hide EVERY other non-detached frame, not
                    // only the previous one — leftovers from an earlier
                    // quiet switch are exactly the floating windows in
                    // the 27 Dec film.
                    List<DocItem> all;
                    try { all = _adapter.GetDocuments(); }
                    catch (Exception) { all = _orderedDocs; }
                    foreach (DocItem other in all)
                    {
                        if (other.Key == doc.Key || _settings.IsDetached(other.Key)) continue;
                        IntPtr f = FrameOf(other);
                        if (f == IntPtr.Zero)
                        {
                            try { f = _adapter.GetDocumentFrameHandle(other); }
                            catch (Exception) { f = IntPtr.Zero; }
                        }
                        if (f != IntPtr.Zero && f != target) HideFrame(f);
                    }
                    if (previous != IntPtr.Zero && previous != target) HideFrame(previous);
                }
                if (!repainted) ForceRepaint(target);
            }
            else
            {
                // Frameless document: legacy inner-window show + activate.
                SetWindowVisibleCached(doc, true);
                _adapter.Activate(doc);
            }

            UpdateDocuments(false);
        }

        /// <summary>Cycles activation to the next (or previous) document. Used by Ctrl+Tab handling in Connect.</summary>
        public void Cycle(bool forward)
        {
            List<DocItem> docs = _orderedDocs.Count > 0 ? _orderedDocs : _adapter.GetDocuments();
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
            if (next != activeIndex) ActivateDocument(docs[next]);
        }

        /// <summary>Alt+1..Alt+9 handler target (called from Connect's keyboard hook).</summary>
        public void SelectTabByIndex(int zeroBasedIndex)
        {
            if (zeroBasedIndex < 0 || zeroBasedIndex >= _orderedDocs.Count) return;
            ActivateDocument(_orderedDocs[zeroBasedIndex]);
        }

        /// <summary>Ctrl+Q handler target (called from Connect's keyboard hook).</summary>
        public void ToggleBarFromShortcut()
        {
            SetBarVisible(!_settings.Visible);
        }

        /// <summary>Show/Hide from the ribbon toggle. Hiding disposes every bar (frames keep their content untouched).</summary>
        public void SetBarVisible(bool visible)
        {
            _settings.Visible = visible;
            _settings.Save();
            if (!visible) SuspendAllBars("hidden by user");
            // When shown again, the next Connect pulse re-creates the bars.
        }

        /// <summary>Called after settings change (ribbon / settings dialog): re-applies the look to every bar and forces a refresh.</summary>
        public void ApplySettings()
        {
            foreach (TabBarForm bar in _bars.Values)
            {
                try
                {
                    bar.ApplyStripSettings();
                    bar.Redock();
                }
                catch (Exception) { /* Next pulse retries. */ }
            }
            UpdateDocuments(true);
        }

        public void ShowSettingsDialog(IWin32Window owner)
        {
            using (var dialog = new SettingsForm(_settings))
            {
                if (dialog.ShowDialog(owner) == DialogResult.OK)
                {
                    ApplySettings();
                }
            }
        }

        // ------------------------------------------------------------------
        // Close paths
        // ------------------------------------------------------------------

        /// <summary>
        /// Close click on a tab. When the ACTIVE tab is closed while
        /// other tabs exist, the reference product asks first — see
        /// ShowCloseReminder. Other closes go straight through.
        /// </summary>
        public void OnCloseRequested(DocItem doc)
        {
            if (doc == null) return;
            // Lock: a locked tab cannot be closed by any path we control.
            if (_settings.IsLocked(doc.Key)) return;

            if (_settings.WarnOnCloseMultiple && _settings.SingleWindow
                && doc.IsActive && _orderedDocs.Count > 1
                && (_adapter.Kind == HostKind.Excel || _adapter.Kind == HostKind.Word))
            {
                CloseReminderResult result = ShowCloseReminder();
                if (result == CloseReminderResult.CloseAll) { CloseAll(); return; }
                if (result == CloseReminderResult.Cancel) return;
                // CloseActive falls through to the plain close below.
            }
            _adapter.Close(doc);
        }

        /// <summary>Closes every document in the list except locked and pinned ones.</summary>
        public void CloseList(IEnumerable<DocItem> docs)
        {
            foreach (DocItem doc in docs)
            {
                if (_settings.IsLocked(doc.Key)) continue;
                // Pinned tabs survive bulk closes; a DIRECT close of the
                // pinned tab itself still works (pin is position, not
                // protection).
                if (_settings.IsPinned(doc.Key)) continue;
                _adapter.Close(doc);
            }
        }

        private CloseReminderResult ShowCloseReminder()
        {
            using (var dialog = new CloseReminderForm())
            {
                dialog.ShowDialog(DialogOwner);
                if (dialog.DontWarnAgain)
                {
                    _settings.WarnOnCloseMultiple = false;
                    _settings.Save();
                }
                return dialog.Result;
            }
        }

        /// <summary>Close All with the reminder first (bar menus and ribbon).</summary>
        public void CloseAllWithReminder()
        {
            if (_settings.WarnOnCloseMultiple && _orderedDocs.Count > 1)
            {
                CloseReminderResult result = ShowCloseReminder();
                if (result == CloseReminderResult.Cancel) return;
                if (result == CloseReminderResult.CloseActive)
                {
                    DocItem active = _orderedDocs.FirstOrDefault(d => d.IsActive);
                    if (active != null) OnCloseRequested(active);
                    return;
                }
            }
            CloseAll();
        }

        public void CloseOthers(DocItem keep)
        {
            CloseList(_adapter.GetDocuments()
                .Where(d => !string.Equals(d.Key, keep.Key, StringComparison.OrdinalIgnoreCase)));
            _adapter.Activate(keep);
        }

        public void CloseLeft(DocItem doc)
        {
            int index = _orderedDocs.FindIndex(d => string.Equals(d.Key, doc.Key, StringComparison.OrdinalIgnoreCase));
            if (index <= 0) return;
            CloseList(_orderedDocs.Take(index).ToList());
        }

        public void CloseRight(DocItem doc)
        {
            int index = _orderedDocs.FindIndex(d => string.Equals(d.Key, doc.Key, StringComparison.OrdinalIgnoreCase));
            if (index < 0) return;
            CloseList(_orderedDocs.Skip(index + 1).ToList());
        }

        public void CloseUnlocked()
        {
            CloseList(_adapter.GetDocuments());
        }

        public void CloseAll()
        {
            CloseList(_adapter.GetDocuments());
        }

        public void OnTabReordered(int from, int to)
        {
            if (from < 0 || to < 0 || from >= _orderedDocs.Count || to >= _orderedDocs.Count) return;
            string fromKey = _orderedDocs[from].Key;
            string toKey = _orderedDocs[to].Key;
            int fromOrder = _displayOrder.FindIndex(k => string.Equals(k, fromKey, StringComparison.OrdinalIgnoreCase));
            int toOrder = _displayOrder.FindIndex(k => string.Equals(k, toKey, StringComparison.OrdinalIgnoreCase));
            if (fromOrder < 0 || toOrder < 0) return;
            _displayOrder.RemoveAt(fromOrder);
            _displayOrder.Insert(toOrder, fromKey);
            UpdateDocuments(true);
        }

        // ------------------------------------------------------------------
        // Document actions that need dialogs (owner = active bar)
        // ------------------------------------------------------------------

        /// <summary>Open... : the host's own multi-select open dialog where available, else a WinForms dialog.</summary>
        public void OpenExisting()
        {
            List<string> paths = null;
            try { paths = _adapter.PickFilesWithHostDialog(); } catch (Exception) { paths = null; }
            if (paths == null)
            {
                using (var dialog = new OpenFileDialog())
                {
                    dialog.Multiselect = true;
                    dialog.Title = "Open";
                    string exts = string.Join(";", _adapter.HostExtensions.Select(e => "*" + e).ToArray());
                    dialog.Filter = _adapter.HostDisplayName + " files|" + exts + "|All files|*.*";
                    if (dialog.ShowDialog(DialogOwner) != DialogResult.OK) return;
                    paths = new List<string>(dialog.FileNames);
                }
            }
            if (paths.Count > 0) _adapter.OpenFiles(paths);
        }

        public void SaveAsDocument(DocItem doc)
        {
            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Save As";
                string exts = string.Join(";", _adapter.HostExtensions.Select(e => "*" + e).ToArray());
                dialog.Filter = _adapter.HostDisplayName + " files|" + exts + "|All files|*.*";
                if (IsSavedPath(doc.Key))
                {
                    dialog.InitialDirectory = System.IO.Path.GetDirectoryName(doc.Key);
                    dialog.FileName = System.IO.Path.GetFileName(doc.Key);
                }
                else
                {
                    dialog.FileName = doc.Title;
                }
                if (dialog.ShowDialog(DialogOwner) != DialogResult.OK) return;
                _adapter.SaveAs(doc, dialog.FileName);
                UpdateDocuments(true);
            }
        }

        public void OpenFolder(DocItem doc)
        {
            if (!IsSavedPath(doc.Key)) return;
            try
            {
                System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + doc.Key + "\"");
            }
            catch (Exception) { /* Explorer unavailable: nothing sensible to fall back to. */ }
        }

        /// <summary>
        /// Rename: only for a saved, unmodified document — close it,
        /// rename the file on disk, reopen it, and carry the per-path
        /// records (group / colour / lock / detached / pinned) over.
        /// </summary>
        public void RenameDocument(DocItem doc)
        {
            if (!IsSavedPath(doc.Key) || doc.IsModified) return;
            string directory = System.IO.Path.GetDirectoryName(doc.Key);
            string oldName = System.IO.Path.GetFileNameWithoutExtension(doc.Key);
            string extension = System.IO.Path.GetExtension(doc.Key);

            string newName = InputDialog.Prompt(DialogOwner, "Rename", "New file name (without extension):", oldName);
            if (string.IsNullOrEmpty(newName)) return;
            newName = newName.Trim();
            foreach (char c in System.IO.Path.GetInvalidFileNameChars())
            {
                newName = newName.Replace(c.ToString(), string.Empty);
            }
            if (newName.Length == 0 || string.Equals(newName, oldName, StringComparison.OrdinalIgnoreCase)) return;

            string newPath = System.IO.Path.Combine(directory, newName + extension);
            if (System.IO.File.Exists(newPath))
            {
                MessageBox.Show(DialogOwner, "A file with that name already exists.", "Rename",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string oldPath = doc.Key;
            try
            {
                _adapter.Close(doc);
                System.IO.File.Move(oldPath, newPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(DialogOwner, "Rename failed: " + ex.Message, "Rename",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            _settings.RemapKey(oldPath, newPath);
            _settings.Save();
            _adapter.OpenFiles(new[] { newPath });
            UpdateDocuments(true);
        }

        /// <summary>
        /// "Open in New Window": the document keeps its own native
        /// top-level window — it is marked detached so the frame hider
        /// never hides it, its frame is shown, and the coordinator
        /// removes the bar from that frame (detached windows carry no
        /// bar, as in v2.2).
        /// </summary>
        public void DetachDocument(DocItem doc)
        {
            if (doc == null || !IsSavedPath(doc.Key)) return;
            _settings.SetDetached(doc.Key, true);
            _settings.Save();
            IntPtr frame = FrameOf(doc);
            if (frame != IntPtr.Zero) { ShowFrame(frame, true); RestoreTaskbarButton(frame); }
            EnsureInnerVisible(doc);
            _adapter.Activate(doc);
            UpdateDocuments(true);
        }

        public void NewInNewWindow()
        {
            _adapter.CreateNew();
            // The new document becomes active; mark it detached on the
            // next refresh cycle once its key is known.
            var timer = new Timer { Interval = 400 };
            timer.Tick += delegate
            {
                timer.Stop();
                timer.Dispose();
                DocItem active = _adapter.GetDocuments().FirstOrDefault(d => d.IsActive);
                if (active != null)
                {
                    _settings.SetDetached(active.Key, true);
                    _settings.Save();
                    UpdateDocuments(true);
                }
            };
            timer.Start();
        }

        // ------------------------------------------------------------------
        // Favorites (two scopes: this host's and the shared "Office")
        // ------------------------------------------------------------------

        /// <summary>The favorites store, loaded lazily and shared by the ribbon, the bars and the manager dialog.</summary>
        public FavoritesFile Favorites
        {
            get
            {
                if (_favorites == null) _favorites = FavoritesStore.Load();
                return _favorites;
            }
        }

        private void SaveFavorites()
        {
            FavoritesStore.Save(Favorites);
            if (FavoritesChanged != null) FavoritesChanged();
        }

        /// <summary>Persists favorites after an external mutation (manager dialog).</summary>
        public void FavPersist()
        {
            SaveFavorites();
        }

        /// <summary>Opens the Favorites manager dialog (ribbon "Manage Favorites…").</summary>
        public void ShowFavoritesManager(IWin32Window owner)
        {
            using (var dialog = new FavoritesManagerForm(this))
            {
                dialog.ShowDialog(owner);
            }
        }

        /// <summary>Creates a new (empty) favorites group in a scope, prompting for the name.</summary>
        public void FavNewGroup(string scope)
        {
            string name = InputDialog.Prompt(DialogOwner, "New Group", "Group name:",
                FavoritesStore.NextDefaultGroupName(Favorites, scope));
            if (string.IsNullOrEmpty(name)) return;
            FavoritesStore.GetOrCreateGroup(Favorites, scope, name.Trim());
            SaveFavorites();
        }

        /// <summary>Deletes a favorites group from a scope.</summary>
        public void FavDeleteGroup(string scope, string groupName)
        {
            List<FavGroupData> groups = FavoritesStore.GetGroups(Favorites, scope);
            FavGroupData group = FavoritesStore.FindGroup(Favorites, scope, groupName);
            if (group != null) groups.Remove(group);
            SaveFavorites();
        }

        private static List<string> SavedDocPaths(IEnumerable<DocItem> docs)
        {
            var paths = new List<string>();
            foreach (DocItem d in docs)
            {
                if (IsSavedPath(d.Key) && !paths.Contains(d.Key, StringComparer.OrdinalIgnoreCase)) paths.Add(d.Key);
            }
            return paths;
        }

        private FavGroupData PickTargetGroup(string scope, string scopeLabel)
        {
            List<FavGroupData> groups = FavoritesStore.GetGroups(Favorites, scope);
            if (groups.Count == 0)
            {
                return FavoritesStore.GetOrCreateGroup(Favorites, scope, FavoritesStore.NextDefaultGroupName(Favorites, scope));
            }
            if (groups.Count == 1) return groups[0];
            var names = groups.Select(g => g.Name).ToList();
            string picked = GroupPickerForm.Pick(DialogOwner, "Add to " + scopeLabel + " Favorites", names);
            if (picked == null) return null;
            return FavoritesStore.FindGroup(Favorites, scope, picked);
        }

        /// <summary>Ribbon "Add to Favorites": add the active document to a group in the scope.</summary>
        public void FavAddActive(string scope, string scopeLabel)
        {
            DocItem active = _orderedDocs.FirstOrDefault(d => d.IsActive);
            if (active == null || !IsSavedPath(active.Key))
            {
                MessageBox.Show(DialogOwner, "The active document has not been saved yet.", "Favorites",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            FavGroupData group = PickTargetGroup(scope, scopeLabel);
            if (group == null) return;
            FavoritesStore.AddFile(group, active.Key);
            SaveFavorites();
        }

        /// <summary>Ribbon "Add to Favorites": add every open (saved) document to a group in the scope.</summary>
        public void FavAddAll(string scope, string scopeLabel)
        {
            List<string> paths = SavedDocPaths(_adapter.GetDocuments());
            if (paths.Count == 0)
            {
                MessageBox.Show(DialogOwner, "No saved documents are open.", "Favorites",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            FavGroupData group = PickTargetGroup(scope, scopeLabel);
            if (group == null) return;
            foreach (string path in paths) FavoritesStore.AddFile(group, path);
            SaveFavorites();
        }

        /// <summary>One group action from the Favorites manager dialog.</summary>
        public void FavGroupAction(string scope, string groupName, string action)
        {
            FavGroupData group = FavoritesStore.FindGroup(Favorites, scope, groupName);
            if (group == null && action != "add" && action != "addAll" && action != "addFiles")
            {
                return;
            }

            switch (action)
            {
                case "add":
                    {
                        DocItem active = _orderedDocs.FirstOrDefault(d => d.IsActive);
                        if (active == null || !IsSavedPath(active.Key))
                        {
                            MessageBox.Show(DialogOwner, "The active document has not been saved yet.", "Favorites",
                                MessageBoxButtons.OK, MessageBoxIcon.Information);
                            return;
                        }
                        if (group == null) group = FavoritesStore.GetOrCreateGroup(Favorites, scope, groupName);
                        FavoritesStore.AddFile(group, active.Key);
                        SaveFavorites();
                        break;
                    }
                case "addAll":
                    {
                        if (group == null) group = FavoritesStore.GetOrCreateGroup(Favorites, scope, groupName);
                        foreach (string path in SavedDocPaths(_adapter.GetDocuments())) FavoritesStore.AddFile(group, path);
                        SaveFavorites();
                        break;
                    }
                case "addFiles":
                    {
                        using (var dialog = new OpenFileDialog())
                        {
                            dialog.Multiselect = true;
                            dialog.Title = "Add Files to this Group";
                            string exts = string.Join(";", _adapter.HostExtensions.Select(e => "*" + e).ToArray());
                            dialog.Filter = _adapter.HostDisplayName + " files|" + exts + "|All files|*.*";
                            if (dialog.ShowDialog(DialogOwner) != DialogResult.OK) return;
                            if (group == null) group = FavoritesStore.GetOrCreateGroup(Favorites, scope, groupName);
                            foreach (string path in dialog.FileNames) FavoritesStore.AddFile(group, path);
                            SaveFavorites();
                        }
                        break;
                    }
                case "open":
                    {
                        // Office-scope groups may hold other hosts' files:
                        // open only files this host can open.
                        var mine = group.Files
                            .Where(p => _adapter.HostExtensions.Contains(
                                System.IO.Path.GetExtension(p) ?? string.Empty, StringComparer.OrdinalIgnoreCase))
                            .ToList();
                        if (mine.Count > 0) _adapter.OpenFiles(mine);
                        break;
                    }
                case "close":
                    {
                        var targets = _adapter.GetDocuments()
                            .Where(d => group.Files.Contains(d.Key, StringComparer.OrdinalIgnoreCase))
                            .ToList();
                        CloseList(targets);
                        break;
                    }
                case "save":
                    {
                        foreach (DocItem d in _adapter.GetDocuments())
                        {
                            if (group.Files.Contains(d.Key, StringComparer.OrdinalIgnoreCase)) _adapter.Save(d);
                        }
                        break;
                    }
                case "organize":
                    {
                        using (var dialog = new OrganizeGroupForm(group))
                        {
                            dialog.ShowDialog(DialogOwner);
                            if (dialog.Deleted)
                            {
                                FavoritesStore.GetGroups(Favorites, scope).Remove(group);
                                SaveFavorites();
                            }
                            else if (dialog.Changed)
                            {
                                SaveFavorites();
                            }
                        }
                        break;
                    }
            }
        }

        /// <summary>Backup menu: export one scope to a JSON file chosen by the user.</summary>
        public void FavExport(string scope, string scopeLabel)
        {
            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Export " + scopeLabel + " Favorites";
                dialog.Filter = "Favorites JSON|*.json|All files|*.*";
                dialog.FileName = scopeLabel.Replace(" ", string.Empty) + "Favorites.json";
                if (dialog.ShowDialog(DialogOwner) != DialogResult.OK) return;
                FavoritesStore.ExportScope(Favorites, scope, dialog.FileName);
            }
        }

        /// <summary>Backup menu: import a favorites JSON file, merging into the current store.</summary>
        public void FavImport()
        {
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Import Favorites";
                dialog.Filter = "Favorites JSON|*.json|All files|*.*";
                if (dialog.ShowDialog(DialogOwner) != DialogResult.OK) return;
                int added = FavoritesStore.ImportMerge(Favorites, dialog.FileName);
                SaveFavorites();
                MessageBox.Show(DialogOwner, "Imported " + added + " group(s).", "Favorites",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // ------------------------------------------------------------------
        // Repaint guarantee + frame Win32
        // ------------------------------------------------------------------

        private const int RDW_INVALIDATE = 0x0001;
        private const int RDW_ERASE = 0x0004;
        private const int RDW_FRAME = 0x0400;
        private const int RDW_ALLCHILDREN = 0x0080;
        private const int RDW_UPDATENOW = 0x0100;

        /// <summary>
        /// Forces one full repaint of a frame and ALL its children —
        /// the grey-screen killer: called after a bar first embeds,
        /// after every frame show and after every switch.
        /// </summary>
        internal static void ForceRepaint(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return;
            try
            {
                FrameNative.RedrawWindow(hwnd, IntPtr.Zero, IntPtr.Zero,
                    RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN | RDW_UPDATENOW);
            }
            catch (Exception) { /* Best effort. */ }
        }
    }

    /// <summary>Minimal user32 surface for frame-level window management (v2.3.1).</summary>
    /// <summary>
    /// v2.5.4: formula-entry state with a safety valve. Logs only the
    /// TRANSITIONS (the 3 Dec log showed per-second sampling is noise) and
    /// stops standing down after 60 s of continuous "editing" so a
    /// misdetection can never freeze tab handling for good.
    /// </summary>
    internal static class FormulaEntryGuard
    {
        private static int _since;          // TickCount when confirmed entry began, 0 = not editing
        private static bool _expired;
        private static int _rawSince;       // TickCount raw signal first seen this episode
        private static int _rawFalseSince;  // TickCount raw signal first absent after entry
        private static bool _ignoredLogged; // one log line per ignored-signal episode

        private static int _lastActive;     // TickCount of the last "editing" answer
        private static int _endedAt;        // TickCount when entry last ended, 0 = never

        /// <summary>Which signal fired last (caret/focus/root classes) — diagnostic.</summary>
        public static string LastSignal = "none";

        /// <summary>True within 60 s after formula entry was last active (diagnostic logging).</summary>
        public static bool Recent
        {
            get { return _lastActive != 0 && unchecked(Environment.TickCount - _lastActive) < 60000; }
        }

        /// <summary>
        /// v2.5.11: true for a short settle window after entry ends.
        /// Hide/show passes wait it out so rapid detected/ended
        /// toggling cannot churn frames; tab clicks are unaffected
        /// (they consult IsEditing, not this).
        /// </summary>
        public static bool JustEnded
        {
            get { return _endedAt != 0 && unchecked(Environment.TickCount - _endedAt) < 2000; }
        }

        /// <summary>
        /// v2.5.13: raw probe for the tab-click path only. A click in
        /// the first instants of genuine entry must still take the
        /// quiet switch (COM Activate is rejected mid-entry), even
        /// before the debounced state below confirms.
        /// </summary>
        public static bool RawSignal(IntPtr anyFrame)
        {
            string signal;
            bool raw = FrameNative.IsExcelTextEntry(anyFrame, out signal);
            LastSignal = signal;
            return raw;
        }

        public static bool IsEditing(IntPtr anyFrame)
        {
            string signal;
            bool raw = FrameNative.IsExcelTextEntry(anyFrame, out signal);
            LastSignal = signal;
            int now = Environment.TickCount;

            if (!raw)
            {
                _rawSince = 0;
                if (signal.StartsWith("ignored:") && !_ignoredLogged)
                {
                    _ignoredLogged = true;
                    RibbonLog.Write("Formula probe ignored (not genuine entry): " + signal);
                }
                if (_since != 0)
                {
                    // v2.5.13 debounce: the caret flickers absent for a
                    // beat during pointing clicks; entry only ends
                    // after the signal stays absent ~800 ms, so rapid
                    // detected/ended toggling cannot churn frames.
                    if (_rawFalseSince == 0) _rawFalseSince = now == 0 ? 1 : now;
                    if (unchecked(now - _rawFalseSince) < 800) return !_expired;
                    _since = 0;
                    _expired = false;
                    _rawFalseSince = 0;
                    _endedAt = now == 0 ? 1 : now;
                    RibbonLog.Write("Formula entry ended; normal window handling resumed");
                }
                return false;
            }
            _ignoredLogged = false;
            _rawFalseSince = 0;
            if (_since == 0)
            {
                // v2.5.13 debounce: a caret blip during a tab click /
                // window transition is not entry. Confirm only after
                // the signal persists ~300 ms across samples.
                if (_rawSince == 0) { _rawSince = now == 0 ? 1 : now; return false; }
                if (unchecked(now - _rawSince) < 300) return false;
                _since = _rawSince;
                _expired = false;
                RibbonLog.Write("Formula entry detected (" + signal + "); window hiding/showing paused");
            }
            // v2.5.5: was 60 s. Pointing at another workbook while building a
            // formula routinely takes longer; resuming mid-entry hid the
            // foreground frame (6 Dec 17:21). Pausing is harmless (frames stay
            // shown, tab clicks use the quiet switch), so the valve is only
            // there for a stuck caret and trips after 15 minutes.
            if (!_expired && unchecked(now - _since) > 900000)
            {
                _expired = true;
                RibbonLog.Write("Formula entry pause expired after 15 min; resuming window handling");
            }
            if (!_expired) _lastActive = now == 0 ? 1 : now;
            return !_expired;
        }
    }

    /// <summary>
    /// v2.5.11: ITaskbarList — remove/restore a window's taskbar
    /// button without hiding the window. This is what lets formula
    /// pointing keep both frames visible while the taskbar still
    /// shows exactly one Excel button.
    /// </summary>
    internal static class TaskbarNative
    {
        [ComImport]
        [Guid("56FDF342-FD6D-11d0-958A-006097C9A090")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface ITaskbarList
        {
            void HrInit();
            void AddTab(IntPtr hwnd);
            void DeleteTab(IntPtr hwnd);
            void ActivateTab(IntPtr hwnd);
            void SetActiveAlt(IntPtr hwnd);
        }

        [ComImport]
        [Guid("56FDF344-FD6D-11d0-958A-006097C9A090")]
        private class TaskbarListClass { }

        private static ITaskbarList _list;
        private static bool _failed;

        private static ITaskbarList List
        {
            get
            {
                if (_list == null && !_failed)
                {
                    try
                    {
                        _list = (ITaskbarList)new TaskbarListClass();
                        _list.HrInit();
                    }
                    catch (Exception) { _failed = true; _list = null; }
                }
                return _list;
            }
        }

        public static bool DeleteTab(IntPtr hwnd)
        {
            try { ITaskbarList l = List; if (l == null) return false; l.DeleteTab(hwnd); return true; }
            catch (Exception) { return false; }
        }

        public static bool AddTab(IntPtr hwnd)
        {
            try { ITaskbarList l = List; if (l == null) return false; l.AddTab(hwnd); return true; }
            catch (Exception) { return false; }
        }
    }

    internal static class FrameNative
    {
        public const int SW_HIDE = 0;
        public const int SW_SHOW = 5;    // show + activate
        public const int SW_SHOWNA = 8;  // show without activating
        public const int SW_RESTORE = 9; // un-minimize (v2.5.6)

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        public static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool RedrawWindow(IntPtr hWnd, IntPtr lprcUpdate, IntPtr hrgnUpdate, int flags);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        // ---------------- v2.5.8: one-window illusion ----------------

        [StructLayout(LayoutKind.Sequential)]
        private struct WPPOINT { public int X, Y; }

        [StructLayout(LayoutKind.Sequential)]
        private struct WINDOWPLACEMENT
        {
            public int length;
            public int flags;
            public int showCmd;
            public WPPOINT ptMinPosition;
            public WPPOINT ptMaxPosition;
            public RECT rcNormalPosition;
        }

        [DllImport("user32.dll")]
        private static extern bool GetWindowPlacement(IntPtr hWnd, ref WINDOWPLACEMENT lpwndpl);

        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int x, int y, int cx, int cy, uint uFlags);

        /// <summary>
        /// v2.5.8: every Excel document is its OWN top-level window, so when
        /// the frames sit at different positions/sizes (restored windows,
        /// cascaded new windows) a tab switch — and above all a pointing
        /// session, which must keep both frames visible — looks like two
        /// separate windows (live screenshot 9 Dec 10:06: YOUN and Hassan
        /// overlapping at different places). The target frame takes the
        /// placement of the frame the user was in: same state (maximized or
        /// not) and the same rectangle, so it covers it exactly.
        /// Returns true when something was changed.
        /// </summary>
        private static int _syncLogs;

        public static bool SyncPlacement(IntPtr from, IntPtr to)
        {
            // v2.5.13: RE-ENABLED, but callers only ever sync a hidden
            // or non-foreground frame TO the frame the user is in —
            // never the foreground/active frame itself, and never
            // from a minimized source — so it cannot undo the user's
            // own minimize/move (the v2.5.10 complaint). Without it
            // (27 Dec film) one frame stayed maximized and the other
            // restored-small, and the kept-visible frame floated over
            // the maximized one: "العجن".
            try
            {
                if (from == IntPtr.Zero || to == IntPtr.Zero || from == to) return false;
                if (!IsWindow(from) || !IsWindow(to) || IsIconic(from)) return false;
                var a = new WINDOWPLACEMENT(); a.length = Marshal.SizeOf(typeof(WINDOWPLACEMENT));
                var b = new WINDOWPLACEMENT(); b.length = a.length;
                if (!GetWindowPlacement(from, ref a) || !GetWindowPlacement(to, ref b)) return false;

                bool fromMax = a.showCmd == 3;   // SW_SHOWMAXIMIZED
                bool toMax = b.showCmd == 3;
                bool changed = false;

                RECT fr, tr;
                GetWindowRect(from, out fr);
                GetWindowRect(to, out tr);
                if (_syncLogs < 12)
                {
                    _syncLogs++;
                    RibbonLog.Write("Placement check: from 0x" + from.ToString("X") + " max=" + fromMax
                        + " rect=" + fr.Left + "," + fr.Top + "," + fr.Right + "," + fr.Bottom
                        + " | to 0x" + to.ToString("X") + " max=" + toMax
                        + " rect=" + tr.Left + "," + tr.Top + "," + tr.Right + "," + tr.Bottom);
                }

                if (fromMax)
                {
                    if (!toMax) { ShowWindow(to, 3 /* SW_MAXIMIZE */); changed = true; }
                    return changed;
                }

                // origin is a normal (restored) window: same rectangle (real
                // screen coordinates — rcNormalPosition is workspace-relative)
                if (toMax) { ShowWindow(to, 9 /* SW_RESTORE */); changed = true; GetWindowRect(to, out tr); }
                int dl = Math.Abs(tr.Left - fr.Left), dt = Math.Abs(tr.Top - fr.Top);
                int dw = Math.Abs((tr.Right - tr.Left) - (fr.Right - fr.Left));
                int dh = Math.Abs((tr.Bottom - tr.Top) - (fr.Bottom - fr.Top));
                if (dl > 2 || dt > 2 || dw > 2 || dh > 2)
                {
                    // SWP_NOZORDER | SWP_NOACTIVATE
                    SetWindowPos(to, IntPtr.Zero, fr.Left, fr.Top, fr.Right - fr.Left, fr.Bottom - fr.Top, 0x0004 | 0x0010);
                    changed = true;
                }
                return changed;
            }
            catch (Exception) { return false; }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        /// <summary>v2.5.13: root frame of the foreground window, or Zero.</summary>
        public static IntPtr ForegroundFrame()
        {
            try
            {
                IntPtr fg = GetForegroundWindow();
                if (fg == IntPtr.Zero) return IntPtr.Zero;
                IntPtr root = GetAncestor(fg, 2 /* GA_ROOT */);
                return root != IntPtr.Zero ? root : fg;
            }
            catch (Exception) { return IntPtr.Zero; }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);

        /// <summary>v2.5.5: true when the window the user is working in belongs to this frame.</summary>
        public static bool IsForegroundFrame(IntPtr frame)
        {
            try
            {
                IntPtr fg = GetForegroundWindow();
                if (fg == IntPtr.Zero || frame == IntPtr.Zero) return false;
                return fg == frame || GetAncestor(fg, 2 /* GA_ROOT */) == frame;
            }
            catch (Exception) { return false; }
        }

        // ---------------- v2.5.4: formula-entry probe ----------------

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

        [DllImport("user32.dll")]
        private static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO lpgui);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, System.Text.StringBuilder lpClassName, int nMaxCount);

        private static string ClassOf(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return "-";
            var sb = new System.Text.StringBuilder(64);
            GetClassName(hwnd, sb, sb.Capacity);
            return sb.ToString();
        }

        private static bool IsExcelClass(IntPtr hwnd)
        {
            string cls = ClassOf(hwnd);
            return cls.StartsWith("EXCEL", StringComparison.Ordinal) || cls == "XLMAIN";
        }

        /// <summary>
        /// True while Excel's UI thread owns a text caret inside one of its own
        /// windows — i.e. a cell / formula is being typed or pointed at (the
        /// caret is absent in plain navigation; confirmed by the 3 Dec log:
        /// caret=0 browsing, caret=1 while entering a formula).
        /// v2.5.13 tightening (27 Dec film/log: entry "detected" during
        /// plain tab clicks and minimize/restore, forcing quiet switches
        /// that kept both frames visible): the caret AND the focus must
        /// both be Excel windows AND the caret's root must be an Excel
        /// frame (XLMAIN) — a caret in our own bar, a dialog, or another
        /// app on the shared thread no longer counts. The signal string
        /// names exactly what fired, for ribbon.log.
        /// </summary>
        public static bool IsExcelTextEntry(IntPtr anyFrame, out string signal)
        {
            signal = "none";
            try
            {
                if (anyFrame == IntPtr.Zero || !IsWindow(anyFrame)) return false;
                uint pid;
                uint tid = GetWindowThreadProcessId(anyFrame, out pid);
                if (tid == 0) return false;
                var gi = new GUITHREADINFO();
                gi.cbSize = Marshal.SizeOf(typeof(GUITHREADINFO));
                if (!GetGUIThreadInfo(tid, ref gi)) return false;
                if (gi.hwndCaret == IntPtr.Zero) return false;
                string caretCls = ClassOf(gi.hwndCaret);
                string focusCls = ClassOf(gi.hwndFocus);
                IntPtr root = GetAncestor(gi.hwndCaret, 2 /* GA_ROOT */);
                string rootCls = ClassOf(root);
                string desc = "caret=" + caretCls + " focus=" + focusCls + " root=" + rootCls
                    + " caretRect=" + (gi.rcCaret.Right - gi.rcCaret.Left) + "x"
                    + (gi.rcCaret.Bottom - gi.rcCaret.Top);
                bool genuine = IsExcelClass(gi.hwndCaret) && IsExcelClass(gi.hwndFocus)
                    && rootCls == "XLMAIN";
                signal = genuine ? desc : "ignored:" + desc;
                return genuine;
            }
            catch (Exception) { return false; }
        }

        // ---------------- v2.3.2: deferred-embed readiness probe ----------------

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        /// <summary>
        /// True when the frame already has a DOCUMENT-AREA child: a
        /// direct child (other than `exclude`, the bar itself) whose
        /// area is at least ~20% of the frame's client area. Same
        /// no-hardcoded-class-names heuristic style as EmbeddedDock.
        /// The deferred embed waits for this so the child shift never
        /// lands before the host has laid out (and painted) the
        /// document area.
        /// </summary>
        public static bool HasLargeDirectChild(IntPtr host, IntPtr exclude)
        {
            if (host == IntPtr.Zero) return false;
            try
            {
                RECT client;
                if (!GetClientRect(host, out client)) return false;
                long clientArea = (long)(client.Right - client.Left) * (client.Bottom - client.Top);
                if (clientArea <= 0) return false;

                bool found = false;
                EnumChildWindows(host, delegate (IntPtr child, IntPtr lParam)
                {
                    try
                    {
                        if (child == exclude) return true;
                        if (GetParent(child) != host) return true;
                        RECT wr;
                        if (!GetWindowRect(child, out wr)) return true;
                        long area = (long)(wr.Right - wr.Left) * (wr.Bottom - wr.Top);
                        if (area * 5 >= clientArea) { found = true; return false; }
                    }
                    catch (Exception) { /* Skip a child that misbehaves. */ }
                    return true;
                }, IntPtr.Zero);
                return found;
            }
            catch (Exception) { return false; }
        }
    }
}
