// HostEvents.cs
// Original clean-room code for the "Office Tabs" add-in (v2.3).
//
// EVENT-DRIVEN ENGINE: instead of polling every 150 ms, the add-in
// subscribes to the host Application's own events and only refreshes /
// re-docks when something actually happened. Idle cost is zero.
//
// Subscription technique (no Office PIAs available): C# dynamic event
// subscription on the COM Application object. The runtime resolves the
// event by name through the host's type information and connection
// points (ComEventsHelper) and sinks it with a generic IDispatch sink —
// the standard way to do this from a shared add-in without PIAs.
//
// Robustness rules:
//   * Every single subscription is in its own try/catch. Some events
//     (by-ref Cancel parameters, version differences) may refuse a
//     plain Action<object> delegate; those are simply skipped.
//   * Only events WITHOUT by-ref parameters are used, so a handler can
//     never corrupt a host interaction.
//   * SubscribedCount tells the caller whether event mode is viable at
//     all; zero means "fall back to polling" (Connect does exactly
//     that, automatically).
//   * Handlers never throw across the COM boundary.
//   * Unsubscribe uses the SAME delegate instances (required for -=).

using System;

namespace OfficeTabsAddin
{
    internal sealed class HostEventSink
    {
        private readonly dynamic _app;
        private readonly HostKind _kind;
        private readonly Action _onEvent;

        // Excel delegates.
        private Action<object> _xlWorkbookOpen;
        private Action<object> _xlNewWorkbook;
        private Action<object> _xlWorkbookActivate;
        private Action<object, object> _xlWindowActivate;

        // Word delegates.
        private Action<object> _wdDocumentOpen;
        private Action<object> _wdNewDocument;
        private Action _wdDocumentChange;
        private Action<object, object> _wdWindowActivate;

        // PowerPoint delegates.
        private Action<object> _ppPresentationOpen;
        private Action<object> _ppNewPresentation;
        private Action<object> _ppPresentationClose;
        private Action<object, object> _ppWindowActivate;

        public int SubscribedCount { get; private set; }

        public HostEventSink(object application, HostKind kind, Action onEvent)
        {
            if (application == null) throw new ArgumentNullException("application");
            _app = application;
            _kind = kind;
            _onEvent = onEvent ?? delegate { };
        }

        private void Fire()
        {
            try { _onEvent(); }
            catch (Exception) { /* Never throw back into the host. */ }
        }

        /// <summary>Subscribes to every usable event of the host. Returns the number of live subscriptions.</summary>
        public int Subscribe()
        {
            SubscribedCount = 0;
            try
            {
                switch (_kind)
                {
                    case HostKind.Excel: SubscribeExcel(); break;
                    case HostKind.Word: SubscribeWord(); break;
                    case HostKind.PowerPoint: SubscribePowerPoint(); break;
                }
            }
            catch (Exception) { /* Count stays whatever succeeded. */ }
            return SubscribedCount;
        }

        private void SubscribeExcel()
        {
            _xlWorkbookOpen = delegate (object wb) { Fire(); };
            try { _app.WorkbookOpen += _xlWorkbookOpen; SubscribedCount++; }
            catch (Exception) { _xlWorkbookOpen = null; }

            _xlNewWorkbook = delegate (object wb) { Fire(); };
            try { _app.NewWorkbook += _xlNewWorkbook; SubscribedCount++; }
            catch (Exception) { _xlNewWorkbook = null; }

            _xlWorkbookActivate = delegate (object wb) { Fire(); };
            try { _app.WorkbookActivate += _xlWorkbookActivate; SubscribedCount++; }
            catch (Exception) { _xlWorkbookActivate = null; }

            _xlWindowActivate = delegate (object wb, object win) { Fire(); };
            try { _app.WindowActivate += _xlWindowActivate; SubscribedCount++; }
            catch (Exception) { _xlWindowActivate = null; }
        }

        private void SubscribeWord()
        {
            _wdDocumentOpen = delegate (object doc) { Fire(); };
            try { _app.DocumentOpen += _wdDocumentOpen; SubscribedCount++; }
            catch (Exception) { _wdDocumentOpen = null; }

            _wdNewDocument = delegate (object doc) { Fire(); };
            try { _app.NewDocument += _wdNewDocument; SubscribedCount++; }
            catch (Exception) { _wdNewDocument = null; }

            // DocumentChange has no parameters and fires on most Word
            // state transitions — the best catch-all Word offers.
            _wdDocumentChange = delegate { Fire(); };
            try { _app.DocumentChange += _wdDocumentChange; SubscribedCount++; }
            catch (Exception) { _wdDocumentChange = null; }

            _wdWindowActivate = delegate (object doc, object win) { Fire(); };
            try { _app.WindowActivate += _wdWindowActivate; SubscribedCount++; }
            catch (Exception) { _wdWindowActivate = null; }
        }

        private void SubscribePowerPoint()
        {
            _ppPresentationOpen = delegate (object pres) { Fire(); };
            try { _app.PresentationOpen += _ppPresentationOpen; SubscribedCount++; }
            catch (Exception) { _ppPresentationOpen = null; }

            _ppNewPresentation = delegate (object pres) { Fire(); };
            try { _app.NewPresentation += _ppNewPresentation; SubscribedCount++; }
            catch (Exception) { _ppNewPresentation = null; }

            _ppPresentationClose = delegate (object pres) { Fire(); };
            try { _app.PresentationClose += _ppPresentationClose; SubscribedCount++; }
            catch (Exception) { _ppPresentationClose = null; }

            _ppWindowActivate = delegate (object pres, object win) { Fire(); };
            try { _app.WindowActivate += _ppWindowActivate; SubscribedCount++; }
            catch (Exception) { _ppWindowActivate = null; }
        }

        /// <summary>Detaches every subscription. Safe to call repeatedly; never throws.</summary>
        public void Unsubscribe()
        {
            try
            {
                if (_xlWorkbookOpen != null) { try { _app.WorkbookOpen -= _xlWorkbookOpen; } catch (Exception) { } _xlWorkbookOpen = null; }
                if (_xlNewWorkbook != null) { try { _app.NewWorkbook -= _xlNewWorkbook; } catch (Exception) { } _xlNewWorkbook = null; }
                if (_xlWorkbookActivate != null) { try { _app.WorkbookActivate -= _xlWorkbookActivate; } catch (Exception) { } _xlWorkbookActivate = null; }
                if (_xlWindowActivate != null) { try { _app.WindowActivate -= _xlWindowActivate; } catch (Exception) { } _xlWindowActivate = null; }

                if (_wdDocumentOpen != null) { try { _app.DocumentOpen -= _wdDocumentOpen; } catch (Exception) { } _wdDocumentOpen = null; }
                if (_wdNewDocument != null) { try { _app.NewDocument -= _wdNewDocument; } catch (Exception) { } _wdNewDocument = null; }
                if (_wdDocumentChange != null) { try { _app.DocumentChange -= _wdDocumentChange; } catch (Exception) { } _wdDocumentChange = null; }
                if (_wdWindowActivate != null) { try { _app.WindowActivate -= _wdWindowActivate; } catch (Exception) { } _wdWindowActivate = null; }

                if (_ppPresentationOpen != null) { try { _app.PresentationOpen -= _ppPresentationOpen; } catch (Exception) { } _ppPresentationOpen = null; }
                if (_ppNewPresentation != null) { try { _app.NewPresentation -= _ppNewPresentation; } catch (Exception) { } _ppNewPresentation = null; }
                if (_ppPresentationClose != null) { try { _app.PresentationClose -= _ppPresentationClose; } catch (Exception) { } _ppPresentationClose = null; }
                if (_ppWindowActivate != null) { try { _app.WindowActivate -= _ppWindowActivate; } catch (Exception) { } _ppWindowActivate = null; }
            }
            catch (Exception) { /* Host is going away anyway. */ }
            SubscribedCount = 0;
        }
    }
}
