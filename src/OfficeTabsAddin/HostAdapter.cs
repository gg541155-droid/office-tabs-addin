// HostAdapter.cs
// Original clean-room code for the "Office Tabs" add-in.
// Abstracts the differences between the Excel, Word and PowerPoint object
// models behind one small API used by the tab bar. Everything goes through
// late binding (dynamic) so the add-in does not depend on a specific
// version of the Office Primary Interop Assemblies.

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace OfficeTabsAddin
{
    /// <summary>Which Office host application we are running inside.</summary>
    public enum HostKind
    {
        Unknown = 0,
        Excel = 1,
        Word = 2,
        PowerPoint = 3
    }

    /// <summary>One open document, as the tab bar sees it.</summary>
    public sealed class DocItem
    {
        /// <summary>Stable key for the document (full path when available, otherwise its name).</summary>
        public string Key { get; set; }

        /// <summary>Display title shown on the tab (file name).</summary>
        public string Title { get; set; }

        /// <summary>True when this is the host's currently active document.</summary>
        public bool IsActive { get; set; }

        /// <summary>True when the document has unsaved changes (its Saved property is false).</summary>
        public bool IsModified { get; set; }

        /// <summary>The underlying COM object (Workbook / Document / Presentation). Kept for activation and closing.</summary>
        public object ComObject { get; set; }
    }

    /// <summary>
    /// Per-host adapter. One instance lives inside one Office process and
    /// talks to that host's Application object through late binding.
    /// All COM calls are wrapped in try/catch: a document can disappear
    /// (user closing it) between a refresh and a click, and the add-in
    /// must never take the host down with it.
    /// </summary>
    public sealed class HostAdapter
    {
        private readonly dynamic _app;

        public HostKind Kind { get; private set; }

        public HostAdapter(object application)
        {
            if (application == null) throw new ArgumentNullException("application");
            _app = application;
            Kind = DetectKind(application);
        }

        /// <summary>Detects the host from the Application object's Name property.</summary>
        public static HostKind DetectKind(object application)
        {
            try
            {
                string name = Convert.ToString(((dynamic)application).Name) ?? string.Empty;
                if (name.IndexOf("Excel", StringComparison.OrdinalIgnoreCase) >= 0) return HostKind.Excel;
                if (name.IndexOf("Word", StringComparison.OrdinalIgnoreCase) >= 0) return HostKind.Word;
                if (name.IndexOf("PowerPoint", StringComparison.OrdinalIgnoreCase) >= 0) return HostKind.PowerPoint;
            }
            catch (Exception)
            {
                // Fall through to Unknown; the tab bar simply stays hidden.
            }
            return HostKind.Unknown;
        }

        /// <summary>Returns the host's document collection as a dynamic object, or null.</summary>
        private dynamic GetCollection()
        {
            try
            {
                switch (Kind)
                {
                    case HostKind.Excel: return _app.Workbooks;
                    case HostKind.Word: return _app.Documents;
                    case HostKind.PowerPoint: return _app.Presentations;
                    default: return null;
                }
            }
            catch (Exception)
            {
                return null;
            }
        }

        /// <summary>Returns the host's active document COM object, or null when none is active.</summary>
        private object GetActiveDocumentObject()
        {
            try
            {
                switch (Kind)
                {
                    case HostKind.Excel: return _app.ActiveWorkbook;
                    case HostKind.Word: return _app.ActiveDocument;
                    case HostKind.PowerPoint: return _app.ActivePresentation;
                    default: return null;
                }
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static string GetKey(dynamic doc)
        {
            try
            {
                string fullName = Convert.ToString(doc.FullName);
                if (!string.IsNullOrEmpty(fullName)) return fullName;
            }
            catch (Exception) { /* Some documents have no FullName yet. */ }

            try { return Convert.ToString(doc.Name) ?? string.Empty; }
            catch (Exception) { return string.Empty; }
        }

        private static string GetTitle(dynamic doc)
        {
            try
            {
                string name = Convert.ToString(doc.Name);
                if (!string.IsNullOrEmpty(name)) return name;
            }
            catch (Exception) { /* Fall through. */ }
            return GetKey(doc);
        }

        /// <summary>Lists every open document of the host, in the host's own order.</summary>
        public List<DocItem> GetDocuments()
        {
            var result = new List<DocItem>();
            dynamic collection = GetCollection();
            if (collection == null) return result;

            object active = GetActiveDocumentObject();
            string activeKey = active != null ? GetKey((dynamic)active) : null;

            try
            {
                int count = Convert.ToInt32(collection.Count);
                for (int i = 1; i <= count; i++) // Office collections are 1-based.
                {
                    try
                    {
                        dynamic doc = collection.Item(i);
                        if (doc == null) continue;
                        string key = GetKey(doc);
                        bool modified = false;
                        try { modified = !Convert.ToBoolean(doc.Saved); }
                        catch (Exception) { /* Some documents do not expose Saved. */ }
                        result.Add(new DocItem
                        {
                            Key = key,
                            Title = GetTitle(doc),
                            IsActive = activeKey != null && string.Equals(key, activeKey, StringComparison.OrdinalIgnoreCase),
                            IsModified = modified,
                            ComObject = doc
                        });
                    }
                    catch (Exception)
                    {
                        // Skip an item that vanished mid-enumeration.
                    }
                }
            }
            catch (Exception)
            {
                // Collection became unavailable (host shutting down). Return what we have.
            }
            return result;
        }

        /// <summary>Brings the document's window to the front and activates it.</summary>
        public void Activate(DocItem item)
        {
            if (item == null || item.ComObject == null) return;
            try
            {
                dynamic doc = item.ComObject;
                if (Kind == HostKind.Word)
                {
                    doc.Activate();
                }
                else
                {
                    // Excel Workbook and PowerPoint Presentation both expose Windows(1).
                    try { doc.Windows.Item(1).Activate(); }
                    catch (Exception) { doc.Activate(); }
                }
            }
            catch (Exception) { /* Document may already be closed. */ }
        }

        /// <summary>
        /// Shows or hides a document's own window (v2.1 true single-window
        /// mode). Excel: Workbook.Windows(1).Visible; Word:
        /// Document.Windows(1).Visible. PowerPoint has no equivalent —
        /// this is a deliberate no-op there (activation only).
        /// v2.3.1: this is now the FALLBACK path, used only for a
        /// document whose top-level frame handle cannot be resolved;
        /// the primary mechanism is frame-level ShowWindow (see
        /// TabBarCoordinator), because a COM-hidden inner window can be
        /// brought forward permanently unpainted.
        /// </summary>
        public void SetWindowVisible(DocItem item, bool visible)
        {
            if (item == null || item.ComObject == null) return;
            if (Kind == HostKind.PowerPoint) return;
            try
            {
                dynamic doc = item.ComObject;
                dynamic window = doc.Windows.Item(1);
                if (window != null) window.Visible = visible;
            }
            catch (Exception) { /* Window may already be gone. */ }
        }

        /// <summary>
        /// Makes EVERY open document's window visible again. Called on
        /// add-in startup (recovery: a previous crashed session must never
        /// leave orphaned hidden windows) and on shutdown/disconnect
        /// (safety: closing Office must never strand a hidden workbook).
        /// </summary>
        public void UnhideAll()
        {
            if (Kind == HostKind.PowerPoint) return;
            foreach (DocItem item in GetDocuments())
            {
                SetWindowVisible(item, true);
            }
        }

        /// <summary>Closes one document. Unsaved changes are left to the host's own prompt.</summary>
        public void Close(DocItem item)
        {
            if (item == null || item.ComObject == null) return;
            try
            {
                dynamic doc = item.ComObject;
                doc.Close();
            }
            catch (Exception) { /* Already closed, or the user cancelled the save prompt. */ }
        }

        /// <summary>Saves one document (no-op for never-saved documents, the host decides).</summary>
        public void Save(DocItem item)
        {
            if (item == null || item.ComObject == null) return;
            try
            {
                dynamic doc = item.ComObject;
                doc.Save();
            }
            catch (Exception) { /* E.g. Save As dialog cancelled by the user. */ }
        }

        /// <summary>Saves every open document that can be saved.</summary>
        public void SaveAll()
        {
            foreach (DocItem item in GetDocuments())
            {
                Save(item);
            }
        }

        /// <summary>Creates a new blank document/workbook/presentation in the host.</summary>
        public void CreateNew()
        {
            try
            {
                dynamic collection = GetCollection();
                if (collection != null) collection.Add();
            }
            catch (Exception) { /* Host refused (e.g. modal dialog open). */ }
        }

        // ---------------- v2.2 additions ----------------

        public string HostDisplayName
        {
            get
            {
                switch (Kind)
                {
                    case HostKind.Excel: return "Excel";
                    case HostKind.Word: return "Word";
                    case HostKind.PowerPoint: return "PowerPoint";
                    default: return "Office";
                }
            }
        }

        /// <summary>File extensions this host opens natively (used by Favorites group-open filtering).</summary>
        public string[] HostExtensions
        {
            get
            {
                switch (Kind)
                {
                    case HostKind.Excel: return new[] { ".xlsx", ".xlsm", ".xlsb", ".xls", ".csv" };
                    case HostKind.Word: return new[] { ".docx", ".docm", ".doc", ".rtf" };
                    case HostKind.PowerPoint: return new[] { ".pptx", ".pptm", ".ppt" };
                    default: return new string[0];
                }
            }
        }

        /// <summary>Opens existing files in the host (Workbooks/Documents/Presentations.Open).</summary>
        public void OpenFiles(IEnumerable<string> paths)
        {
            dynamic collection = GetCollection();
            if (collection == null || paths == null) return;
            foreach (string path in paths)
            {
                if (string.IsNullOrEmpty(path)) continue;
                try { collection.Open(path); }
                catch (Exception) { /* Missing file or host refused; skip it. */ }
            }
        }

        /// <summary>
        /// Excel only: the host's own GetOpenFilename dialog. Returns the
        /// chosen paths, or null when unavailable/cancelled (the caller
        /// then falls back to a WinForms dialog).
        /// </summary>
        public List<string> PickFilesWithHostDialog()
        {
            if (Kind != HostKind.Excel) return null;
            try
            {
                object result = _app.GetOpenFilename(null, null, "Open", null, true);
                if (result == null) return null;
                if (result is bool) return null; // False = cancelled
                var paths = new List<string>();
                var single = result as string;
                if (single != null) { paths.Add(single); return paths; }
                var array = result as Array;
                if (array != null)
                {
                    foreach (object item in array)
                    {
                        string s = Convert.ToString(item);
                        if (!string.IsNullOrEmpty(s)) paths.Add(s);
                    }
                    return paths;
                }
                return null;
            }
            catch (Exception) { return null; }
        }

        /// <summary>Saves a document under a new path (Save As).</summary>
        public void SaveAs(DocItem item, string path)
        {
            if (item == null || item.ComObject == null || string.IsNullOrEmpty(path)) return;
            try
            {
                dynamic doc = item.ComObject;
                doc.SaveAs(path);
            }
            catch (Exception) { /* Host refused (format mismatch etc.). */ }
        }

        /// <summary>True when the document's own window is currently visible (best effort).</summary>
        public bool IsWindowVisible(DocItem item)
        {
            if (item == null || item.ComObject == null) return false;
            try
            {
                dynamic window = TryFirstWindow((dynamic)item.ComObject);
                if (window != null) return Convert.ToBoolean(window.Visible);
            }
            catch (Exception) { /* fall through */ }
            return false;
        }

        /// <summary>Quits the host application (its own save prompts still apply).</summary>
        public void Quit()
        {
            try { _app.Quit(); }
            catch (Exception) { /* Host may already be shutting down. */ }
        }

        /// <summary>Extracts a window handle (Hwnd/HWND, 32- or 64-bit) from a window COM object.</summary>
        private static IntPtr TryHandleFromWindow(dynamic window)
        {
            if (window == null) return IntPtr.Zero;
            try { return new IntPtr(Convert.ToInt64(window.Hwnd)); }
            catch (Exception) { /* Try the all-caps spelling below. */ }
            try { return new IntPtr(Convert.ToInt64(window.HWND)); }
            catch (Exception) { return IntPtr.Zero; }
        }

        /// <summary>Returns the first window of a document COM object, or null.</summary>
        private static dynamic TryFirstWindow(dynamic doc)
        {
            if (doc == null) return null;
            try { return doc.Windows.Item(1); }
            catch (Exception) { /* Some collections index differently; try below. */ }
            try { return doc.Windows(1); }
            catch (Exception) { return null; }
        }

        /// <summary>
        /// Handle of the ACTIVE document's OWN top-level window (v1.1 fix).
        /// Excel and Word use SDI: every workbook/document has its own
        /// top-level window, so docking to Application.Hwnd alone leaves the
        /// tab bar behind on the first window when the user switches to
        /// another workbook. This returns the active document window's
        /// handle; GetHostWindowHandle() is only a fallback.
        /// </summary>
        public IntPtr GetActiveDocumentWindowHandle()
        {
            try
            {
                switch (Kind)
                {
                    case HostKind.Excel:
                    {
                        // Excel: ActiveWorkbook.Windows(1).Hwnd
                        dynamic window = TryFirstWindow(_app.ActiveWorkbook);
                        IntPtr handle = TryHandleFromWindow(window);
                        if (handle != IntPtr.Zero) return handle;
                        break;
                    }
                    case HostKind.Word:
                    {
                        // Word: ActiveWindow.Hwnd, then ActiveDocument.Windows(1).
                        IntPtr handle = TryHandleFromWindow(_app.ActiveWindow);
                        if (handle != IntPtr.Zero) return handle;
                        handle = TryHandleFromWindow(TryFirstWindow(_app.ActiveDocument));
                        if (handle != IntPtr.Zero) return handle;
                        break;
                    }
                    case HostKind.PowerPoint:
                    {
                        // PowerPoint: the active presentation's window, then ActiveWindow.
                        IntPtr handle = TryHandleFromWindow(TryFirstWindow(_app.ActivePresentation));
                        if (handle != IntPtr.Zero) return handle;
                        handle = TryHandleFromWindow(_app.ActiveWindow);
                        if (handle != IntPtr.Zero) return handle;
                        break;
                    }
                }
            }
            catch (Exception) { /* No active document right now; caller falls back. */ }

            return IntPtr.Zero;
        }

        /// <summary>
        /// Handle of one specific document's own top-level window
        /// (v2.3: used to lock redraw on exactly the windows a tab
        /// switch touches). Zero when it cannot be determined.
        /// </summary>
        public IntPtr GetDocumentWindowHandle(DocItem item)
        {
            if (item == null || item.ComObject == null) return IntPtr.Zero;
            try
            {
                return TryHandleFromWindow(TryFirstWindow((dynamic)item.ComObject));
            }
            catch (Exception) { return IntPtr.Zero; }
        }

        /// <summary>
        /// v2.3.1: handle of one specific document's TOP-LEVEL FRAME
        /// window — the unit the frame-level single-window mode shows
        /// and hides. Primary source is the document window's own Hwnd
        /// (in the SDI hosts that IS the top-level frame handle: it is
        /// the same handle GetActiveDocumentWindowHandle returns and
        /// the embedded bar parents into). When the COM Hwnd cannot be
        /// read, falls back to matching this process's top-level
        /// windows by caption ("&lt;file name&gt; - Excel" etc.).
        /// Zero when no frame can be resolved — the caller then uses
        /// the legacy COM inner-window visibility for that document.
        /// </summary>
        public IntPtr GetDocumentFrameHandle(DocItem item)
        {
            IntPtr handle = GetDocumentWindowHandle(item);
            if (handle != IntPtr.Zero) return handle;
            if (item == null) return IntPtr.Zero;
            return FindTopLevelFrameByTitle(item.Title);
        }

        // v2.3.4: resolved once (was a new Process object per lookup).
        private static readonly uint HostPid = (uint)Process.GetCurrentProcess().Id;

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern int GetWindowTextLength(IntPtr hWnd);

        /// <summary>
        /// Caption-match fallback for frame resolution: scans this
        /// process's top-level windows and returns the one whose
        /// caption best matches the document title (exact caption,
        /// then "&lt;title&gt; - …" prefix, then substring). Our own
        /// bar/dialog windows never carry a document file name as
        /// their caption, so they cannot be mistaken for a frame.
        /// </summary>
        public IntPtr FindTopLevelFrameByTitle(string docTitle)
        {
            if (string.IsNullOrEmpty(docTitle)) return IntPtr.Zero;
            uint pid = HostPid;

            IntPtr found = IntPtr.Zero;
            int bestScore = 0;
            try
            {
                EnumWindows(delegate (IntPtr hwnd, IntPtr lParam)
                {
                    try
                    {
                        uint windowPid;
                        GetWindowThreadProcessId(hwnd, out windowPid);
                        if (windowPid != pid) return true;
                        int length = GetWindowTextLength(hwnd);
                        if (length <= 0) return true;
                        var captionBuilder = new StringBuilder(length + 1);
                        GetWindowText(hwnd, captionBuilder, captionBuilder.Capacity);
                        string caption = captionBuilder.ToString();

                        int score = 0;
                        if (string.Equals(caption, docTitle, StringComparison.OrdinalIgnoreCase)) score = 3;
                        else if (caption.StartsWith(docTitle + " - ", StringComparison.OrdinalIgnoreCase)) score = 2;
                        else if (caption.IndexOf(docTitle, StringComparison.OrdinalIgnoreCase) >= 0) score = 1;
                        if (score > bestScore)
                        {
                            bestScore = score;
                            found = hwnd;
                        }
                    }
                    catch (Exception) { /* Skip a window that misbehaves. */ }
                    return true;
                }, IntPtr.Zero);
            }
            catch (Exception) { /* Enumeration failed; no fallback this time. */ }
            return found;
        }

        /// <summary>
        /// Best-effort handle of the host's main window, used to dock the tab bar.
        /// Excel exposes Application.Hwnd; Word and PowerPoint expose it on the
        /// active window. Returns IntPtr.Zero when it cannot be determined.
        /// Fallback only — prefer GetActiveDocumentWindowHandle() (v1.1).
        /// </summary>
        public IntPtr GetHostWindowHandle()
        {
            try
            {
                if (Kind == HostKind.Excel)
                {
                    return new IntPtr(Convert.ToInt64(_app.Hwnd));
                }
            }
            catch (Exception) { /* Try the active window below. */ }

            try
            {
                IntPtr handle = TryHandleFromWindow(_app.ActiveWindow);
                if (handle != IntPtr.Zero) return handle;
            }
            catch (Exception) { /* No active window right now. */ }

            return IntPtr.Zero;
        }

        /// <summary>Releases the Application reference on shutdown.</summary>
        public void Release()
        {
            try
            {
                if (_app != null && Marshal.IsComObject((object)_app))
                {
                    Marshal.ReleaseComObject((object)_app);
                }
            }
            catch (Exception) { /* Nothing useful to do during shutdown. */ }
        }
    }
}
