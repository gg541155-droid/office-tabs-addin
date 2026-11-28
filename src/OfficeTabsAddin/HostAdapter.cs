// HostAdapter.cs
// Original clean-room code for the "Office Tabs" add-in.
// Abstracts the differences between the Excel, Word and PowerPoint object
// models behind one small API used by the tab bar. Everything goes through
// late binding (dynamic) so the add-in does not depend on a specific
// version of the Office Primary Interop Assemblies.

using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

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
                        result.Add(new DocItem
                        {
                            Key = key,
                            Title = GetTitle(doc),
                            IsActive = activeKey != null && string.Equals(key, activeKey, StringComparison.OrdinalIgnoreCase),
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

        /// <summary>
        /// Best-effort handle of the host's main window, used to dock the tab bar.
        /// Excel exposes Application.Hwnd; Word and PowerPoint expose it on the
        /// active window. Returns IntPtr.Zero when it cannot be determined.
        /// </summary>
        public IntPtr GetHostWindowHandle()
        {
            try
            {
                if (Kind == HostKind.Excel)
                {
                    return new IntPtr(Convert.ToInt32(_app.Hwnd));
                }
            }
            catch (Exception) { /* Try the active window below. */ }

            try
            {
                dynamic window = _app.ActiveWindow;
                if (window != null)
                {
                    try { return new IntPtr(Convert.ToInt32(window.Hwnd)); }
                    catch (Exception) { return new IntPtr(Convert.ToInt32(window.HWND)); }
                }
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
