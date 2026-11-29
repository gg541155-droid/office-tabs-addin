// RibbonExtensibility.cs
// Original clean-room code for the "Office Tabs" add-in (v2).
//
// Standard documented COM interop declarations for the Office ribbon
// extensibility interfaces, declared locally for the same reason as
// IDTExtensibility2 in Extensibility.cs: the real ones live in an
// Office PIA whose location varies by machine and is absent on CI.
//
//   IRibbonExtensibility — implemented by Connect; Office calls
//     GetCustomUI(ribbonID) and loads our "Office Tabs" ribbon tab.
//   IRibbonControl — passed to every ribbon callback.
//   IRibbonUI — kept from the ribbon's onLoad so Connect can
//     Invalidate() controls when state changes (e.g. settings dialog).
//
// If a host ever refuses the ribbon extension, the tab bar keeps
// working on its own: the ribbon is a control surface, not a
// dependency of the bar.

using System.Runtime.InteropServices;

namespace OfficeTabsAddin
{
    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        string GetCustomUI(string RibbonID);
    }

    [ComImport]
    [Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { get; }

        [DispId(2)]
        object Context { get; }

        [DispId(3)]
        string Tag { get; }
    }

    [ComImport]
    [Guid("000C0394-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonUI
    {
        [DispId(1)]
        void Invalidate();

        [DispId(2)]
        void InvalidateControl(string ControlID);

        [DispId(3)]
        void ActivateTab(string ControlID);

        [DispId(4)]
        void ActivateTabMso(string ControlID);

        [DispId(5)]
        void ActivateTabQ(string ControlID, string Namespace);
    }
}
