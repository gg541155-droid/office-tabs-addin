// Extensibility.cs
// Local declaration of the IDTExtensibility2 COM interface (the interface
// every Office shared COM add-in must implement), so this project does NOT
// depend on the external "Extensibility" assembly (extensibility.dll),
// whose HintPath differs between Visual Studio editions/installations and
// is not present on CI build machines.
//
// These are the standard, publicly documented interop declarations for the
// interface (see Microsoft Learn: "IDTExtensibility2 Interface"):
//   IID_IDTExtensibility2 = {B65AD801-ABAF-11D0-BB8B-00A0C90F2744}
//   DISPIDs in the MSADDNDR type library:
//     1 OnConnection, 2 OnDisconnection, 3 OnAddInsUpdate,
//     4 OnStartupComplete, 5 OnBeginShutdown
// The "custom" parameter is a SAFEARRAY(VARIANT) passed by reference,
// exposed to .NET as System.Array, matching the signatures in Connect.cs.

using System;
using System.Runtime.InteropServices;

namespace Extensibility
{
    public enum ext_ConnectMode
    {
        ext_cm_AfterStartup = 0,
        ext_cm_Startup = 1,
        ext_cm_External = 2,
        ext_cm_CommandLine = 3,
        ext_cm_Solution = 4,
        ext_cm_UISetup = 5
    }

    public enum ext_DisconnectMode
    {
        ext_dm_HostShutdown = 0,
        ext_dm_UserClosed = 1
    }

    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [In, MarshalAs(UnmanagedType.IDispatch)] object application,
            [In] ext_ConnectMode connectMode,
            [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(2)]
        void OnDisconnection(
            [In] ext_DisconnectMode removeMode,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(4)]
        void OnStartupComplete(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        [DispId(5)]
        void OnBeginShutdown(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }
}
