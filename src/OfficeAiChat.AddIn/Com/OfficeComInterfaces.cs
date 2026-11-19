using System.Runtime.InteropServices;

namespace OfficeAiChat.AddIn.Com;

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
    ext_dm_UserClosed = 1,
    ext_dm_UISetupComplete = 2,
    ext_dm_SolutionClosed = 3
}

public enum MsoCTPDockPosition
{
    msoCTPDockPositionLeft = 0,
    msoCTPDockPositionTop = 1,
    msoCTPDockPositionRight = 2,
    msoCTPDockPositionBottom = 3,
    msoCTPDockPositionFloating = 4
}

public enum MsoCTPDockPositionRestrict
{
    msoCTPDockPositionRestrictNone = 0,
    msoCTPDockPositionRestrictNoChange = 1,
    msoCTPDockPositionRestrictNoHorizontal = 2,
    msoCTPDockPositionRestrictNoVertical = 3
}

[ComImport]
[Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IDTExtensibility2
{
    void OnConnection(
        [MarshalAs(UnmanagedType.IDispatch)] object Application,
        ext_ConnectMode ConnectMode,
        [MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    void OnDisconnection(
        ext_DisconnectMode RemoveMode,
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    void OnAddInsUpdate(
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    void OnStartupComplete(
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

    void OnBeginShutdown(
        [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
}

[ComImport]
[Guid("000C0396-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonExtensibility
{
    [return: MarshalAs(UnmanagedType.BStr)]
    string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string RibbonID);
}

[ComImport]
[Guid("000C033E-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface ICustomTaskPaneConsumer
{
    void CTPFactoryAvailable([MarshalAs(UnmanagedType.Interface)] ICTPFactory CTPFactoryInst);
}

[ComImport]
[Guid("000C033D-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface ICTPFactory
{
    [return: MarshalAs(UnmanagedType.Interface)]
    CustomTaskPane CreateCTP(
        [MarshalAs(UnmanagedType.BStr)] string CTPAxID,
        [MarshalAs(UnmanagedType.BStr)] string CTPTitle,
        [Optional, MarshalAs(UnmanagedType.Struct)] object CTPParentWindow);
}

[ComImport]
[Guid("000C033B-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface CustomTaskPane
{
    string Title { [return: MarshalAs(UnmanagedType.BStr)] get; }
    object Application { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
    object Window { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
    bool Visible { get; set; }
    object ContentControl { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
    int Height { get; set; }
    int Width { get; set; }
    MsoCTPDockPosition DockPosition { get; set; }
    MsoCTPDockPositionRestrict DockPositionRestrict { get; set; }
    void Delete();
}

[ComImport]
[Guid("000C03A7-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonUI
{
    void Invalidate();
    void InvalidateControl([MarshalAs(UnmanagedType.BStr)] string ControlID);
    void InvalidateControlMso([MarshalAs(UnmanagedType.BStr)] string ControlID);
    void ActivateTab([MarshalAs(UnmanagedType.BStr)] string ControlID);
    void ActivateTabMso([MarshalAs(UnmanagedType.BStr)] string ControlID);
    void ActivateTabQ([MarshalAs(UnmanagedType.BStr)] string ControlID, [MarshalAs(UnmanagedType.BStr)] string Namespace);
}

[ComImport]
[Guid("000C0395-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonControl
{
    string Id { [return: MarshalAs(UnmanagedType.BStr)] get; }
    object Context { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
    string Tag { [return: MarshalAs(UnmanagedType.BStr)] get; }
}

[ComVisible(true)]
[Guid("3969CBE7-85C3-4E93-B012-0D624B511B49")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface ITaskPaneControlCom
{
}

[ComVisible(true)]
[Guid("C755A07D-4834-42C2-B7DA-B905300594EB")]
[InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IConnectCallbacks
{
    void OnRibbonLoad(IRibbonUI ribbonUi);
    bool GetPanePressed(IRibbonControl control);
    void OnTogglePane(IRibbonControl control, bool isPressed);
    void OnPinFromContextMenu(IRibbonControl control);
    [return: MarshalAs(UnmanagedType.IDispatch)]
    object GetAiIcon(IRibbonControl control);
}
