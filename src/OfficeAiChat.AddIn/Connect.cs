using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using OfficeAiChat.AddIn.Com;
using OfficeAiChat.AddIn.Services;

namespace OfficeAiChat.AddIn;

/// <summary>
/// COM Add-in entrypoint registered for Microsoft Office (Word, Excel, PowerPoint).
/// </summary>
[ComVisible(true)]
[Guid("7A2B3C4D-5E6F-4A7B-8C9D-0E1F2A3B4C5D")]
[ProgId("OfficeAiChat.Connect")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IConnectCallbacks))]
public sealed class Connect : IConnectCallbacks, IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
{
    private object? _application;
    private ICTPFactory? _ctpFactory;
    private CustomTaskPane? _taskPane;
    private TaskPaneControl? _paneControl;
    private IRibbonUI? _ribbonUi;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        _application = Application;
    }

    public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
    {
        if (_taskPane is not null)
        {
            try { _taskPane.Delete(); } catch { }
            _taskPane = null;
        }

        if (_paneControl is not null)
        {
            try { _paneControl.Dispose(); } catch { }
            _paneControl = null;
        }

        _ctpFactory = null;
        _ribbonUi = null;
        _application = null;
    }

    public void OnAddInsUpdate(ref Array custom) { }

    public void OnStartupComplete(ref Array custom) { }

    public void OnBeginShutdown(ref Array custom) { }

    public string GetCustomUI(string RibbonID)
    {
        var assembly = typeof(Connect).Assembly;
        const string resourceName = "OfficeAiChat.AddIn.Ribbon.xml";
        using var stream = assembly.GetManifestResourceStream(resourceName)
            ?? throw new InvalidOperationException($"Embedded ribbon '{resourceName}' not found.");
        using var reader = new StreamReader(stream);
        var template = reader.ReadToEnd();
        return template.Replace("<!-- CONTEXT_MENUS -->", BuildContextMenusXml(RibbonID), StringComparison.Ordinal);
    }

    private static string BuildContextMenusXml(string ribbonId)
    {
        if (ribbonId.Contains("Excel", StringComparison.OrdinalIgnoreCase))
        {
            return """
              <contextMenus>
                <contextMenu idMso="ContextMenuCell">
                  <button id="CtxPinExcelCellToAi"
                          label="Ghim vào AI Chat"
                          getImage="GetAiIcon"
                          onAction="OnPinFromContextMenu" />
                </contextMenu>
              </contextMenus>
            """;
        }

        if (ribbonId.Contains("PowerPoint", StringComparison.OrdinalIgnoreCase))
        {
            return """
              <contextMenus>
                <contextMenu idMso="ContextMenuTextEdit">
                  <button id="CtxPinPptTextToAi"
                          label="Ghim vào AI Chat"
                          getImage="GetAiIcon"
                          onAction="OnPinFromContextMenu" />
                </contextMenu>
                <contextMenu idMso="ContextMenuShape">
                  <button id="CtxPinPptShapeToAi"
                          label="Ghim vào AI Chat"
                          getImage="GetAiIcon"
                          onAction="OnPinFromContextMenu" />
                </contextMenu>
              </contextMenus>
            """;
        }

        return """
          <contextMenus>
            <contextMenu idMso="ContextMenuText">
              <button id="CtxPinTextToAi"
                      label="Ghim vào AI Chat"
                      getImage="GetAiIcon"
                      onAction="OnPinFromContextMenu" />
            </contextMenu>
            <contextMenu idMso="ContextMenuTableCell">
              <button id="CtxPinCellToAi"
                      label="Ghim vào AI Chat"
                      getImage="GetAiIcon"
                      onAction="OnPinFromContextMenu" />
            </contextMenu>
            <contextMenu idMso="ContextMenuList">
              <button id="CtxPinListToAi"
                      label="Ghim vào AI Chat"
                      getImage="GetAiIcon"
                      onAction="OnPinFromContextMenu" />
            </contextMenu>
          </contextMenus>
        """;
    }

    public void CTPFactoryAvailable(ICTPFactory CTPFactoryInst)
    {
        _ctpFactory = CTPFactoryInst;
    }

    public void OnRibbonLoad(IRibbonUI ribbonUi)
    {
        _ribbonUi = ribbonUi;
    }

    public bool GetPanePressed(IRibbonControl control)
    {
        if (_taskPane is null)
        {
            return false;
        }

        try
        {
            return _taskPane.Visible;
        }
        catch
        {
            ResetStaleTaskPane();
            return false;
        }
    }

    public void OnTogglePane(IRibbonControl control, bool isPressed)
    {
        EnsureTaskPaneCreated(visible: isPressed);
        if (_taskPane is not null)
        {
            try
            {
                _taskPane.Visible = isPressed;
            }
            catch
            {
                ResetStaleTaskPane();
                EnsureTaskPaneCreated(visible: isPressed);
                if (_taskPane is not null)
                {
                    try { _taskPane.Visible = isPressed; } catch { }
                }
            }
        }
        _ribbonUi?.InvalidateControl("BtnToggleAiPane");
    }

    public async void OnPinFromContextMenu(IRibbonControl control)
    {
        try
        {
            EnsureTaskPaneCreated(visible: true);
            if (_taskPane is not null)
            {
                try
                {
                    _taskPane.Visible = true;
                }
                catch
                {
                    ResetStaleTaskPane();
                    EnsureTaskPaneCreated(visible: true);
                    if (_taskPane is not null)
                    {
                        _taskPane.Visible = true;
                    }
                }

                _ribbonUi?.InvalidateControl("BtnToggleAiPane");
            }

            if (_paneControl is not null)
            {
                await _paneControl.PinSelectionFromHostAsync();
            }
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("OnPinFromContextMenu", ex);
        }
    }

    public object GetAiIcon(IRibbonControl control)
    {
        using var bmp = RenderAiSparkleBadge(64);
        var hBitmap = bmp.GetHbitmap(Color.FromArgb(243, 243, 243));
        try
        {
            var desc = new PictDescBitmap
            {
                cbSizeOfStruct = Marshal.SizeOf<PictDescBitmap>(),
                picType = 1, // PICTYPE_BITMAP
                hbitmap = hBitmap,
                hpal = IntPtr.Zero
            };

            var iidPictureDisp = new Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB");
            var hr = OleCreatePictureIndirect(ref desc, ref iidPictureDisp, true, out var picture);
            if (hr != 0 || picture is null)
            {
                DeleteObject(hBitmap);
                return null!;
            }

            return picture;
        }
        catch
        {
            DeleteObject(hBitmap);
            return null!;
        }
    }

    private void ResetStaleTaskPane()
    {
        _taskPane = null;
        if (_paneControl is not null)
        {
            try { _paneControl.Dispose(); } catch { }
            _paneControl = null;
        }
    }

    private void EnsureTaskPaneCreated(bool visible)
    {
        if (_taskPane is not null)
        {
            try
            {
                _ = _taskPane.Visible;
                return;
            }
            catch
            {
                ResetStaleTaskPane();
            }
        }

        if (_ctpFactory is null)
        {
            return;
        }

        try
        {
            _taskPane = _ctpFactory.CreateCTP(
                "OfficeAiChat.TaskPaneControl",
                "Office AI Assistant",
                Type.Missing);

            _taskPane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
            _taskPane.Width = 400;

            _paneControl = _taskPane.ContentControl as TaskPaneControl ?? TaskPaneControl.LatestInstance;
            if (_paneControl is not null && _application is not null)
            {
                _paneControl.InitializeHost(_application);
            }

            _taskPane.Visible = visible;
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("EnsureTaskPaneCreated", ex);
        }
    }

    private static Bitmap RenderAiSparkleBadge(int size)
    {
        var bmp = new Bitmap(size, size);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Color.Transparent);

        var pad = size * 0.08f;
        var rect = new RectangleF(pad, pad, size - 2 * pad, size - 2 * pad);
        var radius = size * 0.22f;

        using (var badgePath = CreateRoundedRectPath(rect, radius))
        using (var bgBrush = new LinearGradientBrush(
            rect,
            Color.FromArgb(13, 148, 136), // #0D9488 Teal
            Color.FromArgb(15, 118, 110), // #0F766E Dark Teal
            LinearGradientMode.ForwardDiagonal))
        {
            g.FillPath(bgBrush, badgePath);
        }

        using (var whiteBrush = new SolidBrush(Color.White))
        using (var mainStar = CreateSparklePath(size * 0.46f, size * 0.52f, size * 0.27f, size * 0.075f))
        {
            g.FillPath(whiteBrush, mainStar);
        }

        using (var orangeBrush = new SolidBrush(Color.FromArgb(234, 88, 12))) // #EA580C Action Orange
        using (var accentStar = CreateSparklePath(size * 0.72f, size * 0.28f, size * 0.13f, size * 0.04f))
        {
            g.FillPath(orangeBrush, accentStar);
        }

        return bmp;
    }

    private static GraphicsPath CreateRoundedRectPath(RectangleF bounds, float radius)
    {
        var d = radius * 2;
        var path = new GraphicsPath();
        path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
        path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
        path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
        path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }

    private static GraphicsPath CreateSparklePath(float cx, float cy, float outerR, float innerR)
    {
        var path = new GraphicsPath();
        var pts = new PointF[8];
        for (var i = 0; i < 8; i++)
        {
            var angle = i * (Math.PI / 4.0) - Math.PI / 2.0;
            var r = i % 2 == 0 ? outerR : innerR;
            pts[i] = new PointF(cx + (float)(Math.Cos(angle) * r), cy + (float)(Math.Sin(angle) * r));
        }

        path.AddPolygon(pts);
        return path;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct PictDescBitmap
    {
        public int cbSizeOfStruct;
        public int picType;
        public IntPtr hbitmap;
        public IntPtr hpal;
    }

    [DllImport("oleaut32.dll", PreserveSig = true)]
    private static extern int OleCreatePictureIndirect(
        ref PictDescBitmap pictdesc,
        ref Guid refiid,
        [MarshalAs(UnmanagedType.Bool)] bool fOwn,
        [MarshalAs(UnmanagedType.IDispatch)] out object? ppvObj);

    [DllImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeleteObject(IntPtr hObject);
}
