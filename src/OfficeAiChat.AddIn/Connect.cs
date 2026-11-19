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
[Guid("E7B452E6-B2C7-4F43-85ED-ED5A72FCF3A3")]
[ProgId("OfficeAiChat.Connect")]
[ClassInterface(ClassInterfaceType.None)]
[ComDefaultInterface(typeof(IConnectCallbacks))]
public sealed class Connect : IConnectCallbacks, IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
{
    /// <summary>
    /// One task pane per Office document window. Word/Excel/PowerPoint run every open file in one process,
    /// so a single shared pane would chat about file A while editing whichever file is active.
    /// </summary>
    private sealed class PaneEntry
    {
        public required object Window { get; init; }
        public required CustomTaskPane Pane { get; init; }
        public TaskPaneControl? Control { get; set; }
    }

    private readonly List<PaneEntry> _panes = [];
    private object? _application;
    private ICTPFactory? _ctpFactory;
    private IRibbonUI? _ribbonUi;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        _application = Application;
    }

    public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
    {
        foreach (var entry in _panes.ToList())
        {
            RemoveEntry(entry);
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
        PruneDeadPanes();
        var entry = FindEntry(ResolveWindow(control));
        if (entry is null)
        {
            return false;
        }

        try
        {
            return entry.Pane.Visible;
        }
        catch
        {
            RemoveEntry(entry);
            return false;
        }
    }

    public void OnTogglePane(IRibbonControl control, bool isPressed)
    {
        // If the toggle still looked "pressed" although the pane was already closed (×), the click means "open".
        var current = FindEntry(ResolveWindow(control));
        if (!isPressed && current is not null)
        {
            try
            {
                if (!current.Pane.Visible)
                {
                    isPressed = true;
                }
            }
            catch { }
        }

        var entry = EnsureTaskPaneCreated(ResolveWindow(control), visible: isPressed);
        if (entry is not null)
        {
            try
            {
                entry.Pane.Visible = isPressed;
            }
            catch
            {
                RemoveEntry(entry);
                entry = EnsureTaskPaneCreated(ResolveWindow(control), visible: isPressed);
                if (entry is not null)
                {
                    try { entry.Pane.Visible = isPressed; } catch { }
                }
            }
        }

        _ribbonUi?.InvalidateControl("BtnToggleAiPane");
    }

    public async void OnPinFromContextMenu(IRibbonControl control)
    {
        try
        {
            // Right-click always happens in the active window; ribbon Context of a context menu is the selection.
            var window = TryGetActiveWindow();
            var entry = EnsureTaskPaneCreated(window, visible: true);
            if (entry is not null)
            {
                try
                {
                    entry.Pane.Visible = true;
                }
                catch
                {
                    RemoveEntry(entry);
                    entry = EnsureTaskPaneCreated(window, visible: true);
                    if (entry is not null)
                    {
                        entry.Pane.Visible = true;
                    }
                }

                _ribbonUi?.InvalidateControl("BtnToggleAiPane");
            }

            if (entry?.Control is not null)
            {
                await entry.Control.PinSelectionFromHostAsync();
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

    /// <summary>Narrowest pane (in CSS px of the chat UI) at which status titles and buttons still fit on one line.</summary>
    private const int MinPaneCssWidth = 360;

    private bool _enforcingWidth;

    private void EnforceMinimumWidth(PaneEntry entry)
    {
        if (_enforcingWidth || entry.Control is null)
        {
            return;
        }

        try
        {
            var dock = entry.Pane.DockPosition;
            if (dock is not (MsoCTPDockPosition.msoCTPDockPositionLeft or MsoCTPDockPosition.msoCTPDockPositionRight))
            {
                return; // top/bottom/floating panes are sized by height or by the user
            }

            var control = entry.Control;
            var minPx = (int)Math.Ceiling(MinPaneCssWidth * control.DeviceDpi / 96.0);
            if (control.Width <= 0 || control.Width >= minPx)
            {
                return;
            }

            // Pane.Width may use different units than the control's pixels; scale by the current ratio.
            var ratio = entry.Pane.Width / (double)control.Width;
            _enforcingWidth = true;
            entry.Pane.Width = (int)Math.Ceiling(minPx * ratio);
        }
        catch
        {
            // Pane being closed or not yet docked.
        }
        finally
        {
            _enforcingWidth = false;
        }
    }

    /// <summary>The document window a ribbon callback belongs to (control.Context), or the active window.</summary>
    private object? ResolveWindow(IRibbonControl? control)
    {
        try
        {
            var ctx = control?.Context;
            if (ctx is not null)
            {
                _ = ((dynamic)ctx).WindowState; // only Window objects expose WindowState
                return ctx;
            }
        }
        catch
        {
            // Context is not a window (or unavailable) — use the active window.
        }

        return TryGetActiveWindow();
    }

    private object? TryGetActiveWindow()
    {
        try
        {
            return _application is null ? null : (object?)((dynamic)_application).ActiveWindow;
        }
        catch
        {
            return null; // e.g. Word start screen with no document open
        }
    }

    private PaneEntry? FindEntry(object? window)
    {
        return window is null ? null : _panes.FirstOrDefault(e => IsSameComObject(e.Window, window));
    }

    private static bool IsSameComObject(object a, object b)
    {
        if (ReferenceEquals(a, b))
        {
            return true;
        }

        try
        {
            var pa = Marshal.GetIUnknownForObject(a);
            var pb = Marshal.GetIUnknownForObject(b);
            Marshal.Release(pa);
            Marshal.Release(pb);
            return pa == pb;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>Drops panes whose document window has been closed.</summary>
    private void PruneDeadPanes()
    {
        foreach (var entry in _panes.ToList())
        {
            try
            {
                _ = entry.Pane.Visible;
                _ = ((dynamic)entry.Window).WindowState;
            }
            catch
            {
                RemoveEntry(entry);
            }
        }
    }

    private void RemoveEntry(PaneEntry entry)
    {
        _panes.Remove(entry);
        try { entry.Pane.Delete(); } catch { }
        if (entry.Control is not null)
        {
            try { entry.Control.Dispose(); } catch { }
            entry.Control = null;
        }
    }

    private PaneEntry? EnsureTaskPaneCreated(object? window, bool visible)
    {
        PruneDeadPanes();
        var existing = FindEntry(window);
        if (existing is not null)
        {
            return existing;
        }

        if (_ctpFactory is null || window is null)
        {
            return null;
        }

        try
        {
            var pane = _ctpFactory.CreateCTP(
                "OfficeAiChat.TaskPaneControl",
                "Office AI Assistant",
                window);

            pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
            pane.Width = 400;

            var entry = new PaneEntry
            {
                Window = window,
                Pane = pane,
                Control = pane.ContentControl as TaskPaneControl ?? TaskPaneControl.LatestInstance
            };
            _panes.Add(entry);

            if (entry.Control is not null && _application is not null)
            {
                entry.Control.InitializeHost(_application, window);

                // Keep the ribbon toggle in sync when the user closes the pane with its own × button.
                entry.Control.PaneVisibilityChanged += (_, _) =>
                {
                    try { _ribbonUi?.InvalidateControl("BtnToggleAiPane"); } catch { }
                };

                // Office task panes have no MinWidth: snap back if the user drags the pane narrower than the UI needs.
                entry.Control.SizeChanged += (_, _) => EnforceMinimumWidth(entry);
            }

            pane.Visible = visible;
            return entry;
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("EnsureTaskPaneCreated", ex);
            return null;
        }
    }

    /// <summary>
    /// Renders the same badge as the chat header avatar (index.html .avatar-badge): a round pastel-blue
    /// badge (#E2EDFF → #C6DBFF) with an ink outline (#454D7C) and an outlined 4-point sparkle (#4474DF).
    /// Used for the ribbon button and every "Ghim vào AI Chat" context-menu item.
    /// </summary>
    private static Bitmap RenderAiSparkleBadge(int size)
    {
        var bmp = new Bitmap(size, size);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.Clear(Color.Transparent);

        var ink = Color.FromArgb(0x45, 0x4D, 0x7C);       // --stroke-ink
        var sparkleBlue = Color.FromArgb(0x44, 0x74, 0xDF); // --btn-blue-bottom
        var borderWidth = size * 0.06f;
        var inset = borderWidth / 2f + size * 0.03f;
        var circle = new RectangleF(inset, inset, size - 2 * inset, size - 2 * inset);

        using (var bgBrush = new LinearGradientBrush(
            circle,
            Color.FromArgb(0xE2, 0xED, 0xFF),
            Color.FromArgb(0xC6, 0xDB, 0xFF),
            LinearGradientMode.Vertical))
        {
            g.FillEllipse(bgBrush, circle);
        }

        // Soft inner bottom shade, like the CSS inset box-shadow on the header badge.
        using (var shadePath = new GraphicsPath())
        {
            shadePath.AddEllipse(circle);
            using var clip = new Region(shadePath);
            g.SetClip(clip, CombineMode.Replace);
            using var shadeBrush = new SolidBrush(Color.FromArgb(36, ink));
            var shadeOffset = size * 0.05f;
            using var shadeHole = new GraphicsPath();
            shadeHole.AddEllipse(circle.X, circle.Y - shadeOffset, circle.Width, circle.Height);
            using var shadeRegion = new Region(shadePath);
            shadeRegion.Exclude(shadeHole);
            g.FillRegion(shadeBrush, shadeRegion);
            g.ResetClip();
        }

        using (var borderPen = new Pen(ink, borderWidth))
        {
            g.DrawEllipse(borderPen, circle);
        }

        // Same path as the header SVG: M12 3 l1.9 5.8 L20 11 l-6.1 2.2 L12 19 l-1.9-5.8 L4 11 l6.1-2.2 Z (viewBox 24).
        var iconBox = size * 0.58f;
        var origin = new PointF((size - iconBox) / 2f, (size - iconBox) / 2f);
        var unit = iconBox / 24f;
        PointF P(float x, float y) => new(origin.X + x * unit, origin.Y + y * unit);
        using (var sparkle = new GraphicsPath())
        {
            sparkle.AddPolygon(new[]
            {
                P(12f, 3f), P(13.9f, 8.8f), P(20f, 11f), P(13.9f, 13.2f),
                P(12f, 19f), P(10.1f, 13.2f), P(4f, 11f), P(10.1f, 8.8f)
            });
            using var sparklePen = new Pen(sparkleBlue, 2.2f * unit) { LineJoin = LineJoin.Round };
            g.DrawPath(sparklePen, sparkle);
        }

        return bmp;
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
