using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using OfficeAiChat.Adapters.Scripting;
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

        /// <summary>The document window's handle (stable, unlike Excel's COM window objects); 0 if unreadable.</summary>
        public long WindowHandle { get; init; }

        public required CustomTaskPane Pane { get; init; }
        public TaskPaneControl? Control { get; set; }
        public System.Windows.Forms.Timer? ResizeGuardTimer { get; set; }

        /// <summary>Pixels Office's pane frame takes around the control (Pane.Width − control width), 0 = not measured yet.</summary>
        public int FramePixels { get; set; }

        /// <summary>Re-checks left after a width correction (Office can ignore a resize while the mouse is still down).</summary>
        public int GuardRetries { get; set; }
    }

    private readonly List<PaneEntry> _panes = [];
    private object? _application;
    private ICTPFactory? _ctpFactory;
    private IRibbonUI? _ribbonUi;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        _application = Application;
        OfficeAiChat.Core.Performance.PerfLog.Sink ??= DiagnosticsLogger.LogInfo;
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
                <contextMenu idMso="ContextMenuPicture">
                  <button id="CtxPinExcelPicToAi"
                          label="Ghim vào AI Chat"
                          getImage="GetAiIcon"
                          onAction="OnPinFromContextMenu" />
                </contextMenu>
                <contextMenu idMso="ContextMenuShape">
                  <button id="CtxPinExcelShapeToAi"
                          label="Ghim vào AI Chat"
                          getImage="GetAiIcon"
                          onAction="OnPinFromContextMenu" />
                </contextMenu>
                <contextMenu idMso="ContextMenuChartArea">
                  <button id="CtxPinExcelChartToAi"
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
                <contextMenu idMso="ContextMenuPicture">
                  <button id="CtxPinPptPicToAi"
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
            <contextMenu idMso="ContextMenuPicture">
              <button id="CtxPinWordPicToAi"
                      label="Ghim vào AI Chat"
                      getImage="GetAiIcon"
                      onAction="OnPinFromContextMenu" />
            </contextMenu>
            <contextMenu idMso="ContextMenuShape">
              <button id="CtxPinWordShapeToAi"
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

            if (entry is not null && isPressed)
            {
                EnsureOpenWidth(entry);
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

                if (entry is not null)
                {
                    EnsureOpenWidth(entry);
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
    private const int MinPaneCssWidth = 416;

    /// <summary>Room a newly opened pane gets above the minimum (CSS px), so it does not open right at the limit.</summary>
    private const int OpenExtraCssWidth = 24;

    /// <summary>
    /// Office's pane frame (border + splitter) before it could be measured, in CSS px. Measured on Word at 125%:
    /// Pane.Width 418 → pane window 418 px, control 402 px → 16 px ≈ 13 CSS px.
    /// </summary>
    private const int DefaultFrameCssWidth = 13;

    private bool _enforcingWidth;

    internal static int CssToPixels(int cssPx, int deviceDpi) => (int)Math.Ceiling(cssPx * Math.Max(96, deviceDpi) / 96.0);

    /// <summary>Control pixels the chat needs at the control's DPI.</summary>
    internal static int MinPanePixels(int deviceDpi) => CssToPixels(MinPaneCssWidth, deviceDpi);

    /// <summary>
    /// Pane.Width that gives the control <paramref name="controlPx"/> pixels. CustomTaskPane.Width is in PHYSICAL pixels of
    /// the whole pane, frame included — not in 96-DPI units. Measured on Word at 125% (DPI 120): Width 418 gave a 418 px
    /// pane and a 402 px control, while the chat needs 416 × 1.25 = 520 px; the old 96-DPI conversion (520 × 0.8 + 2 = 418)
    /// therefore always left the chat clipped, on first open and after every snap-back.
    /// </summary>
    internal static int PaneWidthFor(int controlPx, int framePx) => controlPx + Math.Max(0, framePx);

    /// <summary>The pane frame in pixels: measured from the live pane when the control has a real width, else the last
    /// measurement, else the default.</summary>
    private static int FramePixelsOf(PaneEntry entry, System.Windows.Forms.Control control)
    {
        try
        {
            if (control.Width >= 100)
            {
                var frame = entry.Pane.Width - control.Width;
                if (frame is >= 0 and <= 200)
                {
                    entry.FramePixels = frame;
                    return frame;
                }
            }
        }
        catch
        {
            // Pane not ready.
        }

        return entry.FramePixels > 0 ? entry.FramePixels : CssToPixels(DefaultFrameCssWidth, control.DeviceDpi);
    }

    /// <summary>
    /// Widens a left/right docked pane whose control is narrower than <paramref name="wantCssWidth"/> (default: the
    /// minimum). The missing pixels are added exactly (target = wanted control px + frame), so it is right at any scale;
    /// if Office still lands short (e.g. mid-drag), the retry measures again and adds the rest.
    /// </summary>
    private void EnforceMinimumWidth(PaneEntry entry, int wantCssWidth = MinPaneCssWidth)
    {
        if (_enforcingWidth || entry.Control is null || entry.Control.IsDisposed)
        {
            return;
        }

        try
        {
            if (!entry.Pane.Visible)
            {
                return;
            }

            var dock = entry.Pane.DockPosition;
            if (dock is not (MsoCTPDockPosition.msoCTPDockPositionLeft or MsoCTPDockPosition.msoCTPDockPositionRight))
            {
                return; // top/bottom/floating panes are sized by height or by the user
            }

            var control = entry.Control;
            var wantPx = CssToPixels(Math.Max(MinPaneCssWidth, wantCssWidth), control.DeviceDpi);
            if (control.Width >= wantPx)
            {
                entry.GuardRetries = 0;
                return;
            }

            var target = PaneWidthFor(wantPx, FramePixelsOf(entry, control));
            target = Math.Min(target, wantPx * 3); // sanity cap: never an absurd width from a bad reading

            _enforcingWidth = true;
            entry.Pane.Width = target;

            // Office may ignore the resize while the user still holds the splitter: look again shortly.
            if (entry.GuardRetries < 5)
            {
                entry.GuardRetries++;
                entry.ResizeGuardTimer?.Stop();
                entry.ResizeGuardTimer?.Start();
            }
        }
        catch (Exception ex)
        {
            // Pane being closed or not yet docked.
            DiagnosticsLogger.LogError("EnforceMinimumWidth", ex);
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

    /// <summary>
    /// The pane of this document window. Matched by window handle: Excel returns a new COM object for the same
    /// window on every call, so COM identity never matched and each ribbon click / "Ghim vào AI Chat" opened
    /// another pane in the same window.
    /// </summary>
    private PaneEntry? FindEntry(object? window)
    {
        if (window is null)
        {
            return null;
        }

        var handle = OfficeAiChat.Adapters.OfficeWindowIdentity.HandleOf(window);
        if (handle != 0)
        {
            var byHandle = _panes.FirstOrDefault(e => e.WindowHandle == handle);
            if (byHandle is not null)
            {
                return byHandle;
            }
        }

        return _panes.FirstOrDefault(e => OfficeAiChat.Adapters.OfficeWindowIdentity.IsSameWindow(window, handle, e.Window));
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
        if (entry.ResizeGuardTimer is not null)
        {
            try
            {
                entry.ResizeGuardTimer.Stop();
                entry.ResizeGuardTimer.Dispose();
            }
            catch { }

            entry.ResizeGuardTimer = null;
        }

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
            var initialDpi = (pane.ContentControl as System.Windows.Forms.Control)?.DeviceDpi ?? 96;
            pane.Width = PaneWidthFor(
                CssToPixels(MinPaneCssWidth + OpenExtraCssWidth, initialDpi),
                CssToPixels(DefaultFrameCssWidth, initialDpi));

            var entry = new PaneEntry
            {
                Window = window,
                WindowHandle = OfficeAiChat.Adapters.OfficeWindowIdentity.HandleOf(window),
                Pane = pane,
                Control = pane.ContentControl as TaskPaneControl ?? TaskPaneControl.LatestInstance
            };
            _panes.Add(entry);
            OfficeScriptRunner.StartBackgroundWarmUp();

            if (entry.Control is not null && _application is not null)
            {
                entry.Control.InitializeHost(_application, window);

                // Keep the ribbon toggle in sync when the user closes the pane with its own × button.
                entry.Control.PaneVisibilityChanged += (_, _) =>
                {
                    try { _ribbonUi?.InvalidateControl("BtnToggleAiPane"); } catch { }
                };

                // Office task panes have no MinWidth: debounce min-width enforcement until dragging settles
                // so per-pixel SizeChanged events never stall the UI thread with synchronous COM Width writes.
                entry.Control.SizeChanged += (_, _) => ScheduleMinimumWidthCheck(entry);
            }

            pane.Visible = visible;
            if (visible)
            {
                EnsureOpenWidth(entry);
            }

            return entry;
        }
        catch (Exception ex)
        {
            DiagnosticsLogger.LogError("EnsureTaskPaneCreated", ex);
            return null;
        }
    }

    /// <summary>
    /// Called whenever a pane is shown: Office may ignore a width set while the pane was hidden and uses its own
    /// default instead. Once Office has laid the pane out, widen it to a little above the minimum if it is narrower.
    /// A pane the user made wider is left as it is.
    /// </summary>
    private void EnsureOpenWidth(PaneEntry entry)
    {
        var control = entry.Control;
        if (control is null || control.IsDisposed)
        {
            return;
        }

        var once = new System.Windows.Forms.Timer { Interval = 200 };
        once.Tick += (_, _) =>
        {
            once.Stop();
            once.Dispose();
            entry.GuardRetries = 0;
            EnforceMinimumWidth(entry, MinPaneCssWidth + OpenExtraCssWidth);
        };
        once.Start();
    }

    private void ScheduleMinimumWidthCheck(PaneEntry entry)
    {
        var control = entry.Control;
        if (control is null || control.IsDisposed)
        {
            return;
        }

        if (control.Width >= MinPanePixels(control.DeviceDpi))
        {
            // A normal width: remember the frame for later corrections.
            _ = FramePixelsOf(entry, control);
            entry.GuardRetries = 0;
            entry.ResizeGuardTimer?.Stop();
            return;
        }

        if (entry.ResizeGuardTimer is null)
        {
            var timer = new System.Windows.Forms.Timer { Interval = 100 };
            timer.Tick += (_, _) =>
            {
                timer.Stop();

                // Never resize while a mouse button is held: the user is still dragging the pane splitter, and
                // changing Pane.Width inside Office's drag loop left Excel stuck in the drag (pane pinned to the
                // right edge, cells not clickable until Esc). Wait for the release, then snap back to the minimum.
                if ((System.Windows.Forms.Control.MouseButtons & (System.Windows.Forms.MouseButtons.Left | System.Windows.Forms.MouseButtons.Right)) != 0)
                {
                    timer.Start();
                    return;
                }

                EnforceMinimumWidth(entry);
            };
            entry.ResizeGuardTimer = timer;
        }

        entry.ResizeGuardTimer.Stop();
        entry.ResizeGuardTimer.Start();
    }

    /// <summary>
    /// Renders the same badge as the task pane logo (.o-logo in theme.css): a rounded-square
    /// lime badge (#C8F749) with a subtle dark border and the Sparkles icon (#0B0D0A).
    /// Used for the ribbon button and every "Ghim vào AI Chat" context-menu item.
    /// </summary>
    private static Bitmap RenderAiSparkleBadge(int size)
    {
        var bmp = new Bitmap(size, size);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.Clear(Color.Transparent);

        var brandLime = Color.FromArgb(0xC8, 0xF7, 0x49);         // --brand
        var onBrand = Color.FromArgb(0x0B, 0x0D, 0x0A);           // --on-brand
        var subtleBorder = Color.FromArgb(36, 0x15, 0x18, 0x10);  // rgba(21, 24, 16, 0.14)

        var inset = size * 0.06f;
        var rect = new RectangleF(inset, inset, size - 2 * inset, size - 2 * inset);
        var radius = rect.Width * 0.28f;

        using var badgePath = CreateRoundedRectPath(rect, radius);
        using (var bgBrush = new SolidBrush(brandLime))
        {
            g.FillPath(bgBrush, badgePath);
        }

        using (var borderPen = new Pen(subtleBorder, Math.Max(1f, size * 0.025f)))
        {
            g.DrawPath(borderPen, badgePath);
        }

        // Sparkles icon in a 24x24 virtual box centered inside the badge.
        var iconBox = rect.Width * 0.62f;
        var origin = new PointF(rect.X + (rect.Width - iconBox) / 2f, rect.Y + (rect.Height - iconBox) / 2f);
        var unit = iconBox / 24f;
        PointF P(float x, float y) => new(origin.X + x * unit, origin.Y + y * unit);

        using var iconPen = new Pen(onBrand, 2.0f * unit)
        {
            LineJoin = LineJoin.Round,
            StartCap = LineCap.Round,
            EndCap = LineCap.Round
        };

        // Main 4-point curved sparkle centered at (10.5, 13) with radius 7.5.
        const float cx = 10.5f;
        const float cy = 13.0f;
        const float r = 7.5f;
        const float pinch = 1.6f;

        using (var sparkle = new GraphicsPath())
        {
            sparkle.AddBezier(P(cx, cy - r), P(cx, cy - pinch), P(cx + pinch, cy), P(cx + r, cy));
            sparkle.AddBezier(P(cx + r, cy), P(cx + pinch, cy), P(cx, cy + pinch), P(cx, cy + r));
            sparkle.AddBezier(P(cx, cy + r), P(cx, cy + pinch), P(cx - pinch, cy), P(cx - r, cy));
            sparkle.AddBezier(P(cx - r, cy), P(cx - pinch, cy), P(cx, cy - pinch), P(cx, cy - r));
            sparkle.CloseFigure();
            g.DrawPath(iconPen, sparkle);
        }

        // Top-right small '+' sparkle.
        g.DrawLine(iconPen, P(18.5f, 3.5f), P(18.5f, 7.5f));
        g.DrawLine(iconPen, P(16.5f, 5.5f), P(20.5f, 5.5f));

        // Bottom-left small accent dot.
        using (var dotBrush = new SolidBrush(onBrand))
        {
            var dotR = 1.15f * unit;
            var dotCenter = P(4.5f, 19.5f);
            g.FillEllipse(dotBrush, dotCenter.X - dotR, dotCenter.Y - dotR, dotR * 2f, dotR * 2f);
        }

        return bmp;
    }

    private static GraphicsPath CreateRoundedRectPath(RectangleF rect, float radius)
    {
        var path = new GraphicsPath();
        var d = radius * 2f;
        path.AddArc(rect.X, rect.Y, d, d, 180, 90);
        path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
        path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
        path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
        path.CloseFigure();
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
