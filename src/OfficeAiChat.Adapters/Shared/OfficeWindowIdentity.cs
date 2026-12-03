using System.Runtime.InteropServices;

namespace OfficeAiChat.Adapters;

/// <summary>
/// Tells whether two Office window objects are the same document window. Excel hands out a NEW COM object every
/// time a window is asked for (two reads of Application.ActiveWindow have different IUnknowns), so COM identity
/// cannot be used: it made every ribbon click / "Ghim vào AI Chat" open another chat pane in the same window.
/// The window handle is stable: Excel/Word Window.Hwnd, PowerPoint DocumentWindow.HWND.
/// </summary>
public static class OfficeWindowIdentity
{
    /// <summary>The window handle of an Office document window, or 0 when it cannot be read.</summary>
    public static long HandleOf(object? window)
    {
        if (window is null)
        {
            return 0;
        }

        try
        {
            object? h = ((dynamic)window).Hwnd; // IDispatch names are case-insensitive: also PowerPoint's HWND
            return h is null ? 0 : Convert.ToInt64(h);
        }
        catch
        {
            return 0;
        }
    }

    public static bool IsSameWindow(object? a, object? b) => IsSameWindow(a, HandleOf(a), b);

    /// <summary>Same as <see cref="IsSameWindow(object?, object?)"/> with the first window's handle already known.</summary>
    public static bool IsSameWindow(object? a, long handleOfA, object? b)
    {
        if (a is null || b is null)
        {
            return false;
        }

        if (ReferenceEquals(a, b))
        {
            return true;
        }

        var hb = HandleOf(b);
        if (handleOfA != 0 && hb != 0)
        {
            return handleOfA == hb;
        }

        // No handle (very old Office or a non-window object): fall back to COM identity.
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
}
