using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Adapters.Media;

/// <summary>
/// Normalizes images extracted from Office documents or user uploads/pastes:
/// rasterizes EMF/WMF metafiles, caps dimensions to 1536px on the long edge,
/// compresses oversize images cleanly to stay under 1.2 MB, and produces UI thumbnails.
/// </summary>
public static class OfficeImageNormalizer
{
    public const int MaxLongEdgePx = 1536;
    public const int MaxPayloadBytes = 1_200_000;
    public const int MaxInputBytes = 15 * 1024 * 1024;
    public const int ThumbnailMaxEdgePx = 140;

    private static readonly ImageCodecInfo? JpegEncoder =
        ImageCodecInfo.GetImageEncoders().FirstOrDefault(e => e.FormatID == ImageFormat.Jpeg.Guid);

    public static OfficeImagePayload? NormalizeFromFile(
        string filePath,
        string id,
        string label,
        string? sourceKind = null)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
        {
            return null;
        }

        try
        {
            var info = new FileInfo(filePath);
            if (info.Length <= 0 || info.Length > MaxInputBytes)
            {
                return null;
            }

            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var ms = new MemoryStream((int)info.Length);
            fs.CopyTo(ms);
            var ext = Path.GetExtension(filePath).ToLowerInvariant();
            var hint = ext switch
            {
                ".emf" => "image/x-emf",
                ".wmf" => "image/x-wmf",
                ".jpg" or ".jpeg" => "image/jpeg",
                ".png" => "image/png",
                ".bmp" => "image/bmp",
                ".gif" => "image/gif",
                ".webp" => "image/webp",
                _ => null
            };
            return NormalizeBytes(ms.ToArray(), hint, id, label, sourceKind);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Loads a rendered slide/page image and crops a normalized [0..1] rectangle,
    /// clamping to image bounds and downscaling only if the cropped long edge exceeds MaxLongEdgePx.
    /// </summary>
    public static OfficeImagePayload? NormalizeCroppedRegionFromFile(
        string filePath,
        double normLeft,
        double normTop,
        double normRight,
        double normBottom,
        string id,
        string label,
        string? sourceKind = null)
    {
        if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
        {
            return null;
        }

        double clampedLeft = Math.Clamp(normLeft, 0.0, 1.0);
        double clampedTop = Math.Clamp(normTop, 0.0, 1.0);
        double clampedRight = Math.Clamp(normRight, 0.0, 1.0);
        double clampedBottom = Math.Clamp(normBottom, 0.0, 1.0);
        if (clampedRight <= clampedLeft || clampedBottom <= clampedTop)
        {
            return null;
        }

        try
        {
            var info = new FileInfo(filePath);
            if (info.Length <= 0 || info.Length > MaxInputBytes)
            {
                return null;
            }

            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var src = Image.FromStream(fs, useEmbeddedColorManagement: false, validateImageData: false);
            if (src.Width <= 0 || src.Height <= 0)
            {
                return null;
            }

            int x1 = Math.Clamp((int)Math.Floor(clampedLeft * src.Width), 0, Math.Max(0, src.Width - 1));
            int y1 = Math.Clamp((int)Math.Floor(clampedTop * src.Height), 0, Math.Max(0, src.Height - 1));
            int x2 = Math.Clamp((int)Math.Ceiling(clampedRight * src.Width), x1 + 1, src.Width);
            int y2 = Math.Clamp((int)Math.Ceiling(clampedBottom * src.Height), y1 + 1, src.Height);
            int cropW = x2 - x1;
            int cropH = y2 - y1;
            if (cropW < 4 || cropH < 4)
            {
                return null;
            }

            var (targetW, targetH) = FitDimensions(cropW, cropH, MaxLongEdgePx);
            using var bmp = new Bitmap(targetW, targetH, PixelFormat.Format32bppArgb);
            bmp.SetResolution(96f, 96f);
            using (var g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                g.CompositingQuality = CompositingQuality.HighQuality;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.SmoothingMode = SmoothingMode.HighQuality;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(src, new Rectangle(0, 0, targetW, targetH), new Rectangle(x1, y1, cropW, cropH), GraphicsUnit.Pixel);
            }

            var (finalBytes, mime, outW, outH) = EncodeBounded(bmp, "image/png");
            if (finalBytes.Length == 0)
            {
                return null;
            }

            return new OfficeImagePayload(
                id,
                mime,
                Convert.ToBase64String(finalBytes),
                label,
                outW,
                outH,
                sourceKind);
        }
        catch
        {
            return null;
        }
    }

    public static OfficeImagePayload? NormalizeDataUrl(
        string? dataUrl,
        string id,
        string label,
        string? sourceKind = null)
    {
        if (string.IsNullOrWhiteSpace(dataUrl))
        {
            return null;
        }

        var trimmed = dataUrl.Trim();
        if (!trimmed.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var comma = trimmed.IndexOf(',');
        if (comma <= 5)
        {
            return null;
        }

        var header = trimmed[5..comma];
        var base64Index = header.IndexOf(";base64", StringComparison.OrdinalIgnoreCase);
        if (base64Index < 0)
        {
            return null;
        }

        var mime = header[..base64Index].Trim();
        if (!mime.StartsWith("image/", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var rawBase64 = trimmed[(comma + 1)..];
        if (rawBase64.Length > (MaxInputBytes * 4 / 3) + 64)
        {
            return null;
        }

        try
        {
            var rawBytes = Convert.FromBase64String(rawBase64);
            return NormalizeBytes(rawBytes, mime, id, label, sourceKind);
        }
        catch
        {
            return null;
        }
    }

    public static OfficeImagePayload? RenderEnhMetaFileBits(
        byte[]? emfBytes,
        string id,
        string label,
        string? sourceKind = null)
    {
        if (emfBytes is null || emfBytes.Length == 0 || emfBytes.Length > MaxInputBytes)
        {
            return null;
        }

        return NormalizeBytes(emfBytes, "image/x-emf", id, label, sourceKind);
    }

    /// <summary>Default long edge for images the agent inspects; enough to judge layout and read body text.</summary>
    public const int InspectLongEdgePx = 1024;

    /// <summary>
    /// Re-encodes an already normalized payload so its long edge is at most <paramref name="maxLongEdgePx"/>.
    /// Returns the payload unchanged when it is already small enough or cannot be decoded.
    /// </summary>
    public static OfficeImagePayload? Downscale(OfficeImagePayload? payload, int maxLongEdgePx)
    {
        if (payload is null || string.IsNullOrEmpty(payload.Base64Data) || maxLongEdgePx <= 0 ||
            (payload.Width > 0 && payload.Height > 0 && Math.Max(payload.Width, payload.Height) <= maxLongEdgePx))
        {
            return payload;
        }

        try
        {
            var bytes = Convert.FromBase64String(payload.Base64Data);
            return NormalizeBytes(bytes, payload.MimeType, payload.Id, payload.Label, payload.SourceKind, maxLongEdgePx) ?? payload;
        }
        catch
        {
            return payload;
        }
    }

    public static OfficeImagePayload? NormalizeBytes(
        byte[]? rawBytes,
        string? hintMimeType,
        string id,
        string label,
        string? sourceKind = null) =>
        NormalizeBytes(rawBytes, hintMimeType, id, label, sourceKind, MaxLongEdgePx);

    public static OfficeImagePayload? NormalizeBytes(
        byte[]? rawBytes,
        string? hintMimeType,
        string id,
        string label,
        string? sourceKind,
        int maxLongEdgePx)
    {
        if (rawBytes is null || rawBytes.Length == 0 || rawBytes.Length > MaxInputBytes)
        {
            return null;
        }

        try
        {
            using var ms = new MemoryStream(rawBytes, writable: false);
            var isMetafile = IsMetafile(rawBytes, hintMimeType);

            using Bitmap? rendered = isMetafile
                ? RenderMetafileToBitmap(ms, maxLongEdgePx)
                : RenderRasterToBitmap(ms, maxLongEdgePx);

            if (rendered is null || rendered.Width <= 0 || rendered.Height <= 0)
            {
                return null;
            }

            var (finalBytes, mime, outW, outH) = EncodeBounded(rendered, hintMimeType);
            if (finalBytes.Length == 0)
            {
                return null;
            }

            return new OfficeImagePayload(
                id,
                mime,
                Convert.ToBase64String(finalBytes),
                label,
                outW,
                outH,
                sourceKind);
        }
        catch
        {
            return null;
        }
    }

    public static string? CreateThumbnailDataUrl(OfficeImagePayload? payload, int maxEdge = ThumbnailMaxEdgePx)
    {
        if (payload is null || string.IsNullOrWhiteSpace(payload.Base64Data))
        {
            return null;
        }

        try
        {
            var raw = Convert.FromBase64String(payload.Base64Data);
            using var ms = new MemoryStream(raw, writable: false);
            using var thumb = RenderRasterToBitmap(ms, Math.Max(32, maxEdge), flattenWhite: true);
            if (thumb is null)
            {
                return null;
            }

            var bytes = EncodeJpeg(thumb, 72L);
            return bytes.Length == 0 ? null : $"data:image/jpeg;base64,{Convert.ToBase64String(bytes)}";
        }
        catch
        {
            return null;
        }
    }

    private static bool IsMetafile(byte[] bytes, string? hintMimeType)
    {
        if (!string.IsNullOrWhiteSpace(hintMimeType) &&
            (hintMimeType.Contains("emf", StringComparison.OrdinalIgnoreCase) ||
             hintMimeType.Contains("wmf", StringComparison.OrdinalIgnoreCase)))
        {
            return true;
        }

        // EMF header starts with EMR_HEADER (0x00000001) and signature " EMF" at offset 40.
        if (bytes.Length >= 44 &&
            bytes[0] == 0x01 && bytes[1] == 0x00 && bytes[2] == 0x00 && bytes[3] == 0x00 &&
            bytes[40] == 0x20 && bytes[41] == 0x45 && bytes[42] == 0x4D && bytes[43] == 0x46)
        {
            return true;
        }

        // Aldus placeable WMF magic 0x9AC6CDD7.
        return bytes.Length >= 4 &&
               bytes[0] == 0xD7 && bytes[1] == 0xCD && bytes[2] == 0xC6 && bytes[3] == 0x9A;
    }

    private static Bitmap? RenderMetafileToBitmap(Stream stream, int maxEdge)
    {
        using var metafile = new Metafile(stream);
        var header = metafile.GetMetafileHeader();
        var srcW = Math.Max(1, metafile.Width);
        var srcH = Math.Max(1, metafile.Height);

        if (header is not null && header.Bounds.Width > 0 && header.Bounds.Height > 0 && (srcW <= 1 || srcH <= 1))
        {
            srcW = header.Bounds.Width;
            srcH = header.Bounds.Height;
        }

        var (targetW, targetH) = FitDimensions(srcW, srcH, maxEdge);
        var bmp = new Bitmap(targetW, targetH, PixelFormat.Format24bppRgb);
        bmp.SetResolution(96f, 96f);
        using var g = Graphics.FromImage(bmp);
        g.Clear(Color.White);
        g.SmoothingMode = SmoothingMode.HighQuality;
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.DrawImage(metafile, new Rectangle(0, 0, targetW, targetH));
        return bmp;
    }

    private static Bitmap? RenderRasterToBitmap(Stream stream, int maxEdge, bool flattenWhite = false)
    {
        using var src = Image.FromStream(stream, useEmbeddedColorManagement: false, validateImageData: false);
        var srcW = Math.Max(1, src.Width);
        var srcH = Math.Max(1, src.Height);
        var (targetW, targetH) = FitDimensions(srcW, srcH, maxEdge);

        var pixelFormat = flattenWhite ? PixelFormat.Format24bppRgb : PixelFormat.Format32bppArgb;
        var bmp = new Bitmap(targetW, targetH, pixelFormat);
        bmp.SetResolution(96f, 96f);
        using var g = Graphics.FromImage(bmp);
        g.Clear(flattenWhite ? Color.White : Color.Transparent);
        g.CompositingQuality = CompositingQuality.HighQuality;
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.SmoothingMode = SmoothingMode.HighQuality;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.DrawImage(src, new Rectangle(0, 0, targetW, targetH));
        return bmp;
    }

    private static (int Width, int Height) FitDimensions(int width, int height, int maxEdge)
    {
        var w = Math.Max(1, width);
        var h = Math.Max(1, height);
        var longest = Math.Max(w, h);
        if (longest <= maxEdge)
        {
            return (w, h);
        }

        var scale = (double)maxEdge / longest;
        return (Math.Max(1, (int)Math.Round(w * scale)), Math.Max(1, (int)Math.Round(h * scale)));
    }

    private static (byte[] Bytes, string MimeType, int Width, int Height) EncodeBounded(Bitmap bitmap, string? hintMimeType)
    {
        // Prefer JPEG right away for JPEG sources to avoid bloating photographic images in PNG.
        if (string.Equals(hintMimeType, "image/jpeg", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(hintMimeType, "image/jpg", StringComparison.OrdinalIgnoreCase))
        {
            using var flat = FlattenOnWhite(bitmap);
            var jpg85 = EncodeJpeg(flat, 85L);
            if (jpg85.Length > 0 && jpg85.Length <= MaxPayloadBytes)
            {
                return (jpg85, "image/jpeg", flat.Width, flat.Height);
            }
        }

        var png = EncodePng(bitmap);
        if (png.Length > 0 && png.Length <= MaxPayloadBytes)
        {
            return (png, "image/png", bitmap.Width, bitmap.Height);
        }

        using var flattened = FlattenOnWhite(bitmap);
        foreach (var quality in new[] { 85L, 72L })
        {
            var jpg = EncodeJpeg(flattened, quality);
            if (jpg.Length > 0 && jpg.Length <= MaxPayloadBytes)
            {
                return (jpg, "image/jpeg", flattened.Width, flattened.Height);
            }
        }

        using var downscaled = ResizeBitmap(flattened, 1024);
        var compact = EncodeJpeg(downscaled, 70L);
        return (compact, "image/jpeg", downscaled.Width, downscaled.Height);
    }

    private static Bitmap FlattenOnWhite(Bitmap src)
    {
        var bmp = new Bitmap(src.Width, src.Height, PixelFormat.Format24bppRgb);
        bmp.SetResolution(96f, 96f);
        using var g = Graphics.FromImage(bmp);
        g.Clear(Color.White);
        g.DrawImage(src, 0, 0, src.Width, src.Height);
        return bmp;
    }

    private static Bitmap ResizeBitmap(Bitmap src, int maxEdge)
    {
        var (w, h) = FitDimensions(src.Width, src.Height, maxEdge);
        var bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb);
        bmp.SetResolution(96f, 96f);
        using var g = Graphics.FromImage(bmp);
        g.Clear(Color.White);
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.SmoothingMode = SmoothingMode.HighQuality;
        g.DrawImage(src, 0, 0, w, h);
        return bmp;
    }

    private static byte[] EncodePng(Bitmap bmp)
    {
        using var outMs = new MemoryStream();
        bmp.Save(outMs, ImageFormat.Png);
        return outMs.ToArray();
    }

    private static byte[] EncodeJpeg(Bitmap bmp, long quality)
    {
        using var outMs = new MemoryStream();
        if (JpegEncoder is null)
        {
            bmp.Save(outMs, ImageFormat.Jpeg);
            return outMs.ToArray();
        }

        using var encParams = new EncoderParameters(1);
        encParams.Param[0] = new EncoderParameter(Encoder.Quality, quality);
        bmp.Save(outMs, JpegEncoder, encParams);
        return outMs.ToArray();
    }
}
