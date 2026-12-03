using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Documents;
using OfficeAiChat.Core.Performance;

namespace OfficeAiChat.Adapters;

public sealed partial class WordAdapter
{
    private static void AppendWordHeadersFooters(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int secCount = Math.Min(3, (int)doc.Sections.Count);
            if (secCount <= 0) return;

            var headers = new List<string>();
            var footers = new List<string>();
            var seenHeader = new HashSet<string>(StringComparer.Ordinal);
            var seenFooter = new HashSet<string>(StringComparer.Ordinal);

            void ReadHf(dynamic collection, List<string> target, HashSet<string> seen, string prefix)
            {
                foreach (var hfType in new[] { 1, 2, 3 })
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hf = collection.Item(hfType);
                        if (!(bool)hf.Exists) continue;
                        var text = NormalizeWordText(Convert.ToString((object?)hf.Range.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text) && seen.Add(text))
                        {
                            var snippet = text.Length > 200 ? text[..200] + "…" : text;
                            target.Add($"{prefix}: {snippet}");
                        }
                    }
                    catch { }
                }
            }

            for (var s = 1; s <= secCount && !budget.Expired; s++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic sec = doc.Sections.Item(s);
                    ReadHf(sec.Headers, headers, seenHeader, secCount > 1 ? $"S{s}" : "Header");
                    ReadHf(sec.Footers, footers, seenFooter, secCount > 1 ? $"S{s}" : "Footer");
                }
                catch { }
            }

            if (headers.Count > 0 || footers.Count > 0)
            {
                var combined = string.Join(" | ", headers.Concat(footers));
                if (combined.Length > 600) combined = combined[..600] + "…";
                sb.AppendLine($"[Header / Footer]: {combined}");
            }
        }
        catch { }
    }

    private static void AppendWordNotes(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int fnCount = 0;
            try { fnCount = (int)doc.Footnotes.Count; } catch { }
            if (fnCount > 0)
            {
                sb.AppendLine($"[Footnotes] ({fnCount} chú thích cuối trang):");
                for (var i = 1; i <= Math.Min(8, fnCount) && !budget.Expired; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        var text = NormalizeWordText(Convert.ToString((object?)doc.Footnotes.Item(i).Range.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            sb.AppendLine($"- [{i}] {(text.Length > 160 ? text[..160] + "…" : text)}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        try
        {
            int enCount = 0;
            try { enCount = (int)doc.Endnotes.Count; } catch { }
            if (enCount > 0)
            {
                sb.AppendLine($"[Endnotes] ({enCount} chú thích cuối tài liệu):");
                for (var i = 1; i <= Math.Min(8, enCount) && !budget.Expired; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        var text = NormalizeWordText(Convert.ToString((object?)doc.Endnotes.Item(i).Range.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            sb.AppendLine($"- [{i}] {(text.Length > 160 ? text[..160] + "…" : text)}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }
    }

    private static void AppendWordComments(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int cCount = (int)doc.Comments.Count;
            if (cCount <= 0) return;

            sb.AppendLine($"[Comments] ({cCount} nhận xét):");
            for (var i = 1; i <= Math.Min(12, cCount) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic cm = doc.Comments.Item(i);
                    var author = SafeString(() => cm.Author) ?? "Ẩn danh";
                    var scope = SafeString(() => NormalizeWordText(Convert.ToString((object?)cm.Scope.Text) ?? string.Empty));
                    var cText = NormalizeWordText(Convert.ToString((object?)cm.Range.Text) ?? string.Empty);
                    if (string.IsNullOrWhiteSpace(cText)) continue;
                    var scopePart = string.IsNullOrWhiteSpace(scope)
                        ? string.Empty
                        : $" (về \"{(scope.Length > 50 ? scope[..50] + "…" : scope)}\")";
                    sb.AppendLine($"- {author}{scopePart}: {(cText.Length > 160 ? cText[..160] + "…" : cText)}");
                }
                catch { }
            }
        }
        catch { }
    }

    private static void AppendWordRevisions(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            bool tracking = false;
            try { tracking = (bool)doc.TrackRevisions; } catch { }
            int revCount = 0;
            try { revCount = (int)doc.Revisions.Count; } catch { }
            if (!tracking && revCount == 0) return;

            sb.AppendLine($"[Track Changes]: {(tracking ? "Đang BẬT" : "Đang TẮT")}, {revCount} thay đổi (Revisions):");
            for (var i = 1; i <= Math.Min(15, revCount) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic rev = doc.Revisions.Item(i);
                    int type = 0;
                    try { type = (int)rev.Type; } catch { }
                    var kind = type switch
                    {
                        1 => "Chèn",
                        2 => "Xóa",
                        3 or 4 or 5 or 6 => "Định dạng",
                        14 => "Chuyển chỗ",
                        _ => $"Loại {type}"
                    };
                    var author = SafeString(() => rev.Author) ?? "Ẩn danh";
                    var text = NormalizeWordText(Convert.ToString((object?)rev.Range.Text) ?? string.Empty);
                    var snippet = text.Length > 100 ? text[..100] + "…" : text;
                    sb.AppendLine($"- [{kind}] {author}: \"{snippet}\"");
                }
                catch { }
            }
        }
        catch { }
    }

    /// <summary>
    /// Text boxes, SmartArt and charts. Charts give only their type here — never Chart.SeriesCollection() /
    /// ChartData (rule R5: on a chart linked to an external workbook that call kills Word). A saved document's charts
    /// (title, linked or not) come from the file instead.
    /// </summary>
    private static void AppendWordShapesAndSmartContent(StringBuilder sb, dynamic doc, TimeBudget budget, WordPackageIndex? index)
    {
        if (budget.Expired)
        {
            return;
        }

        // Floating TextBoxes
        try
        {
            var textBoxes = new List<string>();
            var s = 0;
            foreach (dynamic shp in doc.Shapes)
            {
                ScriptKeepAlive.Pulse();
                s++;
                if (textBoxes.Count >= 12 || s > 200 || budget.Expired)
                {
                    break;
                }

                try
                {
                    if ((int)shp.TextFrame.HasText != 0)
                    {
                        var text = NormalizeWordText(Convert.ToString((object?)shp.TextFrame.TextRange.Text) ?? string.Empty);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            var name = SafeString(() => shp.Name) ?? $"TextBox {s}";
                            var snippet = text.Length > 200 ? text[..200] + "…" : text;
                            textBoxes.Add($"- [{name}]: {snippet}");
                        }
                    }
                }
                catch { }
            }

            if (textBoxes.Count > 0)
            {
                sb.AppendLine($"[TextBox / Shape có chữ] ({textBoxes.Count}):");
                foreach (var tb in textBoxes) sb.AppendLine(tb);
            }
        }
        catch { }

        if (index is not null && index.Charts.Count > 0)
        {
            sb.AppendLine($"[Biểu đồ Word] ({index.Charts.Count}):");
            foreach (var chart in index.Charts.Take(8))
            {
                var title = string.IsNullOrWhiteSpace(chart.Title) ? string.Empty : $" \"{chart.Title}\"";
                var linked = chart.LinkedToExternalFile ? " — liên kết file Excel ngoài: KHÔNG đọc/sửa dữ liệu (SeriesCollection, ChartData) vì có thể làm Word treo/đóng" : string.Empty;
                sb.AppendLine($"- Biểu đồ {chart.Number}{title}{linked}");
            }
        }

        // SmartArt & charts across InlineShapes + Shapes
        try
        {
            var smartCount = 0;
            var chartCount = 0;
            var visited = 0;
            void InspectCollection(dynamic col, string prefix)
            {
                var i = 0;
                foreach (dynamic item in col)
                {
                    ScriptKeepAlive.Pulse();
                    i++;
                    if (++visited > 400 || budget.Expired)
                    {
                        break;
                    }

                    try
                    {
                        var hasSmart = false;
                        try { hasSmart = (int)item.HasSmartArt != 0; } catch { }
                        if (hasSmart && smartCount < 3)
                        {
                            smartCount++;
                            var nodes = new List<string>();
                            foreach (dynamic n in item.SmartArt.AllNodes)
                            {
                                ScriptKeepAlive.Pulse();
                                if (nodes.Count >= 25 || budget.Expired) break;
                                try
                                {
                                    var t = NormalizeWordText(Convert.ToString((object?)n.TextFrame2.TextRange.Text) ?? string.Empty);
                                    if (!string.IsNullOrWhiteSpace(t))
                                    {
                                        int lvl = 1;
                                        try { lvl = Math.Clamp((int)n.Level, 1, 6); } catch { }
                                        nodes.Add($"{new string(' ', (lvl - 1) * 2)}- {t}");
                                    }
                                }
                                catch { }
                            }

                            if (nodes.Count > 0)
                            {
                                sb.AppendLine($"[SmartArt {prefix}:{i}]:");
                                foreach (var line in nodes) sb.AppendLine("  " + line);
                            }
                        }

                        if (index is null && chartCount < 5)
                        {
                            var hasChart = false;
                            try { hasChart = (int)item.HasChart != 0; } catch { }
                            if (hasChart)
                            {
                                chartCount++;
                                // Measured safe on a chart linked to a missing workbook: ChartType, HasTitle,
                                // ChartTitle.Text, ChartData.IsLinked (a few ms each). SeriesCollection() is not.
                                dynamic ch = item.Chart;
                                int chartType = 0;
                                try { chartType = (int)ch.ChartType; } catch { }
                                var title = string.Empty;
                                try { if ((bool)ch.HasTitle) title = NormalizeWordText(Convert.ToString((object?)ch.ChartTitle.Text) ?? string.Empty); } catch { }
                                var linked = false;
                                try { linked = (bool)ch.ChartData.IsLinked; } catch { }
                                var titlePart = string.IsNullOrWhiteSpace(title) ? string.Empty : $" \"{title}\"";
                                var linkedPart = linked ? " — liên kết file Excel ngoài: KHÔNG đọc/sửa dữ liệu (SeriesCollection, ChartData) vì có thể làm Word treo/đóng" : string.Empty;
                                sb.AppendLine($"[Biểu đồ Word {prefix}:{i}]{titlePart} (ChartType={chartType}){linkedPart}");
                            }
                        }
                    }
                    catch { }
                }
            }

            InspectCollection(doc.InlineShapes, "inline");
            InspectCollection(doc.Shapes, "shape");
        }
        catch { }
    }

    private static void AppendWordEquations(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int count = (int)doc.OMaths.Count;
            if (count <= 0) return;

            sb.AppendLine($"[Công thức toán (OMaths)] ({count} công thức):");
            for (var i = 1; i <= Math.Min(10, count) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    var text = NormalizeWordText(Convert.ToString((object?)doc.OMaths.Item(i).Range.Text) ?? string.Empty);
                    if (!string.IsNullOrWhiteSpace(text))
                    {
                        sb.AppendLine($"- [{i}] {(text.Length > 150 ? text[..150] + "…" : text)}");
                    }
                }
                catch { }
            }
        }
        catch { }
    }

    private static void AppendWordLinksAndControls(StringBuilder sb, dynamic doc, TimeBudget budget)
    {
        if (budget.Expired) return;

        try
        {
            int hlCount = (int)doc.Hyperlinks.Count;
            if (hlCount > 0)
            {
                sb.AppendLine($"[Hyperlinks] ({hlCount}):");
                for (var i = 1; i <= Math.Min(10, hlCount) && !budget.Expired; i++)
                {
                    ScriptKeepAlive.Pulse();
                    try
                    {
                        dynamic hl = doc.Hyperlinks.Item(i);
                        var label = SafeString(() => hl.TextToDisplay) ?? "Link";
                        var addr = SafeString(() => hl.Address) ?? SafeString(() => hl.SubAddress) ?? string.Empty;
                        if (!string.IsNullOrWhiteSpace(addr))
                        {
                            sb.AppendLine($"- {label} -> {addr}");
                        }
                    }
                    catch { }
                }
            }
        }
        catch { }

        try
        {
            int ccCount = 0;
            try { ccCount = (int)doc.ContentControls.Count; } catch { }
            int fldCount = 0;
            try { fldCount = (int)doc.Fields.Count; } catch { }
            if (ccCount == 0 && fldCount == 0) return;

            sb.AppendLine($"[ContentControls & Fields]: {ccCount} ContentControls, {fldCount} Fields");
            for (var i = 1; i <= Math.Min(8, ccCount) && !budget.Expired; i++)
            {
                ScriptKeepAlive.Pulse();
                try
                {
                    dynamic cc = doc.ContentControls.Item(i);
                    var title = SafeString(() => cc.Title) ?? SafeString(() => cc.Tag) ?? $"Control {i}";
                    var val = NormalizeWordText(Convert.ToString((object?)cc.Range.Text) ?? string.Empty);
                    sb.AppendLine($"- [{title}]: {(val.Length > 120 ? val[..120] + "…" : val)}");
                }
                catch { }
            }
        }
        catch { }
    }
}
