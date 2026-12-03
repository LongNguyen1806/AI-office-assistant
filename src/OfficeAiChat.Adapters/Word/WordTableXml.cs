using System.Text;
using System.Xml;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// Reads a Word table's cell grid from its WordprocessingML (Range.WordOpenXML of the table): one COM call instead of
/// one per cell, and exact for merged cells — w:gridSpan gives the columns a cell covers, a w:vMerge continuation is an
/// empty cell under the merged one, w:gridBefore skips leading grid columns. Text of nested tables stays in the outer
/// cell (as Word's Cell.Range.Text has it); paragraphs of a cell are joined with "\n".
/// </summary>
internal static class WordTableXml
{
    private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>Fills <paramref name="grid"/> (rows × columns, pre-filled with ""); false when no table could be read.</summary>
    public static bool TryFill(string? flatXml, string[,] grid)
    {
        if (string.IsNullOrEmpty(flatXml))
        {
            return false;
        }

        try
        {
            using var reader = XmlReader.Create(new StringReader(flatXml), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            int rows = grid.GetLength(0), cols = grid.GetLength(1);
            var depth = 0;          // table nesting depth (1 = the table being read)
            int row = -1, col = 0, span = 1;
            var continuation = false;
            var inText = false;
            StringBuilder? cell = null;
            var cellParagraphs = 0;
            var found = false;

            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI == W)
                {
                    switch (reader.LocalName)
                    {
                        case "tbl":
                            depth++;
                            found |= depth == 1;
                            break;
                        case "tr" when depth == 1:
                            row++;
                            col = 0;
                            if (row >= rows) return found;
                            break;
                        case "gridBefore" when depth == 1:
                            col += int.TryParse(reader.GetAttribute("val", W), out var before) ? before : 0;
                            break;
                        case "tc" when depth == 1:
                            cell = new StringBuilder();
                            cellParagraphs = 0;
                            span = 1;
                            continuation = false;
                            break;
                        case "gridSpan" when depth == 1 && cell is not null:
                            span = int.TryParse(reader.GetAttribute("val", W), out var g) && g > 0 ? g : 1;
                            break;
                        case "vMerge" when depth == 1 && cell is not null:
                            continuation = reader.GetAttribute("val", W) is not "restart";
                            break;
                        case "p" when cell is not null:
                            if (cellParagraphs++ > 0) cell.Append('\n');
                            break;
                        case "t" when cell is not null:
                            inText = !reader.IsEmptyElement;
                            break;
                    }
                }
                else if (inText && cell is not null && reader.NodeType is XmlNodeType.Text or XmlNodeType.SignificantWhitespace or XmlNodeType.Whitespace)
                {
                    cell.Append(reader.Value);
                }
                else if (reader.NodeType == XmlNodeType.EndElement && reader.NamespaceURI == W)
                {
                    switch (reader.LocalName)
                    {
                        case "t":
                            inText = false;
                            break;
                        case "tc" when depth == 1 && cell is not null:
                            if (row >= 0 && row < rows && col < cols && !continuation)
                            {
                                grid[row, col] = cell.ToString().Trim();
                            }

                            col += span;
                            cell = null;
                            break;
                        case "tbl":
                            depth--;
                            if (depth == 0 && found) return true; // only the first table of the range
                            break;
                    }
                }
            }

            return found;
        }
        catch
        {
            return false;
        }
    }
}
