using System.Diagnostics;
using System.IO.Compression;
using System.Text;

namespace OfficeAiChat.RealOfficeTests;

/// <summary>
/// Excel and PowerPoint part of the performance corpus (DOC/large-document-performance-process.md, section 3),
/// built through Office's own COM (a hidden Excel / a minimised PowerPoint started here, never the user's; closed by
/// PID). Charts linked to an external workbook are written into the saved .pptx package directly — the same
/// OpenXML structure as a real report — so no clipboard is touched. Deterministic: fixed seed.
/// </summary>
internal static class OfficeCorpusBuilder
{
    public static void Build(string outDir)
    {
        Directory.CreateDirectory(outDir);
        BuildExcel(outDir);
        BuildPowerPoint(outDir);
    }

    // ---------------------------------------------------------------- Excel

    private static void BuildExcel(string outDir)
    {
        var targets = new[] { "X-S", "X-L", "X-MANY", "X-LINK" }.Select(n => Path.Combine(outDir, n + ".xlsx")).ToArray();
        if (targets.All(File.Exists))
        {
            Console.WriteLine("  Excel corpus: đã có, bỏ qua");
            return;
        }

        RunOffice("Excel.Application", "EXCEL", app =>
        {
            app.Visible = false;
            app.DisplayAlerts = false;
            app.ScreenUpdating = false;

            Workbook((object)app, targets[0], wb => FillSheet(wb.Worksheets[1], 1_000, 10, withFormulas: true));
            Workbook((object)app, targets[1], wb => FillSheet(wb.Worksheets[1], 200_000, 15, withFormulas: true));
            Workbook((object)app, targets[2], wb =>
            {
                while ((int)wb.Worksheets.Count < 30) wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
                for (var s = 1; s <= 30; s++)
                {
                    dynamic ws = wb.Worksheets[s];
                    ws.Name = $"Thang{s:00}";
                    FillSheet(ws, 5_000, 10, withFormulas: s % 3 == 0);
                }

                for (var c = 0; c < 10; c++)
                {
                    dynamic ws = wb.Worksheets[c + 1];
                    dynamic co = ws.ChartObjects().Add(600, 20, 420, 260);
                    co.Chart.ChartType = 51; // xlColumnClustered
                    co.Chart.SetSourceData(ws.Range("B1:D13"));
                    co.Chart.HasTitle = true;
                    co.Chart.ChartTitle.Text = $"Khối lượng {c + 1}";
                }

                for (var pvt = 0; pvt < 5; pvt++)
                {
                    dynamic src = wb.Worksheets[pvt + 2];
                    dynamic cache = wb.PivotCaches().Create(1, src.Range("A1:J5001"));
                    dynamic dest = wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
                    dest.Name = $"Pivot{pvt + 1}";
                    dynamic pt = cache.CreatePivotTable(dest.Range("A3"), $"PivotKL{pvt + 1}");
                    pt.PivotFields("Hạng mục").Orientation = 1;               // xlRowField
                    pt.AddDataField(pt.PivotFields("Khối lượng"), "Tổng khối lượng", -4157); // xlSum
                }
            });

            // X-LINK: formulas and a chart pointing at a workbook that is then deleted (moved report folder).
            var source = Path.Combine(outDir, "X-LINK-nguon.xlsx");
            Workbook((object)app, source, wb => FillSheet(wb.Worksheets[1], 200, 5, withFormulas: false));
            dynamic opened = app.Workbooks.Open(source);
            Workbook((object)app, targets[3], wb =>
            {
                dynamic ws = wb.Worksheets[1];
                FillSheet(ws, 2_000, 6, withFormulas: true);
                ws.Range("H2:H201").Formula = "='" + Path.GetDirectoryName(source) + "\\[" + Path.GetFileName(source) + "]Sheet1'!C2*2";
                dynamic co = ws.ChartObjects().Add(500, 20, 420, 260);
                co.Chart.ChartType = 4; // xlLine
                co.Chart.SetSourceData(opened.Worksheets[1].Range("B1:C40"));
                co.Chart.HasTitle = true;
                co.Chart.ChartTitle.Text = "Liên kết ngoài";
            });
            opened.Close(false);
            File.Delete(source);
        });

        foreach (var t in targets.Where(File.Exists))
        {
            Console.WriteLine($"  {Path.GetFileName(t)}  {new FileInfo(t).Length / 1024} KB");
        }
    }

    private static void Workbook(object application, string path, Action<dynamic> fill)
    {
        dynamic app = application;
        if (File.Exists(path)) File.Delete(path);
        dynamic wb = app.Workbooks.Add();
        try
        {
            fill(wb);
            wb.SaveAs(path, 51); // xlOpenXMLWorkbook
        }
        finally
        {
            wb.Close(false);
        }
    }

    private static readonly string[] Items = ["Bê tông", "Cốt thép", "Ván khuôn", "Xây tô", "Điện", "Nước", "Hoàn thiện", "Kết cấu thép"];

    /// <summary>Header + rows × cols, written in blocks of 10,000 rows (one COM call each).</summary>
    private static void FillSheet(dynamic ws, int rows, int cols, bool withFormulas)
    {
        var rnd = new Random(20261130 + rows + cols);
        var header = new object[1, cols];
        header[0, 0] = "Mã";
        header[0, 1] = "Hạng mục";
        header[0, 2] = "Khối lượng";
        for (var c = 3; c < cols; c++) header[0, c] = $"Cột {c + 1}";
        ws.Range(ws.Cells[1, 1], ws.Cells[1, cols]).Value2 = header;

        const int block = 10_000;
        for (var start = 0; start < rows; start += block)
        {
            var n = Math.Min(block, rows - start);
            var data = new object[n, cols];
            for (var r = 0; r < n; r++)
            {
                data[r, 0] = $"HM-{start + r + 1:000000}";
                data[r, 1] = Items[rnd.Next(Items.Length)];
                data[r, 2] = Math.Round(rnd.NextDouble() * 1000, 2);
                for (var c = 3; c < cols; c++) data[r, c] = rnd.Next(0, 100_000);
            }

            ws.Range(ws.Cells[start + 2, 1], ws.Cells[start + 1 + n, cols]).Value2 = data;
        }

        if (withFormulas && cols >= 5)
        {
            ws.Range(ws.Cells[2, cols], ws.Cells[rows + 1, cols]).FormulaR1C1 = "=RC3*RC4/1000";
        }
    }

    // ---------------------------------------------------------------- PowerPoint

    private static void BuildPowerPoint(string outDir)
    {
        var specs = new (string Name, int Slides, int TextBoxes, bool Tables, bool Pictures, int LinkedCharts, bool MissingSource)[]
        {
            ("P-S", 10, 3, true, true, 0, false),
            ("P-L", 300, 12, true, true, 0, false),
            ("P-CHART", 10, 3, false, true, 3, false),
            ("P-CHART-MISSING", 10, 3, false, true, 3, true),
        };
        if (specs.All(s => File.Exists(Path.Combine(outDir, s.Name + ".pptx"))))
        {
            Console.WriteLine("  PowerPoint corpus: đã có, bỏ qua");
            return;
        }

        var picture = Path.Combine(outDir, "_corpus-picture.png");
        File.WriteAllBytes(picture, CorpusBuilder.MakePngForCorpus());
        RunOffice("PowerPoint.Application", "POWERPNT", app =>
        {
            app.Visible = -1;
            app.WindowState = 2; // ppWindowMinimized: out of the user's way
            foreach (var spec in specs)
            {
                var path = Path.Combine(outDir, spec.Name + ".pptx");
                if (File.Exists(path)) File.Delete(path);
                dynamic pres = app.Presentations.Add(0); // no window
                try
                {
                    var rnd = new Random(20261130 + spec.Slides);
                    for (var i = 1; i <= spec.Slides; i++)
                    {
                        dynamic slide = pres.Slides.Add(i, 11); // ppLayoutTitleOnly
                        slide.Shapes[1].TextFrame.TextRange.Text = $"Slide {i}: Báo cáo tiến độ hạng mục {Items[i % Items.Length]}";
                        for (var t = 0; t < spec.TextBoxes; t++)
                        {
                            dynamic tb = slide.Shapes.AddTextbox(1, 40 + (t % 3) * 220, 120 + (t / 3) * 60, 200, 50);
                            tb.TextFrame.TextRange.Text = $"{Items[rnd.Next(Items.Length)]}: {rnd.Next(10, 99)}% hoàn thành, còn {rnd.Next(1, 30)} ngày.";
                        }

                        if (spec.Tables && i % 6 == 0)
                        {
                            dynamic tbl = slide.Shapes.AddTable(5, 4, 60, 330, 600, 150).Table;
                            for (var r = 1; r <= 5; r++)
                                for (var c = 1; c <= 4; c++)
                                    tbl.Cell(r, c).Shape.TextFrame.TextRange.Text = r == 1 ? $"Cột {c}" : rnd.Next(1, 9999).ToString();
                        }

                        if (spec.Pictures && i % 3 == 0)
                        {
                            slide.Shapes.AddPicture(picture, 0, -1, 520, 300, 300, 225);
                        }
                    }

                    pres.SaveAs(path, 24); // ppSaveAsOpenXMLPresentation
                }
                finally
                {
                    pres.Close();
                }

                if (spec.LinkedCharts > 0)
                {
                    var source = Path.Combine(outDir, spec.Name + "-data.xlsx");
                    if (spec.MissingSource)
                    {
                        File.Delete(source);
                    }
                    else
                    {
                        File.WriteAllBytes(source, CorpusBuilder.MakeXlsxForCorpus());
                    }

                    InjectLinkedCharts(path, spec.LinkedCharts, source);
                }

                Console.WriteLine($"  {spec.Name}.pptx  {new FileInfo(path).Length / 1024} KB");
            }
        });
        File.Delete(picture);
    }

    /// <summary>Adds charts linked to <paramref name="source"/> (c:externalData → oleObject, TargetMode External) to slides 2, 4, 6….</summary>
    private static void InjectLinkedCharts(string pptx, int count, string source)
    {
        using var zip = ZipFile.Open(pptx, ZipArchiveMode.Update);
        var types = Read(zip, "[Content_Types].xml");
        var rnd = new Random(7);
        for (var c = 1; c <= count; c++)
        {
            var slideNo = c * 2;
            var slidePath = $"ppt/slides/slide{slideNo}.xml";
            var relsPath = $"ppt/slides/_rels/slide{slideNo}.xml.rels";
            Write(zip, $"ppt/charts/chart{c}.xml", CorpusBuilder.ChartXmlForCorpus(rnd, c));
            Write(zip, $"ppt/charts/_rels/chart{c}.xml.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                $"<Relationship Id=\"rIdData\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\" Target=\"{System.Security.SecurityElement.Escape(new Uri(source).AbsoluteUri)}\" TargetMode=\"External\"/></Relationships>");
            types = types.Replace("</Types>",
                $"<Override PartName=\"/ppt/charts/chart{c}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/></Types>");

            var rels = Read(zip, relsPath);
            rels = rels.Replace("</Relationships>",
                $"<Relationship Id=\"rIdChart{c}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart{c}.xml\"/></Relationships>");
            Write(zip, relsPath, rels);

            var slide = Read(zip, slidePath);
            var frame =
                $"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"{900 + c}\" name=\"Biểu đồ liên kết {c}\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>" +
                "<p:xfrm><a:off x=\"609600\" y=\"1600200\"/><a:ext cx=\"5486400\" cy=\"3200400\"/></p:xfrm>" +
                "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">" +
                $"<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdChart{c}\"/>" +
                "</a:graphicData></a:graphic></p:graphicFrame>";
            slide = slide.Replace("</p:spTree>", frame + "</p:spTree>");
            Write(zip, slidePath, slide);
        }

        Write(zip, "[Content_Types].xml", types);
    }

    private static string Read(ZipArchive zip, string name)
    {
        using var reader = new StreamReader(zip.GetEntry(name)!.Open(), Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static void Write(ZipArchive zip, string name, string content)
    {
        zip.GetEntry(name)?.Delete();
        using var writer = new StreamWriter(zip.CreateEntry(name, CompressionLevel.Optimal).Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    // ---------------------------------------------------------------- Office process

    /// <summary>Starts a new instance of the app (refuses to use the user's running one), runs, then closes it by PID.</summary>
    internal static void RunOffice(string progId, string processName, Action<dynamic> work)
    {
        var before = Process.GetProcessesByName(processName).Select(p => p.Id).ToHashSet();
        if (processName == "POWERPNT" && before.Count > 0)
        {
            throw new InvalidOperationException("PowerPoint đang mở tài liệu của người dùng (PowerPoint chỉ có 1 tiến trình) — đóng nó rồi chạy lại.");
        }

        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID(progId)!)!;
        Thread.Sleep(500);
        var mine = Process.GetProcessesByName(processName).Select(p => p.Id).Where(id => !before.Contains(id)).ToArray();
        try
        {
            if (mine.Length == 0)
            {
                throw new InvalidOperationException($"{processName}: không tạo được tiến trình mới — dừng để không đụng Office của người dùng.");
            }

            work(app);
        }
        finally
        {
            try { app.Quit(); } catch { }
            Program.Release(app);
            Thread.Sleep(800);
            foreach (var id in mine)
            {
                try { Process.GetProcessById(id).Kill(); } catch { }
            }
        }
    }
}
