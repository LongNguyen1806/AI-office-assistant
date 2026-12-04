using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Excel's bundled Agent Skills; <see cref="BundledOfficeSkills.All"/> puts them in order.</summary>
internal static class ExcelSkills
{
    /// <summary>Core skills, on by default.</summary>
    public static IReadOnlyList<BundledSkillDefinition> Core { get; } =
    [
        new(
            "excel-advanced",
            SkillScope.Excel,
            SkillTier.Core,
            true,
            "Kỹ thuật Excel COM & bộ lệnh xl",
            "API bộ lệnh xl tốc độ cao, Database SQLite Mode, xử lý mảng 2D, Formula2 và bẫy COM Excel.",
            """
            ---
            name: excel-advanced
            description: >-
              Use before writing office_query or office_run_script C# code for Excel that reads or analyzes data,
              queries tables with SQL, audits or reconciles formulas, writes dynamic arrays (`XLOOKUP`/`FILTER`/`UNIQUE`),
              builds pivot tables, sorts/filters, sets up printing, draws/inspects charts, or batch-reads/writes via `xl`.
            ---

            # Excel COM & `xl` Toolkit Playbook

            Variables: `app`, `doc` (Workbook), `selection`, `targetRange`, `xl`, `Print(x)`, `Highlight(range)`. Take sheet with `dynamic sheet = doc.ActiveSheet;` or `targetRange.Worksheet`.

            ## L1 Inspect & Database Mode (Anti-Hallucination)
            - Never guess numbers or row coordinates. Inspect schema first: `Print(xl.InspectSchema(targetRange));`.
            - Query precisely with SQLite `:memory:` (`table` named `data` for single range, including `_excel_row`):
              `Print(xl.QuerySql("SELECT COUNT(*) FROM data", targetRange));`
            - Multi-sheet SQL: `Print(xl.QuerySql("SELECT a.Key, a.Amt, b.Amt FROM a JOIN b ON a.Key=b.Key", "a", s1, "b", s2));`.
            - Audit/Metadata: `xl.InspectSheetMetadata(sheet)`, `xl.FindFormulaErrors(sheet)`, `xl.FindHardcodedInFormulaColumns(sheet)`, `xl.ReconcileTables(s1, s2, "key_col")`.

            ## L2 Fast Batch & Native Excel Tools
            - Read/write 2D `object[,]` in ONE COM call (10-50x faster than looping `Cells[r, c]`): `xl.ReadValues(rng)`, `xl.ReadFormulas(rng)`, `xl.WriteValues(topLeft, data2D)`, `xl.WriteFormulas(topLeft, formulas2D, true)`.
            - Sheets & coords: `xl.GetOrCreateSheet("Name", clearIfExists: true)`, `xl.LastUsedRow(sheet, col)`, `xl.ColName(colIdx)`, `xl.ColIndex("AA")`.
            - Data/Report: `xl.SortRange(...)`, `xl.FilterRange(...)`, `xl.CreatePivotTable(...)`, `xl.SetupPrintPage(sheet, true, 1, 0, "$1:$1")`.
            - Charts: `var ch = xl.CreateChart(sheet, 75, 240, 20, 480, 320, "Title");`, `xl.AddSeries(...)`, `xl.ConfigureAxis(...)`, `Print(xl.InspectChart(ch));`.

            ## L3 Excel COM Traps & Essential Recipes
            - **Dynamic Array Formulas (`XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`)**: NEVER assign via `.Formula` (Excel inserts implicit `@` intersection breaking the formula!). Always use `xl.SetFormula2(cell, "=UNIQUE(A2:A50)")` or `rng.Formula2 = "..."`.
            - **Syntax trap**: `sheet.Range["A1:B10"]` uses `[]`, whereas `sheet.ChartObjects(i)` / `ch.SeriesCollection(j)` uses `()`.
            - **Sheet names**: max 31 chars, no `: \ / ? * [ ]`, unique — `ws.Name = xl.SafeSheetName("Báo cáo: Q1/2026");`.
            - **Excel Table (`ListObject`)**: `dynamic lo = sheet.ListObjects.Add(1, srcRng, Type.Missing, 1); lo.Name = "tblData";`.
            - **Freeze Panes**: `sheet.Activate(); sheet.Range["A2"].Select(); app.ActiveWindow.FreezePanes = true;`.
            - **Data Validation dropdown**: `rng.Validation.Delete(); rng.Validation.Add(3, 1, 1, "OptionA,OptionB");`.
            """),

        new(
            "excel-spreadsheet-craft",
            SkillScope.Excel,
            SkillTier.Core,
            true,
            "Chuẩn bảng tính Excel (Trung lập)",
            "Công thức động thay cho nhập tay, giữ nguyên định dạng gốc, AutoFit chống ### và bắt buộc kiểm toán 0 lỗi sau khi sửa.",
            """
            ---
            name: excel-spreadsheet-craft
            description: >-
              Core quality standards for any Excel spreadsheet task. Enforces dynamic formulas over hardcoded results,
              preserving existing workbook formatting/locale, clean column sizing without ### overflow, and mandatory formula error audits.
            ---

            # Format-Neutral Excel Spreadsheet Craft

            **Never modify open `.xlsx` files on disk with `openpyxl`/external scripts.** Always use live COM via `office_run_script` / `xl`.

            ## 1. Dynamic Formulas, Zero Hardcoded Calculations
            - Compute every subtotal, total, variance, lookup, percentage, and aggregation with native Excel formulas (`SUM`, `SUMIFS`, `AVERAGE`, `IFERROR`, `INDEX/MATCH` or `XLOOKUP`/`FILTER` via `xl.SetFormula2`).
            - Never calculate totals in C# and write static values into summary cells unless the user explicitly asks for frozen values.

            ## 2. Preserve Existing Theme & Formatting (Format-Neutral)
            - Keep the workbook's existing fonts, header palette, sheet naming language, and number/date format conventions unless the user requests a redesign or activates a domain modeling skill.
            - Apply explicit, consistent `NumberFormat` per column type (integers `#,##0`, decimals `#,##0.00`, percentages `0.0%`, dates `dd/MM/yyyy` or workbook standard) and keep headers visually distinct.
            - Add subtle padding after `Columns.AutoFit()` (`col.ColumnWidth = col.ColumnWidth + 2`) and enable `WrapText` where needed so values never display as `###`.

            ## 3. Scale & Performance
            - Process rows >= 10 using 2D `object[,]` arrays (`xl.ReadValues` / `xl.WriteValues` / `xl.WriteFormulas`), never per-cell COM loops.

            ## 4. Mandatory Post-Edit Audit Checklist
            - Before finishing any write script/turn that touches formulas or data tables, run `xl.FindFormulaErrors(sheet)` and check altered outputs with `xl.ReadValues(...)` to guarantee **0** `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!` errors.
            """),
    ];

    /// <summary>Optional skills, off by default (0 tokens until the user turns one on).</summary>
    public static IReadOnlyList<BundledSkillDefinition> Optional { get; } =
    [
        new(
            "excel-financial-modeling",
            SkillScope.Excel,
            SkillTier.Optional,
            false,
            "Mô hình tài chính & Dự báo",
            "Quy ước màu chuẩn quốc tế (Input xanh dương / Formula đen / Link xanh lá), tách Assumptions & Summary, hàm NPV/IRR/PMT và check cân đối.",
            """
            ---
            name: excel-financial-modeling
            description: >-
              Apply ONLY for financial models, cash-flow forecasts, valuations, and budgets: Wall-Street color coding
              (blue inputs, black formulas, green cross-sheet links), separated Assumptions/Model/Summary tabs, and balance checks.
            ---

            # Financial Modeling & Forecasting Standard

            ## Industry Color Coding (BGR via `xl` / COM)
            - **Blue (`Font.Color = 0xFF0000`, RGB `0,0,255`)**: Hardcoded assumptions, rates, driver inputs.
            - **Black (`0x000000`)**: Same-sheet formulas and calculations.
            - **Green (`0x008000`, RGB `0,128,0`)**: Cross-sheet links (`=Assumptions!B5`).
            - Highlight check cells (`Balance Check`, `Error Flag`) cleanly (`Check = 0` or `"OK"`).

            ## Structural Discipline
            - Separate tabs cleanly: `Assumptions` (single source of truth for drivers) -> `Model` (monthly/annual projections) -> `Summary` / `Output` (KPIs, `NPV`, `IRR`, payback, sensitivity).
            - Never embed magic numbers (`=B10*0.1`) inside model formulas — reference a labeled driver cell in `Assumptions`.
            - Wrap division/ratio formulas cleanly (`=IFERROR(..., 0)`), keep signs consistent, and place a total Balance/Reconciliation check row on every statement.
            - Audit with `xl.FindFormulaErrors` and `xl.FindHardcodedInFormulaColumns` before completing.
            """),

        new(
            "excel-data-cleaning-etl",
            SkillScope.Excel,
            SkillTier.Optional,
            false,
            "Làm sạch dữ liệu bẩn & Chuẩn hóa (ETL)",
            "Pipeline 2D tốc độ cao: xóa khoảng trắng/NBSP, ép số dạng text về số thật, chuẩn ngày tháng, lọc trùng và giữ nguyên sheet gốc.",
            """
            ---
            name: excel-data-cleaning-etl
            description: >-
              High-speed ETL data cleaning in Excel using 2D arrays: strip whitespace/NBSP, convert text-stored numbers
              to real numeric values, standardize dates, remove duplicates, flag missing fields, and preserve raw data.
            ---

            # High-Speed Excel Data Cleaning (ETL) Playbook

            ## Safety & Performance Rules
            - **Never mutate raw source silently** on destructive cleanups unless asked: clone to a `Data_Sach` sheet (or keep `Data_Goc` intact) so the user can compare and roll back easily.
            - **Zero cell-by-cell loops**: always pull the entire used data block into C# with `object[,] raw = xl.ReadValues(srcRange);`, clean in memory, and write back in ONE batch via `xl.WriteValues`.

            ## Deterministic Cleaning Checklist
            1. **Whitespace & Invisible Characters**: Replace `\u00A0` (non-breaking space) and `\r\n`/`\t` inside identifiers, `.Trim()`, collapse repeated internal spaces (`Regex.Replace`).
            2. **Text-to-Number Conversion**: Strip grouping commas/spaces if unambiguous, handle leading apostrophe strings, parse with `double.TryParse(..., InvariantCulture)` (respecting VN `,` decimal vs `.` thousand separators carefully based on workbook evidence — never corrupt `1.500`!).
            3. **Date Normalization**: Convert consistent string date patterns (`dd/MM/yyyy`) into real `DateTime` / `.ToOADate()` values with explicit `NumberFormat = "dd/MM/yyyy"`.
            4. **Missing & Duplicate Hygiene**: Deduplicate only on clear primary keys (`xl.InspectSchema` / `xl.QuerySql` first to inspect duplicates before deleting!) and highlight missing required cells subtly rather than inventing fake values.
            """),

        new(
            "excel-dashboard-kpi-charts",
            SkillScope.Excel,
            SkillTier.Optional,
            false,
            "Thiết kế Dashboard & Biểu đồ KPI",
            "Bố cục 1 màn hình (KPI Cards -> Charts -> Bảng chi tiết), ẩn Gridlines, Combo Chart 2 trục, PivotTable và Setup trang in A4.",
            """
            ---
            name: excel-dashboard-kpi-charts
            description: >-
              Design cohesive Excel executive dashboards and KPI chart sheets: KPI cards, proper chart types & dual-axis combos,
              Conditional Formatting, hidden gridlines, PivotTable links, and landscape 1-page-wide print setup.
            ---

            # Executive Dashboard & Chart Craft

            ## Visual Hierarchy (Top -> Bottom)
            1. **Header Banner**: Report title, reporting period, dynamic update timestamp (`=TODAY()`).
            2. **KPI Summary Strip**: 3-5 linked formula KPI cards (Actual, Target, Variance `%`) using clean `NumberFormat` and Conditional Formatting arrows/icons.
            3. **Chart Zone**: Aligned grid (`2` charts per row max) positioned cleanly by cell bounds; avoid cluttered 3D charts or pie charts with > 6 slices.
               - Trend over time -> Line (`4`) or Clustered Column (`51`).
               - Part comparison / ranking -> Horizontal Bar (`57`).
               - Dual metrics (Revenue vs Margin %) -> Combo Chart (`xl.AddSeries(..., secondaryAxis: true)` + `xl.ConfigureAxis`).
            4. **Detail Summary Table**: PivotTable or formula summary table below charts.

            ## Polish & Verification
            - Turn off gridlines on the dashboard sheet: `sheet.Activate(); app.ActiveWindow.DisplayGridlines = false;`.
            - Configure print layout: `xl.SetupPrintPage(sheet, landscape: true, fitToWidth: 1, fitToHeight: 1);`.
            - Inspect every created chart via `Print(xl.InspectChart(ch))` and verify layout visually via `office_inspect_visual(visual_id="range:...")` or `chart:1`.
            """),

        new(
            "excel-cost-boq-estimation",
            SkillScope.Excel,
            SkillTier.Optional,
            false,
            "Bảng Dự toán / Khối lượng / Báo giá (BOQ)",
            "Cấu trúc nhóm hạng mục chuẩn, dùng SUBTOTAL(9,...) chống cộng đúp, VAT, kiểm tra làm tròn ROUND và đối chiếu thành tiền.",
            """
            ---
            name: excel-cost-boq-estimation
            description: >-
              Standards for engineering BOQs, cost estimates, and commercial quotations in Excel: item hierarchy,
              SUBTOTAL(9,...) to avoid double counting, ROUND checks, and clean print setup.
            ---

            # Cost Estimate / BOQ / Quotation Playbook

            - **Standard Columns**: `STT | Mã hiệu (nếu có) | Hạng mục công việc | ĐVT | Khối lượng | Đơn giá | Thành tiền | Ghi chú`.
            - **Anti-Double-Counting Rule**: Use `=SUBTOTAL(9, G10:G25)` on category header/subtotal rows so a sheet-level `=SUBTOTAL(9, G10:G100)` Grand Total automatically excludes category subtotals cleanly without double counting!
            - **Line-Item Precision**: Use `=ROUND(Qty*UnitPrice, 0)` (for VND) or `2` decimals where currency requires, ensuring sum of rounded line items equals invoice totals (`VAT = ROUND(PreTax * VatRate, 0)`, `GrandTotal = PreTax + VAT`).
            - **Audit Check**: Verify zero `#REF!`/`#VALUE!`, confirm no hardcoded totals with `xl.FindHardcodedInFormulaColumns`, and set repeating print headers (`$1:$N`) via `xl.SetupPrintPage`.
            """),

        new(
            "excel-reconciliation-audit",
            SkillScope.Excel,
            SkillTier.Optional,
            false,
            "Đối chiếu sổ sách & Kiểm toán đa bảng",
            "Phát hiện ô nhập cứng, dùng xl.ReconcileTables và xl.QuerySql JOIN nhiều sheet để xuất tab Doi_Chieu rõ dòng sai lệch.",
            """
            ---
            name: excel-reconciliation-audit
            description: >-
              Multi-sheet accounting and operational reconciliation audit using xl.InspectSchema, xl.ReconcileTables,
              xl.FindHardcodedInFormulaColumns, and multi-table SQLite JOINs to output categorized discrepancy tabs.
            ---

            # Multi-Table Reconciliation & Audit Playbook

            1. **Inspect Both Sources First**: Call `xl.InspectSchema(sheetA)` and `xl.InspectSchema(sheetB)` via `office_query` to verify exact normalized column headers, key uniqueness, and `_excel_row`.
            2. **Automated Comparison**:
               - Prefer `Print(xl.ReconcileTables(rangeA, rangeB, "key_col", compareCols, 0.01));` OR multi-sheet SQL `xl.QuerySql(..., "a", rangeA, "b", rangeB)` for custom join logic (trimming keys, aggregating duplicates by key first!).
            3. **Generate Clean `Doi_Chieu` Output Tab** (via `xl.GetOrCreateSheet("Doi_Chieu", true)` + `xl.WriteValues`):
               - Include Key, Value A, Value B, Difference (`=B-A` formula), `_row_A`, `_row_B`, and Status (`Khớp`, `Lệch số liệu`, `Chỉ có ở A`, `Chỉ có ở B`).
               - Highlight discrepancies clearly and keep summary KPI counts (`=COUNTIF(...)`) at the top.
            4. **Formula Integrity Audit**: Run `xl.FindFormulaErrors` and `xl.FindHardcodedInFormulaColumns` across checked sheets and report exact cell addresses for every anomaly.
            """),
    ];
}
