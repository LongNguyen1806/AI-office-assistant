using OfficeAiChat.Core.Abstractions;

namespace OfficeAiChat.Core.Skills;

/// <summary>
/// Curated Agent Skills shipped inside Office AI:
/// - 7 Core skills (ON by default, strictly format-neutral & COM-safe)
/// - 13 Optional domain/workflow skills (OFF by default = 0 tokens until user turns one on)
/// Display titles/summaries are Vietnamese for the UI; SKILL.md bodies are crisp English to minimize
/// token overhead while user-facing chat replies follow the Vietnamese rules in GEMINI.md.
/// </summary>
public static class BundledOfficeSkills
{
    public static IReadOnlyList<BundledSkillDefinition> All { get; } =
    [
        // ============================================================
        // 7 CORE SKILLS (Enabled by default, strictly format-neutral)
        // ============================================================
        new(
            "word-advanced",
            SkillScope.Word,
            SkillTier.Core,
            true,
            "Kỹ thuật Word COM & bộ lệnh wd",
            "API bộ lệnh wd tốc độ cao, tránh bẫy COM và đọc/sửa bảng có ô gộp an toàn.",
            """
            ---
            name: word-advanced
            description: >-
              Use before writing office_query or office_run_script C# code for Word that inspects styles or tables,
              reads merged-cell tables, sets margins, applies Headings, builds or styles tables, runs bulk find/replace,
              sets headers/footers/page numbers, manages breaks/TOC/Comments/Track Changes, or exports PDF via `wd` and Word COM.
            ---

            # Word COM & `wd` Toolkit Playbook

            Variables in `office_query` (read-only) and `office_run_script`: `app`, `doc`, `selection`, `targetRange`, `wd`, `Print(x)`, `Highlight(range)`.

            ## L1 -> L2 -> L3 Execution Strategy
            1. **L1 Inspect (read-only `office_query`)**: `Print(wd.InspectStyles());`, `Print(wd.InspectTables());`, `var data = wd.ReadTable(doc.Tables[1]);`.
            2. **L2 High-level `wd` helpers** (prefer over raw COM):
               - Margins: `wd.SetPageMarginsCm(2.0, 2.0, 3.0, 1.5);`
               - Formatting: `wd.FormatRange(targetRange, null, null, null, null, null, null, 0, 1.15f, 0f, 6f);`
               - Headings (locale-safe): `wd.ApplyHeading(range, 1);` (levels 1..9).
               - Tables: `wd.CreateStyledTable(range, headers, rows);` or `wd.StyleTable(doc.Tables[1]);`.
               - Content (reports, letters, new sections): `wd.InsertMarkdown(md, ...)` — see 1-shot document building below.
               - Find/Replace & Chrome: `wd.ReplaceAll("old", "new");`, `wd.SetHeaderFooter("Header", null, addPageNumbers: true);`, `wd.InsertToc(range, 1, 3, true);`.
            3. **L3 Raw Word COM recipes & Traps**:
               - **1-based collections**: `doc.Paragraphs[1]`, `doc.Tables[1]`, `doc.Sections[1]`.
               - **No named arguments** in C# dynamic COM: pass positional args and `Type.Missing` if needed, integers instead of `Wd*` enums.
               - **Merged cells trap**: `table.Rows[r].Cells` throws COM 5991 when rows have horizontally/vertically merged cells! Always use `wd.ReadTable(tbl)` or `tbl.Cell(r, c)` inside try/catch, OR `foreach (dynamic cell in tbl.Range.Cells)`.
               - **KeepWithNext**: `p.Format.KeepWithNext = -1;` (heading stays with following paragraph); `p.Format.KeepTogether = -1;`.
               - **Breaks**: `rng.InsertBreak(7)` (`7` = page break, `2` = section break next page).
               - **Different first page**: `doc.PageSetup.DifferentFirstPageHeaderFooter = -1;`.
               - **Update TOC/Fields**: `if (doc.TablesOfContents.Count > 0) doc.TablesOfContents[1].Update(); doc.Fields.Update();`.
               - **Comments / Revisions**: `doc.Comments.Add(rng, "note");` | `doc.TrackRevisions = true;`.
               - **Export PDF** (only when user explicitly requests): `doc.ExportAsFixedFormat(outPdfPath, 17);` (`17` = wdExportFormatPDF).
               - **1-shot document building**: write the content as Markdown and call `Print(wd.InsertMarkdown(md));` (append) / `wd.InsertMarkdown(md, after: someRange)` (insert after that paragraph) / `wd.InsertMarkdown(md, replaceDocument: true)` (rebuild the whole document). It creates real Heading styles, bullet/numbered lists, styled tables and **bold**/*italic* runs; optional theme: `fontName`, `fontSize`, `textColorHex`, `headingColorHex`, `lineSpacingMultiple`, `spaceAfterPt`, `justify`. Do not hand-write AddPara/AddHeading helpers. Always place a heading or paragraph between two tables so Word does not merge adjacent tables.
               - **Style reading trap**: NEVER call `p.get_Style()` (throws `RuntimeBinderException` on dynamic COM). Use `wd.InspectStyles()` or `p.Style.NameLocal`.
               - **Table widths**: `wd.CreateStyledTable(..., colWidthsPercent)` takes percentages (sum ≤ 100; larger sums are scaled down).
               - **Code blocks**: `wd.InsertMarkdown` turns fenced ``` blocks into Consolas paragraphs on a grey background (one paragraph per line) — do not post-process them.
               - **Minimize round-trips**: Do all document creation/edits in ONE `office_run_script` call and call `Print(wd.InspectTables());` (plus section/paragraph counts) at the end of that same script instead of issuing multiple follow-up `office_query` calls.
            """),

        new(
            "word-document-craft",
            SkillScope.Word,
            SkillTier.Core,
            true,
            "Chuẩn soạn thảo Word (Trung lập)",
            "Giữ nguyên phong cách/font gốc của tài liệu; đảm bảo cấu trúc Heading, khoảng cách, bảng biểu và tự kiểm chứng.",
            """
            ---
            name: word-document-craft
            description: >-
              Core quality standards when creating or editing any Word document (free-form docs, proposals, notes, reports).
              Enforces format neutrality, real styles/Headings, clean spacing, unbroken tables, and visual/structural verification.
            ---

            # Format-Neutral Word Document Craft

            **Never rewrite `.docx` on disk with Python/XML while open in Word.** Always edit through `office_edit_text` or `office_run_script`.

            ## 1. Respect Existing Document Style (Format-Neutral)
            - When editing an existing document, **preserve its current font family, sizes, color palette, margins, and language conventions** unless the user explicitly asks to restyle or applies an active template rule.
            - Check `wd.InspectStyles()` first so inserted text/headings inherit the document's look rather than imposing an unrequested template font or margin scheme.

            ## 2. Structural Integrity
            - Use real Heading styles (`wd.ApplyHeading(range, level)`) for titles/sections so Navigation Pane and automatic TOC work — never fake headings with bold + manual font size alone.
            - **Zero blank-paragraph spacing**: never insert repeated empty Enter lines to push content down. Use `SpaceBefore`, `SpaceAfter`, or an explicit page/section break (`InsertBreak`).
            - Prevent orphan headings by keeping `KeepWithNext = -1` on headings.

            ## 3. Clean, Readable Tables
            - Always keep header row repeating across pages (`RepeatHeader = true` / `row.HeadingFormat = -1`) and stop body rows splitting mid-page (`row.AllowBreakAcrossPages = 0`).
            - Align consistently: numbers right-aligned, short status/codes centered, descriptive text left-aligned, explicit cell padding.
            - Use `wd.ReadTable` / `wd.StyleTable` on complex tables so merged cells do not break formatting.

            ## 4. Verification
            - Verify structure inside the same `office_run_script` via `Print(wd.InspectTables());` or summary counts instead of adding extra `office_query` round-trips.
            - Only call `office_inspect_visual` when the user asks about visual/image issues or when positioning complex shapes, charts, or multi-column page layouts — skip full-page screenshots for standard text/table reports.
            """),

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

        new(
            "powerpoint-advanced",
            SkillScope.PowerPoint,
            SkillTier.Core,
            true,
            "Kỹ thuật PowerPoint COM & bộ lệnh ppt",
            "API bộ lệnh ppt kiểm tra tràn mép/đè chữ, tạo shape/bảng, căn chỉnh lưới và đồng bộ font toàn deck.",
            """
            ---
            name: powerpoint-advanced
            description: >-
              Use before writing office_query or office_run_script C# code for PowerPoint that checks slide overlaps/bounds,
              adds/duplicates slides, sets backgrounds, creates styled text boxes/shapes/tables, aligns/distributes shapes,
              restyles deck fonts, or sets Speaker Notes via `ppt`.
            ---

            # PowerPoint COM & `ppt` Toolkit Playbook

            Variables: `app`, `doc` (Presentation), `selection`, `targetRange`, `ppt`, `Print(x)`, `Highlight(range)`.

            ## L1 -> L2 -> L3 Workflow
            1. **L1 Inspect (read-only `office_query`)**:
               - `Print(ppt.InspectDeckOutline());`
               - `Print(ppt.InspectSlideLayout(doc.Slides[1]));` -> reports exact bounds and flags `OUT_OF_BOUNDS` or `OVERLAP`.
            2. **L2 High-level `ppt` helpers**:
               - Slides & Background: `var s = ppt.AddSlide(null, 12, "Title");`, `var s2 = ppt.DuplicateSlide(1);`, `ppt.SetSlideBackground(s, "#0F172A");`.
               - Elements: `ppt.AddTextBox(s, 48, 40, 860, 60, "Text", "Segoe UI", 28f, true, "#FFFFFF", 1);`, `ppt.AddStyledShape(s, 5, 60, 140, 260, 120, "#22C55E", "none", null, "Card", "Segoe UI", 16f, true, "#FFFFFF");`, `ppt.AddStyledTable(s, 60, 150, 840, 280, headers, rows);`.
               - Precision layout & consistency: `ppt.AlignShapes(s, new[]{"A","B"}, "top");`, `ppt.DistributeShapes(s, new[]{"A","B","C"}, true, 24);`, `ppt.RestyleDeckFonts("Segoe UI", 14f);`, `ppt.SetNotes(s, "Speaker notes");`.
            3. **L3 COM Traps**:
               - Booleans like `Bold` / `Visible` / `HasTable` / `HasTextFrame` are MsoTriState ints `-1` (True), `0` (False), `-2` (mixed), not C# `bool`: test with `ComBool(shape.HasTable)`, never `if (shape.HasTable)`.
               - `slide.Shapes.AddTable` / `ppt.AddStyledTable` allow at most 75 rows and 75 columns: split long data over several slides.
               - `doc.Slides[1]` and `slide.Shapes[i]` are 1-based; convert hex colors via `ppt.HexColor("#RRGGBB")`.
               - Never inspect only text: visual collisions only show up in `ppt.InspectSlideLayout` and `office_inspect_visual`.
            """),

        new(
            "powerpoint-deck-craft",
            SkillScope.PowerPoint,
            SkillTier.Core,
            true,
            "Chuẩn thiết kế Slide (Trung lập)",
            "Giữ nguyên Theme/Master gốc khi chỉnh sửa; bố cục thoáng mắt, chữ đủ đọc >=14pt và kiểm tra không đè/tràn mép.",
            """
            ---
            name: powerpoint-deck-craft
            description: >-
              Core visual and structural standards for PowerPoint presentations. Preserves existing Theme/Master when editing,
              maintains scannable hierarchy, avoids walls of text, and enforces overlap/bounds checks.
            ---

            # Format-Neutral PowerPoint Deck Craft

            ## 1. Respect Active Deck Theme (When Editing)
            - Preserve the presentation's existing Slide Master, color theme, and typography unless asked to retheme.
            - Check `ppt.InspectDeckOutline()` and `doc.PageSetup.SlideWidth` / `SlideHeight` before placing new shapes so coordinates fit the slide size (e.g. 960x540pt vs 720x540pt).

            ## 2. Readability & Visual Hierarchy
            - Avoid walls of text: synthesize slides into concise scannable points (<= 4-6 lines per card/block, generous margins >= 36pt). Move detailed prose to Speaker Notes via `ppt.SetNotes`.
            - Maintain readable sizes: body text >= 14pt (never < 12pt except subtle footers), clear contrast between section titles, headers, and captions.
            - Keep multi-card grids aligned cleanly using `ppt.AlignShapes` and `ppt.DistributeShapes`.

            ## 3. Mandatory Layout & Visual Check
            - After adding or repositioning shapes/tables on a slide, run `ppt.InspectSlideLayout(slide)` to confirm zero `OVERLAP` and zero `OUT_OF_BOUNDS`, and verify key edited slides with `office_inspect_visual(visual_id="slide:N")`.
            """),

        new(
            "office-tool-authoring",
            SkillScope.Shared,
            SkillTier.Core,
            true,
            "Chuẩn viết & lưu công cụ tái sử dụng (C# và Python)",
            "Dùng lại/sửa nhỏ công cụ có sẵn, tham số hóa (ArgString/ARGS), Python → file → C# cho số liệu, kiểm chứng trước khi lưu.",
            """
            ---
            name: office-tool-authoring
            description: >-
              Use before writing a workflow the Tool Library may already have, and before office_save_reusable_tool:
              reuse or adapt saved tools, parameterize C#/Python, pass data through files, verify before saving.
            ---

            # Reusable Office Tools

            Save only workflows future files will need again: never one-off edits, never code holding copied data.

            1. **Reuse first.** A library tool that almost fits: `office_get_saved_tool` → change only what differs → run → save. Same `tool_id` = new version (old one kept); another situation = new `tool_id` + `based_on`.
            2. **Parameterize.** C#: `ArgString/ArgNumber/ArgInt/ArgBool/ArgStringArray(key, default)` or `args["key"]`; Python: `ARGS.get("key", default)`. No hardcoded sheet, column, date or file names. Give `parameters_schema` and `sample_args`.
            3. **Data from files.** Python extracts with code (never retypes values, in Python or C#) → writes CSV/JSON to OUTPUT_DIR → C# `ReadSandboxTable(file, key)` → `xl.WriteValues`, all in one script. Save both tools, linked with `related_tools`.
            4. **Resilience.** Empty tables, merged/blank cells, missing args, `targetRange == null`; prefer `wd`/`xl`/`ppt` helpers; `Print` a short summary of what changed.
            5. **Verify.** Save exactly the code that just ran successfully, with its `execution_id` as `source_execution_id`.
            """),

        // ============================================================
        // 13 OPTIONAL SKILLS (OFF by default = 0 tokens until toggled ON)
        // ============================================================

        // --- Word Optional (5) ---
        new(
            "word-vn-admin-nd30",
            SkillScope.Word,
            SkillTier.Optional,
            false,
            "Văn bản hành chính VN (NĐ30/2020)",
            "Thể thức Nghị định 30/2020/NĐ-CP: font Times New Roman, lề chuẩn, Quốc hiệu tiêu ngữ, số ký hiệu, chữ ký và nơi nhận.",
            """
            ---
            name: word-vn-admin-nd30
            description: >-
              Apply ONLY when drafting or formatting official Vietnamese administrative documents under Decree 30/2020/ND-CP
              (Quoc hieu, tieu ngu, Times New Roman, official margins, header block, signature & recipients).
            ---

            # Vietnamese Administrative Standard (Decree 30/2020/ND-CP)

            Activate only for Vietnamese administrative documents (`Công văn`, `Quyết định`, `Tờ trình`, `Thông báo`, `Biên bản hành chính`).

            ## Page Setup & Typography
            - Paper: A4 portrait (`210 x 297 mm`). Margins via `wd.SetPageMarginsCm(2.0, 2.0, 3.0, 1.5);` (Top 2-2.5cm, Bottom 2-2.5cm, Left 3-3.5cm, Right 1.5-2cm).
            - Font: `Times New Roman`, body text size `13pt` or `14pt` (consistent across the document), black `#000000`.
            - Body paragraphs: Justified (`alignment: 3`), line spacing `1.15` to `1.3` (`lineSpacingMultiple: 1.2f`), `spaceBeforePt: 0f`, `spaceAfterPt: 6f`, `firstLineIndentCm: 1.0f` or `1.27f`.

            ## Standard Header Block (Borderless 2-Column Table)
            - Left column (centered): Issuing parent authority (uppercase, regular 12-13pt), Issuing organization (uppercase, **bold** 12-13pt + short horizontal rule below), Document No./Symbol (`Số: .../CV-...` centered 13pt).
            - Right column (centered): `"CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"` (uppercase **bold** 12-13pt), `"Độc lập - Tự do - Hạnh phúc"` (title case **bold** 13-14pt + horizontal rule matching text width), Place & Date in *italic* 13-14pt (`..., ngày ... tháng ... năm ...`).

            ## Title, Footer & Signature Block
            - Document name (`QUYẾT ĐỊNH`, `TỜ TRÌNH`, `THÔNG BÁO`...): uppercase **bold** centered 13-14pt; subject abstract centered **bold** 13-14pt below (or `Về việc ...` left-aligned under `Số:` for `Công văn`).
            - Footer page numbers: top-center (or bottom per template), suppressed on page 1 if desired (`DifferentFirstPage`), `Times New Roman` 13-14pt.
            - Closing signature block (2-column borderless table): Left `Nơi nhận:` (`italic bold` 12pt, recipients `11pt`); Right Authority title (`uppercase bold` 13-14pt), space for signature, Full Name (`bold` 13-14pt).
            """),

        new(
            "word-contract-legal-review",
            SkillScope.Word,
            SkillTier.Optional,
            false,
            "Soạn thảo & Rà soát Hợp đồng / Pháp lý",
            "Cấu trúc Điều/Khoản/Điểm chặt chẽ, kiểm tra nhất quán thuật ngữ và góp ý bằng Comment/Track Changes.",
            """
            ---
            name: word-contract-legal-review
            description: >-
              Specialized playbook for drafting, auditing, or redlining legal contracts and agreements in Word
              (Điều/Khoản structure, defined terms, clause completeness, Track Changes & Comments).
            ---

            # Contract & Legal Document Playbook

            ## Review Mode vs Redraft Mode
            - When **reviewing/auditing an existing contract**, NEVER silently overwrite legal clauses unless explicitly told to produce a clean final text.
            - Enable Track Changes (`doc.TrackRevisions = true;`) when proposing wording edits, and use Word Comments (`doc.Comments.Add(range, "...")`) to flag ambiguities, missing protections, or conflicting obligations.

            ## Legal Structure & Numbering Consistency
            - Enforce clean hierarchy: `ĐIỀU N.` / `Article N.` -> `N.1.`, `N.2.` -> `a)`, `b)`. Never mix numbering schemes across sections.
            - Keep defined terms (`Bên A`, `Bên B`, `Giá trị Hợp đồng`, etc.) capitalized consistently throughout; check with `office_query` before finalizing edits.

            ## Completeness Audit Checklist
            1. Legal capacity & party details (tax ID, address, authorized signatory, power of attorney reference if applicable).
            2. Scope of work / deliverables & acceptance criteria.
            3. Contract value, VAT/tax inclusion, payment schedule, late-payment terms, advance guarantee.
            4. Delivery milestones, liquidated damages / penalty caps, termination triggers & cure periods.
            5. Force majeure, confidentiality/IP ownership, governing law, dispute resolution & effective date.
            """),

        new(
            "word-technical-proposal-report",
            SkillScope.Word,
            SkillTier.Optional,
            false,
            "Báo cáo kỹ thuật / Đề xuất / Thuyết minh",
            "Bố cục chuẩn Tóm tắt -> Hiện trạng -> Giải pháp -> Tiến độ/Kinh phí, Heading phân cấp, Caption Hình/Bảng và TOC tự động.",
            """
            ---
            name: word-technical-proposal-report
            description: >-
              Structured workflow for multi-section technical reports, engineering proposals, and project explanations in Word
              with cover separation, multilevel Headings, numbered captions, comparison matrices, and auto-updating TOC.
            ---

            # Technical Proposal & Engineering Report Standard

            ## Recommended Flow
            1. **Executive Summary / Tóm tắt điều hành** (problem, scope, proposed option, cost/timeline headline).
            2. **Background & Requirements** (assumptions, constraints, inputs).
            3. **Technical Approach / Solution Architecture** (methodology, alternatives comparison table, diagrams).
            4. **Implementation Plan, Deliverables & Budget** (milestone table, responsibility matrix, resource/cost summary).
            5. **Risks, Mitigations & Conclusion**.

            ## Word Implementation Rules
            - Configure cover page cleanly (`doc.PageSetup.DifferentFirstPageHeaderFooter = -1;`) with section/page break before body (`InsertBreak`).
            - Strictly apply `wd.ApplyHeading(range, 1|2|3)` to all section headers; keep `KeepWithNext = -1` on headings and captions.
            - Style every comparison and budget table uniformly via `wd.StyleTable(...)` with `RepeatHeader = true`, right-aligned numerical/cost columns, and `AllowBreakAcrossPages = 0`.
            - Insert/update Table of Contents (`wd.InsertToc` or `doc.TablesOfContents[1].Update()`) and verify all page/table rendering with `office_inspect_visual`.
            """),

        new(
            "word-academic-thesis-format",
            SkillScope.Word,
            SkillTier.Optional,
            false,
            "Luận văn / Nghiên cứu / Tài liệu đào tạo",
            "Ngắt Section đánh số trang La Mã & Ả Rập, Footnote/Endnote, trích dẫn tài liệu tham khảo và đánh nhãn Hình/Bảng.",
            """
            ---
            name: word-academic-thesis-format
            description: >-
              Formatting and structuring guide for academic theses, research papers, and training manuals in Word:
              Section Breaks, Roman vs Arabic page numbering, captions, footnotes/endnotes, and citation consistency.
            ---

            # Academic & Research Formatting Playbook

            - **Front-matter vs Body Pagination**: Insert a Next Page Section Break (`InsertBreak(2)`) between abstract/TOC/lists and Chapter 1. Unlink footer (`section2.Footers[1].LinkToPrevious = false;`) so front matter uses lowercase Roman (`i, ii, iii`) while main chapters restart at Arabic `1, 2, 3`.
            - **Numbered Captions**: Label every figure (`Hình X.Y: ...` below graphic, centered) and table (`Bảng X.Y: ...` above table) cleanly so `Table of Figures` / `Table of Tables` and cross-references stay accurate.
            - **Citations & Footnotes**: Check consistency of citation format (APA, IEEE, or Harvard as specified by user) between in-text markers and the References list; use native `doc.Footnotes.Add(...)` rather than manual superscript paragraphs.
            """),

        new(
            "word-meeting-minutes-sop",
            SkillScope.Word,
            SkillTier.Optional,
            false,
            "Biên bản họp & Quy trình SOP",
            "Chuẩn hóa bảng Action Items (Đầu việc / Phụ trách / Hạn chót / Trạng thái) và cấu trúc SOP kèm RACI.",
            """
            ---
            name: word-meeting-minutes-sop
            description: >-
              Templates and rules for structured Meeting Minutes (decisions + Action Items table)
              and Standard Operating Procedures / SOPs (scope, roles/RACI, numbered steps, forms).
            ---

            # Meeting Minutes & SOP Playbook

            ## For Meeting Minutes
            - Header block: Title, Date/Time, Location/Link, Chair, Note-taker, Attendees/Absentees.
            - Separate **Key Discussions**, **Formal Decisions** (bulleted, bold decision owner/effective date), and a mandatory **Action Items Table** (`STT | Công việc | Người phụ trách | Hạn hoàn thành | Trạng thái`) created via `wd.CreateStyledTable`.

            ## For SOP / Process Documents
            - Metadata header table: Document Code, Version, Effective Date, Owner, Approver.
            - Standard sections: 1. Mục đích, 2. Phạm vi áp dụng, 3. Thuật ngữ & Vai trò (RACI table where helpful), 4. Nội dung quy trình (numbered sequential steps with explicit Input -> Action -> Output/Decision branches), 5. Biểu mẫu & Hồ sơ lưu.
            """),

        // --- Excel Optional (5) ---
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

        // --- PowerPoint Optional (3) ---
        new(
            "ppt-executive-pitch-deck",
            SkillScope.PowerPoint,
            SkillTier.Optional,
            false,
            "Slide Lãnh đạo / Pitch / Bán hàng",
            "Tiêu đề kết luận (Action Title), 1 thông điệp/slide, tối đa 3-5 ý gọn hoặc thẻ KPI và slide khuyến nghị hành động.",
            """
            ---
            name: ppt-executive-pitch-deck
            description: >-
              Executive storytelling & pitch deck structure: Pyramid Principle Action Titles, 1 key takeaway per slide,
              KPI cards, minimal bullet density, and crisp next-steps close.
            ---

            # Executive & Pitch Deck Storytelling Playbook

            - **Action Titles**: Every slide title must state the **conclusion / insight** ("Chi phí Q3 tăng 18% do nguyên vật liệu"), NEVER a generic label ("Biểu đồ chi phí").
            - **One Core Message Per Slide**: Max 3-5 concise scannable points (<= 10-12 words/bullet) or 3 KPI cards with big bold metrics + brief context labels.
            - **Narrative Flow**: Situation/Context -> Core Insight/Evidence -> Proposed Option -> Impact/ROI -> Concrete Decisions / Next Steps Needed.
            - Keep detailed backup numbers and scripts in Speaker Notes (`ppt.SetNotes`) and validate layout cleanliness via `ppt.InspectSlideLayout`.
            """),

        new(
            "ppt-technical-architecture-deck",
            SkillScope.PowerPoint,
            SkillTier.Optional,
            false,
            "Slide Kiến trúc kỹ thuật & Tiến độ dự án",
            "Sơ đồ khối thẳng hàng (AlignShapes/DistributeShapes), ma trận so sánh phương án, bảng rủi ro và timeline rõ mốc.",
            """
            ---
            name: ppt-technical-architecture-deck
            description: >-
              Design crisp technical architecture, comparison matrix, risk register, and milestone timeline slides
              using precision `ppt` grid alignment and Speaker Notes offloading.
            ---

            # Technical Architecture & Roadmap Slide Playbook

            - **Architecture Block Diagrams**: Build modular boxes via `ppt.AddStyledShape`, enforce uniform heights/widths, and always align/space rows cleanly with `ppt.AlignShapes` and `ppt.DistributeShapes`. Avoid overflowing text inside small boxes.
            - **Option Tradeoff Matrices**: Use `ppt.AddStyledTable` (max 5-6 rows x 4-5 concise columns: Tiêu chí | Phương án A | Phương án B | Khuyến nghị), highlighting the recommended option column clearly.
            - **Roadmaps & Risks**: Use clean horizontal milestone cards (`Giai đoạn 1 -> 2 -> 3`) and a compact Risk table (`Rủi ro | Mức độ | Biện pháp`). Offload verbose specs to `ppt.SetNotes`.
            """),

        new(
            "ppt-visual-polish-cleanup",
            SkillScope.PowerPoint,
            SkillTier.Optional,
            false,
            "Rà soát & Chỉnh lỗi thẩm mỹ toàn Deck",
            "Quét toàn deck bắt tràn mép OUT_OF_BOUNDS, chữ đè OVERLAP, đồng bộ font RestyleDeckFonts và kiểm chứng bằng ảnh.",
            """
            ---
            name: ppt-visual-polish-cleanup
            description: >-
              Full-deck QA & cleanup workflow: scan every slide with ppt.InspectSlideLayout for OVERLAP and OUT_OF_BOUNDS,
              unify fonts/min sizes with ppt.RestyleDeckFonts, realign drifted cards, and confirm visually.
            ---

            # Full-Deck Visual Polish & Cleanup Playbook

            1. **Deck-Wide Diagnostic Scan (`office_query`)**:
               - Call `ppt.InspectDeckOutline()` and loop through `doc.Slides` calling `ppt.InspectSlideLayout(doc.Slides[i])` to collect every `OVERLAP`, `OUT_OF_BOUNDS`, inconsistent font, and tiny-text warning (< 12pt).
            2. **Systematic Fix (`office_run_script`)**:
               - Standardize typography safely via `ppt.RestyleDeckFonts(targetFont, minSizePt: 13f);`.
               - Reposition overflowing or colliding shapes back within `[36..SlideWidth-36, 36..SlideHeight-36]`, enable word wrap, and align rows/columns using `ppt.AlignShapes` / `ppt.DistributeShapes`.
            3. **Re-Scan & Visual Spot Check**:
               - Re-run `ppt.InspectSlideLayout` on modified slides to prove 0 layout warnings remain, and verify the worst-offending slides with `office_inspect_visual`.
            """)
    ];

    private static readonly Dictionary<string, BundledSkillDefinition> ById =
        All.ToDictionary(s => s.SkillId, StringComparer.OrdinalIgnoreCase);

    public static BundledSkillDefinition? TryGet(string? skillId) =>
        string.IsNullOrWhiteSpace(skillId) ? null : ById.GetValueOrDefault(skillId.Trim());

    public static string GetRequiredContent(string skillId) =>
        TryGet(skillId)?.MarkdownContent
        ?? throw new KeyNotFoundException($"Bundled skill '{skillId}' not found.");

    public static IReadOnlyList<BundledSkillDefinition> GetForApp(OfficeAppType appType) =>
        All.Where(s => SkillScope.IsApplicable(s.Scope, appType)).ToList();

    public static IReadOnlyDictionary<string, string> GetDefaultEnabledWorkspaceFiles(OfficeAppType appType)
    {
        var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var skill in All)
        {
            if (skill.DefaultEnabled && SkillScope.IsApplicable(skill.Scope, appType))
            {
                files[$".agents/skills/{skill.SkillId}/SKILL.md"] = skill.MarkdownContent;
            }
        }

        return files;
    }
}
