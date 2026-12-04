using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Hosts;

/// <summary>Word's bundled Agent Skills; <see cref="BundledOfficeSkills.All"/> puts them in order.</summary>
internal static class WordSkills
{
    /// <summary>Core skills, on by default.</summary>
    public static IReadOnlyList<BundledSkillDefinition> Core { get; } =
    [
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
    ];

    /// <summary>Optional skills, off by default (0 tokens until the user turns one on).</summary>
    public static IReadOnlyList<BundledSkillDefinition> Optional { get; } =
    [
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
    ];
}
