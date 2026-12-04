using OfficeAiChat.Core.Skills;

namespace OfficeAiChat.Core.Hosts;

/// <summary>PowerPoint's bundled Agent Skills; <see cref="BundledOfficeSkills.All"/> puts them in order.</summary>
internal static class PowerPointSkills
{
    /// <summary>Core skills, on by default.</summary>
    public static IReadOnlyList<BundledSkillDefinition> Core { get; } =
    [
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
    ];

    /// <summary>Optional skills, off by default (0 tokens until the user turns one on).</summary>
    public static IReadOnlyList<BundledSkillDefinition> Optional { get; } =
    [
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
}
