using System.Dynamic;
using OfficeAiChat.Adapters.Scripting;
using OfficeAiChat.Core.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// AI scripts guess COM value types wrong ((int)font.Bold on Excel's bool, if (shape.HasTable) on PowerPoint's -1,
/// (string)cell.Value2 on a number). The runner turns those casts into tolerant conversions; a failure that remains
/// names the script line and gives a hint. An ExpandoObject stands in for the COM object: the C# binder applies the
/// same strict conversions to it as to a real COM value.
/// </summary>
[Collection(nameof(ActiveContentGateCollection))]
public sealed class ComValueCoercionTests
{
    private static OfficeScriptGlobals Globals(IDictionary<string, object?> target) => new()
    {
        app = new ExpandoObject(),
        doc = new ExpandoObject(),
        selection = new ExpandoObject(),
        targetRange = target,
        Highlight = _ => { }
    };

    private static object? Run(string code, IDictionary<string, object?> target, bool query = false)
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code, query);
        Assert.True(script is not null, error);
        return OfficeScriptRunner.ExecuteCompiled(script!, Globals(target), TimeSpan.FromSeconds(10));
    }

    private static IDictionary<string, object?> Com(params (string Name, object? Value)[] props)
    {
        IDictionary<string, object?> o = new ExpandoObject();
        foreach (var (name, value) in props) o[name] = value;
        return o;
    }

    [Fact]
    public void Cast_of_an_Excel_bool_to_int_gives_Office_true()
    {
        Assert.Equal(-1, Run("return (int)targetRange.Bold;", Com(("Bold", true))));
        Assert.Equal(0, Run("return (int)targetRange.Bold;", Com(("Bold", false))));
        Assert.Equal(0, Run("return (int)targetRange.Bold;", Com(("Bold", null))));
    }

    [Fact]
    public void Cast_of_a_Word_int_to_bool_and_condition_on_a_PowerPoint_tristate()
    {
        Assert.Equal(true, Run("return (bool)targetRange.Bold;", Com(("Bold", -1))));
        Assert.Equal(false, Run("return (bool)targetRange.Bold;", Com(("Bold", 9999999)))); // wdUndefined = mixed
        Assert.Equal(1, Run("if (targetRange.HasTable) return 1; return 0;", Com(("HasTable", -1))));
        Assert.Equal(0, Run("if (targetRange.HasTable) return 1; return 0;", Com(("HasTable", 0))));
        Assert.Equal("yes", Run("return targetRange.HasTable ? \"yes\" : \"no\";", Com(("HasTable", -1))));
    }

    [Fact]
    public void Logical_operators_on_tristate_values()
    {
        Assert.Equal(true, Run("return targetRange.HasTable && targetRange.Visible;", Com(("HasTable", -1), ("Visible", -1))));
        Assert.Equal(true, Run("return !targetRange.Visible;", Com(("Visible", 0))));
        Assert.Equal(true, Run("return targetRange.Visible || false;", Com(("Visible", -1))));
    }

    [Fact]
    public void Comparison_of_a_bool_with_a_number_compares_truthiness()
    {
        Assert.Equal(true, Run("return targetRange.Bold == -1;", Com(("Bold", true))));
        Assert.Equal(true, Run("return targetRange.Bold != 0;", Com(("Bold", true))));
        Assert.Equal(true, Run("return targetRange.Bold == true;", Com(("Bold", -1))));
        Assert.Equal(false, Run("return targetRange.Bold == -1;", Com(("Bold", false))));
        Assert.Equal(true, Run("return targetRange.Size == 12;", Com(("Size", 12.0))));
    }

    [Fact]
    public void Number_read_as_string_and_double_read_as_int()
    {
        Assert.Equal("3.5", Run("return (string)targetRange.Value2;", Com(("Value2", 3.5))));
        Assert.Null(Run("return (string)targetRange.Value2;", Com(("Value2", null))));
        Assert.Equal(7, Run("int n = targetRange.Count; return n;", Com(("Count", 7.0))));
        Assert.Equal("12", Run("string s = targetRange.Value2; return s;", Com(("Value2", 12.0))));
        Assert.Equal(42.5, Run("double d = targetRange.Value2; return d;", Com(("Value2", "42.5"))));
    }

    [Fact]
    public void Converted_values_keep_a_static_type_for_linq_and_math()
    {
        Assert.Equal(-6, Run("return new[] { 1, 2, 3 }.Select(i => (int)targetRange.Bold * i).Sum();", Com(("Bold", true))));
        Assert.Equal(5, Run("return Math.Max((int)targetRange.Count, 5);", Com(("Count", 2))));
    }

    [Fact]
    public void Casts_of_plain_values_are_untouched()
    {
        Assert.Equal(3, Run("double x = 3.7; return (int)x;", Com()));
        Assert.Equal("ok", Run("object o = \"ok\"; return (string)o;", Com()));
    }

    [Fact]
    public void Writing_COM_values_still_goes_through_unchanged()
    {
        var target = Com(("Bold", 0));
        Run("targetRange.Bold = -1; targetRange.Name = \"x\";", target);
        Assert.Equal(-1, target["Bold"]);
        Assert.Equal("x", target["Name"]);
    }

    [Fact]
    public void Run_time_error_names_the_script_line_and_its_code()
    {
        const string code = "var a = 1;\nvar b = 2;\nvar c = targetRange.Missing.Value;\nreturn c;";
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code);
        Assert.True(script is not null, error);

        var ex = Assert.ThrowsAny<Exception>(() => OfficeScriptRunner.ExecuteCompiled(script!, Globals(Com()), TimeSpan.FromSeconds(10)));
        var message = OfficeScriptRunner.DescribeFailure(ex, code);

        Assert.StartsWith("Dòng 3: `var c = targetRange.Missing.Value;` →", message);
        Assert.Contains("RuntimeBinderException", message);
    }

    [Fact]
    public void Error_inside_a_loop_still_reports_the_original_line()
    {
        // The guard rewriter adds __ai_guard.Tick() into loops: line numbers must not move.
        const string code = "int total = 0;\nfor (int i = 0; i < 3; i++)\n{\n    total += i;\n    if (i == 2) { var x = targetRange.Nope; }\n}\nreturn total;";
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code);
        Assert.True(script is not null, error);

        var ex = Assert.ThrowsAny<Exception>(() => OfficeScriptRunner.ExecuteCompiled(script!, Globals(Com()), TimeSpan.FromSeconds(10)));
        Assert.StartsWith("Dòng 5:", OfficeScriptRunner.DescribeFailure(ex, code));
    }

    [Fact]
    public void Unconvertible_cast_gets_the_ComInt_hint()
    {
        const string code = "return (DateTime)targetRange.Bold;";
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code);
        Assert.True(script is not null, error);

        var ex = Assert.ThrowsAny<Exception>(() => OfficeScriptRunner.ExecuteCompiled(script!, Globals(Com(("Bold", true))), TimeSpan.FromSeconds(10)));
        var message = OfficeScriptRunner.DescribeFailure(ex, code);
        Assert.Contains("Dòng 1:", message);
        Assert.Contains("Gợi ý:", message);
        Assert.Contains("ComInt", message);
    }

    [Fact]
    public void Out_of_range_COM_error_explains_the_percentage_width()
    {
        var message = OfficeScriptRunner.DescribeFailure(
            new System.Runtime.InteropServices.COMException("The number must be between 0 and 100."), "x");
        Assert.Contains("0–100", message);
        Assert.Contains("%", message);
    }

    [Fact]
    public void ComValue_conversions()
    {
        Assert.Equal(-1, ComValue.ToInt(true));
        Assert.Equal(0, ComValue.ToInt(DBNull.Value));
        Assert.Equal(3, ComValue.ToInt(3.9));
        Assert.Equal(12, ComValue.ToInt(" 12 "));
        Assert.True(ComValue.ToBool(-1));
        Assert.True(ComValue.ToBool(1));
        Assert.False(ComValue.ToBool(0));
        Assert.False(ComValue.ToBool(9999999));
        Assert.False(ComValue.ToBool(-2));
        Assert.True(ComValue.ToBool("True"));
        Assert.Equal("3", ComValue.ToStr(3.0));
        Assert.Equal(-1.0, ComValue.ToDouble(true));
        Assert.True(ComValue.AreEqual(true, -1));
        Assert.True(ComValue.AreEqual(true, 1));
        Assert.True(ComValue.AreEqual(false, 0));
        Assert.True(ComValue.AreEqual(12, 12.0));
        Assert.False(ComValue.AreEqual(null, 0));
        Assert.Throws<FormatException>(() => ComValue.ToInt("abc"));
    }

    [Fact]
    public void Script_can_call_the_helpers_directly()
    {
        Assert.Equal(-1, Run("return ComInt(targetRange.Bold);", Com(("Bold", true))));
        Assert.Equal(true, Run("return ComBool(targetRange.HasTable);", Com(("HasTable", -1))));
        Assert.Equal("4", Run("return ComStr(targetRange.Value2);", Com(("Value2", 4.0))));
        Assert.Equal(2.5, Run("return ComDouble(targetRange.Value2);", Com(("Value2", "2.5"))));
    }

    [Fact]
    public void Read_only_query_may_prepare_a_Word_Find_but_not_edit()
    {
        Assert.Null(OfficeScriptRunner.ValidateAndCompile(
            "targetRange.Find.ClearFormatting(); targetRange.Find.Text = \"a\"; targetRange.Find.Forward = true;", readOnlyQuery: true).ErrorMessage);
        Assert.Null(OfficeScriptRunner.ValidateAndCompile(
            "dynamic f = targetRange.Find; f.ClearFormatting(); f.Text = \"a\"; f.Highlight = 1;", readOnlyQuery: true).ErrorMessage);

        Assert.NotNull(OfficeScriptRunner.ValidateAndCompile("targetRange.Text = \"a\";", readOnlyQuery: true).ErrorMessage);
        Assert.NotNull(OfficeScriptRunner.ValidateAndCompile("targetRange.Find.Replacement.Text = \"b\";", readOnlyQuery: true).ErrorMessage);
        Assert.NotNull(OfficeScriptRunner.ValidateAndCompile(
            "dynamic f = targetRange.Find; f = targetRange; f.Text = \"a\";", readOnlyQuery: true).ErrorMessage);
        Assert.NotNull(OfficeScriptRunner.ValidateAndCompile("targetRange.ClearFormatting();", readOnlyQuery: true).ErrorMessage);
        Assert.Null(OfficeScriptRunner.ValidateAndCompile(
            "targetRange.Find.Text = \"a\"; Print(targetRange.Find.Execute());", readOnlyQuery: true).ErrorMessage);
        Assert.NotNull(OfficeScriptRunner.ValidateAndCompile(
            "targetRange.Find.Execute(\"a\", false, false, false, false, false, true, 1, false, \"b\", 2);", readOnlyQuery: true).ErrorMessage);
    }

    [Fact]
    public void Fenced_code_block_is_one_block_kept_verbatim()
    {
        var blocks = MarkdownBlockParser.Parse(
            "Trước\n\n```text\nOfficeAiChat.slnx\n├── src/\n│   └── *Core*/   # `ghi chú`\n\n    thụt lề\n```\n\nSau");

        Assert.Collection(blocks,
            b => Assert.Equal(MarkdownBlockKind.Paragraph, b.Kind),
            b =>
            {
                Assert.Equal(MarkdownBlockKind.CodeBlock, b.Kind);
                Assert.Equal("OfficeAiChat.slnx\n├── src/\n│   └── *Core*/   # `ghi chú`\n\n    thụt lề", b.Text);
                Assert.Empty(b.Spans);
            },
            b => { Assert.Equal(MarkdownBlockKind.Paragraph, b.Kind); Assert.Equal("Sau", b.Text); });
    }

    [Fact]
    public void Unclosed_fence_runs_to_the_end_and_tilde_fences_work()
    {
        var blocks = MarkdownBlockParser.Parse("~~~\na\n~~~\n```ps1\nb\nc");
        Assert.Collection(blocks,
            b => { Assert.Equal(MarkdownBlockKind.CodeBlock, b.Kind); Assert.Equal("a", b.Text); },
            b => { Assert.Equal(MarkdownBlockKind.CodeBlock, b.Kind); Assert.Equal("b\nc", b.Text); });
    }

    [Fact]
    public void Column_widths_are_normalised_to_percentages_Word_accepts()
    {
        Assert.Equal([25.0, 50.0, 25.0], WordScriptToolkit.NormalizeWidthsPercent(3, [30, 60, 30]));
        Assert.Equal([20.0, 40.0, 40.0], WordScriptToolkit.NormalizeWidthsPercent(3, [20]));
        Assert.Equal(100.0, WordScriptToolkit.NormalizeWidthsPercent(4, [120, 80, -5, double.NaN]).Sum(), 1);
        Assert.All(WordScriptToolkit.NormalizeWidthsPercent(2, [500, 500]), w => Assert.InRange(w, 1, 100));
    }

    [Fact]
    public void Safe_sheet_name_removes_forbidden_characters_and_caps_the_length()
    {
        var xl = new ExcelScriptToolkit(new ExpandoObject());
        Assert.Equal("Báo cáo_ Q1_2026", xl.SafeSheetName("Báo cáo: Q1/2026", unique: false));
        Assert.Equal(31, xl.SafeSheetName(new string('x', 40), unique: false).Length);
        Assert.Equal("History_", xl.SafeSheetName("History", unique: false));
        Assert.Equal("a_b_", xl.SafeSheetName("a[b]", unique: true)); // no workbook to compare with: still valid
    }
}
