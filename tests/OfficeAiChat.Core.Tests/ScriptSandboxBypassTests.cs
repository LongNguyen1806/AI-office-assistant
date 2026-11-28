using OfficeAiChat.Adapters.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>
/// The semantic allowlist must refuse every route from a script to .NET internals (reflection, add-in classes,
/// .NET objects turned dynamic) while ordinary Office scripts keep compiling.
/// </summary>
public class ScriptSandboxBypassTests
{
    [Theory]
    [InlineData("var n = ((dynamic)typeof(string)).Name;", "typeof")]
    [InlineData("Func<int> f = () => 1; var m = f.Method;", "Method")]
    [InlineData("var e = new Exception(); var t = e.TargetSite;", "MethodBase")]
    [InlineData("try { throw new Exception(); } catch (Exception e) { dynamic d = e; }", "dynamic")]
    [InlineData("object o = new StringBuilder(); dynamic d = o;", "dynamic")]
    [InlineData("var l = new List<object> { new Exception() }; foreach (dynamic x in l) { }", "dynamic")]
    [InlineData("var l = new List<dynamic>(); l.Add(new StringBuilder());", "dynamic")]
    [InlineData("void F(dynamic d) { } F(new Exception());", "dynamic")]
    [InlineData("var s = new OfficeAiChat.Core.Sessions.SessionManager(null);", "SessionManager")]
    [InlineData("var x = OfficeAiChat.Adapters.Scripting.OfficeScriptRunner.ScriptTimeBudget;", "OfficeScriptRunner")]
    [InlineData("var x = OfficeAiChat.Core.Config.AppSettings.Load(null);", "AppSettings")]
    [InlineData("System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.InvariantCulture;", "CurrentCulture")]
    [InlineData("var q = new List<int>().AsQueryable();", "Queryable")]
    [InlineData("var p = new List<int>().AsParallel();", "Parallel")]
    [InlineData("var u = new Uri(\"http://x\");", "Uri")]
    [InlineData("var lazy = new Lazy<int>(() => 1);", "Lazy")]
    [InlineData("var n = Type.GetType(\"System.String\");", "Type")]
    [InlineData("var n = typeof(int).Name;", "typeof")]
    public void Escape_routes_are_refused(string code, string expectedInMessage)
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code);

        Assert.Null(script);
        Assert.NotNull(error);
        Assert.Contains(expectedInMessage, error, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Internal_linked_file_reader_is_not_reachable_from_scripts()
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(
            "var t = OfficeAiChat.Core.Scripting.LinkedFileAccess.ReadText(\"C:\\\\\", \"secret.txt\");");

        Assert.Null(script);
        Assert.NotNull(error);
    }

    [Theory]
    [InlineData("var data = new object[2, 2]; data[0, 0] = \"a\"; data[1, 1] = 2.5; targetRange.Value2 = data; Print(data.Length);")]
    [InlineData("int n = 0; foreach (dynamic p in doc.Paragraphs) { n++; } Print(n);")]
    [InlineData("dynamic cell = targetRange.Cells[1, 1]; cell.Value2 = \"x\"; cell.Font.Bold = -1;")]
    [InlineData("var nums = new List<double> { 1, 2, 3 }; Print(nums.Where(x => x > 1).Sum().ToString(System.Globalization.CultureInfo.InvariantCulture));")]
    [InlineData("dynamic d = 5; string s = \"x\"; dynamic ds = s; dynamic arr = new[] { 1.0, 2.0 }; Print(d + ds);")]
    [InlineData("var sb = new StringBuilder(); sb.Append(\"x\").AppendLine(); Print(sb.ToString());")]
    [InlineData("Print(System.Text.RegularExpressions.Regex.IsMatch(\"a1\", @\"\\d\"));")]
    [InlineData("try { throw new InvalidOperationException(\"x\"); } catch (Exception ex) { Print(ex.Message); }")]
    [InlineData("int Sq(int v) => v * v; Print(Sq(3));")]
    [InlineData("var name = ArgString(\"x\", \"a\"); var k = ArgInt(\"k\", 1); Print(name + k);")]
    [InlineData("Print(Math.Round(2.5, MidpointRounding.AwayFromZero)); Print(DateTime.Now.ToString(\"dd/MM/yyyy\"));")]
    [InlineData("var t = (1, \"a\"); Print(t.Item2); var dict = new Dictionary<string, int> { [\"a\"] = 1 }; Print(dict[\"a\"]);")]
    [InlineData("var groups = new[] { \"a\", \"b\", \"a\" }.GroupBy(x => x).Select(g => new { g.Key, N = g.Count() }).ToList(); Print(groups.Count);")]
    [InlineData("double.TryParse(\"1.5\", System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var v); Print(v);")]
    [InlineData("object o = targetRange.Value2; if (o is string str) Print(str); else Print(Convert.ToString(o));")]
    [InlineData("var rows = new List<object[]>(); rows.Add(new object[] { \"a\", 1 }); Print(rows.Count);")]
    [InlineData("dynamic lo = targetRange.ListObjects.Add(1, targetRange, Type.Missing, 1); var m = System.Type.Missing;")]
    public void Ordinary_office_scripts_still_compile(string code)
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile(code);

        Assert.True(script is not null, error);
    }

    [Fact]
    public void Read_only_query_gets_the_same_allowlist()
    {
        var (script, error) = OfficeScriptRunner.ValidateAndCompile("Func<int> f = () => 1; Print(f.Method);", readOnlyQuery: true);

        Assert.Null(script);
        Assert.Contains("Method", error);
    }
}
