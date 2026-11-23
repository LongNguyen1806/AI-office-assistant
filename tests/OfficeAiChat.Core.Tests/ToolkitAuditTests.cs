using OfficeAiChat.Adapters.Scripting;
using Xunit;

namespace OfficeAiChat.Core.Tests;

/// <summary>Regressions from the toolkit audit that do not need a running Office (the rest are real-Office scenarios).</summary>
public sealed class ToolkitAuditTests
{
    [Theory]
    [InlineData("SELECT replace(Ma, 'U', 'X') AS m FROM data", true)]
    [InlineData("SELECT REPLACE (Ma, 'U', 'X') FROM data", true)]
    [InlineData("SELECT Ma FROM data; REPLACE INTO data VALUES (1)", false)]
    [InlineData("WITH x AS (SELECT 1) REPLACE INTO data SELECT * FROM x", false)]
    [InlineData("WITH x AS (SELECT 1) DELETE FROM data", false)]
    [InlineData("SELECT * FROM data WHERE note = 'delete me'", true)]
    public void Sql_guard_allows_the_replace_function_but_not_write_statements(string sql, bool allowed) =>
        Assert.Equal(allowed, ExcelScriptToolkit.IsReadOnlySelectSql(sql, out _));

    [Fact]
    public void String_arrays_are_copied_into_variant_arrays_for_excel()
    {
        string[,] typed = { { "=1+1", "12.5" } };
        var converted = ExcelScriptToolkit.ToVariantArray(typed);
        Assert.Equal(typeof(object[,]), converted.GetType());
        Assert.Equal("=1+1", converted[0, 0]);
        Assert.Equal("12.5", converted[0, 1]);

        object?[,] already = { { 1.0 } };
        Assert.Same(already, ExcelScriptToolkit.ToVariantArray(already));
    }
}
