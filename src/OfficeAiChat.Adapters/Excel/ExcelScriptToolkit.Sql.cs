using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAiChat.Adapters.Scripting;

public sealed partial class ExcelScriptToolkit
{
    private const int MaxQueryResultRows = 200;
    private const int MaxQueryScanRows = 10000;

    [GeneratedRegex(@"/\*[\s\S]*?\*/|--[^\r\n]*|'(?:''|[^'])*'", RegexOptions.Compiled)]
    private static partial Regex SqlCommentsAndLiteralsRegex();

    // REPLACE is refused only as a statement ("REPLACE INTO"); replace(x, a, b) is SQLite's string function.
    [GeneratedRegex(@"\b(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|REPLACE(?!\s*\()|TRUNCATE|ATTACH|DETACH|PRAGMA|VACUUM|REINDEX|LOAD_EXTENSION)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled)]
    private static partial Regex ForbiddenSqlKeywordsRegex();

    /// <summary>
    /// Loads the provided sheet/range into an in-memory read-only SQLite database as table 'data'
    /// and executes a read-only SELECT query.
    /// </summary>
    public string QuerySql(string sql, dynamic rangeOrSheet, int? headerRows = null)
    {
        var tables = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase)
        {
            ["data"] = (object)rangeOrSheet
        };
        return QuerySqlInternal(sql, tables, headerRows);
    }

    /// <summary>
    /// Loads named sheets/ranges (pairs: "table1", range1, "table2", range2, ...) into SQLite :memory:
    /// and executes a read-only SELECT/JOIN/GROUP BY query.
    /// </summary>
    public string QuerySql(string sql, params object[] namedTables)
    {
        if (namedTables is null || namedTables.Length == 0)
        {
            return QuerySql(sql, Workbook.ActiveSheet, null);
        }

        if (namedTables.Length == 1 && namedTables[0] is IDictionary<string, object> dict)
        {
            return QuerySqlInternal(sql, dict, null);
        }

        if (namedTables.Length == 1)
        {
            return QuerySql(sql, namedTables[0], null);
        }

        if (namedTables.Length % 2 != 0)
        {
            throw new ArgumentException("Danh sách bảng phải truyền theo cặp (tênBảng, sheetHoặcRange).");
        }

        var map = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < namedTables.Length; i += 2)
        {
            ScriptKeepAlive.Pulse();
            var name = Convert.ToString(namedTables[i]) ?? $"t{(i / 2) + 1}";
            map[name] = namedTables[i + 1];
        }

        return QuerySqlInternal(sql, map, null);
    }

    public static bool IsReadOnlySelectSql(string? sql, out string? error)
    {
        if (string.IsNullOrWhiteSpace(sql))
        {
            error = "Câu lệnh SQL không được để trống.";
            return false;
        }

        var stripped = SqlCommentsAndLiteralsRegex().Replace(sql, " ").Trim();
        if (stripped.EndsWith(';'))
        {
            stripped = stripped[..^1].TrimEnd();
        }

        if (stripped.Contains(';'))
        {
            error = "Chỉ cho phép 1 câu lệnh SELECT duy nhất (không cho phép nhiều câu lệnh ngăn cách bởi ';').";
            return false;
        }

        if (!Regex.IsMatch(stripped, @"^(SELECT|WITH)\b", RegexOptions.IgnoreCase))
        {
            error = "Chỉ cho phép truy vấn chỉ đọc (SELECT hoặc WITH ... SELECT).";
            return false;
        }

        var match = ForbiddenSqlKeywordsRegex().Match(stripped);
        if (match.Success)
        {
            error = $"Từ khóa SQL '{match.Value.ToUpperInvariant()}' bị cấm trong chế độ truy vấn chỉ đọc.";
            return false;
        }

        error = null;
        return true;
    }

    private string QuerySqlInternal(string sql, IDictionary<string, object> tableInputs, int? headerRows)
    {
        if (!IsReadOnlySelectSql(sql, out var validationError))
        {
            throw new InvalidOperationException(validationError);
        }

        var normalizedTables = new List<NormalizedExcelTable>();
        var usedTableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var kv in tableInputs)
        {
            ScriptKeepAlive.Pulse();
            var baseName = SanitizeIdentifier(kv.Key, $"table_{normalizedTables.Count + 1}");
            var uniqueName = baseName;
            var suffix = 2;
            while (!usedTableNames.Add(uniqueName))
            {
                uniqueName = $"{baseName}_{suffix++}";
            }

            normalizedTables.Add(ExtractNormalizedTable(uniqueName, kv.Value, headerRows));
        }

        if (NativeSqlite.Open(ToUtf8Null(":memory:"), out var db) != NativeSqlite.SqliteOk || db == IntPtr.Zero)
        {
            throw new InvalidOperationException("Không thể khởi tạo SQLite :memory: (winsqlite3.dll).");
        }

        try
        {
            foreach (var tbl in normalizedTables)
            {
                ScriptKeepAlive.Pulse();
                var colDefs = new List<string> { "\"_excel_row\" INTEGER" };
                foreach (var col in tbl.Columns)
                {
                    ScriptKeepAlive.Pulse();
                    colDefs.Add($"\"{col.SqlName}\" {col.SqlType}");
                }

                ExecNonQuery(db, $"CREATE TABLE \"{tbl.TableName}\" ({string.Join(", ", colDefs)});");

                if (tbl.Rows.Count == 0)
                {
                    continue;
                }

                ExecNonQuery(db, "BEGIN TRANSACTION;");
                var placeholders = string.Join(", ", Enumerable.Repeat("?", tbl.Columns.Count + 1));
                var insertSql = $"INSERT INTO \"{tbl.TableName}\" VALUES ({placeholders});";
                PrepareStatement(db, insertSql, out var insertStmt);
                try
                {
                    foreach (var row in tbl.Rows)
                    {
                        ScriptKeepAlive.Pulse();
                        NativeSqlite.Reset(insertStmt);
                        NativeSqlite.ClearBindings(insertStmt);
                        NativeSqlite.BindInt64(insertStmt, 1, row.ExcelRow);

                        for (var c = 0; c < tbl.Columns.Count; c++)
                        {
                            ScriptKeepAlive.Pulse();
                            var val = row.Values[c];
                            BindCellValue(insertStmt, c + 2, val, tbl.Columns[c].SqlType);
                        }

                        var stepRc = NativeSqlite.Step(insertStmt);
                        if (stepRc != NativeSqlite.SqliteDone)
                        {
                            throw new InvalidOperationException($"Lỗi nạp dữ liệu vào SQLite: {ReadError(db)}");
                        }
                    }
                }
                finally
                {
                    NativeSqlite.Finalize(insertStmt);
                }

                ExecNonQuery(db, "COMMIT;");
            }

            // Lock database to read-only before executing AI SQL.
            ExecNonQuery(db, "PRAGMA query_only = ON;");

            PrepareStatement(db, sql, out var queryStmt);
            try
            {
                int colCount = NativeSqlite.ColumnCount(queryStmt);
                var colNames = new string[colCount];
                for (var c = 0; c < colCount; c++)
                {
                    ScriptKeepAlive.Pulse();
                    var namePtr = NativeSqlite.ColumnName(queryStmt, c);
                    colNames[c] = namePtr == IntPtr.Zero ? $"col_{c + 1}" : Marshal.PtrToStringUTF8(namePtr) ?? $"col_{c + 1}";
                }

                var rowsOut = new List<string>();
                var totalRows = 0;
                var truncated = false;
                var scanCapped = false;
                while (true)
                {
                    var rc = NativeSqlite.Step(queryStmt);
                    if (rc == NativeSqlite.SqliteRow)
                    {
                        totalRows++;
                        if (rowsOut.Count >= MaxQueryResultRows)
                        {
                            truncated = true;
                            if (totalRows >= MaxQueryScanRows)
                            {
                                scanCapped = true;
                                break;
                            }

                            continue;
                        }

                        var vals = new string[colCount];
                        for (var c = 0; c < colCount; c++)
                        {
                            ScriptKeepAlive.Pulse();
                            vals[c] = ReadSqliteColumn(queryStmt, c);
                        }

                        rowsOut.Add(string.Join(" | ", vals));
                    }
                    else if (rc == NativeSqlite.SqliteDone)
                    {
                        break;
                    }
                    else
                    {
                        throw new InvalidOperationException($"Lỗi thực thi SQL: {ReadError(db)}");
                    }
                }

                var sb = new StringBuilder();
                var totalLabel = scanCapped ? $"{totalRows}+" : totalRows.ToString(CultureInfo.InvariantCulture);
                foreach (var tbl in normalizedTables)
                {
                    ScriptKeepAlive.Pulse();
                    foreach (var note in tbl.Notes.Where(n => n.StartsWith('⚠') || !n.StartsWith("Dòng tiêu đề", StringComparison.Ordinal)))
                    {
                        ScriptKeepAlive.Pulse();
                        sb.AppendLine($"[{tbl.TableName}] {note}");
                    }
                }

                sb.AppendLine($"Kết quả SQL ({totalLabel} dòng):");
                if (colCount > 0)
                {
                    sb.AppendLine(string.Join(" | ", colNames));
                }

                foreach (var line in rowsOut)
                {
                    ScriptKeepAlive.Pulse();
                    sb.AppendLine(line);
                }

                if (truncated)
                {
                    sb.AppendLine($"... (đã hiển thị {MaxQueryResultRows}/{totalLabel} dòng; hãy dùng LIMIT/OFFSET hoặc GROUP BY để thu gọn).");
                }

                return sb.ToString().TrimEnd();
            }
            finally
            {
                NativeSqlite.Finalize(queryStmt);
            }
        }
        finally
        {
            NativeSqlite.Close(db);
        }
    }

    private static string SanitizeIdentifier(string raw, string fallback)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return fallback;
        }

        var normalized = raw.Normalize(NormalizationForm.FormD);
        var sb = new StringBuilder(normalized.Length);
        var lastUnderscore = false;

        foreach (var ch in normalized)
        {
            ScriptKeepAlive.Pulse();
            var cat = CharUnicodeInfo.GetUnicodeCategory(ch);
            if (cat == UnicodeCategory.NonSpacingMark)
            {
                continue;
            }

            var mapped = ch switch
            {
                'đ' => 'd',
                'Đ' => 'D',
                '+' => 'p',
                _ => ch
            };

            if ((mapped is >= 'a' and <= 'z') || (mapped is >= 'A' and <= 'Z') || (mapped is >= '0' and <= '9'))
            {
                sb.Append(char.ToLowerInvariant(mapped));
                lastUnderscore = false;
            }
            else if (!lastUnderscore && sb.Length > 0)
            {
                sb.Append('_');
                lastUnderscore = true;
            }
        }

        var result = sb.ToString().Trim('_');
        if (string.IsNullOrEmpty(result))
        {
            return fallback;
        }

        if (char.IsDigit(result[0]))
        {
            result = "c_" + result;
        }

        return result;
    }

    private static void BindCellValue(IntPtr stmt, int paramIndex, object? val, string sqlType)
    {
        if (val is null || val is DBNull)
        {
            NativeSqlite.BindNull(stmt, paramIndex);
            return;
        }

        var errorCode = TryGetExcelErrorCode(val);
        if (errorCode is not null)
        {
            if (sqlType == "REAL")
            {
                NativeSqlite.BindNull(stmt, paramIndex);
                return;
            }

            var errBytes = Encoding.UTF8.GetBytes(errorCode);
            NativeSqlite.BindText(stmt, paramIndex, errBytes, errBytes.Length, NativeSqlite.TransientDestructor);
            return;
        }

        if (sqlType == "REAL" && IsNumericValue(val))
        {
            NativeSqlite.BindDouble(stmt, paramIndex, Convert.ToDouble(val, CultureInfo.InvariantCulture));
            return;
        }

        var text = FormatScalar(val);
        var bytes = Encoding.UTF8.GetBytes(text);
        NativeSqlite.BindText(stmt, paramIndex, bytes, bytes.Length, NativeSqlite.TransientDestructor);
    }

    private static string ReadSqliteColumn(IntPtr stmt, int colIndex)
    {
        var type = NativeSqlite.ColumnType(stmt, colIndex);
        return type switch
        {
            NativeSqlite.SqliteNull => string.Empty,
            NativeSqlite.SqliteInteger => NativeSqlite.ColumnInt64(stmt, colIndex).ToString(CultureInfo.InvariantCulture),
            NativeSqlite.SqliteFloat => NativeSqlite.ColumnDouble(stmt, colIndex).ToString("G15", CultureInfo.InvariantCulture),
            _ => ReadColumnUtf8(stmt, colIndex)
        };
    }

    private static void ExecNonQuery(IntPtr db, string sql)
    {
        PrepareStatement(db, sql, out var stmt);
        try
        {
            var rc = NativeSqlite.Step(stmt);
            if (rc != NativeSqlite.SqliteDone && rc != NativeSqlite.SqliteOk)
            {
                throw new InvalidOperationException($"SQLite error ({rc}): {ReadError(db)}");
            }
        }
        finally
        {
            NativeSqlite.Finalize(stmt);
        }
    }

    private static void PrepareStatement(IntPtr db, string sql, out IntPtr stmt)
    {
        var bytes = ToUtf8Null(sql);
        var rc = NativeSqlite.PrepareV2(db, bytes, -1, out stmt, IntPtr.Zero);
        if (rc != NativeSqlite.SqliteOk || stmt == IntPtr.Zero)
        {
            throw new InvalidOperationException($"Lỗi cú pháp SQLite: {ReadError(db)}");
        }
    }

    private static byte[] ToUtf8Null(string value) => Encoding.UTF8.GetBytes(value + "\0");

    private static string ReadColumnUtf8(IntPtr stmt, int colIndex)
    {
        var ptr = NativeSqlite.ColumnText(stmt, colIndex);
        return ptr == IntPtr.Zero ? string.Empty : Marshal.PtrToStringUTF8(ptr) ?? string.Empty;
    }

    private static string ReadError(IntPtr db)
    {
        var ptr = NativeSqlite.ErrMsg(db);
        return ptr == IntPtr.Zero ? "Unknown SQLite error" : Marshal.PtrToStringUTF8(ptr) ?? "Unknown SQLite error";
    }

    private static class NativeSqlite
    {
        internal const int SqliteOk = 0;
        internal const int SqliteRow = 100;
        internal const int SqliteDone = 101;
        internal const int SqliteInteger = 1;
        internal const int SqliteFloat = 2;
        internal const int SqliteNull = 5;
        internal static readonly IntPtr TransientDestructor = new(-1);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_open", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Open(byte[] filename, out IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_close", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Close(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_prepare_v2", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int PrepareV2(IntPtr db, byte[] sql, int nByte, out IntPtr stmt, IntPtr pzTail);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_reset", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Reset(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_clear_bindings", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int ClearBindings(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_null", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindNull(IntPtr stmt, int index);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_int64", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindInt64(IntPtr stmt, int index, long val);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_double", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindDouble(IntPtr stmt, int index, double val);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_bind_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int BindText(IntPtr stmt, int index, byte[] val, int n, IntPtr destructor);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_step", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Step(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_count", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int ColumnCount(IntPtr stmt);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_name", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ColumnName(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_type", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int ColumnType(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_int64", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern long ColumnInt64(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_double", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern double ColumnDouble(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_column_text", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ColumnText(IntPtr stmt, int iCol);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_errmsg", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern IntPtr ErrMsg(IntPtr db);

        [DllImport("winsqlite3.dll", EntryPoint = "sqlite3_finalize", CallingConvention = CallingConvention.StdCall, ExactSpelling = true)]
        internal static extern int Finalize(IntPtr stmt);
    }
}
