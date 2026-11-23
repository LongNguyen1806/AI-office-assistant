using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace OfficeAiChat.Adapters.Scripting;

/// <summary>
/// Turns a script error that comes from calling the add-in's own helpers wrongly (a toolkit method that does not
/// exist, wrong arguments, a global that does not exist) into the right call, read by reflection from the toolkit
/// classes themselves, so the agent fixes the call on the next attempt instead of spending steps probing.
/// </summary>
internal static class ScriptHints
{
    private static readonly (Type Type, string Prefix)[] Toolkits =
    [
        (typeof(ExcelScriptToolkit), "xl."),
        (typeof(WordScriptToolkit), "wd."),
        (typeof(PowerPointScriptToolkit), "ppt."),
        (typeof(OfficeScriptGlobals), string.Empty)
    ];

    /// <summary>Hints for compile errors, one line each ("Gợi ý: ..."), or null when none applies.</summary>
    public static string? ForCompileErrors(Compilation compilation, IReadOnlyList<Diagnostic> errors)
    {
        var hints = new List<string>();
        foreach (var error in errors.Take(6))
        {
            string? hint;
            try
            {
                hint = error.Id switch
                {
                    "CS1061" or "CS0117" => MissingMember(compilation, error),
                    "CS0103" => MissingName(error),
                    "CS1501" or "CS7036" or "CS1739" or "CS1503" or "CS1502" or "CS1620" or "CS1615" => WrongArguments(compilation, error),
                    _ => null
                };
            }
            catch
            {
                hint = null; // a hint is a convenience: never let it hide the compile error itself
            }

            if (hint is not null && !hints.Contains(hint))
            {
                hints.Add(hint);
            }
        }

        return hints.Count == 0 ? null : string.Join("\n", hints.Select(h => "Gợi ý: " + h));
    }

    /// <summary>Hint for a run-time binder error on a toolkit call (dynamic arguments), or null.</summary>
    public static string? ForRuntimeBinder(string message)
    {
        var call = Regex.Match(message, @"(ExcelScriptToolkit|WordScriptToolkit|PowerPointScriptToolkit|OfficeScriptGlobals)\.(\w+)\(");
        if (call.Success && Find(call.Groups[1].Value) is { } owner)
        {
            return Signatures(owner.Type, owner.Prefix, call.Groups[2].Value) is { } sig
                ? "Chữ ký đúng: " + sig + ". Giá trị COM (dynamic) hãy ép rõ bằng ComInt/ComDouble/ComStr trước khi truyền vào."
                : null;
        }

        var missing = Regex.Match(message, @"'(ExcelScriptToolkit|WordScriptToolkit|PowerPointScriptToolkit)' does not contain a definition for '(\w+)'");
        return missing.Success && Find(missing.Groups[1].Value) is { } t ? NoSuchMethod(t.Type, t.Prefix, missing.Groups[2].Value) : null;
    }

    private static (Type Type, string Prefix)? Find(string typeName)
    {
        foreach (var t in Toolkits)
        {
            if (t.Type.Name == typeName) return t;
        }

        return null;
    }

    private static SyntaxNode? NodeAt(Diagnostic error) =>
        error.Location.SourceTree?.GetRoot().FindNode(error.Location.SourceSpan, getInnermostNodeForTie: true);

    private static (Type Type, string Prefix)? ReceiverToolkit(Compilation compilation, ExpressionSyntax receiver)
    {
        var model = compilation.GetSemanticModel(receiver.SyntaxTree);
        var type = model.GetTypeInfo(receiver).Type;
        return type is null ? null : Find(type.Name);
    }

    private static string? MissingMember(Compilation compilation, Diagnostic error)
    {
        var access = NodeAt(error)?.AncestorsAndSelf().OfType<MemberAccessExpressionSyntax>().FirstOrDefault();
        if (access is null || ReceiverToolkit(compilation, access.Expression) is not { } owner)
        {
            return null;
        }

        return NoSuchMethod(owner.Type, owner.Prefix, access.Name.Identifier.Text);
    }

    private static string? MissingName(Diagnostic error)
    {
        if (NodeAt(error)?.AncestorsAndSelf().OfType<IdentifierNameSyntax>().FirstOrDefault() is not { } id)
        {
            return null;
        }

        var name = id.Identifier.Text;
        var owners = Toolkits.Where(t => t.Prefix.Length > 0 && PublicMethods(t.Type).Any(m => m.Name == name)).ToList();
        if (owners.Count > 0)
        {
            return $"{name} là hàm của toolkit, gọi kèm tiền tố: " + string.Join(" | ", owners.Select(o => Signatures(o.Type, o.Prefix, name)));
        }

        var globals = PublicMembers(typeof(OfficeScriptGlobals)).ToList();
        var close = Closest(name, globals);
        if (close.Count > 0)
        {
            return $"Không có biến/hàm '{name}'. Gần nhất: " + string.Join(", ", close.Select(c =>
                Signatures(typeof(OfficeScriptGlobals), string.Empty, c) ?? c));
        }

        // Not a helper at all: most often a variable from an earlier run (seen in a real log: the agent split one job
        // over several office_run_script calls, then resent the whole 400-line script).
        return $"'{name}' chưa khai báo trong script này. Mỗi lần office_run_script/office_query là một script độc lập: biến của lần chạy trước " +
               "không còn — lấy lại đối tượng (vd doc.Worksheets[\"Tên\"]) hoặc làm trọn việc trong một script.";
    }

    private static string? WrongArguments(Compilation compilation, Diagnostic error)
    {
        var invocation = NodeAt(error)?.AncestorsAndSelf().OfType<InvocationExpressionSyntax>().FirstOrDefault();
        switch (invocation?.Expression)
        {
            case MemberAccessExpressionSyntax access when ReceiverToolkit(compilation, access.Expression) is { } owner:
                return Signatures(owner.Type, owner.Prefix, access.Name.Identifier.Text) is { } sig ? "Chữ ký đúng: " + sig : null;
            case IdentifierNameSyntax id:
                return Signatures(typeof(OfficeScriptGlobals), string.Empty, id.Identifier.Text) is { } g ? "Chữ ký đúng: " + g : null;
            default:
                return null;
        }
    }

    private static string NoSuchMethod(Type type, string prefix, string name)
    {
        var close = Closest(name, PublicMethods(type).Select(m => m.Name).Distinct().ToList());
        var head = $"{prefix.TrimEnd('.')} không có hàm {name}.";
        return close.Count > 0
            ? head + " Gần nhất: " + string.Join(" | ", close.Select(c => Signatures(type, prefix, c)))
            : head + " Các hàm có: " + string.Join(", ", PublicMethods(type).Select(m => prefix + m.Name).Distinct()) + ".";
    }

    internal static IEnumerable<MethodInfo> PublicMethods(Type type) =>
        type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => !m.IsSpecialName && !m.Name.StartsWith("__", StringComparison.Ordinal));

    private static IEnumerable<string> PublicMembers(Type type) =>
        type.GetMembers(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => m is MethodInfo { IsSpecialName: false } or PropertyInfo)
            .Select(m => m.Name)
            .Where(n => !n.StartsWith("__", StringComparison.Ordinal))
            .Distinct();

    /// <summary>Every overload of a method as "xl.Name(type param = default, ...) → result", joined by " | ".</summary>
    internal static string? Signatures(Type type, string prefix, string name)
    {
        var overloads = PublicMethods(type).Where(m => m.Name == name).ToList();
        if (overloads.Count == 0)
        {
            return type.GetProperty(name) is { } property ? prefix + name + " (" + TypeName(property.PropertyType, property) + ")" : null;
        }

        return string.Join(" | ", overloads.Select(m =>
        {
            var parameters = string.Join(", ", m.GetParameters().Select(p =>
            {
                var text = TypeName(p.ParameterType, p) + " " + p.Name;
                return p.HasDefaultValue ? text + " = " + Literal(p.DefaultValue) : text;
            }));
            var result = m.ReturnType == typeof(void) ? string.Empty : " → " + TypeName(m.ReturnType, m.ReturnParameter);
            return $"{prefix}{name}({parameters}){result}";
        }));
    }

    private static string TypeName(Type type, ICustomAttributeProvider? source)
    {
        if (source?.IsDefined(typeof(DynamicAttribute), false) == true && type == typeof(object))
        {
            return "dynamic";
        }

        if (Nullable.GetUnderlyingType(type) is { } inner)
        {
            return TypeName(inner, null) + "?";
        }

        if (type.IsArray)
        {
            return TypeName(type.GetElementType()!, null) + "[" + new string(',', type.GetArrayRank() - 1) + "]";
        }

        if (type.IsGenericType)
        {
            var name = type.Name[..type.Name.IndexOf('`')];
            return name + "<" + string.Join(", ", type.GetGenericArguments().Select(a => TypeName(a, null))) + ">";
        }

        return Type.GetTypeCode(type) switch
        {
            TypeCode.Int32 => "int",
            TypeCode.Int64 => "long",
            TypeCode.String => "string",
            TypeCode.Boolean => "bool",
            TypeCode.Double => "double",
            TypeCode.Single => "float",
            _ => type == typeof(object) ? "object" : type.Name
        };
    }

    private static string Literal(object? value) => value switch
    {
        null => "null",
        string s => "\"" + s + "\"",
        bool b => b ? "true" : "false",
        IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
        _ => value.ToString() ?? "null"
    };

    /// <summary>Up to three names closest to <paramref name="name"/> (edit distance, or one contains the other).</summary>
    internal static List<string> Closest(string name, IReadOnlyCollection<string> candidates)
    {
        var lower = name.ToLowerInvariant();
        return candidates
            .Select(c => (Name: c, Score: Score(lower, c.ToLowerInvariant())))
            .Where(x => x.Score <= Math.Max(2, lower.Length / 3))
            .OrderBy(x => x.Score)
            .ThenBy(x => x.Name, StringComparer.Ordinal)
            .Take(3)
            .Select(x => x.Name)
            .ToList();

        static int Score(string a, string b) =>
            a.Length >= 4 && b.Length >= 4 && (a.Contains(b, StringComparison.Ordinal) || b.Contains(a, StringComparison.Ordinal)) ? 1 : Distance(a, b);
    }

    private static int Distance(string a, string b)
    {
        var previous = new int[b.Length + 1];
        var current = new int[b.Length + 1];
        for (var j = 0; j <= b.Length; j++) previous[j] = j;
        for (var i = 1; i <= a.Length; i++)
        {
            current[0] = i;
            for (var j = 1; j <= b.Length; j++)
            {
                var cost = a[i - 1] == b[j - 1] ? 0 : 1;
                current[j] = Math.Min(Math.Min(current[j - 1] + 1, previous[j] + 1), previous[j - 1] + cost);
            }

            (previous, current) = (current, previous);
        }

        return previous[b.Length];
    }
}
