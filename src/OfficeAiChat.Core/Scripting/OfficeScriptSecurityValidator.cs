using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Result of static security validation for AI-generated Office scripts.
/// </summary>
public sealed record ScriptValidationResult(bool IsValid, string? ErrorMessage = null);

/// <summary>
/// Validates AI-generated C# Office COM scripts using Roslyn syntax analysis before compilation,
/// blocking disk, network, process, reflection, async/await deadlock patterns, and dangerous COM calls.
/// </summary>
public static class OfficeScriptSecurityValidator
{
    private static readonly CSharpParseOptions ScriptParseOptions =
        new(LanguageVersion.Latest, kind: SourceCodeKind.Script);

    private static readonly HashSet<string> ForbiddenTypeOrNamespaceIdentifiers = new(StringComparer.Ordinal)
    {
        "File", "Directory", "FileInfo", "DirectoryInfo", "FileStream", "StreamReader", "StreamWriter",
        "HttpClient", "WebClient", "WebRequest", "Socket", "TcpClient", "UdpClient",
        "Process", "ProcessStartInfo",
        "Registry", "RegistryKey",
        "Assembly", "Activator", "MethodInfo", "MethodBase", "PropertyInfo", "FieldInfo", "AppDomain",
        "Marshal", "DllImport", "DllImportAttribute", "LibraryImport", "LibraryImportAttribute",
        "Environment", "Task", "Thread", "ThreadPool", "Parallel"
    };

    private static readonly HashSet<string> ForbiddenNamespacePrefixes = new(StringComparer.Ordinal)
    {
        "System.IO",
        "System.Net",
        "System.Diagnostics",
        "System.Reflection",
        "System.Runtime.InteropServices",
        "System.Threading",
        "Microsoft.Win32"
    };

    private static readonly HashSet<string> ForbiddenMemberPropertyNames = new(StringComparer.Ordinal)
    {
        "Assembly",
        "CurrentDomain"
    };

    private static readonly HashSet<string> ForbiddenMethodNames = new(StringComparer.Ordinal)
    {
        "Quit",
        "Close",
        "SaveAs",
        "SaveAs2",
        "SaveCopyAs",
        "ExecuteExcel4Macro",
        "AddOLEObject",
        "DoVerb",
        "Run",
        "GetType",
        "GetMethod",
        "GetMethods",
        "GetProperty",
        "GetProperties",
        "GetField",
        "GetFields",
        "GetMember",
        "GetMembers",
        "InvokeMember",
        "CreateInstance",
        "GetAssemblies",
        "LoadFile",
        "LoadFrom"
    };

    public static ScriptValidationResult Validate(string? scriptCode)
    {
        if (string.IsNullOrWhiteSpace(scriptCode))
        {
            return new ScriptValidationResult(false, "Script rỗng.");
        }

        var tree = CSharpSyntaxTree.ParseText(scriptCode, ScriptParseOptions);
        var root = tree.GetRoot();

        foreach (var trivia in root.DescendantTrivia(descendIntoTrivia: true))
        {
            if (trivia.IsKind(SyntaxKind.ReferenceDirectiveTrivia) ||
                trivia.IsKind(SyntaxKind.LoadDirectiveTrivia))
            {
                return new ScriptValidationResult(false, "Chỉ thị #r hoặc #load bị cấm trong Office script.");
            }
        }

        foreach (var node in root.DescendantNodes())
        {
            var violation = CheckNode(node);
            if (violation is not null)
            {
                return new ScriptValidationResult(false, violation);
            }
        }

        foreach (var token in root.DescendantTokens())
        {
            if (token.IsKind(SyntaxKind.UnsafeKeyword))
            {
                return new ScriptValidationResult(false, "Mã unsafe bị cấm.");
            }

            if (token.IsKind(SyntaxKind.AsyncKeyword) || token.IsKind(SyntaxKind.AwaitKeyword))
            {
                return new ScriptValidationResult(false, "async/await bị cấm trong Office script vì có thể gây treo STA UI thread.");
            }
        }

        return new ScriptValidationResult(true);
    }

    private static string? CheckNode(SyntaxNode node)
    {
        switch (node)
        {
            case AwaitExpressionSyntax:
                return "async/await bị cấm trong Office script vì có thể gây treo STA UI thread.";

            case UnsafeStatementSyntax:
            case PointerTypeSyntax:
                return "Mã unsafe bị cấm.";

            case UsingDirectiveSyntax usingDir:
                if (usingDir.StaticKeyword.IsKind(SyntaxKind.StaticKeyword))
                {
                    return "using static bị cấm trong Office script.";
                }

                var nsName = usingDir.Name?.ToString();
                if (nsName is not null && IsForbiddenNamespace(nsName))
                {
                    return $"Namespace '{nsName}' bị cấm trong Office script.";
                }

                break;

            case QualifiedNameSyntax qualifiedName:
                var fullQualified = NormalizeName(qualifiedName);
                if (IsForbiddenNamespace(fullQualified) || IsForbiddenStaticPathAccess(fullQualified))
                {
                    return $"Truy cập '{fullQualified}' bị cấm trong Office script.";
                }

                break;

            case MemberAccessExpressionSyntax memberAccess:
                var memberName = memberAccess.Name.Identifier.ValueText;
                var fullMember = NormalizeMemberAccess(memberAccess);
                if (IsForbiddenNamespace(fullMember) || IsForbiddenStaticPathAccess(fullMember))
                {
                    return $"Truy cập '{fullMember}' bị cấm trong Office script.";
                }

                if (ForbiddenMemberPropertyNames.Contains(memberName))
                {
                    return $"Truy cập thuộc tính '{memberName}' bị cấm trong Office script.";
                }

                if (memberAccess.Parent is InvocationExpressionSyntax inv &&
                    ReferenceEquals(inv.Expression, memberAccess) &&
                    ForbiddenMethodNames.Contains(memberName))
                {
                    return $"Gọi phương thức '{memberName}' bị cấm trong Office script.";
                }

                break;

            case InvocationExpressionSyntax invocation when invocation.Expression is IdentifierNameSyntax directId:
                if (ForbiddenMethodNames.Contains(directId.Identifier.ValueText))
                {
                    return $"Gọi phương thức '{directId.Identifier.ValueText}' bị cấm trong Office script.";
                }

                break;

            case IdentifierNameSyntax id:
                var text = id.Identifier.ValueText;
                if (ForbiddenTypeOrNamespaceIdentifiers.Contains(text) && !IsMemberNameOfAccess(id))
                {
                    return $"Định danh '{text}' bị cấm trong Office script.";
                }

                if (text == "Path" && IsStandalonePathClassUsage(id))
                {
                    return "Thao tác System.IO.Path bị cấm trong Office script.";
                }

                break;

            case AttributeSyntax attr:
                var attrName = attr.Name.ToString();
                if (attrName.Contains("DllImport", StringComparison.Ordinal) ||
                    attrName.Contains("LibraryImport", StringComparison.Ordinal))
                {
                    return "P/Invoke và Marshal bị cấm.";
                }

                break;
        }

        return null;
    }

    private static bool IsMemberNameOfAccess(IdentifierNameSyntax id)
    {
        return id.Parent is MemberAccessExpressionSyntax ma && ReferenceEquals(ma.Name, id);
    }

    private static bool IsStandalonePathClassUsage(IdentifierNameSyntax id)
    {
        if (IsMemberNameOfAccess(id))
        {
            return false;
        }

        // Block `Path.Combine(...)` etc., while allowing COM properties like `doc.Path` or `doc.Path.Length`.
        return id.Parent is MemberAccessExpressionSyntax ma && ReferenceEquals(ma.Expression, id);
    }

    private static bool IsForbiddenStaticPathAccess(string name)
    {
        var normalized = StripGlobalPrefix(name);
        return normalized.Equals("System.IO.Path", StringComparison.Ordinal) ||
               normalized.StartsWith("System.IO.Path.", StringComparison.Ordinal) ||
               normalized.Equals("Path", StringComparison.Ordinal) ||
               normalized.StartsWith("Path.", StringComparison.Ordinal);
    }

    private static bool IsForbiddenNamespace(string name)
    {
        var normalized = StripGlobalPrefix(name);
        foreach (var prefix in ForbiddenNamespacePrefixes)
        {
            if (normalized.Equals(prefix, StringComparison.Ordinal) ||
                normalized.StartsWith(prefix + ".", StringComparison.Ordinal))
            {
                return true;
            }
        }

        return false;
    }

    private static string StripGlobalPrefix(string name)
    {
        const string globalPrefix = "global::";
        return name.StartsWith(globalPrefix, StringComparison.Ordinal)
            ? name[globalPrefix.Length..]
            : name;
    }

    private static string NormalizeName(NameSyntax name)
    {
        return name switch
        {
            SimpleNameSyntax s => s.Identifier.ValueText,
            QualifiedNameSyntax q => NormalizeName(q.Left) + "." + q.Right.Identifier.ValueText,
            AliasQualifiedNameSyntax a => a.Alias.Identifier.ValueText + "::" + a.Name.Identifier.ValueText,
            _ => name.ToString()
        };
    }

    private static string NormalizeMemberAccess(MemberAccessExpressionSyntax access)
    {
        var left = access.Expression switch
        {
            MemberAccessExpressionSyntax ma => NormalizeMemberAccess(ma),
            NameSyntax n => NormalizeName(n),
            _ => string.Empty
        };

        var right = access.Name.Identifier.ValueText;
        return string.IsNullOrEmpty(left) ? right : $"{left}.{right}";
    }
}
