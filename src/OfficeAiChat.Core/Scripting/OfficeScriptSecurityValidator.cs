using System.Text.RegularExpressions;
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
/// blocking disk, network, process, reflection, async/await deadlock patterns, dangerous COM calls
/// (launching files, opening external documents, exporting to disk, macro/VBA access) and
/// formulas that reach outside the workbook (WEBSERVICE, DDE, CALL...).
/// </summary>
public static partial class OfficeScriptSecurityValidator
{
    /// <summary>Identifier prefix reserved for host-injected guard code; scripts may not use it.</summary>
    public const string ReservedIdentifierPrefix = "__ai_";

    private static readonly CSharpParseOptions ScriptParseOptions =
        new(LanguageVersion.Latest, kind: SourceCodeKind.Script);

    private static readonly HashSet<string> ForbiddenTypeOrNamespaceIdentifiers = new(StringComparer.Ordinal)
    {
        "File", "Directory", "FileInfo", "DirectoryInfo", "FileStream", "StreamReader", "StreamWriter",
        "HttpClient", "WebClient", "WebRequest", "Socket", "TcpClient", "UdpClient",
        "Process", "ProcessStartInfo",
        "Registry", "RegistryKey",
        "Assembly", "Activator", "MethodInfo", "MethodBase", "PropertyInfo", "FieldInfo", "AppDomain",
        "ConstructorInfo", "TypeInfo", "AssemblyLoadContext", "AppContext", "Unsafe",
        "Marshal", "DllImport", "DllImportAttribute", "LibraryImport", "LibraryImportAttribute",
        "NativeLibrary", "GCHandle", "Interaction",
        "Environment", "Task", "Thread", "ThreadPool", "Parallel", "Timer"
    };

    private static readonly HashSet<string> ForbiddenNamespacePrefixes = new(StringComparer.Ordinal)
    {
        "System.IO",
        "System.Net",
        "System.Diagnostics",
        "System.Reflection",
        "System.Runtime.InteropServices",
        "System.Runtime.Loader",
        "System.Runtime.CompilerServices",
        "System.Security",
        "System.Threading",
        "System.Resources",
        "Microsoft.Win32",
        "Microsoft.CSharp",
        "Microsoft.VisualBasic"
    };

    /// <summary>
    /// Member names that must never be touched (read or write): VBA/macro access, file dialogs,
    /// macro security, linked/embedded external objects, registry-backed settings, password protection.
    /// </summary>
    private static readonly HashSet<string> ForbiddenMemberPropertyNames = new(StringComparer.Ordinal)
    {
        "Assembly",
        "CurrentDomain",
        "Module",
        "Modules",
        "DefinedTypes",
        "ExportedTypes",
        "VBProject",
        "VBE",
        "Dialogs",
        "FileDialog",
        "CommandBars",
        "AutomationSecurity",
        "PrivateProfileString",
        "ProfileString",
        "OLEFormat",
        "LinkFormat",
        "SourceFullName",
        "DefaultFilePath",
        "StartupPath",
        "AltStartupPath",
        "AttachedTemplate",
        "AddIns",
        "COMAddIns",
        "RecentFiles",
        "FileSearch",
        "FileConverters",
        "MailEnvelope",
        "MailMerge",
        "PublishObjects",
        "Password",
        "WritePassword",
        "PasswordEncryptionProvider"
    };

    /// <summary>
    /// Method names that launch, open, export, save, print, send, schedule or evaluate code/files,
    /// plus reflection entry points.
    /// </summary>
    private static readonly HashSet<string> ForbiddenMethodNames = new(StringComparer.Ordinal)
    {
        // Close / save / export to disk
        "Quit", "Close", "Save", "SaveAs", "SaveAs2", "SaveCopyAs", "SaveAsFixedFormat",
        "ExportAsFixedFormat", "ExportAsFixedFormat2", "ExportAsFixedFormat3", "Export", "ExportXml",
        "Publish", "PrintOut", "PrintOutEx", "PrintToFile",
        // Launch / open / navigate external files and URLs
        "FollowHyperlink", "Follow", "Navigate", "Open", "OpenText", "OpenXML", "OpenDatabase",
        "OpenNoRepairDialog", "OpenLinks", "InsertFile", "Shell",
        // External content that is fetched from a path/URL
        "AddPicture", "AddPicture2", "AddMediaObject", "AddMediaObject2", "AddMediaObjectFromEmbedTag",
        "AddOLEObject", "AddOLEControl", "DoVerb",
        // Mail / review
        "SendMail", "SendForReview", "SendFaxOverInternet",
        // Macros, scheduled or evaluated code
        "Run", "RunAutoMacros", "ExecuteExcel4Macro", "ExecuteMso", "Evaluate", "RegisterXLL",
        "OnTime", "OnKey", "OnRepeat", "OnUndo", "CreateObject", "GetObject",
        // Password protection (could lock the user out of their own document)
        "Protect", "Unprotect", "ProtectSharing", "SetPasswordEncryptionOptions",
        // Reflection
        "GetType", "GetTypes", "GetExportedTypes", "GetTypeFromProgID", "GetTypeFromCLSID",
        "GetMethod", "GetMethods", "GetProperty", "GetProperties", "GetField", "GetFields",
        "GetMember", "GetMembers", "GetConstructor", "GetConstructors", "GetNestedType", "GetNestedTypes",
        "GetInterface", "GetInterfaces", "GetEvent", "GetEvents",
        "GetRuntimeMethod", "GetRuntimeMethods", "GetRuntimeProperties", "GetRuntimeFields",
        "GetDeclaredMethod", "GetDeclaredProperty",
        "InvokeMember", "CreateInstance", "DynamicInvoke", "CreateDelegate",
        "GetAssemblies", "LoadFile", "LoadFrom", "LoadFromAssemblyPath", "LoadFromAssemblyName", "LoadFromStream"
    };

    /// <summary>Collections whose Add(...) with arguments can load an external template/file.</summary>
    private static readonly HashSet<string> DocumentCollectionNames = new(StringComparer.Ordinal)
    {
        "Documents", "Workbooks", "Presentations", "Templates"
    };

    /// <summary>
    /// Method names (exact) that mutate a document; blocked on COM objects in read-only &lt;office_query&gt;.
    /// </summary>
    private static readonly HashSet<string> MutatingMethodNames = new(StringComparer.Ordinal)
    {
        "Cut", "Copy", "Sort", "AutoFilter", "AutoFit", "UnMerge", "Replace", "Move", "Group", "Ungroup",
        "Refresh", "RefreshAll", "Undo", "Redo", "TextToColumns", "Consolidate", "Subtotal",
        "RemoveSubtotal", "ShowAllData", "Calculate", "CalculateFull", "Duplicate",
        "Reset", "ConvertToText", "ConvertToTable", "Split", "Join", "Update", "Accept", "Reject",
        "AcceptAllRevisions", "RejectAllRevisions", "TypeText", "TypeParagraph", "TypeBackspace"
    };

    /// <summary>Method-name prefixes that mutate a document (Add*, Insert*, Delete*, Set*...).</summary>
    private static readonly string[] MutatingMethodPrefixes =
    [
        "Add", "Insert", "Delete", "Clear", "Paste", "Remove", "Apply", "Fill", "Merge", "Set", "Change"
    ];

    private static readonly HashSet<string> MutatingPrefixExceptions = new(StringComparer.Ordinal)
    {
        "Address", "AddressLocal"
    };

    /// <summary>
    /// Formula functions / field codes that reach outside the document (network, DLL calls, DDE, remote files).
    /// </summary>
    [GeneratedRegex(@"\b(WEBSERVICE|FILTERXML|RTD)\s*\(|\b(REGISTER(\.ID)?|EXEC)\(|\b(INCLUDETEXT|INCLUDEPICTURE|DDEAUTO)\b|\bDDE\s+""", RegexOptions.IgnoreCase)]
    private static partial Regex DangerousFunctionRegex();

    /// <summary>Functions that are only dangerous inside a formula (text starting with = + @).</summary>
    [GeneratedRegex(@"^\s*[=+@][\s\S]*\b(CALL|IMAGE|REGISTER|EXEC)\s*\(", RegexOptions.IgnoreCase)]
    private static partial Regex DangerousFormulaOnlyRegex();

    /// <summary>DDE command link such as =cmd|' /C calc'!A0.</summary>
    [GeneratedRegex(@"^\s*[=+@]\s*'?[A-Za-z0-9_.]+'?\s*\|", RegexOptions.Multiline)]
    private static partial Regex DdeLinkRegex();

    // External-data connections stored in the document (QueryTables/ListObjects/Connections/Power Query): like
    // WEBSERVICE they fetch data from outside and refresh when the file is opened. A local "TEXT;C:\..." import
    // (e.g. loading a CSV/.acf file the user linked) stays allowed; remote or UNC text sources do not.
    [GeneratedRegex(@"^\s*(URL|OLEDB|ODBC|FINDER)\s*;|^\s*TEXT\s*;\s*(\\\\|[a-z][a-z0-9+.\-]*://)|\bWeb\.(Contents|Page|BrowserContents)\s*\(", RegexOptions.IgnoreCase | RegexOptions.Multiline)]
    private static partial Regex ExternalConnectionRegex();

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

            if (token.IsKind(SyntaxKind.GotoKeyword))
            {
                return new ScriptValidationResult(false, "goto bị cấm trong Office script.");
            }

            if (token.IsKind(SyntaxKind.IdentifierToken) &&
                token.ValueText.StartsWith(ReservedIdentifierPrefix, StringComparison.Ordinal))
            {
                return new ScriptValidationResult(false, $"Định danh bắt đầu bằng '{ReservedIdentifierPrefix}' được dành riêng cho hệ thống.");
            }

            if (IsStringTextToken(token) && ContainsDangerousFormula(token.ValueText))
            {
                return new ScriptValidationResult(false,
                    "Công thức/field truy cập bên ngoài tài liệu (WEBSERVICE, IMAGE, RTD, CALL, DDE, INCLUDETEXT...) bị cấm.");
            }
        }

        return new ScriptValidationResult(true);
    }

    /// <summary>
    /// True when text (a cell value, formula or field code) would make Office reach outside the document:
    /// network functions, DLL calls, DDE command links or remote includes.
    /// </summary>
    public static bool ContainsDangerousFormula(string? text)
    {
        return !string.IsNullOrEmpty(text) &&
               (DangerousFunctionRegex().IsMatch(text) ||
                DangerousFormulaOnlyRegex().IsMatch(text) ||
                DdeLinkRegex().IsMatch(text) ||
                ExternalConnectionRegex().IsMatch(text));
    }

    /// <summary>
    /// Semantic check for read-only &lt;office_query&gt; scripts: rejects any assignment to a COM (dynamic)
    /// member/indexer and any call of a mutating method name on a COM (dynamic) object.
    /// Typed helpers (e.g. the read-only `xl` toolkit) and local .NET collections stay usable.
    /// </summary>
    public static ScriptValidationResult ValidateReadOnlyQuery(Compilation compilation)
    {
        ArgumentNullException.ThrowIfNull(compilation);

        foreach (var tree in compilation.SyntaxTrees)
        {
            var model = compilation.GetSemanticModel(tree);
            foreach (var node in tree.GetRoot().DescendantNodes())
            {
                switch (node)
                {
                    case AssignmentExpressionSyntax assignment when IsDynamicMemberTarget(model, assignment.Left):
                        return new ScriptValidationResult(false,
                            $"<office_query> chỉ được đọc dữ liệu, không được gán '{Shorten(assignment.Left.ToString())}'. Hãy dùng <office_script> để sửa tài liệu.");

                    case PrefixUnaryExpressionSyntax prefix
                        when (prefix.IsKind(SyntaxKind.PreIncrementExpression) || prefix.IsKind(SyntaxKind.PreDecrementExpression))
                             && IsDynamicMemberTarget(model, prefix.Operand):
                        return new ScriptValidationResult(false, "<office_query> chỉ được đọc dữ liệu, không được tăng/giảm giá trị trong tài liệu.");

                    case PostfixUnaryExpressionSyntax postfix
                        when (postfix.IsKind(SyntaxKind.PostIncrementExpression) || postfix.IsKind(SyntaxKind.PostDecrementExpression))
                             && IsDynamicMemberTarget(model, postfix.Operand):
                        return new ScriptValidationResult(false, "<office_query> chỉ được đọc dữ liệu, không được tăng/giảm giá trị trong tài liệu.");

                    case InvocationExpressionSyntax { Expression: MemberAccessExpressionSyntax memberAccess }
                        when IsMutatingMethodName(memberAccess.Name.Identifier.ValueText)
                             && IsDynamic(model, memberAccess.Expression):
                        return new ScriptValidationResult(false,
                            $"<office_query> chỉ được đọc dữ liệu, không được gọi '{memberAccess.Name.Identifier.ValueText}()'. Hãy dùng <office_script> để sửa tài liệu.");
                }
            }
        }

        return new ScriptValidationResult(true);
    }

    public static bool IsMutatingMethodName(string name)
    {
        if (string.IsNullOrEmpty(name) || MutatingPrefixExceptions.Contains(name))
        {
            return false;
        }

        if (MutatingMethodNames.Contains(name))
        {
            return true;
        }

        foreach (var prefix in MutatingMethodPrefixes)
        {
            if (name.StartsWith(prefix, StringComparison.Ordinal))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsDynamicMemberTarget(SemanticModel model, ExpressionSyntax target)
    {
        return target switch
        {
            MemberAccessExpressionSyntax ma => IsDynamic(model, ma.Expression),
            ElementAccessExpressionSyntax ea => IsDynamic(model, ea.Expression),
            _ => false
        };
    }

    private static bool IsDynamic(SemanticModel model, ExpressionSyntax expression)
    {
        var type = model.GetTypeInfo(expression).Type;
        return type is { TypeKind: TypeKind.Dynamic };
    }

    private static string Shorten(string text) => text.Length > 60 ? text[..60] + "..." : text;

    private static bool IsStringTextToken(SyntaxToken token)
    {
        return token.IsKind(SyntaxKind.StringLiteralToken) ||
               token.IsKind(SyntaxKind.InterpolatedStringTextToken) ||
               token.IsKind(SyntaxKind.SingleLineRawStringLiteralToken) ||
               token.IsKind(SyntaxKind.MultiLineRawStringLiteralToken) ||
               token.IsKind(SyntaxKind.Utf8StringLiteralToken);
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

            case GotoStatementSyntax:
            case LabeledStatementSyntax:
                return "goto/nhãn bị cấm trong Office script.";

            case UsingDirectiveSyntax usingDir:
                if (usingDir.StaticKeyword.IsKind(SyntaxKind.StaticKeyword))
                {
                    return "using static bị cấm trong Office script.";
                }

                if (usingDir.Alias is not null)
                {
                    return "using alias bị cấm trong Office script.";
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
                    ReferenceEquals(inv.Expression, memberAccess))
                {
                    if (ForbiddenMethodNames.Contains(memberName))
                    {
                        return $"Gọi phương thức '{memberName}' bị cấm trong Office script.";
                    }

                    if ((memberName is "Add" or "Add2") &&
                        inv.ArgumentList.Arguments.Count > 0 &&
                        DocumentCollectionNames.Contains(GetRightmostName(memberAccess.Expression)))
                    {
                        return "Mở/tạo tài liệu từ file mẫu bên ngoài bị cấm trong Office script.";
                    }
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
                if (ForbiddenTypeOrNamespaceIdentifiers.Contains(text) && !IsMemberNameOfAccess(id) && !IsNameOfDeclaredMember(id))
                {
                    return $"Định danh '{text}' bị cấm trong Office script.";
                }

                if (ForbiddenMemberPropertyNames.Contains(text) && IsMemberNameOfAccess(id))
                {
                    return $"Truy cập thuộc tính '{text}' bị cấm trong Office script.";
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

    private static string GetRightmostName(ExpressionSyntax expression)
    {
        return expression switch
        {
            MemberAccessExpressionSyntax ma => ma.Name.Identifier.ValueText,
            IdentifierNameSyntax id => id.Identifier.ValueText,
            InvocationExpressionSyntax inv => GetRightmostName(inv.Expression),
            ElementAccessExpressionSyntax ea => GetRightmostName(ea.Expression),
            _ => string.Empty
        };
    }

    private static bool IsMemberNameOfAccess(IdentifierNameSyntax id)
    {
        return id.Parent is MemberAccessExpressionSyntax ma && ReferenceEquals(ma.Name, id);
    }

    /// <summary>
    /// True when the identifier only names a member the script itself declares or sets — an anonymous-type
    /// property (<c>new { File = x }</c>), an object-initializer member (<c>new T { File = x }</c>) or a named
    /// argument (<c>File: x</c>). Such a name never refers to the type <c>System.IO.File</c>.
    /// </summary>
    private static bool IsNameOfDeclaredMember(IdentifierNameSyntax id)
    {
        return id.Parent switch
        {
            NameEqualsSyntax { Parent: AnonymousObjectMemberDeclaratorSyntax } => true,
            NameColonSyntax => true,
            AssignmentExpressionSyntax assignment when ReferenceEquals(assignment.Left, id) &&
                assignment.Parent is InitializerExpressionSyntax init &&
                init.IsKind(SyntaxKind.ObjectInitializerExpression) => true,
            _ => false
        };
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
