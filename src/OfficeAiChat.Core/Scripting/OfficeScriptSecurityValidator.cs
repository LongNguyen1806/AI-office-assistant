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
        // Close / save in place / print. Saving a COPY, exporting, opening and inserting files are allowed but
        // their path is checked at run time by ScriptExecutionGuard.Arg + PathPolicy (linked folder only).
        "Quit", "Close", "Save", "SaveAsFixedFormat", "ExportXml",
        "Publish", "PrintOut", "PrintOutEx", "PrintToFile",
        // Launch / navigate external files and URLs
        "FollowHyperlink", "Follow", "Navigate", "OpenDatabase", "OpenNoRepairDialog", "OpenLinks", "Shell",
        "ActivateMicrosoftApp",
        // External content embedded or refreshed from outside the document
        "AddMediaObjectFromEmbedTag", "AddOLEObject", "AddOLEControl", "DoVerb",
        "ChangeLink", "UpdateLink", "UpdateLinks", "XmlImportXml",
        // Keystrokes into whatever window has focus; DDE talks to other programs
        "SendKeys", "DDEInitiate", "DDEExecute", "DDEPoke", "DDERequest", "DDETerminate", "DDETerminateAll",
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
        "AcceptAllRevisions", "RejectAllRevisions", "TypeText", "TypeParagraph", "TypeBackspace",
        // File-taking methods change the document or write files: never in a read-only query.
        "SaveAs", "SaveAs2", "SaveCopyAs", "SaveCopyAs2", "ExportAsFixedFormat", "ExportAsFixedFormat2",
        "ExportAsFixedFormat3", "Export", "Open", "OpenText", "OpenXML", "Merge", "Compare", "XmlImport",
        "UserPicture", "UserTextured", "ImportFragment"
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

            // String literals are not scanned for formula/field words: a script may legitimately write a code sample or a
            // document that names WEBSERVICE/INCLUDETEXT as text. Whether a value is active depends on where it is written,
            // which only the runtime guard knows (ScriptExecutionGuard → ActiveContentGate).
        }

        return new ScriptValidationResult(true);
    }

    /// <summary>
    /// True when text (a cell value, formula or field code) would make Office reach outside the document:
    /// network functions, DLL calls, DDE command links or remote includes.
    /// </summary>
    public static bool ContainsDangerousFormula(string? text) =>
        ActiveContentPolicy.Classify(text, ActiveContentContext.Cell) is not null;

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
                    // Word's Find object holds search options, not document content: rng.Find.Text = "x",
                    // f.ClearFormatting() only prepare a search, so a read-only query may use them.
                    case AssignmentExpressionSyntax { Left: MemberAccessExpressionSyntax findOption }
                        when IsFindOption(model, findOption):
                        break;

                    case InvocationExpressionSyntax { Expression: MemberAccessExpressionSyntax findCall }
                        when findCall.Name.Identifier.ValueText is "ClearFormatting" or "ClearAllFuzzyOptions" &&
                             IsFindObject(model, findCall.Expression):
                        break;

                    // Find.Execute(text, ..., ReplaceWith, Replace) — the 10th/11th arguments turn a search into a replace.
                    case InvocationExpressionSyntax { Expression: MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Execute" } exec } findExecute
                        when findExecute.ArgumentList.Arguments.Count > 9 && IsDynamic(model, exec.Expression):
                        return new ScriptValidationResult(false,
                            "<office_query> chỉ được tìm, không được thay thế (Find.Execute có ReplaceWith/Replace). Hãy dùng <office_script> để sửa tài liệu.");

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

    /// <summary>
    /// Semantic allowlist for every script (query and edit): each type and member the compiler resolved must be in
    /// <see cref="ScriptAllowlist"/>, .NET objects may not be turned into <c>dynamic</c> (late binding would skip this
    /// check), <c>typeof</c> is refused and static state of .NET types cannot be assigned.
    /// The name-based checks in <see cref="Validate"/> stay as a first, fast layer.
    /// </summary>
    public static ScriptValidationResult ValidateSemantic(Compilation compilation)
    {
        ArgumentNullException.ThrowIfNull(compilation);
        var tree = compilation.SyntaxTrees.Last();
        var model = compilation.GetSemanticModel(tree);

        foreach (var node in tree.GetRoot().DescendantNodes())
        {
            var violation = CheckSemanticNode(model, node);
            if (violation is not null)
            {
                return new ScriptValidationResult(false, violation);
            }
        }

        return new ScriptValidationResult(true);
    }

    private const string DynamicHint =
        " Chỉ đối tượng COM của Office (app, doc, selection, targetRange và giá trị chúng trả về) mới dùng kiểu dynamic; giá trị .NET hãy giữ kiểu cụ thể (string, double, object[,]...).";

    private static string? CheckSemanticNode(SemanticModel model, SyntaxNode node)
    {
        switch (node)
        {
            case TypeOfExpressionSyntax:
                return "typeof(...) bị cấm trong Office script (không cần dùng kiểu Type để thao tác Office).";

            case CastExpressionSyntax cast when IsDynamicType(model, cast.Type) &&
                                                !ScriptAllowlist.IsSafeForDynamic(model.GetTypeInfo(cast.Expression).Type):
                return $"Không được ép '{Shorten(cast.Expression.ToString())}' sang dynamic.{DynamicHint}";

            case BinaryExpressionSyntax binary when binary.IsKind(SyntaxKind.AsExpression) &&
                                                    binary.Right is TypeSyntax asType && IsDynamicType(model, asType) &&
                                                    !ScriptAllowlist.IsSafeForDynamic(model.GetTypeInfo(binary.Left).Type):
                return $"Không được ép '{Shorten(binary.Left.ToString())}' sang dynamic.{DynamicHint}";

            case ForEachStatementSyntax forEach when IsDynamicType(model, forEach.Type):
                var collectionType = model.GetTypeInfo(forEach.Expression).Type;
                if (collectionType is not IDynamicTypeSymbol &&
                    !ScriptAllowlist.IsSafeForDynamic(model.GetForEachStatementInfo(forEach).ElementType))
                {
                    return $"Không được duyệt '{Shorten(forEach.Expression.ToString())}' bằng biến dynamic.{DynamicHint}";
                }

                break;

            case AssignmentExpressionSyntax assignment when model.GetSymbolInfo(assignment.Left).Symbol is { IsStatic: true } target &&
                                                            target is IPropertySymbol or IFieldSymbol &&
                                                            target.Locations.Any(l => l.IsInMetadata):
                return $"Không được gán giá trị cho '{target.ContainingType?.Name}.{target.Name}' (trạng thái dùng chung của Office).";
        }

        // Identifiers are TypeSyntax in Roslyn too, so only skip nodes that sit where a type is expected.
        if (node is ExpressionSyntax expression && !(node is TypeSyntax typeNode && SyntaxFacts.IsInTypeOnlyContext(typeNode)))
        {
            var info = model.GetTypeInfo(expression);
            if (info.ConvertedType is IDynamicTypeSymbol && info.Type is not null and not IDynamicTypeSymbol &&
                !ScriptAllowlist.IsSafeForDynamic(info.Type))
            {
                return $"Không được chuyển '{Shorten(expression.ToString())}' ({info.Type.ToDisplayString()}) sang dynamic.{DynamicHint}";
            }
        }

        if (node is not (SimpleNameSyntax or PredefinedTypeSyntax or ObjectCreationExpressionSyntax or
            ImplicitObjectCreationExpressionSyntax or ElementAccessExpressionSyntax))
        {
            return null;
        }

        var symbol = model.GetSymbolInfo(node).Symbol;
        switch (symbol)
        {
            case null or INamespaceSymbol or ILocalSymbol or IParameterSymbol or IRangeVariableSymbol or ILabelSymbol or
                IDiscardSymbol or ITypeParameterSymbol or IAliasSymbol:
                return null;

            case ITypeSymbol type when !ScriptAllowlist.IsAllowedType(type) && !IsTypeMissingReceiver(model, node):
                return $"Kiểu '{type.ToDisplayString()}' không được phép trong Office script.";

            case IMethodSymbol { MethodKind: MethodKind.Constructor } ctor when !ScriptAllowlist.IsAllowedType(ctor.ContainingType):
                return $"Kiểu '{ctor.ContainingType.ToDisplayString()}' không được phép trong Office script.";

            case IMethodSymbol method:
                var reduced = method.ReducedFrom ?? method;
                return ScriptAllowlist.IsAllowedMember(reduced) && method.TypeArguments.All(ScriptAllowlist.IsAllowedType)
                    ? null
                    : $"'{reduced.ContainingType?.Name}.{reduced.Name}' không được phép trong Office script.";

            case IPropertySymbol or IFieldSymbol or IEventSymbol when !ScriptAllowlist.IsAllowedMember(symbol):
                return $"'{symbol.ContainingType?.Name}.{symbol.Name}' không được phép trong Office script.";
        }

        return null;
    }

    /// <summary>The <c>Type</c> in <c>Type.Missing</c> (or System.Type.Missing).</summary>
    private static bool IsTypeMissingReceiver(SemanticModel model, SyntaxNode node)
    {
        // `System.Type.Missing`: the Type identifier is the Name of the inner `System.Type` member access.
        var current = node.Parent is MemberAccessExpressionSyntax qualified && ReferenceEquals(qualified.Name, node)
            ? qualified
            : node;

        return current.Parent is MemberAccessExpressionSyntax access && ReferenceEquals(access.Expression, current) &&
               model.GetSymbolInfo(access).Symbol is { } member && ScriptAllowlist.IsComMissingPlaceholder(member);
    }

    private static bool IsDynamicType(SemanticModel model, TypeSyntax type) =>
        model.GetTypeInfo(type).Type is IDynamicTypeSymbol;

    /// <summary>A search option of a Find object (not its Replacement: replacing is editing).</summary>
    private static bool IsFindOption(SemanticModel model, MemberAccessExpressionSyntax target) =>
        target.Name.Identifier.ValueText != "Replacement" &&
        target.Expression is not MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Replacement" } &&
        IsFindObject(model, target.Expression);

    /// <summary>
    /// <c>x.Find</c> / <c>x.Find.Replacement</c>, or a local initialised with one (<c>dynamic f = rng.Find;</c>) and
    /// never assigned another value.
    /// </summary>
    private static bool IsFindObject(SemanticModel model, ExpressionSyntax expression)
    {
        if (!IsDynamic(model, expression))
        {
            return false;
        }

        switch (expression)
        {
            case MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Find" }:
                return true;
            case MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Replacement" } replacement:
                return replacement.Expression is MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Find" };
            // A top-level script variable is a field of the submission class, a variable inside a block a local.
            case IdentifierNameSyntax id when model.GetSymbolInfo(id).Symbol is (ILocalSymbol or IFieldSymbol) and var local:
                var declarations = local.DeclaringSyntaxReferences;
                if (declarations.Length != 1 ||
                    declarations[0].GetSyntax() is not VariableDeclaratorSyntax { Initializer.Value: MemberAccessExpressionSyntax { Name.Identifier.ValueText: "Find" } })
                {
                    return false;
                }

                // Reassigned later (f = doc.Range()) → no longer known to be a Find object.
                var root = id.SyntaxTree.GetRoot();
                return !root.DescendantNodes().OfType<AssignmentExpressionSyntax>().Any(a =>
                    a.Left is IdentifierNameSyntax left && left.Identifier.ValueText == id.Identifier.ValueText &&
                    SymbolEqualityComparer.Default.Equals(model.GetSymbolInfo(left).Symbol, local));
            default:
                return false;
        }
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
