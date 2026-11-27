using Microsoft.CodeAnalysis;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// The .NET surface an AI-generated Office script may use. Everything else is refused by
/// <see cref="OfficeScriptSecurityValidator.ValidateSemantic"/>: the check runs on the symbols the compiler resolved,
/// so renaming, aliasing or reflection tricks cannot reach a type that is not listed here.
/// Office itself is reached only through the dynamic COM globals (app/doc/selection/targetRange) and the toolkits.
/// </summary>
public static class ScriptAllowlist
{
    /// <summary>Namespaces whose public types are all allowed (minus <see cref="DeniedTypes"/>).</summary>
    private static readonly HashSet<string> AllowedNamespaces = new(StringComparer.Ordinal)
    {
        "System.Collections",
        "System.Collections.Generic",
        "System.Collections.ObjectModel",
        "System.Linq",
        "System.Globalization",
        "System.Text.RegularExpressions"
    };

    private static readonly HashSet<string> DeniedTypes = new(StringComparer.Ordinal)
    {
        "System.Linq.Queryable",
        "System.Linq.EnumerableQuery`1",
        "System.Linq.EnumerableExecutor`1",
        "System.Linq.ParallelEnumerable",
        "System.Linq.ParallelQuery",
        "System.Linq.ParallelQuery`1",
        "System.Linq.IQueryable",
        "System.Linq.IQueryable`1",
        "System.Linq.IQueryProvider"
    };

    /// <summary>Individually allowed types (metadata names, generic arity as `N).</summary>
    private static readonly HashSet<string> AllowedTypes = new(StringComparer.Ordinal)
    {
        // Primitives and basic values
        "System.Object", "System.String", "System.Char", "System.Boolean", "System.Byte", "System.SByte",
        "System.Int16", "System.UInt16", "System.Int32", "System.UInt32", "System.Int64", "System.UInt64",
        "System.Single", "System.Double", "System.Decimal", "System.Void", "System.Enum", "System.ValueType",
        "System.Nullable", "System.Nullable`1", "System.Array", "System.Index", "System.Range",
        "System.Span`1", "System.ReadOnlySpan`1", "System.MemoryExtensions", "System.FormattableString",
        // Math, conversion, dates, text helpers
        "System.Math", "System.MathF", "System.Convert", "System.BitConverter", "System.Random", "System.Guid",
        "System.DateTime", "System.DateTimeOffset", "System.TimeSpan", "System.DateOnly", "System.TimeOnly",
        "System.DayOfWeek", "System.DateTimeKind", "System.MidpointRounding",
        "System.StringComparer", "System.StringComparison", "System.StringSplitOptions", "System.CharEnumerator",
        "System.Text.StringBuilder", "System.Text.Encoding", "System.Text.NormalizationForm", "System.Text.Rune",
        "System.Dynamic.ExpandoObject",
        // Tuples and delegates (Invoke only: Delegate.Method/Target/DynamicInvoke live on System.Delegate)
        "System.Tuple", "System.ValueTuple",
        "System.Action", "System.Predicate`1", "System.Comparison`1", "System.Converter`2",
        // Interfaces
        "System.IDisposable", "System.IComparable", "System.IComparable`1", "System.IEquatable`1",
        "System.IFormattable", "System.IFormatProvider", "System.IConvertible",
        // Exceptions a script may throw or catch
        "System.Exception", "System.ArgumentException", "System.ArgumentNullException",
        "System.ArgumentOutOfRangeException", "System.InvalidOperationException", "System.FormatException",
        "System.NotSupportedException", "System.NotImplementedException", "System.IndexOutOfRangeException",
        "System.DivideByZeroException", "System.OverflowException", "System.InvalidCastException",
        "System.NullReferenceException", "System.TimeoutException", "System.InsufficientExecutionStackException",
        // Script globals and toolkits
        "OfficeAiChat.Adapters.Scripting.OfficeScriptGlobals",
        "OfficeAiChat.Adapters.Scripting.ExcelScriptToolkit",
        "OfficeAiChat.Adapters.Scripting.WordScriptToolkit",
        "OfficeAiChat.Adapters.Scripting.PowerPointScriptToolkit",
        "OfficeAiChat.Core.Scripting.ScriptExecutionGuard"
    };

    /// <summary>Members of allowed types that still lead to reflection or runtime internals.</summary>
    private static readonly HashSet<string> DeniedMembers = new(StringComparer.Ordinal)
    {
        "System.Object.GetType",
        "System.Object.MemberwiseClone",
        "System.Exception.TargetSite",
        "System.Exception.GetType",
        "System.Array.CreateInstance",
        "System.Array.CreateInstanceFromArrayType",
        "System.Enum.GetUnderlyingType",
        "System.Convert.ChangeType",
        "System.Guid.TryWriteBytes"
    };

    static ScriptAllowlist()
    {
        for (var arity = 1; arity <= 17; arity++)
        {
            AllowedTypes.Add($"System.Func`{arity}");
            AllowedTypes.Add($"System.Action`{arity}");
        }

        for (var arity = 1; arity <= 8; arity++)
        {
            AllowedTypes.Add($"System.Tuple`{arity}");
            AllowedTypes.Add($"System.ValueTuple`{arity}");
        }
    }

    /// <summary>Metadata name like <c>System.Collections.Generic.List`1</c> (nested types use '+').</summary>
    public static string MetadataName(INamedTypeSymbol type)
    {
        var name = type.MetadataName;
        for (var outer = type.ContainingType; outer is not null; outer = outer.ContainingType)
        {
            name = outer.MetadataName + "+" + name;
        }

        var ns = type.ContainingNamespace is { IsGlobalNamespace: false } n ? n.ToDisplayString() + "." : string.Empty;
        return ns + name;
    }

    public static bool IsAllowedType(ITypeSymbol? type)
    {
        switch (type)
        {
            case null:
                return true;
            case IArrayTypeSymbol array:
                return IsAllowedType(array.ElementType);
            case IPointerTypeSymbol or IFunctionPointerTypeSymbol:
                return false;
            case ITypeParameterSymbol or IDynamicTypeSymbol or IErrorTypeSymbol:
                return true;
            case INamedTypeSymbol named:
                if (named.IsAnonymousType || IsDeclaredInScript(named))
                {
                    return true;
                }

                if (named.IsTupleType)
                {
                    return named.TupleElements.All(e => IsAllowedType(e.Type));
                }

                var definition = named.OriginalDefinition;
                if (definition.ContainingType is { } outer)
                {
                    // Nested types (List<T>.Enumerator, Dictionary<K,V>.KeyCollection...) follow their outer type.
                    return IsAllowedType(outer) && named.TypeArguments.All(IsAllowedType);
                }

                var fullName = MetadataName(definition);
                if (DeniedTypes.Contains(fullName))
                {
                    return false;
                }

                var ns = definition.ContainingNamespace?.ToDisplayString() ?? string.Empty;
                var allowed = AllowedTypes.Contains(fullName) || AllowedNamespaces.Contains(ns);
                return allowed && named.TypeArguments.All(IsAllowedType);
            default:
                return false;
        }
    }

    /// <summary>True when the member may be used: its type is allowed, it is not denied, and it does not hand out reflection objects.</summary>
    /// <summary>
    /// <c>Type.Missing</c>: the standard "omit this optional COM argument" placeholder. It is a plain object field,
    /// so allowing it does not expose any other member of System.Type.
    /// </summary>
    public static bool IsComMissingPlaceholder(ISymbol member) =>
        member is IFieldSymbol { Name: "Missing", IsStatic: true } field &&
        field.ContainingType is { } t && MetadataName(t) == "System.Type";

    public static bool IsAllowedMember(ISymbol member)
    {
        if (IsDeclaredInScript(member) || IsComMissingPlaceholder(member))
        {
            return true;
        }

        var containing = member.ContainingType;
        if (containing is not null && !IsAllowedType(containing))
        {
            return false;
        }

        var original = member.OriginalDefinition;
        var owner = original.ContainingType is { } t ? MetadataName(t) : string.Empty;
        if (DeniedMembers.Contains(owner + "." + original.Name))
        {
            return false;
        }

        var exposed = member switch
        {
            IMethodSymbol m => m.ReturnType,
            IPropertySymbol p => p.Type,
            IFieldSymbol f => f.Type,
            IEventSymbol e => e.Type,
            _ => null
        };
        return !IsReflectionType(exposed);
    }

    /// <summary>System.Type, anything in System.Reflection, delegates' base types and the like.</summary>
    public static bool IsReflectionType(ITypeSymbol? type)
    {
        if (type is IArrayTypeSymbol array)
        {
            return IsReflectionType(array.ElementType);
        }

        if (type is not INamedTypeSymbol named)
        {
            return false;
        }

        var ns = named.ContainingNamespace?.ToDisplayString() ?? string.Empty;
        var name = MetadataName(named.OriginalDefinition);
        return name is "System.Type" or "System.Delegate" or "System.MulticastDelegate" or "System.RuntimeTypeHandle"
                   or "System.RuntimeMethodHandle" or "System.RuntimeFieldHandle" or "System.AppDomain" ||
               ns.StartsWith("System.Reflection", StringComparison.Ordinal) ||
               ns.StartsWith("System.Runtime", StringComparison.Ordinal);
    }

    /// <summary>
    /// Values a script may turn into <c>dynamic</c>. Only COM objects (already dynamic) and plain values qualify:
    /// a .NET object made dynamic would bypass the compile-time check (late-bound members are not resolved here).
    /// </summary>
    public static bool IsSafeForDynamic(ITypeSymbol? type)
    {
        switch (type)
        {
            case null or IDynamicTypeSymbol:
                return true;
            case IArrayTypeSymbol array:
                return IsSafeForDynamic(array.ElementType);
            case INamedTypeSymbol named:
                if (named.TypeKind == TypeKind.Enum)
                {
                    return true;
                }

                if (named.IsTupleType)
                {
                    return named.TupleElements.All(e => IsSafeForDynamic(e.Type));
                }

                if (named.OriginalDefinition.SpecialType == SpecialType.System_Nullable_T)
                {
                    return IsSafeForDynamic(named.TypeArguments[0]);
                }

                return named.SpecialType is SpecialType.System_String or SpecialType.System_Boolean or SpecialType.System_Char
                    or SpecialType.System_Byte or SpecialType.System_SByte or SpecialType.System_Int16 or SpecialType.System_UInt16
                    or SpecialType.System_Int32 or SpecialType.System_UInt32 or SpecialType.System_Int64 or SpecialType.System_UInt64
                    or SpecialType.System_Single or SpecialType.System_Double or SpecialType.System_Decimal or SpecialType.System_DateTime;
            default:
                return false;
        }
    }

    private static bool IsDeclaredInScript(ISymbol symbol) =>
        symbol.Locations.Length > 0 && symbol.Locations.All(l => l.IsInSource);
}
