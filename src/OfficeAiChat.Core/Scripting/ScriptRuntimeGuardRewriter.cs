using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Second, semantic rewrite pass (needs a compiled script):
/// <list type="bullet">
/// <item>every value assigned to a COM (dynamic) member/indexer becomes <c>__ai_guard.Check(value)</c>;
///       <c>x.P += y</c> becomes <c>x.P = __ai_guard.Check(x.P + (y))</c>;</item>
/// <item>every argument of a method call on a COM (dynamic) object is wrapped the same way;</item>
/// <item>expression-bodied lambdas get the Enter/try/finally Exit recursion guard (their void-ness is
///       only known semantically, which is why the syntactic pass skips them).</item>
/// </list>
/// This catches dangerous formulas built at run time, which a static scan of string literals cannot see.
/// Injected code stays on the same lines so compiler error line numbers do not move.
/// </summary>
public sealed class ScriptRuntimeGuardRewriter : CSharpSyntaxRewriter
{
    private const string CheckCall = ScriptExecutionGuard.GlobalName + "." + nameof(ScriptExecutionGuard.Check);
    private const string ArgCall = ScriptExecutionGuard.GlobalName + "." + nameof(ScriptExecutionGuard.Arg);

    private int _callSites;

    private readonly SemanticModel _model;
    private readonly bool _coerceComValues;

    /// <summary>Marks expressions this pass already turned into a <c>__ai_guard.ComX(...)</c> conversion.</summary>
    private static readonly SyntaxAnnotation Coerced = new("ai-com-coerced");

    private ScriptRuntimeGuardRewriter(SemanticModel model, bool coerceComValues)
    {
        _model = model;
        _coerceComValues = coerceComValues;
    }

    /// <summary>Rewrites the (single) script tree of a compiled script and returns the new source.</summary>
    /// <param name="coerceComValues">
    /// Also route casts and implicit conversions of dynamic (COM) values to int/bool/double/string... through the
    /// tolerant <see cref="ComValue"/> helpers, and ==/!=/!/&amp;&amp;/|| on them, so <c>(int)font.Bold</c> works whether
    /// the app returned a bool (Excel) or an int (Word).
    /// </param>
    public static string Rewrite(Compilation compilation, bool coerceComValues = true)
    {
        ArgumentNullException.ThrowIfNull(compilation);
        var tree = compilation.SyntaxTrees.Last();
        var model = compilation.GetSemanticModel(tree);
        return new ScriptRuntimeGuardRewriter(model, coerceComValues).Visit(tree.GetRoot()).ToFullString();
    }

    /// <summary>Guard helper for a conversion of a dynamic value to <paramref name="type"/>, or null for other types.</summary>
    private static string? CoercionHelper(ITypeSymbol? type) => type?.SpecialType switch
    {
        SpecialType.System_Int32 => nameof(ScriptExecutionGuard.ComInt),
        SpecialType.System_Int64 => nameof(ScriptExecutionGuard.ComLong),
        SpecialType.System_Boolean => nameof(ScriptExecutionGuard.ComBool),
        SpecialType.System_Double => nameof(ScriptExecutionGuard.ComDouble),
        SpecialType.System_Single => nameof(ScriptExecutionGuard.ComFloat),
        SpecialType.System_Decimal => nameof(ScriptExecutionGuard.ComDecimal),
        SpecialType.System_String => nameof(ScriptExecutionGuard.ComStr),
        _ => null
    };

    /// <summary><c>__ai_guard.Helper((object)(expr))</c> — the object cast keeps the call statically typed.</summary>
    private static ExpressionSyntax WrapCoerce(string helper, params ExpressionSyntax[] values)
    {
        var args = values.Select(v => SyntaxFactory.Argument(
            SyntaxFactory.CastExpression(
                SyntaxFactory.PredefinedType(SyntaxFactory.Token(SyntaxKind.ObjectKeyword)),
                SyntaxFactory.ParenthesizedExpression(v.WithoutTrivia()))));
        return SyntaxFactory.InvocationExpression(
                SyntaxFactory.ParseExpression(ScriptExecutionGuard.GlobalName + "." + helper),
                SyntaxFactory.ArgumentList(SyntaxFactory.SeparatedList(args)))
            .WithAdditionalAnnotations(Coerced);
    }

    [return: System.Diagnostics.CodeAnalysis.NotNullIfNotNull(nameof(node))]
    public override SyntaxNode? Visit(SyntaxNode? node)
    {
        var visited = base.Visit(node);
        if (!_coerceComValues || node is not ExpressionSyntax expression || visited is not ExpressionSyntax rewritten ||
            rewritten.HasAnnotation(Coerced) || node is CastExpressionSyntax || !IsCoercibleSite(expression))
        {
            return visited;
        }

        // if (shape.HasTable) / while / for / ?: on a dynamic value: the run-time "operator true" rejects -1.
        if (IsConditionOf(expression) && IsDynamic(expression))
        {
            return WrapCoerce(nameof(ScriptExecutionGuard.ComBool), rewritten).WithTriviaFrom(rewritten);
        }

        // An implicit conversion of a dynamic value (int n = doc.X; string s = cell.Value2) happens at run time
        // with C#'s strict rules: make it tolerant.
        var info = _model.GetTypeInfo(expression);
        if (info.Type is not { TypeKind: TypeKind.Dynamic } || info.ConvertedType is null or { TypeKind: TypeKind.Dynamic })
        {
            return visited;
        }

        var helper = CoercionHelper(info.ConvertedType);
        return helper is null ? visited : WrapCoerce(helper, rewritten).WithTriviaFrom(rewritten);
    }

    private static bool IsConditionOf(ExpressionSyntax expression) => expression.Parent switch
    {
        IfStatementSyntax s => s.Condition == expression,
        WhileStatementSyntax s => s.Condition == expression,
        DoStatementSyntax s => s.Condition == expression,
        ForStatementSyntax s => s.Condition == expression,
        ConditionalExpressionSyntax c => c.Condition == expression,
        _ => false
    };

    /// <summary>Positions where an expression may be replaced by a call (not a member name, not an assignment target).</summary>
    private static bool IsCoercibleSite(ExpressionSyntax expression)
    {
        switch (expression.Parent)
        {
            case MemberAccessExpressionSyntax ma when ma.Name == expression:
            case MemberBindingExpressionSyntax:
            case ConditionalAccessExpressionSyntax ca when ca.WhenNotNull == expression:
            case InvocationExpressionSyntax inv when inv.Expression == expression:
            case AssignmentExpressionSyntax asg when asg.Left == expression:
            case ArgumentSyntax arg when !arg.RefKindKeyword.IsKind(SyntaxKind.None):
            case PrefixUnaryExpressionSyntax pre when pre.IsKind(SyntaxKind.PreIncrementExpression) || pre.IsKind(SyntaxKind.PreDecrementExpression):
            case PostfixUnaryExpressionSyntax:
            case RefExpressionSyntax:
                return false;
            default:
                return expression is not (LiteralExpressionSyntax or DeclarationExpressionSyntax or ThrowExpressionSyntax);
        }
    }

    public override SyntaxNode? VisitCastExpression(CastExpressionSyntax node)
    {
        var helper = _coerceComValues && IsDynamic(node.Expression)
            ? CoercionHelper(_model.GetTypeInfo(node.Type).Type)
            : null;
        var visited = (CastExpressionSyntax)base.VisitCastExpression(node)!;
        return helper is null ? visited : WrapCoerce(helper, visited.Expression).WithTriviaFrom(visited);
    }

    public override SyntaxNode? VisitBinaryExpression(BinaryExpressionSyntax node)
    {
        if (!_coerceComValues)
        {
            return base.VisitBinaryExpression(node);
        }

        var leftDynamic = IsDynamic(node.Left);
        var rightDynamic = IsDynamic(node.Right);
        var visited = (BinaryExpressionSyntax)base.VisitBinaryExpression(node)!;
        if (!leftDynamic && !rightDynamic)
        {
            return visited;
        }

        if (node.IsKind(SyntaxKind.EqualsExpression) || node.IsKind(SyntaxKind.NotEqualsExpression))
        {
            // font.Bold == -1 / == true: Excel returns a bool, Word an int — compare by truthiness, not by type.
            var other = leftDynamic ? node.Right : node.Left;
            if ((leftDynamic && rightDynamic) || IsNumericOrBool(other))
            {
                ExpressionSyntax eq = WrapCoerce(nameof(ScriptExecutionGuard.ComEq), visited.Left, visited.Right);
                if (node.IsKind(SyntaxKind.NotEqualsExpression))
                {
                    eq = SyntaxFactory.PrefixUnaryExpression(SyntaxKind.LogicalNotExpression, eq).WithAdditionalAnnotations(Coerced);
                }

                return eq.WithTriviaFrom(visited);
            }

            return visited;
        }

        if (node.IsKind(SyntaxKind.LogicalAndExpression) || node.IsKind(SyntaxKind.LogicalOrExpression))
        {
            // shape.HasTable && ...: an int -1 has no operator true at run time.
            var left = leftDynamic ? AsBool(visited.Left) : visited.Left;
            var right = rightDynamic ? AsBool(visited.Right) : visited.Right;
            return visited.WithLeft(left).WithRight(right);
        }

        return visited;
    }

    public override SyntaxNode? VisitPrefixUnaryExpression(PrefixUnaryExpressionSyntax node)
    {
        var operandDynamic = _coerceComValues && node.IsKind(SyntaxKind.LogicalNotExpression) && IsDynamic(node.Operand);
        var visited = (PrefixUnaryExpressionSyntax)base.VisitPrefixUnaryExpression(node)!;
        return operandDynamic && !visited.Operand.HasAnnotation(Coerced)
            ? visited.WithOperand(AsBool(visited.Operand))
            : visited;
    }

    private static ExpressionSyntax AsBool(ExpressionSyntax expression) =>
        expression.HasAnnotation(Coerced)
            ? expression
            : WrapCoerce(nameof(ScriptExecutionGuard.ComBool), expression).WithTriviaFrom(expression);

    private bool IsNumericOrBool(ExpressionSyntax expression) =>
        _model.GetTypeInfo(expression).Type?.SpecialType is
            SpecialType.System_Boolean or SpecialType.System_Int32 or SpecialType.System_Int64 or SpecialType.System_Int16 or
            SpecialType.System_Byte or SpecialType.System_Double or SpecialType.System_Single or SpecialType.System_Decimal;

    public override SyntaxNode? VisitAssignmentExpression(AssignmentExpressionSyntax node)
    {
        var isComTarget = IsDynamicMemberTarget(node.Left);
        var visited = (AssignmentExpressionSyntax)base.VisitAssignmentExpression(node)!;
        if (!isComTarget)
        {
            return visited;
        }

        if (node.IsKind(SyntaxKind.SimpleAssignmentExpression))
        {
            return visited
                .WithLeft(WrapReceiver(visited.Left))
                .WithRight(WrapCheck(visited.Right, MemberName(node.Left)));
        }

        if (node.IsKind(SyntaxKind.AddAssignmentExpression))
        {
            // x.P += y  ->  x.P = __ai_guard.Check(x.P + (y)) so the concatenated result is checked.
            var combined = SyntaxFactory.BinaryExpression(
                SyntaxKind.AddExpression,
                visited.Left.WithoutTrivia(),
                SyntaxFactory.Token(SyntaxKind.PlusToken).WithLeadingTrivia(SyntaxFactory.Space).WithTrailingTrivia(SyntaxFactory.Space),
                SyntaxFactory.ParenthesizedExpression(visited.Right.WithoutTrivia()));
            return SyntaxFactory.AssignmentExpression(
                    SyntaxKind.SimpleAssignmentExpression,
                    WrapReceiver(visited.Left),
                    SyntaxFactory.Token(SyntaxKind.EqualsToken).WithLeadingTrivia(SyntaxFactory.Space).WithTrailingTrivia(SyntaxFactory.Space),
                    WrapCheck(combined, MemberName(node.Left)))
                .WithTriviaFrom(visited);
        }

        return visited;
    }

    public override SyntaxNode? VisitInvocationExpression(InvocationExpressionSyntax node)
    {
        var isComCall = node.Expression is MemberAccessExpressionSyntax ma && IsDynamic(ma.Expression);
        var visited = (InvocationExpressionSyntax)base.VisitInvocationExpression(node)!;
        if (!isComCall)
        {
            return visited;
        }

        // "Receiver.Method" lets the guard apply per-method rules (file paths, Word field types, hyperlinks).
        var member = (MemberAccessExpressionSyntax)node.Expression;
        var call = $"{RightmostName(member.Expression)}.{member.Name.Identifier.ValueText}";
        var site = ++_callSites;
        var args = visited.ArgumentList.Arguments;
        var newArgs = new List<ArgumentSyntax>(args.Count);
        for (var i = 0; i < args.Count; i++)
        {
            var arg = args[i];
            var skip = !arg.RefKindKeyword.IsKind(SyntaxKind.None) ||
                       arg.Expression.IsKind(SyntaxKind.NullLiteralExpression) ||
                       arg.Expression.IsKind(SyntaxKind.DefaultLiteralExpression);
            newArgs.Add(skip ? arg : arg.WithExpression(WrapArg(site, call, i, arg.Expression)));
        }

        // The receiver goes through __ai_guard.Target so the adapter knows what the call acts on (original-data
        // guard: a failed write is traced to its sheet; Delete/rename of an original sheet is stopped beforehand).
        var visitedMember = (MemberAccessExpressionSyntax)visited.Expression;
        return visited
            .WithExpression(visitedMember.WithExpression(WrapTarget(visitedMember.Expression, member.Name.Identifier.ValueText)))
            .WithArgumentList(visited.ArgumentList.WithArguments(SyntaxFactory.SeparatedList(newArgs, args.GetSeparators())));
    }

    private const string TargetCall = ScriptExecutionGuard.GlobalName + "." + nameof(ScriptExecutionGuard.Target);

    /// <summary><c>__ai_guard.Target(receiver, "Member")</c> on one line, keeping the receiver's trivia.</summary>
    private static ExpressionSyntax WrapTarget(ExpressionSyntax receiver, string member) =>
        SyntaxFactory.InvocationExpression(
                SyntaxFactory.ParseExpression(TargetCall),
                SyntaxFactory.ArgumentList(SyntaxFactory.SeparatedList(new[]
                {
                    SyntaxFactory.Argument(receiver.WithoutTrivia()),
                    SyntaxFactory.Argument(SyntaxFactory.LiteralExpression(SyntaxKind.StringLiteralExpression, SyntaxFactory.Literal(member)))
                })))
            .WithTriviaFrom(receiver);

    /// <summary>The assignment target with its COM receiver routed through __ai_guard.Target.</summary>
    private static ExpressionSyntax WrapReceiver(ExpressionSyntax left) => left switch
    {
        // The plain member name ("Name", "Value2"): the host matches it, unlike the "Receiver.Member" form of Check.
        MemberAccessExpressionSyntax ma => ma.WithExpression(WrapTarget(ma.Expression, ma.Name.Identifier.ValueText)),
        ElementAccessExpressionSyntax ea => ea.WithExpression(WrapTarget(ea.Expression, "Item")),
        _ => left
    };

    public override SyntaxNode? VisitSimpleLambdaExpression(SimpleLambdaExpressionSyntax node)
    {
        var returnsVoid = LambdaReturnsVoid(node);
        var visited = (SimpleLambdaExpressionSyntax)base.VisitSimpleLambdaExpression(node)!;
        return visited.ExpressionBody is { } body && returnsVoid is not null
            ? visited.WithExpressionBody(null).WithBlock(WrapExpressionBody(body, returnsVoid.Value))
            : visited;
    }

    public override SyntaxNode? VisitParenthesizedLambdaExpression(ParenthesizedLambdaExpressionSyntax node)
    {
        var returnsVoid = LambdaReturnsVoid(node);
        var visited = (ParenthesizedLambdaExpressionSyntax)base.VisitParenthesizedLambdaExpression(node)!;
        return visited.ExpressionBody is { } body && returnsVoid is not null
            ? visited.WithExpressionBody(null).WithBlock(WrapExpressionBody(body, returnsVoid.Value))
            : visited;
    }

    private bool? LambdaReturnsVoid(LambdaExpressionSyntax lambda)
    {
        if (lambda.ExpressionBody is null)
        {
            return null;
        }

        // Expression trees (IQueryable) cannot contain blocks; leave them alone.
        var converted = _model.GetTypeInfo(lambda).ConvertedType;
        if (converted is INamedTypeSymbol { Name: "Expression" })
        {
            return null;
        }

        return _model.GetSymbolInfo(lambda).Symbol is IMethodSymbol method ? method.ReturnsVoid : null;
    }

    private static BlockSyntax WrapExpressionBody(ExpressionSyntax body, bool returnsVoid)
    {
        var expression = body.WithoutTrivia();
        StatementSyntax inner = returnsVoid
            ? SyntaxFactory.ExpressionStatement(expression)
            : SyntaxFactory.ReturnStatement(expression.WithLeadingTrivia(SyntaxFactory.Space));
        return ScriptGuardRewriter.WrapDepth(SyntaxFactory.Block(inner))
            .WithLeadingTrivia(body.GetLeadingTrivia())
            .WithTrailingTrivia(body.GetTrailingTrivia());
    }

    private static ExpressionSyntax WrapArg(int site, string call, int index, ExpressionSyntax expression)
    {
        var invocation = SyntaxFactory.InvocationExpression(
            SyntaxFactory.ParseExpression(ArgCall),
            SyntaxFactory.ArgumentList(SyntaxFactory.SeparatedList(new[]
            {
                SyntaxFactory.Argument(SyntaxFactory.LiteralExpression(SyntaxKind.NumericLiteralExpression, SyntaxFactory.Literal(site))),
                SyntaxFactory.Argument(SyntaxFactory.LiteralExpression(SyntaxKind.StringLiteralExpression, SyntaxFactory.Literal(call))),
                SyntaxFactory.Argument(SyntaxFactory.LiteralExpression(SyntaxKind.NumericLiteralExpression, SyntaxFactory.Literal(index))),
                SyntaxFactory.Argument(expression.WithoutTrivia())
            })));
        return invocation.WithTriviaFrom(expression);
    }

    private static string RightmostName(ExpressionSyntax expression) => expression switch
    {
        MemberAccessExpressionSyntax ma => ma.Name.Identifier.ValueText,
        IdentifierNameSyntax id => id.Identifier.ValueText,
        InvocationExpressionSyntax inv => RightmostName(inv.Expression),
        ElementAccessExpressionSyntax ea => RightmostName(ea.Expression),
        ParenthesizedExpressionSyntax p => RightmostName(p.Expression),
        _ => string.Empty
    };

    /// <summary>"Receiver.Member" for x.Receiver.Member = v, "Receiver[]" for x.Receiver[i] = v.</summary>
    private static string MemberName(ExpressionSyntax target) => target switch
    {
        MemberAccessExpressionSyntax ma => $"{RightmostName(ma.Expression)}.{ma.Name.Identifier.ValueText}",
        ElementAccessExpressionSyntax ea => $"{RightmostName(ea.Expression)}[]",
        _ => string.Empty
    };

    private static ExpressionSyntax WrapCheck(ExpressionSyntax expression, string member)
    {
        var call = SyntaxFactory.InvocationExpression(
            SyntaxFactory.ParseExpression(CheckCall),
            SyntaxFactory.ArgumentList(SyntaxFactory.SeparatedList(new[]
            {
                SyntaxFactory.Argument(expression.WithoutTrivia()),
                SyntaxFactory.Argument(SyntaxFactory.LiteralExpression(SyntaxKind.StringLiteralExpression, SyntaxFactory.Literal(member)))
            })));
        return call.WithTriviaFrom(expression);
    }

    private bool IsDynamicMemberTarget(ExpressionSyntax target)
    {
        return target switch
        {
            MemberAccessExpressionSyntax ma => IsDynamic(ma.Expression),
            ElementAccessExpressionSyntax ea => IsDynamic(ea.Expression),
            _ => false
        };
    }

    private bool IsDynamic(ExpressionSyntax expression)
    {
        return _model.GetTypeInfo(expression).Type is { TypeKind: TypeKind.Dynamic };
    }
}
