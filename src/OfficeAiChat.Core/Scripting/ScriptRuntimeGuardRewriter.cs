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

    private readonly SemanticModel _model;

    private ScriptRuntimeGuardRewriter(SemanticModel model)
    {
        _model = model;
    }

    /// <summary>Rewrites the (single) script tree of a compiled script and returns the new source.</summary>
    public static string Rewrite(Compilation compilation)
    {
        ArgumentNullException.ThrowIfNull(compilation);
        var tree = compilation.SyntaxTrees.Last();
        var model = compilation.GetSemanticModel(tree);
        return new ScriptRuntimeGuardRewriter(model).Visit(tree.GetRoot()).ToFullString();
    }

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
            return visited.WithRight(WrapCheck(visited.Right));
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
                    visited.Left,
                    SyntaxFactory.Token(SyntaxKind.EqualsToken).WithLeadingTrivia(SyntaxFactory.Space).WithTrailingTrivia(SyntaxFactory.Space),
                    WrapCheck(combined))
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

        var args = visited.ArgumentList.Arguments;
        var newArgs = new List<ArgumentSyntax>(args.Count);
        foreach (var arg in args)
        {
            var skip = !arg.RefKindKeyword.IsKind(SyntaxKind.None) ||
                       arg.Expression.IsKind(SyntaxKind.NullLiteralExpression) ||
                       arg.Expression.IsKind(SyntaxKind.DefaultLiteralExpression);
            newArgs.Add(skip ? arg : arg.WithExpression(WrapCheck(arg.Expression)));
        }

        return visited.WithArgumentList(
            visited.ArgumentList.WithArguments(SyntaxFactory.SeparatedList(newArgs, args.GetSeparators())));
    }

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

    private static ExpressionSyntax WrapCheck(ExpressionSyntax expression)
    {
        var call = SyntaxFactory.InvocationExpression(
            SyntaxFactory.ParseExpression(CheckCall),
            SyntaxFactory.ArgumentList(SyntaxFactory.SingletonSeparatedList(
                SyntaxFactory.Argument(expression.WithoutTrivia()))));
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
