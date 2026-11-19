using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace OfficeAiChat.Core.Scripting;

/// <summary>
/// Rewrites a validated script so every loop body starts with <c>__ai_guard.Tick();</c> and every
/// local function / block lambda is wrapped in <c>__ai_guard.Enter(); try { ... } finally { __ai_guard.Exit(); }</c>.
/// Injected code is placed on existing lines (no new line breaks) so compiler error line numbers are unchanged.
/// </summary>
public sealed class ScriptGuardRewriter : CSharpSyntaxRewriter
{
    private static readonly CSharpParseOptions ScriptParseOptions =
        new(LanguageVersion.Latest, kind: SourceCodeKind.Script);

    public static string Rewrite(string scriptCode)
    {
        var tree = CSharpSyntaxTree.ParseText(scriptCode, ScriptParseOptions);
        var rewritten = new ScriptGuardRewriter().Visit(tree.GetRoot());
        return rewritten.ToFullString();
    }

    public override SyntaxNode? VisitWhileStatement(WhileStatementSyntax node)
    {
        var visited = (WhileStatementSyntax)base.VisitWhileStatement(node)!;
        return visited.WithStatement(PrependTick(visited.Statement));
    }

    public override SyntaxNode? VisitDoStatement(DoStatementSyntax node)
    {
        var visited = (DoStatementSyntax)base.VisitDoStatement(node)!;
        return visited.WithStatement(PrependTick(visited.Statement));
    }

    public override SyntaxNode? VisitForStatement(ForStatementSyntax node)
    {
        var visited = (ForStatementSyntax)base.VisitForStatement(node)!;
        return visited.WithStatement(PrependTick(visited.Statement));
    }

    public override SyntaxNode? VisitForEachStatement(ForEachStatementSyntax node)
    {
        var visited = (ForEachStatementSyntax)base.VisitForEachStatement(node)!;
        return visited.WithStatement(PrependTick(visited.Statement));
    }

    public override SyntaxNode? VisitForEachVariableStatement(ForEachVariableStatementSyntax node)
    {
        var visited = (ForEachVariableStatementSyntax)base.VisitForEachVariableStatement(node)!;
        return visited.WithStatement(PrependTick(visited.Statement));
    }

    public override SyntaxNode? VisitLocalFunctionStatement(LocalFunctionStatementSyntax node)
    {
        var visited = (LocalFunctionStatementSyntax)base.VisitLocalFunctionStatement(node)!;
        if (visited.Body is not null)
        {
            return visited.WithBody(WrapDepth(visited.Body));
        }

        if (visited.ExpressionBody is not null)
        {
            return visited
                .WithExpressionBody(null)
                .WithSemicolonToken(default)
                .WithBody(WrapExpressionBody(visited.ReturnType, visited.ExpressionBody, visited.SemicolonToken));
        }

        return visited;
    }

    /// <summary>Top-level script functions (and methods of script classes) parse as methods, not local functions.</summary>
    public override SyntaxNode? VisitMethodDeclaration(MethodDeclarationSyntax node)
    {
        var visited = (MethodDeclarationSyntax)base.VisitMethodDeclaration(node)!;
        if (visited.Body is not null)
        {
            return visited.WithBody(WrapDepth(visited.Body));
        }

        if (visited.ExpressionBody is not null)
        {
            return visited
                .WithExpressionBody(null)
                .WithSemicolonToken(default)
                .WithBody(WrapExpressionBody(visited.ReturnType, visited.ExpressionBody, visited.SemicolonToken));
        }

        return visited;
    }

    private static BlockSyntax WrapExpressionBody(TypeSyntax returnType, ArrowExpressionClauseSyntax body, SyntaxToken semicolon)
    {
        var isVoid = returnType is PredefinedTypeSyntax p && p.Keyword.IsKind(SyntaxKind.VoidKeyword);
        var expression = body.Expression.WithoutTrivia();
        var inner = isVoid
            ? (StatementSyntax)SyntaxFactory.ExpressionStatement(expression)
            : SyntaxFactory.ReturnStatement(expression.WithLeadingTrivia(SyntaxFactory.Space));
        return WrapDepth(SyntaxFactory.Block(inner))
            .WithLeadingTrivia(SyntaxFactory.Space)
            .WithTrailingTrivia(semicolon.TrailingTrivia);
    }

    public override SyntaxNode? VisitParenthesizedLambdaExpression(ParenthesizedLambdaExpressionSyntax node)
    {
        var visited = (ParenthesizedLambdaExpressionSyntax)base.VisitParenthesizedLambdaExpression(node)!;
        return visited.Block is not null ? visited.WithBlock(WrapDepth(visited.Block)) : visited;
    }

    public override SyntaxNode? VisitSimpleLambdaExpression(SimpleLambdaExpressionSyntax node)
    {
        var visited = (SimpleLambdaExpressionSyntax)base.VisitSimpleLambdaExpression(node)!;
        return visited.Block is not null ? visited.WithBlock(WrapDepth(visited.Block)) : visited;
    }

    private static StatementSyntax GuardCall(string method)
    {
        return SyntaxFactory.ParseStatement($"{ScriptExecutionGuard.GlobalName}.{method}(); ");
    }

    private static StatementSyntax PrependTick(StatementSyntax body)
    {
        if (body is BlockSyntax block)
        {
            return block.WithStatements(block.Statements.Insert(0, GuardCall(nameof(ScriptExecutionGuard.Tick))));
        }

        // `while (x) stmt;` -> `while (x) { __ai_guard.Tick(); stmt; }` keeping the original trivia.
        return SyntaxFactory.Block(
                SyntaxFactory.Token(SyntaxKind.OpenBraceToken).WithTrailingTrivia(SyntaxFactory.Space),
                SyntaxFactory.List(new[] { GuardCall(nameof(ScriptExecutionGuard.Tick)), body.WithoutTrivia() }),
                SyntaxFactory.Token(SyntaxKind.CloseBraceToken).WithLeadingTrivia(SyntaxFactory.Space))
            .WithLeadingTrivia(body.GetLeadingTrivia())
            .WithTrailingTrivia(body.GetTrailingTrivia());
    }

    internal static BlockSyntax WrapDepth(BlockSyntax body)
    {
        var tryStatement = SyntaxFactory.TryStatement(
                SyntaxFactory.Token(SyntaxKind.TryKeyword).WithTrailingTrivia(SyntaxFactory.Space),
                body.WithoutTrivia(),
                default,
                SyntaxFactory.FinallyClause(
                    SyntaxFactory.Token(SyntaxKind.FinallyKeyword).WithLeadingTrivia(SyntaxFactory.Space).WithTrailingTrivia(SyntaxFactory.Space),
                    SyntaxFactory.Block(
                        SyntaxFactory.Token(SyntaxKind.OpenBraceToken).WithTrailingTrivia(SyntaxFactory.Space),
                        SyntaxFactory.SingletonList(GuardCall(nameof(ScriptExecutionGuard.Exit))),
                        SyntaxFactory.Token(SyntaxKind.CloseBraceToken))));

        return SyntaxFactory.Block(
                SyntaxFactory.Token(SyntaxKind.OpenBraceToken).WithTrailingTrivia(SyntaxFactory.Space),
                SyntaxFactory.List(new[] { GuardCall(nameof(ScriptExecutionGuard.Enter)), tryStatement }),
                SyntaxFactory.Token(SyntaxKind.CloseBraceToken).WithLeadingTrivia(SyntaxFactory.Space))
            .WithLeadingTrivia(body.GetLeadingTrivia())
            .WithTrailingTrivia(body.GetTrailingTrivia());
    }
}
