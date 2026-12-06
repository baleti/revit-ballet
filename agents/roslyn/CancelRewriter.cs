using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;

namespace RevitBallet.Engines.Roslyn
{
    /// <summary>
    /// The cancellation point the rewriter inserts into scripts. A job's token is set before the script runs; when the host cancels the job
    /// (DELETE /v1/jobs/{id}, a timeout) the next check throws <see cref="OperationCanceledException"/> and the script unwinds normally:
    /// finally blocks run and a Transaction in a using block rolls back. Nothing is aborted from outside.
    /// </summary>
    public static class CancelGuard
    {
        private static CancellationToken token;

        public static void Set(CancellationToken t) { token = t; }
        public static void Check() { token.ThrowIfCancellationRequested(); }
    }

    /// <summary>
    /// Makes every script cancellable without the author doing anything: a <c>CancelGuard.Check()</c> goes at the top of every loop body,
    /// method, local function, lambda and catch block (a catch block, so a script that swallows exceptions cannot swallow the cancellation).
    /// Insertions never add a line break, so compiler line numbers still match the script the caller sent.
    /// </summary>
    internal sealed class CancelRewriter : CSharpSyntaxRewriter
    {
        internal const string CheckCall = "global::RevitBallet.Engines.Roslyn.CancelGuard.Check();";

        private readonly HashSet<int> voidLambdas;   // ordinals (document order) of expression-bodied lambdas to rewrite as a statement, not a return
        private int lambdaOrdinal = -1;
        public int Inserted;

        private CancelRewriter(HashSet<int> voidLambdas) { this.voidLambdas = voidLambdas; }

        public sealed class Result { public string Text; public int Inserted; }

        public static Result Rewrite(string code, HashSet<int> voidLambdas = null)
        {
            var tree = CSharpSyntaxTree.ParseText(code, new CSharpParseOptions(kind: SourceCodeKind.Script));
            var rw = new CancelRewriter(voidLambdas ?? new HashSet<int>());
            var root = rw.Visit(tree.GetRoot());
            return new Result { Text = rw.Inserted == 0 ? code : root.ToFullString(), Inserted = rw.Inserted };
        }

        /// <summary>Ordinal of the lambda enclosing a position of a rewritten script (the rewriter never adds or removes lambdas, so ordinals match the original).</summary>
        public static int LambdaOrdinalAt(string rewritten, int position)
        {
            var root = CSharpSyntaxTree.ParseText(rewritten, new CSharpParseOptions(kind: SourceCodeKind.Script)).GetRoot();
            var lambdas = root.DescendantNodes().OfType<LambdaExpressionSyntax>().ToList();
            var tok = root.FindToken(Math.Min(position, Math.Max(0, rewritten.Length - 1)));
            var node = tok.Parent == null ? null : tok.Parent.AncestorsAndSelf().OfType<LambdaExpressionSyntax>().FirstOrDefault();
            return node == null ? -1 : lambdas.IndexOf(node);
        }

        private StatementSyntax Check()
        {
            Inserted++;
            return SyntaxFactory.ParseStatement(CheckCall + " ");
        }

        private BlockSyntax WithCheck(BlockSyntax b) { return b == null ? null : b.WithStatements(b.Statements.Insert(0, Check())); }

        private StatementSyntax InBlock(StatementSyntax body)
        {
            var b = body as BlockSyntax;
            if (b != null) return WithCheck(b);
            Inserted++;
            return SyntaxFactory.ParseStatement("{ " + CheckCall + " " + body.ToFullString() + " }");
        }

        public override SyntaxNode VisitForStatement(ForStatementSyntax node) { var n = (ForStatementSyntax)base.VisitForStatement(node); return n.WithStatement(InBlock(n.Statement)); }
        public override SyntaxNode VisitForEachStatement(ForEachStatementSyntax node) { var n = (ForEachStatementSyntax)base.VisitForEachStatement(node); return n.WithStatement(InBlock(n.Statement)); }
        public override SyntaxNode VisitForEachVariableStatement(ForEachVariableStatementSyntax node) { var n = (ForEachVariableStatementSyntax)base.VisitForEachVariableStatement(node); return n.WithStatement(InBlock(n.Statement)); }
        public override SyntaxNode VisitWhileStatement(WhileStatementSyntax node) { var n = (WhileStatementSyntax)base.VisitWhileStatement(node); return n.WithStatement(InBlock(n.Statement)); }
        public override SyntaxNode VisitDoStatement(DoStatementSyntax node) { var n = (DoStatementSyntax)base.VisitDoStatement(node); return n.WithStatement(InBlock(n.Statement)); }

        public override SyntaxNode VisitCatchClause(CatchClauseSyntax node) { var n = (CatchClauseSyntax)base.VisitCatchClause(node); return n.WithBlock(WithCheck(n.Block)); }

        public override SyntaxNode VisitMethodDeclaration(MethodDeclarationSyntax node)
        {
            var n = (MethodDeclarationSyntax)base.VisitMethodDeclaration(node);
            return n.Body != null ? n.WithBody(WithCheck(n.Body)) : n;
        }

        public override SyntaxNode VisitLocalFunctionStatement(LocalFunctionStatementSyntax node)
        {
            var n = (LocalFunctionStatementSyntax)base.VisitLocalFunctionStatement(node);
            return n.Body != null ? n.WithBody(WithCheck(n.Body)) : n;
        }

        public override SyntaxNode VisitConstructorDeclaration(ConstructorDeclarationSyntax node)
        {
            var n = (ConstructorDeclarationSyntax)base.VisitConstructorDeclaration(node);
            return n.Body != null ? n.WithBody(WithCheck(n.Body)) : n;
        }

        public override SyntaxNode VisitAnonymousMethodExpression(AnonymousMethodExpressionSyntax node)
        {
            var n = (AnonymousMethodExpressionSyntax)base.VisitAnonymousMethodExpression(node);
            var b = n.Body as BlockSyntax;
            return b != null ? n.WithBody(WithCheck(b)) : n;
        }

        public override SyntaxNode VisitSimpleLambdaExpression(SimpleLambdaExpressionSyntax node)
        {
            int ordinal = ++lambdaOrdinal;
            var n = (SimpleLambdaExpressionSyntax)base.VisitSimpleLambdaExpression(node);
            var body = LambdaBody(n.Body, ordinal);
            return body == null ? (SyntaxNode)n : n.WithBody(body);
        }

        public override SyntaxNode VisitParenthesizedLambdaExpression(ParenthesizedLambdaExpressionSyntax node)
        {
            int ordinal = ++lambdaOrdinal;
            var n = (ParenthesizedLambdaExpressionSyntax)base.VisitParenthesizedLambdaExpression(node);
            var body = LambdaBody(n.Body, ordinal);
            return body == null ? (SyntaxNode)n : n.WithBody(body);
        }

        private CSharpSyntaxNode LambdaBody(CSharpSyntaxNode body, int ordinal)
        {
            var b = body as BlockSyntax;
            if (b != null) return WithCheck(b);
            var e = body as ExpressionSyntax;
            if (e == null || e is ThrowExpressionSyntax) return null;
            Inserted++;
            // x => expr  becomes  x => { check; return expr; }  (or  { check; expr; }  when the delegate returns void).
            var stmt = voidLambdas.Contains(ordinal) ? e.ToFullString() + ";" : "return " + e.ToFullString() + ";";
            return (BlockSyntax)SyntaxFactory.ParseStatement("{ " + CheckCall + " " + stmt + " }")
                .WithTriviaFrom(e);
        }
    }
}
