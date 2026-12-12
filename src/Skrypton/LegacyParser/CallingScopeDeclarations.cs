using System;
using System.Collections.Generic;
using System.Linq;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.LegacyParser
{
    /// <summary>
    /// Code of the run time (Execute / ExecuteGlobal - issue #256): a Dim of the code (not in a Sub / Function / Class of it) declares a variable of
    /// the scope that runs the code - a local variable of the procedure, or a global variable - not a variable of the code. The Dim statements are
    /// removed (the names are returned, the caller declares them in the scope); an array with dimensions becomes ReDim (it creates the array in the
    /// variable of the scope). In a method of a class, Me is the name of the instance that the caller gives (meName).
    /// </summary>
    internal static class CallingScopeDeclarations
    {
        internal static IToken[] Rewrite(IToken[] tokens, ICollection<string> declaredNames, string? meName = null)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (declaredNames == null)
                throw new ArgumentNullException(nameof(declaredNames));
            var result = new List<IToken>();
            var statement = new List<IToken>();
            int nesting = 0;
            foreach (IToken token in (meName == null) ? tokens : tokens.Select(t => IsKeyword(t, "ME") ? new NameToken(meName, t.LineIndex) : t))
            {
                if ((token is AbstractEndOfStatementToken) || (token is CommentToken))
                {
                    result.AddRange(RewriteStatement(statement, ref nesting, declaredNames));
                    result.Add(token);
                    statement.Clear();
                }
                else
                {
                    statement.Add(token);
                }
            }
            result.AddRange(RewriteStatement(statement, ref nesting, declaredNames));
            return result.ToArray();
        }

        private static IToken[] RewriteStatement(List<IToken> statement, ref int nesting, ICollection<string> declaredNames)
        {
            IToken[] head = statement.SkipWhile(t => IsKeyword(t, "PUBLIC") || IsKeyword(t, "PRIVATE") || IsKeyword(t, "DEFAULT")).ToArray();
            if ((head.Length > 0) && (IsKeyword(head[0], "SUB") || IsKeyword(head[0], "FUNCTION") || IsKeyword(head[0], "CLASS") || IsKeyword(head[0], "PROPERTY")))
                nesting++;
            else if ((head.Length >= 2) && IsKeyword(head[0], "END") && (IsKeyword(head[1], "SUB") || IsKeyword(head[1], "FUNCTION") || IsKeyword(head[1], "CLASS") || IsKeyword(head[1], "PROPERTY")))
                nesting = Math.Max(0, nesting - 1);
            if ((nesting > 0) || (statement.Count < 2) || !IsKeyword(statement[0], "DIM"))
                return statement.ToArray();

            // the statement is checked as VBScript checks it before it is removed - a name that is missing (Dim 1), a dimension that is not a number,
            // two values next to each other, a name declared twice in the code (Name redefined): they ran without an error (issue #422 F51)
            int lineIndex = statement[0].LineIndex;
            CodeBlocks.CodeBlockHandler.RootBlock.Process(statement.Concat(new IToken[] { new EndOfStatementNewLineToken(lineIndex) }).ToList(), out string[]? _);

            // Dim a, b(3): "a" and "b" are declared in the scope; "ReDim b(3)" creates the array
            var arrays = new List<IToken>();
            foreach (List<IToken> variable in SplitVariables(statement.Skip(1)))
            {
                if (variable.Count == 0)
                    continue;
                if (declaredNames.Contains(variable[0].Content, StringComparer.OrdinalIgnoreCase))
                    throw CompilationErrorLine.WithPosition(new Skrypton.CSharpWriter.CodeTranslation.NameRedefinedException((variable[0] as NameToken) ?? new NameToken(variable[0].Content, variable[0].LineIndex)), variable[0]);
                declaredNames.Add(variable[0].Content);
                bool hasDimensions = (variable.Count > 3) && (variable[1] is OpenBrace); // b(3) - not b() (a dynamic array: declared)
                if (!hasDimensions)
                    continue;
                if (arrays.Count > 0)
                    arrays.Add(new ArgumentSeparatorToken(lineIndex));
                arrays.AddRange(variable);
            }
            return (arrays.Count == 0)
                ? Array.Empty<IToken>()
                : new[] { AtomToken.GetNewToken("REDIM".ToUpperX(), hasLeadingWhiteSpace: false, lineIndex) }.Concat(arrays).ToArray();
        }

        private static IEnumerable<List<IToken>> SplitVariables(IEnumerable<IToken> tokens)
        {
            var variable = new List<IToken>();
            int brackets = 0;
            foreach (IToken token in tokens)
            {
                if (token is OpenBrace)
                    brackets++;
                else if (token is CloseBrace)
                    brackets--;
                if ((brackets == 0) && (token is ArgumentSeparatorToken))
                {
                    yield return variable;
                    variable = new List<IToken>();
                }
                else
                {
                    variable.Add(token);
                }
            }
            yield return variable;
        }

        private static bool IsKeyword(IToken token, string upperName) => (token is AtomToken) && !(token is BuiltInFunctionToken) && string.Equals(token.Content, upperName, StringComparison.OrdinalIgnoreCase);
    }
}
