using System;
using System.Collections.Generic;
using System.Linq;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.LegacyParser
{
    /// <summary>
    /// The code of a ScriptControl session (issue #302): its definitions - Sub / Function / Class / Property blocks, Dim / Const / Public / Private
    /// declarations, Option Explicit - are the program of the session; its other statements run once, when the code is added. The tokens keep their
    /// lines (the errors are reported at the line of the code).
    /// </summary>
    internal static class SessionCode
    {
        internal static IToken[] Definitions(IToken[] tokens) => Select(tokens, definitions: true);

        /// <summary>
        /// Only the Sub / Function / Class / Property blocks - Execute in a procedure (issue #256): its procedures are global procedures that only
        /// this call of the procedure has; Dim / Const stay statements (local variables of the call)
        /// </summary>
        internal static IToken[] ProcedureBlocks(IToken[] tokens) => Select(tokens, definitions: true, blocksOnly: true);

        internal static IToken[] WithoutProcedureBlocks(IToken[] tokens) => Select(tokens, definitions: false, blocksOnly: true);

        internal static bool HasProcedureBlocks(IToken[] tokens) => ProcedureBlocks(tokens).Any(t => !(t is AbstractEndOfStatementToken) && !(t is CommentToken));

        internal static IToken[] Statements(IToken[] tokens) => Select(tokens, definitions: false);

        /// <summary>
        /// Whether the code has a definition (it changes the program of the session)
        /// </summary>
        internal static bool HasDefinitions(IToken[] tokens) => Select(tokens, definitions: true).Any(t => !(t is AbstractEndOfStatementToken) && !(t is CommentToken));

        private static IToken[] Select(IToken[] tokens, bool definitions, bool blocksOnly = false)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            var result = new List<IToken>();
            var statement = new List<IToken>();
            int nesting = 0;
            foreach (IToken token in tokens)
            {
                if ((token is AbstractEndOfStatementToken) || (token is CommentToken))
                {
                    if (IsDefinition(statement, ref nesting, blocksOnly) == definitions)
                        result.AddRange(statement);
                    result.Add(token); // the line breaks stay (the lines of the code)
                    statement.Clear();
                }
                else
                {
                    statement.Add(token);
                }
            }
            if (IsDefinition(statement, ref nesting, blocksOnly) == definitions)
                result.AddRange(statement);
            return result.ToArray();
        }

        private static bool IsDefinition(List<IToken> statement, ref int nesting, bool blocksOnly)
        {
            if (statement.Count == 0)
                return false;
            IToken[] head = statement.SkipWhile(t => IsKeyword(t, "PUBLIC") || IsKeyword(t, "PRIVATE") || IsKeyword(t, "DEFAULT")).ToArray();
            bool modifierOnly = (head.Length < statement.Count) && (head.Length > 0) && (head[0] is NameToken); // Public x / Private x
            if ((head.Length > 0) && (IsKeyword(head[0], "SUB") || IsKeyword(head[0], "FUNCTION") || IsKeyword(head[0], "CLASS") || IsKeyword(head[0], "PROPERTY")))
            {
                nesting++;
                return true;
            }
            if ((head.Length >= 2) && IsKeyword(head[0], "END") && (IsKeyword(head[1], "SUB") || IsKeyword(head[1], "FUNCTION") || IsKeyword(head[1], "CLASS") || IsKeyword(head[1], "PROPERTY")))
            {
                nesting = Math.Max(0, nesting - 1);
                return true;
            }
            if (nesting > 0)
                return true;
            if (blocksOnly)
                return false;
            return modifierOnly || IsKeyword(statement[0], "DIM") || IsKeyword(statement[0], "CONST") || IsKeyword(statement[0], "OPTION")
                || ((statement.Count > 1) && (IsKeyword(statement[0], "PUBLIC") || IsKeyword(statement[0], "PRIVATE")) && IsKeyword(statement[1], "CONST"));
        }

        private static bool IsKeyword(IToken token, string upperName) => (token is AtomToken) && !(token is BuiltInFunctionToken) && string.Equals(token.Content, upperName, StringComparison.OrdinalIgnoreCase);
    }
}
