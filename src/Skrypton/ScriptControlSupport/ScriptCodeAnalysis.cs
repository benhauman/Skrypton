using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The code analysis of a verification (CompileCode with CollectAllIssues - issue #422 T6): hints of unclean places of a script, which compiles
    /// and runs. The rules are conservative - a name that might be used (by any token of its scope with its name, or a string that contains it, for
    /// Execute / Eval / GetRef) is used:
    /// - SKY201: a variable of a procedure (Dim) that is never used
    /// - SKY202: a Private Sub / Function / Property of a class that is never used (not Class_Initialize / Class_Terminate)
    /// - SKY203: the condition of an If / ElseIf that is always True or False (a literal: If True Then, If 0 Then)
    /// - SKY204 (a Warning): a member of a host object that its declared type (IEagerScriptEngine.DeclareObject) does not have - error 438 when the
    ///   line runs (issue #422 T7)
    /// </summary>
    internal static class ScriptCodeAnalysis
    {
        internal const string UnusedVariableCode = "SKY201";
        internal const string UnusedPrivateProcedureCode = "SKY202";
        internal const string ConstantConditionCode = "SKY203";
        internal const string UnknownMemberCode = "SKY204";

        /// <summary>
        /// The hints of the script, in the order of the lines - none if the script can not be broken into tokens
        /// </summary>
        internal static IReadOnlyList<Error> Analyze(CultureInfo culture, string script, IReadOnlyDictionary<string, Type>? declaredObjects = null)
        {
            IToken[] tokens;
            try
            {
                tokens = Skrypton.CSharpWriter.DefaultTranslator.GetRawTokens(culture, script);
            }
            catch (Exception e) when (!(e is OutOfMemoryException))
            {
                return Array.Empty<Error>(); // the errors of the script report it
            }
            string[] lines = script.Split('\n').Select(line => line.TrimEnd('\r')).ToArray();
            List<Statement> statements = Statements(tokens);
            List<Error> hints = new List<Error>();
            hints.AddRange(UnusedVariables(statements, tokens, lines));
            hints.AddRange(UnusedPrivateProcedures(statements, tokens, lines));
            hints.AddRange(ConstantConditions(statements, lines));
            if (declaredObjects != null)
                hints.AddRange(UnknownMembersOfHostObjects(statements, lines, declaredObjects));
            return hints.OrderBy(h => h.Line).ThenBy(h => h.Column).ToList();
        }

        /// <summary>
        /// A statement: its tokens (without the comment) and where it is - the procedure (the index of its header statement, -1 outside one) and the class
        /// (the index of its Class statement, -1 outside one)
        /// </summary>
        private sealed class Statement
        {
            public Statement(int index, IToken[] tokens, int firstTokenIndex)
            {
                Index = index;
                Tokens = tokens;
                FirstTokenIndex = firstTokenIndex;
            }

            public int Index { get; }

            public IToken[] Tokens { get; }

            public int FirstTokenIndex { get; }

            public int Procedure { get; set; } = -1;

            public int Class { get; set; } = -1;

            public bool IsWord(int index, string word) => (index < Tokens.Length) && (Tokens[index] is AtomToken) && Tokens[index].Content.Equals(word, StringComparison.OrdinalIgnoreCase);
        }

        private static List<Statement> Statements(IToken[] tokens)
        {
            List<Statement> statements = new List<Statement>();
            List<IToken> current = new List<IToken>();
            int first = 0;
            int procedure = -1;
            int @class = -1;
            for (int index = 0; index <= tokens.Length; index++)
            {
                IToken? token = (index < tokens.Length) ? tokens[index] : null;
                if ((token != null) && !(token is AbstractEndOfStatementToken))
                {
                    if (current.Count == 0)
                        first = index;
                    if (!(token is CommentToken))
                        current.Add(token);
                    continue;
                }
                if (current.Count > 0)
                {
                    Statement statement = new Statement(statements.Count, current.ToArray(), first);
                    if (IsEnd(statement, "CLASS"))
                        @class = -1;
                    if (IsEnd(statement, "SUB") || IsEnd(statement, "FUNCTION") || IsEnd(statement, "PROPERTY"))
                        procedure = -1;
                    if (ProcedureNameIndex(statement) >= 0)
                        procedure = statement.Index;
                    statement.Procedure = procedure;
                    statement.Class = @class;
                    if (statement.IsWord(0, "CLASS"))
                        @class = statement.Index;
                    statements.Add(statement);
                }
                current.Clear();
            }
            return statements;
        }

        private static bool IsEnd(Statement statement, string what) => statement.IsWord(0, "END") && statement.IsWord(1, what);

        /// <summary>
        /// The index of the name in a procedure header ([Public | Private] [Default] Sub | Function | Property Get | Let | Set name) - -1 if it is not one
        /// </summary>
        private static int ProcedureNameIndex(Statement statement)
        {
            int index = 0;
            if (statement.IsWord(index, "PUBLIC") || statement.IsWord(index, "PRIVATE"))
                index++;
            if (statement.IsWord(index, "DEFAULT"))
                index++;
            if (statement.IsWord(index, "SUB") || statement.IsWord(index, "FUNCTION"))
                index++;
            else if (statement.IsWord(index, "PROPERTY") && (statement.IsWord(index + 1, "GET") || statement.IsWord(index + 1, "LET") || statement.IsWord(index + 1, "SET")))
                index += 2;
            else
                return -1;
            return ((index < statement.Tokens.Length) && (statement.Tokens[index] is NameToken)) ? index : -1;
        }

        /// <summary>
        /// Whether a token of the statements (other than the declarations) or a string of the script uses the name
        /// </summary>
        private static bool IsUsed(string name, IEnumerable<Statement> scope, HashSet<IToken> declarations, IToken[] allTokens)
        {
            if (scope.SelectMany(s => s.Tokens).Any(t => (t is AtomToken) && !declarations.Contains(t) && t.Content.Equals(name, StringComparison.OrdinalIgnoreCase)))
                return true;
            Regex word = new Regex(@"(?<![\w])" + Regex.Escape(name) + @"(?![\w])", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            return allTokens.OfType<StringToken>().Any(s => word.IsMatch(s.Content)); // Execute "x = 1", GetRef("M")
        }

        /// <summary>
        /// SKY201: a variable of a procedure (Dim) that no other statement of the procedure uses
        /// </summary>
        private static IEnumerable<Error> UnusedVariables(List<Statement> statements, IToken[] allTokens, string[] lines)
        {
            foreach (Statement dim in statements.Where(s => (s.Procedure >= 0) && s.IsWord(0, "DIM")))
            {
                List<IToken> names = DeclaredNames(dim);
                Statement[] procedure = statements.Where(s => s.Procedure == dim.Procedure).ToArray();
                foreach (IToken name in names)
                {
                    if (IsUsed(name.Content, procedure, new HashSet<IToken> { name }, allTokens) || (name.GetColumnIndex() < 0))
                        continue;
                    yield return Hint(UnusedVariableCode, $"The variable '{name.Content}' is declared but never used", name, lines, RemoveDeclarationFix(dim, names, name, lines));
                }
            }
        }

        /// <summary>
        /// The names of a Dim statement (not the dimensions in brackets)
        /// </summary>
        private static List<IToken> DeclaredNames(Statement dim)
        {
            List<IToken> names = new List<IToken>();
            int depth = 0;
            bool expectsName = true;
            for (int index = 1; index < dim.Tokens.Length; index++)
            {
                IToken token = dim.Tokens[index];
                if (token is OpenBrace)
                    depth++;
                else if (token is CloseBrace)
                    depth--;
                else if ((depth == 0) && (token is ArgumentSeparatorToken))
                    expectsName = true;
                else if ((depth == 0) && expectsName && (token is NameToken))
                {
                    names.Add(token);
                    expectsName = false;
                }
            }
            return names;
        }

        /// <summary>
        /// The fix of an unused variable: the Dim statement without it - the whole statement if it is its only name, else the name with its dimensions and
        /// one separator
        /// </summary>
        private static ScriptFix[] RemoveDeclarationFix(Statement dim, List<IToken> names, IToken name, string[] lines)
        {
            IToken first = dim.Tokens[0];
            IToken last = dim.Tokens[dim.Tokens.Length - 1];
            if ((first.LineIndex != last.LineIndex) || (first.GetColumnIndex() < 0) || (last.GetColumnIndex() < 0) || (last is StringToken) || (last is DateLiteralToken))
                return Array.Empty<ScriptFix>();
            int line = first.LineIndex;
            int start;
            int end;
            if (names.Count == 1)
            {
                start = first.GetColumnIndex();
                end = last.GetColumnIndex() + last.Content.Length;
            }
            else
            {
                int position = names.IndexOf(name);
                start = (position == names.Count - 1) ? SeparatorBefore(dim, name) : name.GetColumnIndex();
                end = (position == names.Count - 1) ? EndOfDeclaration(dim) : names[position + 1].GetColumnIndex();
                if ((start < 0) || (end < 0))
                    return Array.Empty<ScriptFix>();
            }
            if ((line < 1) || (line > lines.Length) || (end > lines[line - 1].Length) || (end <= start))
                return Array.Empty<ScriptFix>();
            string title = (names.Count == 1) ? "Remove the declaration" : $"Remove '{name.Content}' from the declaration";
            return new[] { new ScriptFix(title, isPreferred: true, new[] { new ScriptTextEdit(line, start, end - start, "") }) };
        }

        private static int SeparatorBefore(Statement dim, IToken name)
        {
            int index = Array.IndexOf(dim.Tokens, name);
            for (int before = index - 1; before > 0; before--)
            {
                if (dim.Tokens[before] is ArgumentSeparatorToken separator)
                    return separator.GetColumnIndex();
            }
            return -1;
        }

        private static int EndOfDeclaration(Statement dim)
        {
            IToken last = dim.Tokens[dim.Tokens.Length - 1];
            return (last.GetColumnIndex() < 0) ? -1 : last.GetColumnIndex() + last.Content.Length; // the last name of the statement: up to its end
        }

        /// <summary>
        /// SKY202: a Private procedure of a class that no statement of the class (other than its own) uses
        /// </summary>
        private static IEnumerable<Error> UnusedPrivateProcedures(List<Statement> statements, IToken[] allTokens, string[] lines)
        {
            IEnumerable<Statement> headers = statements.Where(s => (s.Class >= 0) && s.IsWord(0, "PRIVATE") && (ProcedureNameIndex(s) >= 0));
            HashSet<IToken> declarations = new HashSet<IToken>(statements.Where(s => ProcedureNameIndex(s) >= 0).Select(s => s.Tokens[ProcedureNameIndex(s)]));
            foreach (IGrouping<string, Statement> procedure in headers.GroupBy(h => h.Class + ":" + h.Tokens[ProcedureNameIndex(h)].Content.ToUpperInvariant()))
            {
                Statement header = procedure.First();
                IToken name = header.Tokens[ProcedureNameIndex(header)];
                if (name.Content.Equals("Class_Initialize", StringComparison.OrdinalIgnoreCase) || name.Content.Equals("Class_Terminate", StringComparison.OrdinalIgnoreCase))
                    continue;
                HashSet<int> ownBodies = new HashSet<int>(statements.Where(s => (s.Class == header.Class) && (ProcedureNameIndex(s) >= 0) && s.Tokens[ProcedureNameIndex(s)].Content.Equals(name.Content, StringComparison.OrdinalIgnoreCase)).Select(s => s.Index));
                IEnumerable<Statement> others = statements.Where(s => (s.Class == header.Class) && !ownBodies.Contains(s.Procedure));
                if (IsUsed(name.Content, others, declarations, allTokens) || (name.GetColumnIndex() < 0))
                    continue;
                yield return Hint(UnusedPrivateProcedureCode, $"The private procedure '{name.Content}' is never used", name, lines, Array.Empty<ScriptFix>());
            }
        }

        /// <summary>
        /// SKY203: If / ElseIf with a literal as the condition (True, False, a number) - always True or False
        /// </summary>
        private static IEnumerable<Error> ConstantConditions(List<Statement> statements, string[] lines)
        {
            foreach (Statement statement in statements)
            {
                if (!(statement.IsWord(0, "IF") || statement.IsWord(0, "ELSEIF")) || !statement.IsWord(2, "THEN"))
                    continue;
                IToken condition = statement.Tokens[1];
                bool? value = ValueOf(condition);
                if ((value == null) || (condition.GetColumnIndex() < 0))
                    continue;
                yield return Hint(ConstantConditionCode, "The condition is always " + (value.Value ? "True" : "False"), condition, lines, Array.Empty<ScriptFix>());
            }
        }

        /// <summary>
        /// The Boolean value of a literal condition (True, False, a number) - null if it is not one
        /// </summary>
        private static bool? ValueOf(IToken condition)
        {
            if (condition is NumericValueToken number)
                return number.Value != 0;
            if (!(condition is BuiltInValueToken))
                return null;
            if (condition.Content.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
                return true;
            if (condition.Content.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
                return false;
            return null;
        }

        /// <summary>
        /// SKY204: "name.Member" of a host object whose declared type has no member of that name (a method, property or field, any case) - error 438 when
        /// the line runs. Not for a late-bound type (object, a COM object, IReflect, dynamic) and not for a name that the script declares as well (a
        /// variable, parameter, procedure, class or constant of its name hides the host object)
        /// </summary>
        private static IEnumerable<Error> UnknownMembersOfHostObjects(List<Statement> statements, string[] lines, IReadOnlyDictionary<string, Type> declaredObjects)
        {
            HashSet<string> declaredByTheScript = new HashSet<string>(
                statements.Where(IsDeclaration).SelectMany(s => s.Tokens).OfType<NameToken>().Select(t => t.Content),
                StringComparer.OrdinalIgnoreCase);
            foreach (Statement statement in statements)
            {
                for (int index = 0; index + 2 < statement.Tokens.Length; index++)
                {
                    IToken target = statement.Tokens[index];
                    if (!(target is NameToken) || !(statement.Tokens[index + 1] is MemberAccessorOrDecimalPointToken) || !(statement.Tokens[index + 2] is AtomToken member))
                        continue;
                    if ((index > 0) && (statement.Tokens[index - 1] is MemberAccessorOrDecimalPointToken))
                        continue; // "x.o.M": a member of something else
                    if (declaredByTheScript.Contains(target.Content) || !declaredObjects.TryGetValue(target.Content, out Type? type) || IsLateBound(type) || HasMember(type, member.Content) || (member.GetColumnIndex() < 0))
                        continue;
                    string typeName = declaredObjects.Keys.First(k => k.Equals(target.Content, StringComparison.OrdinalIgnoreCase));
                    yield return Hint(UnknownMemberCode, $"'{member.Content}' is not a member of '{typeName}' ({type.Name}) - error 438 when the line runs", member, lines, Array.Empty<ScriptFix>(), ScriptDiagnosticSeverity.Warning);
                }
            }
        }

        private static bool IsDeclaration(Statement statement) =>
            statement.IsWord(0, "DIM") || statement.IsWord(0, "REDIM") || statement.IsWord(0, "CONST") || statement.IsWord(0, "CLASS")
            || ((statement.IsWord(0, "PUBLIC") || statement.IsWord(0, "PRIVATE")) && !(ProcedureNameIndex(statement) >= 0) && !statement.IsWord(1, "CONST")) // Public x, y
            || statement.IsWord(1, "CONST") // Private Const x = 1
            || (ProcedureNameIndex(statement) >= 0); // its name and its parameters

        private static bool IsLateBound(Type type) =>
            (type == typeof(object)) || type.IsCOMObject || typeof(System.Reflection.IReflect).IsAssignableFrom(type) || typeof(System.Dynamic.IDynamicMetaObjectProvider).IsAssignableFrom(type);

        private static bool HasMember(Type type, string name)
        {
            const System.Reflection.BindingFlags flags = System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.Static
                | System.Reflection.BindingFlags.IgnoreCase | System.Reflection.BindingFlags.FlattenHierarchy;
            return new[] { type }.Concat(type.GetInterfaces())
                .Any(t => t.GetMember(name, System.Reflection.MemberTypes.Method | System.Reflection.MemberTypes.Property | System.Reflection.MemberTypes.Field, flags).Length > 0);
        }

        private static ScriptCodeHint Hint(string code, string description, IToken token, string[] lines, IReadOnlyList<ScriptFix> fixes, ScriptDiagnosticSeverity severity = ScriptDiagnosticSeverity.Hint)
        {
            int line = token.LineIndex;
            string text = ((line >= 1) && (line <= lines.Length)) ? lines[line - 1] : "";
            return new ScriptCodeHint(code, description, line, token.GetColumnIndex(), token.Content.Length, text, fixes, severity);
        }
    }
}
