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
    /// - SKY205 (a Warning): a call of a Sub / Function of the script (not of a class) with another number of arguments than it takes - error 450 when
    ///   the line runs
    /// - SKY206 (a Warning): Set with a value that is not an object (a number, a string, a date, True, False, Null) - error 424 when the line runs
    /// - SKY207: a value of a Case that an earlier Case of the same Select has already (a literal number or string) - it never matches there
    /// - SKY208: a statement after Exit Sub / Function / Property / Do / For in the same block - it never runs
    /// - SKY209: a variable of a procedure (Dim) that is assigned but never read
    /// - SKY210: an empty block - an If without statements up to its End If, a For / Do / While loop without statements
    /// </summary>
    internal static class ScriptCodeAnalysis
    {
        internal const string UnusedVariableCode = "SKY201";
        internal const string UnusedPrivateProcedureCode = "SKY202";
        internal const string ConstantConditionCode = "SKY203";
        internal const string UnknownMemberCode = "SKY204";
        internal const string WrongNumberOfArgumentsCode = "SKY205";
        internal const string SetOfAValueCode = "SKY206";
        internal const string DuplicateCaseCode = "SKY207";
        internal const string UnreachableCodeCode = "SKY208";
        internal const string AssignedButNeverReadCode = "SKY209";
        internal const string EmptyBlockCode = "SKY210";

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
            hints.AddRange(WrongNumbersOfArguments(statements, lines));
            hints.AddRange(SetsOfValues(statements, lines));
            hints.AddRange(DuplicateCases(statements, lines));
            hints.AddRange(UnreachableStatements(statements, lines));
            hints.AddRange(VariablesThatAreNeverRead(statements, tokens, lines));
            hints.AddRange(EmptyBlocks(statements, lines));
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

        /// <summary>
        /// SKY205: a call of a Sub / Function of the script (outside a class) with another number of arguments than its parameters - "S 1, 2",
        /// "Call S(1)", "x = F(1)" or "x = F" (outside F, where F is its return value). Not for a name that the script declares otherwise as well (a
        /// variable, parameter, member of a class or another procedure of its name), not for a member ("o.S") and not for a call whose arguments are
        /// unclear ("S (1), 2", "F(1)(2)")
        /// </summary>
        private static IEnumerable<Error> WrongNumbersOfArguments(List<Statement> statements, string[] lines)
        {
            Statement[] headers = statements.Where(s => (s.Class < 0) && (ProcedureNameIndex(s) >= 0) && !s.IsWord(Math.Max(0, ProcedureNameIndex(s) - 2), "PROPERTY")).ToArray();
            HashSet<IToken> headerNames = new HashSet<IToken>(headers.Select(h => h.Tokens[ProcedureNameIndex(h)]));
            HashSet<string> declaredOtherwise = new HashSet<string>(
                statements.Where(IsDeclaration).SelectMany(s => s.Tokens).OfType<NameToken>().Where(t => !headerNames.Contains(t)).Select(t => t.Content),
                StringComparer.OrdinalIgnoreCase);
            Dictionary<string, Procedure> procedures = headers
                .GroupBy(h => h.Tokens[ProcedureNameIndex(h)].Content, StringComparer.OrdinalIgnoreCase)
                .Where(g => (g.Count() == 1) && !declaredOtherwise.Contains(g.Key))
                .ToDictionary(g => g.Key, g => new Procedure(g.First()), StringComparer.OrdinalIgnoreCase);
            if (procedures.Count == 0)
                yield break;
            foreach (Statement statement in statements.Where(s => !IsDeclaration(s)))
            {
                foreach (KeyValuePair<IToken, int> call in Calls(statement, procedures))
                {
                    IToken name = call.Key;
                    Procedure procedure = procedures[name.Content];
                    if ((procedure.Parameters == call.Value) || (name.GetColumnIndex() < 0))
                        continue;
                    string takes = procedure.Parameters.ToString(CultureInfo.InvariantCulture) + ((procedure.Parameters == 1) ? " argument" : " arguments");
                    string passes = (call.Value == 0) ? "none" : call.Value.ToString(CultureInfo.InvariantCulture);
                    yield return Hint(WrongNumberOfArgumentsCode, $"'{name.Content}' takes {takes}, the call passes {passes} - error 450 when the line runs", name, lines, Array.Empty<ScriptFix>(), ScriptDiagnosticSeverity.Warning);
                }
            }
        }

        /// <summary>
        /// A Sub / Function of the script: its header and the number of its parameters
        /// </summary>
        private sealed class Procedure
        {
            public Procedure(Statement header)
            {
                Header = header;
                int open = ProcedureNameIndex(header) + 1;
                IsFunction = header.IsWord(open - 2, "FUNCTION");
                if ((open < header.Tokens.Length) && (header.Tokens[open] is OpenBrace))
                {
                    int close = CloseBraceOf(header.Tokens, open);
                    Parameters = ArgumentCount(header.Tokens, open + 1, (close < 0) ? header.Tokens.Length : close);
                }
            }

            public Statement Header { get; }

            public bool IsFunction { get; }

            public int Parameters { get; }
        }

        /// <summary>
        /// The calls of the procedures in a statement with the number of their arguments: the call statement ("S", "S 1, 2", "S(1)", "Call S",
        /// "Call S(1, 2)") and a Function in a value ("F(1, 2)", "F" - not in F, where it is its return value)
        /// </summary>
        private static IEnumerable<KeyValuePair<IToken, int>> Calls(Statement statement, Dictionary<string, Procedure> procedures)
        {
            IToken[] tokens = statement.Tokens;
            int start = statement.IsWord(0, "CALL") ? 1 : 0;
            if ((start < tokens.Length) && (tokens[start] is NameToken callee) && procedures.ContainsKey(callee.Content))
            {
                if (start + 1 == tokens.Length)
                    yield return new KeyValuePair<IToken, int>(callee, 0);
                else if (tokens[start + 1] is OpenBrace)
                {
                    int close = CloseBraceOf(tokens, start + 1);
                    if ((close == tokens.Length - 1) && ((start == 1) || (ArgumentCount(tokens, start + 2, close) == 1)))
                        yield return new KeyValuePair<IToken, int>(callee, ArgumentCount(tokens, start + 2, close));
                }
                else if ((start == 0) && !(tokens[1] is MemberAccessorOrDecimalPointToken) && !IsEquals(tokens[1]))
                    yield return new KeyValuePair<IToken, int>(callee, ArgumentCount(tokens, 1, tokens.Length));
            }
            for (int index = start + 1; index < tokens.Length; index++)
            {
                if (!(tokens[index] is NameToken name) || !procedures.TryGetValue(name.Content, out Procedure? procedure) || !procedure.IsFunction
                    || (tokens[index - 1] is MemberAccessorOrDecimalPointToken))
                    continue;
                if ((index + 1 < tokens.Length) && (tokens[index + 1] is OpenBrace))
                {
                    int close = CloseBraceOf(tokens, index + 1);
                    if ((close > 0) && !((close + 1 < tokens.Length) && (tokens[close + 1] is OpenBrace)))
                        yield return new KeyValuePair<IToken, int>(name, ArgumentCount(tokens, index + 2, close));
                }
                else if (statement.Procedure != procedure.Header.Index)
                    yield return new KeyValuePair<IToken, int>(name, 0);
            }
        }

        private static bool IsEquals(IToken token) => (token is OperatorToken) && (token.Content == "=");

        /// <summary>
        /// The index of the bracket that closes the bracket at the index - -1 if it is not closed
        /// </summary>
        private static int CloseBraceOf(IToken[] tokens, int open)
        {
            int depth = 0;
            for (int index = open; index < tokens.Length; index++)
            {
                if (tokens[index] is OpenBrace)
                    depth++;
                else if ((tokens[index] is CloseBrace) && (--depth == 0))
                    return index;
            }
            return -1;
        }

        /// <summary>
        /// The number of arguments in the tokens from start to end (exclusive) - their separators outside brackets plus one, none if there is no token
        /// </summary>
        private static int ArgumentCount(IToken[] tokens, int start, int end)
        {
            if (start >= end)
                return 0;
            int depth = 0;
            int count = 1;
            for (int index = start; index < end; index++)
            {
                if (tokens[index] is OpenBrace)
                    depth++;
                else if (tokens[index] is CloseBrace)
                    depth--;
                else if ((depth == 0) && (tokens[index] is ArgumentSeparatorToken))
                    count++;
            }
            return count;
        }

        /// <summary>
        /// SKY206: "Set x = 5" - Set with a literal that is not an object (a number, a string, a date, True, False, Null)
        /// </summary>
        private static IEnumerable<Error> SetsOfValues(List<Statement> statements, string[] lines)
        {
            string[] values = { "TRUE", "FALSE", "NULL" };
            foreach (Statement statement in statements.Where(s => s.IsWord(0, "SET")))
            {
                int equals = Array.FindIndex(statement.Tokens, IsEquals);
                if (equals < 0)
                    continue;
                IToken[] value = statement.Tokens.Skip(equals + 1).ToArray();
                bool isAValue = (Literal(value) != null) || ((value.Length == 1) && (value[0] is BuiltInValueToken) && values.Contains(value[0].Content, StringComparer.OrdinalIgnoreCase));
                if (!isAValue || (value[0].GetColumnIndex() < 0))
                    continue;
                string text = string.Join("", value.Select(t => (t is StringToken) ? "\"" + t.Content + "\"" : t.Content));
                yield return Hint(SetOfAValueCode, $"Set needs an object, {text} is not one - error 424 when the line runs", value[0], lines, Array.Empty<ScriptFix>(), ScriptDiagnosticSeverity.Warning);
            }
        }

        /// <summary>
        /// The literal of a number, a string or a date ("5", "-5", a string, "#1/1/2020#") - null if the tokens are not one
        /// </summary>
        private static IToken? Literal(IToken[] value)
        {
            if ((value.Length == 1) && ((value[0] is NumericValueToken) || (value[0] is StringToken) || (value[0] is DateLiteralToken)))
                return value[0];
            if ((value.Length == 2) && (value[0] is OperatorToken) && (value[0].Content == "-") && (value[1] is NumericValueToken))
                return value[1];
            return null;
        }

        /// <summary>
        /// SKY207: a literal value (a number or a string) of a Case that an earlier Case of the same Select Case has - the earlier Case matches it
        /// </summary>
        private static IEnumerable<Error> DuplicateCases(List<Statement> statements, string[] lines)
        {
            Stack<HashSet<string>> selects = new Stack<HashSet<string>>();
            foreach (Statement statement in statements)
            {
                if (statement.IsWord(0, "SELECT") && statement.IsWord(1, "CASE"))
                    selects.Push(new HashSet<string>(StringComparer.Ordinal));
                else if (IsEnd(statement, "SELECT") && (selects.Count > 0))
                    selects.Pop();
                else if (statement.IsWord(0, "CASE") && !statement.IsWord(1, "ELSE") && (selects.Count > 0))
                {
                    HashSet<string> values = selects.Peek();
                    foreach (IToken[] value in CaseValues(statement))
                    {
                        IToken? literal = Literal(value);
                        if ((literal == null) || (literal is DateLiteralToken) || (value[0].GetColumnIndex() < 0))
                            continue;
                        string key = (literal is NumericValueToken number)
                            ? "n:" + ((value.Length == 2) ? -number.Value : number.Value).ToString("R", CultureInfo.InvariantCulture)
                            : "s:" + literal.Content;
                        if (!values.Add(key))
                            yield return Hint(DuplicateCaseCode, "An earlier Case of this Select has the value already - it never matches here", value[0], lines, Array.Empty<ScriptFix>());
                    }
                }
            }
        }

        /// <summary>
        /// The values of a Case statement (its tokens between the separators outside brackets)
        /// </summary>
        private static IEnumerable<IToken[]> CaseValues(Statement statement)
        {
            List<IToken> value = new List<IToken>();
            int depth = 0;
            foreach (IToken token in statement.Tokens.Skip(1))
            {
                if (token is OpenBrace)
                    depth++;
                else if (token is CloseBrace)
                    depth--;
                if ((depth == 0) && (token is ArgumentSeparatorToken))
                {
                    yield return value.ToArray();
                    value.Clear();
                }
                else
                    value.Add(token);
            }
            yield return value.ToArray();
        }

        /// <summary>
        /// SKY208: the statement after "Exit Sub / Function / Property / Do / For" in the same block (not the end of the block, Else, ElseIf, Case,
        /// Loop, Next or Wend) - not when the Exit is in a single-line If ("If a Then Exit Sub"), where the next line runs
        /// </summary>
        private static IEnumerable<Error> UnreachableStatements(List<Statement> statements, string[] lines)
        {
            string[] endsOfBlocks = { "END", "ELSE", "ELSEIF", "CASE", "LOOP", "NEXT", "WEND" };
            for (int index = 0; index + 1 < statements.Count; index++)
            {
                Statement exit = statements[index];
                if (!exit.IsWord(0, "EXIT") || (exit.Tokens.Length < 2))
                    continue;
                Statement next = statements[index + 1];
                if (endsOfBlocks.Any(word => next.IsWord(0, word)) || (ProcedureNameIndex(next) >= 0) || (next.Tokens[0].GetColumnIndex() < 0))
                    continue;
                int line = exit.Tokens[0].LineIndex;
                bool inASingleLineIf = statements.Take(index).Reverse().TakeWhile(s => s.Tokens[s.Tokens.Length - 1].LineIndex == line)
                    .Any(s => s.IsWord(0, "IF") || s.IsWord(0, "ELSEIF") || s.IsWord(0, "ELSE"));
                if (inASingleLineIf)
                    continue;
                yield return Hint(UnreachableCodeCode, $"The statement never runs - it follows Exit {exit.Tokens[1].Content}", next.Tokens[0], lines, Array.Empty<ScriptFix>());
            }
        }

        /// <summary>
        /// SKY209: a variable of a procedure (Dim) whose every use is an assignment to it ("x = 1", "Set x = o") - not when a string of the script
        /// contains its name (Execute, Eval) or a use is anything else (a value, an argument - ByRef -, an element, a member, ReDim, For)
        /// </summary>
        private static IEnumerable<Error> VariablesThatAreNeverRead(List<Statement> statements, IToken[] allTokens, string[] lines)
        {
            foreach (Statement dim in statements.Where(s => (s.Procedure >= 0) && s.IsWord(0, "DIM")))
            {
                Statement[] procedure = statements.Where(s => (s.Procedure == dim.Procedure) && (s != dim)).ToArray();
                foreach (IToken name in DeclaredNames(dim))
                {
                    if (name.GetColumnIndex() < 0)
                        continue;
                    bool isAssigned = false;
                    bool isRead = false;
                    foreach (Statement statement in procedure)
                    {
                        for (int index = 0; index < statement.Tokens.Length; index++)
                        {
                            IToken token = statement.Tokens[index];
                            if (!(token is AtomToken) || !token.Content.Equals(name.Content, StringComparison.OrdinalIgnoreCase))
                                continue;
                            int start = ((index > 0) && statement.IsWord(index - 1, "SET")) ? index - 1 : index; // "Set x = o"
                            bool startsAStatement = (start == 0) || statement.IsWord(start - 1, "THEN") || statement.IsWord(start - 1, "ELSE"); // "If c Then x = 1"
                            bool isAssignment = startsAStatement && (index + 1 < statement.Tokens.Length) && IsEquals(statement.Tokens[index + 1]);
                            isAssigned |= isAssignment;
                            isRead |= !isAssignment;
                        }
                    }
                    if (!isAssigned || isRead || IsUsed(name.Content, Array.Empty<Statement>(), new HashSet<IToken>(), allTokens))
                        continue; // SKY201 when it is never used
                    yield return Hint(AssignedButNeverReadCode, $"The variable '{name.Content}' is assigned but never read", name, lines, Array.Empty<ScriptFix>());
                }
            }
        }

        /// <summary>
        /// SKY210: an If whose End If follows it (no statement, no Else), a For / For Each / Do / While loop whose Next / Loop / Wend follows it
        /// </summary>
        private static IEnumerable<Error> EmptyBlocks(List<Statement> statements, string[] lines)
        {
            for (int index = 0; index + 1 < statements.Count; index++)
            {
                Statement block = statements[index];
                Statement next = statements[index + 1];
                string? what = null;
                if (block.IsWord(0, "IF") && block.IsWord(block.Tokens.Length - 1, "THEN") && IsEnd(next, "IF"))
                    what = "The If has no statement";
                else if ((block.IsWord(0, "FOR") && next.IsWord(0, "NEXT")) || (block.IsWord(0, "DO") && next.IsWord(0, "LOOP")) || (block.IsWord(0, "WHILE") && next.IsWord(0, "WEND")))
                    what = "The loop has no statement";
                if ((what == null) || (block.Tokens[0].GetColumnIndex() < 0))
                    continue;
                yield return Hint(EmptyBlockCode, what, block.Tokens[0], lines, Array.Empty<ScriptFix>());
            }
        }

        private static ScriptCodeHint Hint(string code, string description, IToken token, string[] lines, IReadOnlyList<ScriptFix> fixes, ScriptDiagnosticSeverity severity = ScriptDiagnosticSeverity.Hint)
        {
            int line = token.LineIndex;
            string text = ((line >= 1) && (line <= lines.Length)) ? lines[line - 1] : "";
            return new ScriptCodeHint(code, description, line, token.GetColumnIndex(), token.Content.Length, text, fixes, severity);
        }
    }
}
