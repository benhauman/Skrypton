using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.LegacyParser
{
    /// <summary>
    /// Execute, ExecuteGlobal and Eval with code that is known when the script is translated (issue #256): a string literal (A), a constant
    /// expression - literals, Const values, vbCrLf .. joined with &amp; (B) - or a variable that is assigned such a value once, before, in the same
    /// scope and used for nothing else (C1). The code is parsed with the script (a syntax error in it is a translation error) and inlined:
    /// - Execute: the statements, in the scope of the statement (a procedure: its local variables)
    /// - ExecuteGlobal (and Execute in the script): Sub / Function / Class / Dim / Const are definitions of the script; the other statements run where
    ///   the statement is - in a procedure they are a generated procedure of the script that runs in the global scope
    /// - Eval(code): the expression, in brackets ("=" is a comparison)
    /// Other code (built when the script runs) is left as it is.
    /// </summary>
    internal static class DynamicCodeLiteralInliner
    {
        internal const string GlobalCodeProcedurePrefix = "SkryptonExecuteGlobal_";

        private const int MaximumDepth = 8; // Execute "Execute ""x = 1"""

        internal static IToken[] Inline(IToken[] tokens, Func<string, IToken[]> tokenize, Func<string, bool> isValidCode)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokenize == null)
                throw new ArgumentNullException(nameof(tokenize));
            if (!tokens.OfType<BuiltInFunctionToken>().Any(IsDynamicCodeFunction))
                return tokens;
            var inliner = new Inliner(tokenize, isValidCode ?? throw new ArgumentNullException(nameof(isValidCode)));
            return inliner.Run(tokens, depth: 0);
        }

        private static bool IsDynamicCodeFunction(BuiltInFunctionToken token) => IsName(token, "EXECUTE") || IsName(token, "EXECUTEGLOBAL") || IsName(token, "EVAL");

        private static bool IsName(IToken token, string upperName) => string.Equals(token.Content, upperName, StringComparison.OrdinalIgnoreCase);

        private static bool IsKeyword(IToken token, string upperName) => (token is AtomToken) && !(token is BuiltInFunctionToken) && IsName(token, upperName); // also a keyword that the tokenizer has not decided yet (MayBeKeywordOrNameToken)

        private sealed class Statement
        {
            public Statement(List<IToken> tokens, IToken? end)
            {
                Tokens = tokens;
                End = end;
            }

            public List<IToken> Tokens { get; }

            public IToken? End { get; }

            public int Scope { get; set; }

            public int BlockDepth { get; set; }
        }

        private sealed class Assignment
        {
            public int Count { get; set; }

            public int StatementIndex { get; set; } = -1;

            public int BlockDepth { get; set; }

            public List<IToken> Value { get; set; } = new List<IToken>();
        }

        private sealed class Inliner
        {
            private readonly Func<string, IToken[]> _tokenize;
            private readonly Func<string, bool> _isValidCode;
            private int _generatedProcedures;

            public Inliner(Func<string, IToken[]> tokenize, Func<string, bool> isValidCode)
            {
                _tokenize = tokenize;
                _isValidCode = isValidCode;
            }

            public IToken[] Run(IToken[] tokens, int depth)
            {
                List<Statement> statements = Split(tokens);
                AssignScopes(statements);
                Dictionary<(int Scope, string Name), List<IToken>> constants = CollectConstants(statements);
                Dictionary<(int Scope, string Name), Assignment> assignments = CollectAssignments(statements);
                Dictionary<(int Scope, string Name), int> uses = CountUses(statements);
                HashSet<int> scopesWithResumeNext = new HashSet<int>(statements.Where(s => IsOnErrorResumeNext(s.Tokens)).Select(s => s.Scope));
                HashSet<int> scopesWithCodeOfTheRunTime = FindProceduresWithCodeOfTheRunTime(statements, constants, assignments, uses);

                var result = new List<IToken>();
                var hoisted = new List<IToken>();
                for (int index = 0; index < statements.Count; index++)
                {
                    Statement statement = statements[index];
                    var context = new FoldContext(statements, index, constants, assignments, uses);
                    bool keepCodeOfTheRunTime = scopesWithCodeOfTheRunTime.Contains(statement.Scope);
                    List<IToken> rewritten = keepCodeOfTheRunTime ? statement.Tokens : RewriteEvals(statement.Tokens, context, depth);
                    if (!keepCodeOfTheRunTime)
                        rewritten = RewriteExecute(rewritten, statement, context, depth, hoisted, scopesWithResumeNext);
                    result.AddRange(rewritten);
                    if (statement.End != null)
                        result.Add(statement.End);
                }
                if (hoisted.Count > 0)
                {
                    int lastLine = (result.Count > 0) ? result[result.Count - 1].LineIndex : 0;
                    if ((result.Count > 0) && !(result[result.Count - 1] is AbstractEndOfStatementToken))
                        result.Add(new EndOfStatementNewLineToken(lastLine));
                    result.AddRange(hoisted);
                }
                return result.ToArray();
            }

            private static List<Statement> Split(IEnumerable<IToken> tokens)
            {
                var statements = new List<Statement>();
                var current = new List<IToken>();
                foreach (IToken token in tokens)
                {
                    if ((token is AbstractEndOfStatementToken) || (token is CommentToken))
                    {
                        // a comment ends the statement too (no end-of-statement token follows it)
                        statements.Add(new Statement(current, token));
                        current = new List<IToken>();
                    }
                    else
                    {
                        current.Add(token);
                    }
                }
                if (current.Count > 0)
                    statements.Add(new Statement(current, null));
                return statements;
            }

            /// <summary>
            /// The scope of each statement (0: the script, then one number per procedure) and its depth of blocks in the scope (If .. End If, For ..
            /// Next, Do .. Loop, While .. Wend, Select .. End Select, With .. End With)
            /// </summary>
            private static void AssignScopes(List<Statement> statements)
            {
                int scope = 0;
                int procedures = 0;
                int blockDepth = 0;
                foreach (Statement statement in statements)
                {
                    List<IToken> code = statement.Tokens.Where(t => !(t is CommentToken)).ToList();
                    IToken[] head = code.SkipWhile(t => IsKeyword(t, "PUBLIC") || IsKeyword(t, "PRIVATE") || IsKeyword(t, "DEFAULT")).ToArray();
                    if ((head.Length > 0) && (IsKeyword(head[0], "SUB") || IsKeyword(head[0], "FUNCTION") || IsKeyword(head[0], "PROPERTY")))
                    {
                        procedures++;
                        scope = procedures;
                        blockDepth = 0;
                        statement.Scope = scope;
                        continue;
                    }
                    if ((code.Count >= 2) && IsKeyword(code[0], "END") && (IsKeyword(code[1], "SUB") || IsKeyword(code[1], "FUNCTION") || IsKeyword(code[1], "PROPERTY")))
                    {
                        statement.Scope = scope;
                        scope = 0;
                        blockDepth = 0;
                        continue;
                    }
                    if ((code.Count >= 2) && IsKeyword(code[0], "END") && (IsKeyword(code[1], "IF") || IsKeyword(code[1], "SELECT") || IsKeyword(code[1], "WITH")))
                        blockDepth = Math.Max(0, blockDepth - 1);
                    else if ((code.Count >= 1) && (IsKeyword(code[0], "NEXT") || IsKeyword(code[0], "LOOP") || IsKeyword(code[0], "WEND")))
                        blockDepth = Math.Max(0, blockDepth - 1);
                    statement.Scope = scope;
                    statement.BlockDepth = blockDepth;
                    if (code.Count == 0)
                        continue;
                    bool opensIf = IsKeyword(code[0], "IF") && IsKeyword(code[code.Count - 1], "THEN");
                    bool opensBlock = IsKeyword(code[0], "FOR") || IsKeyword(code[0], "DO") || IsKeyword(code[0], "WHILE") || IsKeyword(code[0], "SELECT") || IsKeyword(code[0], "WITH");
                    if (opensIf || opensBlock)
                        blockDepth++;
                }
            }

            private static Dictionary<(int Scope, string Name), List<IToken>> CollectConstants(List<Statement> statements)
            {
                var constants = new Dictionary<(int Scope, string Name), List<IToken>>();
                foreach (Statement statement in statements)
                {
                    IToken[] code = statement.Tokens.Where(t => !(t is CommentToken)).SkipWhile(t => IsKeyword(t, "PUBLIC") || IsKeyword(t, "PRIVATE")).ToArray();
                    if ((code.Length < 4) || !IsKeyword(code[0], "CONST"))
                        continue;
                    // Const A = "x", B = "y"
                    int position = 1;
                    while (position + 2 < code.Length + 1)
                    {
                        if (!(code[position] is NameToken) || (position + 2 >= code.Length) || (code[position + 1].Content != "="))
                            break;
                        int end = position + 2;
                        while ((end < code.Length) && !(code[end] is ArgumentSeparatorToken))
                            end++;
                        constants[(statement.Scope, code[position].Content.ToUpperInvariant())] = code.Skip(position + 2).Take(end - position - 2).ToList();
                        position = end + 1;
                    }
                }
                return constants;
            }

            /// <summary>
            /// The assignments "name = value" of each scope (Set / ReDim count as an assignment that is not a constant)
            /// </summary>
            private static Dictionary<(int Scope, string Name), Assignment> CollectAssignments(List<Statement> statements)
            {
                var assignments = new Dictionary<(int Scope, string Name), Assignment>();
                for (int index = 0; index < statements.Count; index++)
                {
                    Statement statement = statements[index];
                    IToken[] code = statement.Tokens.Where(t => !(t is CommentToken)).ToArray();
                    if (code.Length == 0)
                        continue;
                    NameToken? target = null;
                    List<IToken>? value = null;
                    if ((code.Length >= 3) && (code[0] is NameToken plainTarget) && (code[1].Content == "="))
                    {
                        target = plainTarget;
                        value = code.Skip(2).ToList();
                    }
                    else if ((code.Length >= 2) && (IsKeyword(code[0], "SET") || IsKeyword(code[0], "REDIM")) && (code[code.Length > 2 && IsKeyword(code[1], "PRESERVE") ? 2 : 1] is NameToken otherTarget))
                    {
                        target = otherTarget;
                    }
                    if (target == null)
                        continue;
                    var key = (statement.Scope, target.Content.ToUpperInvariant());
                    if (!assignments.TryGetValue(key, out Assignment? assignment))
                    {
                        assignment = new Assignment();
                        assignments[key] = assignment;
                    }
                    assignment.Count++;
                    assignment.StatementIndex = index;
                    assignment.BlockDepth = statement.BlockDepth;
                    assignment.Value = value ?? new List<IToken>();
                    if (value == null)
                        assignment.Count++; // Set / ReDim: never a constant
                }
                return assignments;
            }

            private static Dictionary<(int Scope, string Name), int> CountUses(List<Statement> statements)
            {
                var uses = new Dictionary<(int Scope, string Name), int>();
                foreach (Statement statement in statements)
                {
                    foreach (NameToken name in statement.Tokens.OfType<NameToken>())
                    {
                        var key = (statement.Scope, name.Content.ToUpperInvariant());
                        uses[key] = uses.TryGetValue(key, out int count) ? count + 1 : 1;
                    }
                }
                return uses;
            }

            private sealed class FoldContext
            {
                public FoldContext(List<Statement> statements, int statementIndex, Dictionary<(int Scope, string Name), List<IToken>> constants, Dictionary<(int Scope, string Name), Assignment> assignments, Dictionary<(int Scope, string Name), int> uses)
                {
                    Statements = statements;
                    StatementIndex = statementIndex;
                    Constants = constants;
                    Assignments = assignments;
                    Uses = uses;
                }

                public List<Statement> Statements { get; }

                public int StatementIndex { get; }

                public Dictionary<(int Scope, string Name), List<IToken>> Constants { get; }

                public Dictionary<(int Scope, string Name), Assignment> Assignments { get; }

                public Dictionary<(int Scope, string Name), int> Uses { get; }

                public int Scope => Statements[StatementIndex].Scope;
            }

            /// <summary>
            /// The value of a constant string expression: literals (strings, whole numbers), Const values, vbCrLf / vbCr / vbLf / vbTab / vbNewLine
            /// and variables assigned such a value once (C1), joined with &amp;, in brackets
            /// </summary>
            private static bool TryFold(List<IToken> expression, FoldContext context, int nesting, out string value)
            {
                value = "";
                if ((expression.Count == 0) || (nesting > 4))
                    return false;
                var builder = new System.Text.StringBuilder();
                int position = 0;
                while (true)
                {
                    if (!TryFoldTerm(expression, ref position, context, nesting, out string term))
                        return false;
                    builder.Append(term);
                    if (position == expression.Count)
                        break;
                    if (expression[position].Content != "&")
                        return false;
                    position++;
                }
                value = builder.ToString();
                return true;
            }

            private static bool TryFoldTerm(List<IToken> expression, ref int position, FoldContext context, int nesting, out string value)
            {
                value = "";
                if (position >= expression.Count)
                    return false;
                IToken token = expression[position];
                if (token is StringToken text)
                {
                    value = text.Content;
                    position++;
                    return true;
                }
                if ((token is NumericValueToken number) && long.TryParse(number.Content, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out long whole))
                {
                    value = whole.ToString(CultureInfo.InvariantCulture);
                    position++;
                    return true;
                }
                if (token is BuiltInValueToken builtIn)
                {
                    string? constant = builtIn.Content.ToUpperInvariant() switch
                    {
                        "VBCRLF" => "\r\n",
                        "VBNEWLINE" => "\r\n",
                        "VBCR" => "\r",
                        "VBLF" => "\n",
                        "VBTAB" => "\t",
                        _ => null,
                    };
                    if (constant == null)
                        return false;
                    value = constant;
                    position++;
                    return true;
                }
                if (token is OpenBrace)
                {
                    int depth = 0;
                    int end = position;
                    for (; end < expression.Count; end++)
                    {
                        if (expression[end] is OpenBrace)
                            depth++;
                        else if ((expression[end] is CloseBrace) && (--depth == 0))
                            break;
                    }
                    if (end >= expression.Count)
                        return false;
                    if (!TryFold(expression.Skip(position + 1).Take(end - position - 1).ToList(), context, nesting + 1, out value))
                        return false;
                    position = end + 1;
                    return true;
                }
                if ((token is NameToken name) && TryFoldName(name, context, nesting, out value))
                {
                    position++;
                    return true;
                }
                return false;
            }

            private static bool TryFoldName(NameToken name, FoldContext context, int nesting, out string value)
            {
                value = "";
                string upperName = name.Content.ToUpperInvariant();
                if (context.Constants.TryGetValue((context.Scope, upperName), out List<IToken>? constant) || context.Constants.TryGetValue((0, upperName), out constant))
                    return TryFold(constant, context, nesting + 1, out value);

                // C1: assigned once, before this statement, not in a block (it runs before it), in the same scope - and the name is used for nothing
                // else in this scope than the assignment and this statement
                if (!context.Assignments.TryGetValue((context.Scope, upperName), out Assignment? assignment) || (assignment.Count != 1))
                    return false;
                if ((assignment.StatementIndex >= context.StatementIndex) || (assignment.BlockDepth != 0))
                    return false;
                if ((context.Scope != 0) && context.Uses.ContainsKey((0, upperName)))
                    return false; // the name of a variable of the script
                if ((context.Scope == 0) && context.Uses.Keys.Any(key => (key.Scope != 0) && (key.Name == upperName)))
                    return false; // a variable of the script that a procedure may change
                int usesInStatement = context.Statements[context.StatementIndex].Tokens.OfType<NameToken>().Count(t => string.Equals(t.Content, upperName, StringComparison.OrdinalIgnoreCase));
                if (context.Uses[(context.Scope, upperName)] != 1 + usesInStatement)
                    return false;
                return TryFold(assignment.Value, context, nesting + 1, out value);
            }

            /// <summary>
            /// Eval(code) - the expression in brackets
            /// </summary>
            private List<IToken> RewriteEvals(List<IToken> tokens, FoldContext context, int depth)
            {
                var result = new List<IToken>();
                for (int index = 0; index < tokens.Count; index++)
                {
                    IToken token = tokens[index];
                    if (!((token is BuiltInFunctionToken function) && IsName(function, "EVAL") && (index + 1 < tokens.Count) && (tokens[index + 1] is OpenBrace)))
                    {
                        result.Add(token);
                        continue;
                    }
                    int end = FindCloseBrace(tokens, index + 1);
                    List<IToken> argument = (end < 0) ? new List<IToken>() : tokens.Skip(index + 2).Take(end - index - 2).ToList();
                    if ((end < 0) || (depth >= MaximumDepth) || !TryFold(argument, context, 0, out string code))
                    {
                        result.Add(token);
                        continue;
                    }
                    IToken[] expression = ParseCode(code, token.LineIndex, depth);
                    // an expression with a syntax error ("1 +", "1 2") is the error "Syntax error" (1002) of the script at its statement, as cscript names it
                    // (a literal is code of the script - strict default, #256) - it was a message of Skrypton (issue #422 F43)
                    if ((expression.Length > 0) && !expression.Any(t => t is AbstractEndOfStatementToken) && !IsValidCode("Dim evaluated__ : evaluated__ = (" + code + ")"))
                        throw CodeBlocks.Handlers.StatementHandler.ErrorAt(CodeBlocks.Handlers.StatementHandler.SyntaxError, tokens[0], null); // at the statement, as cscript
                    if ((expression.Length == 0) || expression.Any(t => t is AbstractEndOfStatementToken))
                    {
                        result.Add(token); // not a single expression: as it was
                        continue;
                    }
                    result.Add(new OpenBrace(token.LineIndex));
                    result.AddRange(expression);
                    result.Add(new CloseBrace(token.LineIndex));
                    index = end;
                }
                return result;
            }

            private static int FindCloseBrace(List<IToken> tokens, int openIndex)
            {
                int depth = 0;
                for (int index = openIndex; index < tokens.Count; index++)
                {
                    if (tokens[index] is OpenBrace)
                        depth++;
                    else if ((tokens[index] is CloseBrace) && (--depth == 0))
                        return index;
                }
                return -1;
            }

            /// <summary>
            /// Execute code / ExecuteGlobal code - as a statement, also after Then / Else of a single-line If
            /// </summary>
            private List<IToken> RewriteExecute(List<IToken> tokens, Statement statement, FoldContext context, int depth, List<IToken> hoisted, HashSet<int> scopesWithResumeNext)
            {
                for (int index = 0; index < tokens.Count; index++)
                {
                    IToken token = tokens[index];
                    if (!((token is BuiltInFunctionToken function) && (IsName(function, "EXECUTE") || IsName(function, "EXECUTEGLOBAL"))))
                        continue;
                    bool atStart = (index == 0) || IsKeyword(tokens[index - 1], "THEN") || IsKeyword(tokens[index - 1], "ELSE");
                    if (!atStart || (depth >= MaximumDepth))
                        continue;
                    bool singleLineIf = index > 0;
                    int end = index + 1;
                    while ((end < tokens.Count) && !(singleLineIf && IsKeyword(tokens[end], "ELSE")))
                        end++;
                    List<IToken> argument = tokens.Skip(index + 1).Take(end - index - 1).ToList();
                    if ((argument.Count > 1) && (argument[0] is OpenBrace) && (FindCloseBrace(argument, 0) == argument.Count - 1))
                        argument = argument.Skip(1).Take(argument.Count - 2).ToList();
                    List<IToken>? replacement;
                    if ((argument.Count == 1) && (argument[0] is NumericValueToken))
                        continue; // Execute 5: not a string - a Type mismatch when the statement runs
                    // The code of Execute has its own On Error state (as a call - verified with cscript): an error in it ends the code, and its
                    // On Error does not change the one of the procedure. Inlined code would share the On Error of the procedure - so code with On
                    // Error, or in a scope with On Error Resume Next, runs as code of the run time (a syntax error in it is still an error of the
                    // script: then it is inlined and the translation reports it).
                    bool hasOwnErrorState = scopesWithResumeNext.Contains(statement.Scope);
                    if (TryFold(argument, context, 0, out string code))
                    {
                        if ((hasOwnErrorState || HasOnError(code, token.LineIndex)) && _isValidCode(code))
                            continue;
                        if (!TryTranslateCode(code, function, statement, token, depth, singleLineIf, allowDefinitions: true, hoisted, out replacement))
                            continue;
                    }
                    else if (singleLineIf || hasOwnErrorState || !TryTranslateKnownSet(argument, tokens.Skip(index).Take(end - index).ToList(), function, statement, token, context, depth, hoisted, out replacement))
                    {
                        continue;
                    }
                    return tokens.Take(index).Concat(replacement).Concat(tokens.Skip(end)).ToList();
                }
                return tokens;
            }

            /// <summary>
            /// C2: Execute name - the variable is assigned one of known constant values (a statement "name = constant" anywhere in the script): Select
            /// Case on its value at run time, with the code of each known value translated, and the statement as it was for any other value
            /// </summary>
            private bool TryTranslateKnownSet(List<IToken> argument, List<IToken> original, BuiltInFunctionToken function, Statement statement, IToken token, FoldContext context, int depth, List<IToken> hoisted, out List<IToken> replacement)
            {
                replacement = new List<IToken>();
                if ((argument.Count != 1) || (argument[0].GetType() != typeof(NameToken)))
                    return false;
                string upperName = argument[0].Content.ToUpperInvariant();
                var values = new List<string>();
                for (int index = 0; index < context.Statements.Count; index++)
                {
                    IToken[] code = context.Statements[index].Tokens.Where(t => !(t is CommentToken)).ToArray();
                    if ((code.Length < 3) || !(code[0] is NameToken target) || !string.Equals(target.Content, upperName, StringComparison.OrdinalIgnoreCase) || (code[1].Content != "="))
                        continue;
                    var valueContext = new FoldContext(context.Statements, index, context.Constants, context.Assignments, context.Uses);
                    if (TryFold(code.Skip(2).ToList(), valueContext, 0, out string value) && !values.Contains(value, StringComparer.Ordinal))
                        values.Add(value);
                }
                if ((values.Count == 0) || values.Contains(""))
                    return false; // (Case "" is also Empty - Execute Empty is an error, Type mismatch)

                var cases = new List<IToken>();
                var caseHoisted = new List<IToken>();
                foreach (string value in values)
                {
                    if (!IsValidCode(value) || HasOnError(value, token.LineIndex)
                        || !TryTranslateCode(value, function, statement, token, depth, singleLineIf: false, allowDefinitions: false, caseHoisted, out List<IToken> caseCode))
                        return false;
                    cases.AddRange(Tokenize("Case " + ToStringExpression(value), token.LineIndex));
                    cases.Add(new EndOfStatementNewLineToken(token.LineIndex));
                    cases.AddRange(caseCode);
                    if (caseCode.Count > 0)
                        cases.Add(new EndOfStatementNewLineToken(token.LineIndex));
                }
                hoisted.AddRange(caseHoisted);
                replacement.AddRange(Tokenize("Select Case", token.LineIndex));
                replacement.AddRange(argument);
                replacement.Add(new EndOfStatementNewLineToken(token.LineIndex));
                replacement.AddRange(cases);
                replacement.AddRange(Tokenize("Case Else", token.LineIndex));
                replacement.Add(new EndOfStatementNewLineToken(token.LineIndex));
                replacement.AddRange(original); // code that is not known: when the statement runs (not translated yet)
                replacement.Add(new EndOfStatementNewLineToken(token.LineIndex));
                replacement.AddRange(Tokenize("End Select", token.LineIndex));
                return true;
            }

            /// <summary>
            /// Whether the code of a known value (C2) can be parsed: the value may never run, so a syntax error in it is not an error of the script -
            /// the statement stays code of the run time (an error when it runs with that value)
            /// </summary>
            private bool IsValidCode(string code) => _isValidCode(code);

            /// <summary>
            /// The procedures that have Execute / Eval with code of the run time (its argument is not a constant): their other Execute / Eval are not
            /// inlined either - code of the run time may declare local variables of the call (Dim) that the other code uses, so all of it resolves
            /// its names in the scope of the call when it runs (a syntax error in a literal is still an error of the script - that code is inlined)
            /// </summary>
            private HashSet<int> FindProceduresWithCodeOfTheRunTime(List<Statement> statements, Dictionary<(int Scope, string Name), List<IToken>> constants, Dictionary<(int Scope, string Name), Assignment> assignments, Dictionary<(int Scope, string Name), int> uses)
            {
                var scopes = new HashSet<int>();
                var scopesWithInvalidLiteral = new HashSet<int>();
                for (int index = 0; index < statements.Count; index++)
                {
                    Statement statement = statements[index];
                    if (statement.Scope == 0)
                        continue;
                    var context = new FoldContext(statements, index, constants, assignments, uses);
                    foreach (List<IToken> argument in DynamicCodeArguments(statement.Tokens))
                    {
                        if (!TryFold(argument, context, 0, out string code))
                            scopes.Add(statement.Scope);
                        else if (!_isValidCode(code))
                            scopesWithInvalidLiteral.Add(statement.Scope);
                    }
                }
                scopes.ExceptWith(scopesWithInvalidLiteral);
                return scopes;
            }

            /// <summary>
            /// The arguments of Execute / ExecuteGlobal (the rest of the statement) and Eval(...) in the statement
            /// </summary>
            private static IEnumerable<List<IToken>> DynamicCodeArguments(List<IToken> tokens)
            {
                for (int index = 0; index < tokens.Count; index++)
                {
                    if (!(tokens[index] is BuiltInFunctionToken function))
                        continue;
                    if (IsName(function, "EVAL") && (index + 1 < tokens.Count) && (tokens[index + 1] is OpenBrace))
                    {
                        int end = FindCloseBrace(tokens, index + 1);
                        if (end > index)
                            yield return tokens.Skip(index + 2).Take(end - index - 2).ToList();
                    }
                    else if (IsName(function, "EXECUTE") || IsName(function, "EXECUTEGLOBAL"))
                    {
                        List<IToken> argument = tokens.Skip(index + 1).TakeWhile(t => !IsKeyword(t, "ELSE")).ToList();
                        if ((argument.Count > 1) && (argument[0] is OpenBrace) && (FindCloseBrace(argument, 0) == argument.Count - 1))
                            argument = argument.Skip(1).Take(argument.Count - 2).ToList();
                        yield return argument;
                    }
                }
            }

            /// <summary>
            /// On Error Resume Next
            /// </summary>
            private static bool IsOnErrorResumeNext(List<IToken> tokens)
            {
                IToken[] code = tokens.Where(t => !(t is CommentToken)).ToArray();
                return (code.Length >= 4) && IsKeyword(code[0], "ON") && IsKeyword(code[1], "ERROR") && IsKeyword(code[2], "RESUME");
            }

            /// <summary>
            /// Whether the code has an On Error statement (its own On Error state - it must run as code of the run time)
            /// </summary>
            private bool HasOnError(string code, int lineIndex)
            {
                IToken[] tokens = Tokenize(code, lineIndex);
                for (int index = 0; index + 1 < tokens.Length; index++)
                {
                    if (IsKeyword(tokens[index], "ON") && IsKeyword(tokens[index + 1], "ERROR"))
                        return true;
                }
                return false;
            }

            /// <summary>
            /// The VBScript expression of a string: "..." joined with vbCrLf / vbCr / vbLf (a string literal has no line break)
            /// </summary>
            private static string ToStringExpression(string value)
            {
                var parts = new List<string>();
                var text = new System.Text.StringBuilder();
                for (int index = 0; index < value.Length; index++)
                {
                    char c = value[index];
                    string? lineBreak = null;
                    if ((c == '\r') && (index + 1 < value.Length) && (value[index + 1] == '\n'))
                    {
                        lineBreak = "vbCrLf";
                        index++;
                    }
                    else if (c == '\r')
                    {
                        lineBreak = "vbCr";
                    }
                    else if (c == '\n')
                    {
                        lineBreak = "vbLf";
                    }
                    if (lineBreak == null)
                    {
                        text.Append(c == '"' ? "\"\"" : c.ToString());
                        continue;
                    }
                    if (text.Length > 0)
                        parts.Add("\"" + text + "\"");
                    text.Clear();
                    parts.Add(lineBreak);
                }
                if ((text.Length > 0) || (parts.Count == 0))
                    parts.Add("\"" + text + "\"");
                return string.Join(" & ", parts);
            }

            /// <summary>
            /// The tokens of the code of Execute / ExecuteGlobal in the place of the statement (definitions of ExecuteGlobal go to hoisted)
            /// </summary>
            private bool TryTranslateCode(string code, BuiltInFunctionToken function, Statement statement, IToken token, int depth, bool singleLineIf, bool allowDefinitions, List<IToken> hoisted, out List<IToken> replacement)
            {
                replacement = new List<IToken>();
                IToken[] parsed = ParseCode(code, token.LineIndex, depth);
                bool isGlobal = IsName(function, "EXECUTEGLOBAL") || (statement.Scope == 0);
                SplitDefinitions(parsed, out List<IToken> definitions, out List<IToken> executable);
                if (definitions.Count > 0)
                {
                    if (!isGlobal && Split(definitions.ToArray()).All(d => d.Tokens.Count > 0 && (IsKeyword(d.Tokens[0], "DIM") || IsKeyword(d.Tokens[0], "CONST"))))
                    {
                        // Dim / Const in the code of Execute in a procedure: a local variable / constant of the procedure
                        executable = parsed.ToList();
                    }
                    else if (isGlobal && allowDefinitions)
                    {
                        hoisted.AddRange(definitions);
                    }
                    else
                    {
                        return false; // a Sub / Function / Class in the code of Execute in a procedure (or of one of known values): as it was
                    }
                }
                if (isGlobal && (statement.Scope != 0) && executable.Any(t => !(t is AbstractEndOfStatementToken)))
                {
                    // ExecuteGlobal in a procedure: the statements run in the global scope - a generated procedure of the script
                    string procedureName = GlobalCodeProcedurePrefix + (++_generatedProcedures).ToString(CultureInfo.InvariantCulture);
                    hoisted.AddRange(Tokenize("Sub " + procedureName, token.LineIndex));
                    hoisted.Add(new EndOfStatementNewLineToken(token.LineIndex));
                    hoisted.AddRange(executable);
                    if (!(executable.LastOrDefault() is AbstractEndOfStatementToken))
                        hoisted.Add(new EndOfStatementNewLineToken(token.LineIndex));
                    hoisted.AddRange(Tokenize("End Sub", token.LineIndex));
                    hoisted.Add(new EndOfStatementNewLineToken(token.LineIndex));
                    replacement = Tokenize(procedureName, token.LineIndex).ToList();
                    return true;
                }
                List<IToken> statements = executable.SkipWhile(t => t is AbstractEndOfStatementToken).ToList();
                if (statement.Scope != 0)
                {
                    // Execute in a procedure: a name that the procedure does not have yet is created as a global variable (not a local one)
                    // (not a member of an object - o.Name)
                    statements = statements.Select((t, i) => ((t.GetType() == typeof(NameToken)) && !((i > 0) && (statements[i - 1] is MemberAccessorOrDecimalPointToken)))
                        ? new ExecuteCodeNameToken((NameToken)t)
                        : t).ToList();
                }
                while ((statements.Count > 0) && (statements[statements.Count - 1] is AbstractEndOfStatementToken))
                    statements.RemoveAt(statements.Count - 1);
                if (singleLineIf)
                {
                    // only statements on one line (Execute "a = 1 : b = 2") after Then / Else
                    if (statements.Any(t => t is EndOfStatementNewLineToken))
                        return false;
                    if (statements.Count == 0)
                        statements = Tokenize("Rem", token.LineIndex).ToList();
                }
                replacement = statements; // Execute "" - nothing
                return true;
            }

            /// <summary>
            /// Sub / Function / Class blocks and Dim / Const statements of the code (definitions of the script for ExecuteGlobal) - and the other
            /// statements
            /// </summary>
            private static void SplitDefinitions(IToken[] code, out List<IToken> definitions, out List<IToken> executable)
            {
                definitions = new List<IToken>();
                executable = new List<IToken>();
                List<Statement> statements = Split(code);
                bool inDefinition = false;
                foreach (Statement statement in statements)
                {
                    IToken[] head = statement.Tokens.Where(t => !(t is CommentToken)).SkipWhile(t => IsKeyword(t, "PUBLIC") || IsKeyword(t, "PRIVATE") || IsKeyword(t, "DEFAULT")).ToArray();
                    bool starts = (head.Length > 0) && (IsKeyword(head[0], "SUB") || IsKeyword(head[0], "FUNCTION") || IsKeyword(head[0], "CLASS") || IsKeyword(head[0], "PROPERTY"));
                    bool ends = (head.Length >= 2) && IsKeyword(head[0], "END") && (IsKeyword(head[1], "SUB") || IsKeyword(head[1], "FUNCTION") || IsKeyword(head[1], "CLASS"));
                    bool declaration = (head.Length > 0) && (IsKeyword(head[0], "DIM") || IsKeyword(head[0], "CONST"));
                    List<IToken> target = (inDefinition || starts || ends || declaration) ? definitions : executable;
                    target.AddRange(statement.Tokens);
                    target.Add(statement.End ?? new EndOfStatementNewLineToken(statement.Tokens.LastOrDefault()?.LineIndex ?? 0));
                    if (starts && !IsKeyword(head[0], "PROPERTY"))
                        inDefinition = true;
                    if (ends)
                        inDefinition = false;
                }
            }

            /// <summary>
            /// The tokens of the code, on the line of the statement (a syntax error is a translation error of the script), with its own literal Execute /
            /// Eval inlined
            /// </summary>
            private IToken[] ParseCode(string code, int lineIndex, int depth)
            {
                IToken[] tokens = Tokenize(code, lineIndex).SkipWhile(t => t is AbstractEndOfStatementToken).ToArray();
                return Run(tokens, depth + 1);
            }

            private IToken[] Tokenize(string code, int lineIndex)
            {
                // the line breaks in front put the tokens on the line of the statement (and the next lines of the code below it) - the first line is 1
                return _tokenize(new string('\n', Math.Max(0, lineIndex - 1)) + code).SkipWhile(t => t is AbstractEndOfStatementToken).ToArray();
            }
        }
    }
}
