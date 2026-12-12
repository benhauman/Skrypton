using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class ConstHandler : AbstractBlockHandler
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));

            // Private Const / Public Const of the script: the modifier makes no difference to the value (issue #379)
            bool withModifier = checkAtomTokenPattern(tokens, ["PRIVATE", "CONST"], false) || checkAtomTokenPattern(tokens, ["PUBLIC", "CONST"], false);
            if (!withModifier && !checkAtomTokenPattern(tokens, "CONST", false))
                return null;

            ThrowIfTheDeclarationIsInvalid(tokens, withModifier ? 2 : 1);
            tokens.RemoveRange(0, withModifier ? 2 : 1); // Trim out the keyword(s) before trying to extract the values being set
            var values = new List<ConstStatement.ConstValueInitialisation>();
            while (true)
            {
                // a constant of a procedure may have the name of a built-in constant with its value (Const vbTextCompare = 1, for older
                // versions of VBScript - issue #380): the built-in constant is the same, the statement declares nothing
                if ((tokens.Count >= 3) && (tokens[0] is BuiltInValueToken builtIn) && (tokens[1] is OperatorToken) && (tokens[1].Content == "=")
                    && (tokens[2] is NumericValueToken number) && HasValue(builtIn, number))
                {
                    tokens.RemoveRange(0, 3);
                    if (tokens.Count == 0 || !(tokens[0] is ArgumentSeparatorToken))
                        break;
                    tokens.RemoveAt(0);
                    continue;
                }
                // a built-in constant with another value outside of a procedure is Name redefined, as VBScript - in a procedure it is a constant of the
                // procedure (FunctionHandler) - it was a message of Skrypton (issue #422)
                if ((tokens.Count >= 1) && (tokens[0] is BuiltInValueToken redefined))
                    throw CompilationErrorLine.WithPosition(new Skrypton.CSharpWriter.CodeTranslation.NameRedefinedException(new EscapedNameToken(("[" + redefined.Content + "]").ToUpperX(), redefined.LineIndex)), redefined);
                if ((tokens.Count < 3) || !(tokens[0] is NameToken) || !(tokens[1] is OperatorToken) || (tokens[1].Content != "="))
                    throw new ArgumentException("Invalid input - encountered invalid CONST statement");

                // a literal in brackets: Const C = (5) (issue #254)
                while ((tokens.Count >= 5) && (tokens[2] is OpenBrace) && (tokens[4] is CloseBrace))
                {
                    tokens.RemoveAt(4);
                    tokens.RemoveAt(2);
                }

                // Note: The ConstValueInitialisation constructor will throw an exception if tokens[2] is not an acceptable value (it must
                // be a literal or one of a set of acceptable built-in values, such as Empty, Null or Nothing)
                values.Add(new ConstStatement.ConstValueInitialisation(
                    (NameToken)tokens[0],
                    tokens[2]
                ));

                // Remove the tokens we've consumed and any comma separators between values - exit if there is no separator indicating that
                // another value follows
                tokens.RemoveRange(0, 3);
                if (tokens.Count == 0 || !(tokens[0] is ArgumentSeparatorToken))
                    break;
                tokens.RemoveAt(0); // Remove the separator and try to process the next value
            }
            return (values.Count == 0) ? new BlankLine() : new ConstStatement(values); // only built-in constants with their values: nothing to declare
        }

        /// <summary>
        /// The constants of Const, as cscript (issue #422 T4) - they failed with a message of Skrypton: a name first and after each ","
        /// ("Expected identifier": "Const = 1", "Const c = 1,"), "=" after the name ("Expected '='": "Const c 1", "Const c"), a value after "="
        /// that is checked as the expression of an assignment ("Syntax error": "Const c =", "Const c = 1 +"; "Expected end of statement": "Const c =
        /// 1 2")
        /// </summary>
        private static void ThrowIfTheDeclarationIsInvalid(List<IToken> tokens, int start)
        {
            int index = start;
            while (true)
            {
                IToken? name = TokenOfTheStatement(tokens, index);
                if ((name == null) || !StatementHandler.IsIdentifier(name))
                    throw StatementHandler.ErrorAt(StatementHandler.ExpectedIdentifier, EndOrToken(tokens, index), tokens[index - 1]);
                index++;
                IToken? equals = TokenOfTheStatement(tokens, index);
                if (!(equals is OperatorToken) || (equals.Content != "="))
                    throw StatementHandler.ErrorAt(StatementHandler.ExpectedEquals, EndOrToken(tokens, index), name);
                index++;
                List<IToken> value = new List<IToken>();
                int depth = 0;
                for (IToken? token = TokenOfTheStatement(tokens, index); (token != null) && !((depth == 0) && (token is ArgumentSeparatorToken)); token = TokenOfTheStatement(tokens, ++index))
                {
                    if (token is OpenBrace)
                        depth++;
                    else if (token is CloseBrace)
                        depth--;
                    value.Add(token);
                }
                StatementHandler.ThrowIfTheExpressionIsInvalid(value, EndOrToken(tokens, index), StatementHandler.ExpectedEndOfStatement, recoverable: false);
                if (TokenOfTheStatement(tokens, index) == null)
                    return;
                index++; // ","
            }
        }

        private static bool HasValue(BuiltInValueToken builtIn, NumericValueToken number)
        {
            // the numeric constants of VBScript (VBScriptConstants, as the translation of a built-in value)
            return Skrypton.RuntimeSupport.VBScriptConstants.Numbers.TryGetValue(builtIn.Content, out int value) && (value == number.Value);
        }
    }
}
