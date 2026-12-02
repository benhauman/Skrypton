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

        private static bool HasValue(BuiltInValueToken builtIn, NumericValueToken number)
        {
            // the constants of VBScript (VBScriptConstants, as the translation of a built-in value)
            System.Reflection.PropertyInfo? constant = typeof(Skrypton.RuntimeSupport.VBScriptConstants).GetProperty(builtIn.Content, System.Reflection.BindingFlags.IgnoreCase | System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static);
            object? value = constant?.GetValue(null);
            return (value != null) && (value is IConvertible) && !(value is string) && !(value is bool)
                && (Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture) == number.Value);
        }
    }
}
