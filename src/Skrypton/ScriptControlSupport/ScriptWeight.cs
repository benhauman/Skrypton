using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The weight of a script (issue #464): how much work it is for Skrypton to verify, translate and compile it. Lines and characters count the
    /// comments and the layout too; the time of a verification follows the tokens - the code without comments and ends of statements. Weight is
    /// Tokens / 100,000: one decimal value per program, the same on every machine and in every version of Skrypton, and additive - the weight of a
    /// program is the sum of the weights of its parts. The speed of a machine is then seconds per weight unit (s/W).
    /// </summary>
    public sealed class ScriptWeight
    {
        /// <summary>
        /// The tokens of one weight unit
        /// </summary>
        public const int TokensPerWeightUnit = 100000;

        private ScriptWeight(int lines, int characters, int tokens, int statements)
        {
            Lines = lines;
            Characters = characters;
            Tokens = tokens;
            Statements = statements;
        }

        /// <summary>
        /// The lines of the script (an empty script has none)
        /// </summary>
        public int Lines { get; }

        /// <summary>
        /// The characters of the script
        /// </summary>
        public int Characters { get; }

        /// <summary>
        /// The tokens of the script without comments and ends of statements (names, keywords, operators, literals, brackets)
        /// </summary>
        public int Tokens { get; }

        /// <summary>
        /// The statements of the script that have code (a line with only a comment is none)
        /// </summary>
        public int Statements { get; }

        /// <summary>
        /// Tokens / 100,000, exact - round it to show it (eg. 0.082)
        /// </summary>
        public decimal Weight => (decimal)Tokens / TokensPerWeightUnit;

        /// <summary>
        /// The weight of a script, its literals read with the invariant culture
        /// </summary>
        public static ScriptWeight Measure(string code) => Measure(code, CultureInfo.InvariantCulture);

        /// <summary>
        /// The weight of a script, its literals read with culture (as CompileCode). A script that can not be broken into tokens as a whole (an error in
        /// a literal, eg. a date literal that is not closed) is measured line by line, without the lines that can not be broken into tokens.
        /// </summary>
        public static ScriptWeight Measure(string code, CultureInfo culture)
        {
            if (code == null) throw new ArgumentNullException(nameof(code));
            if (culture == null) throw new ArgumentNullException(nameof(culture));
            string[] lines = code.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            int lineCount = (code.Length == 0) ? 0 : lines.Length;
            (int Tokens, int Statements)? whole = Count(culture, code);
            if (whole is (int, int) counted)
                return new ScriptWeight(lineCount, code.Length, counted.Tokens, counted.Statements);
            int tokens = 0;
            int statements = 0;
            foreach (string line in lines)
            {
                if (Count(culture, line) is (int, int) ofLine)
                {
                    tokens += ofLine.Tokens;
                    statements += ofLine.Statements;
                }
            }
            return new ScriptWeight(lineCount, code.Length, tokens, statements);
        }

        /// <summary>
        /// The tokens and the statements of code, null if it can not be broken into tokens
        /// </summary>
        private static (int Tokens, int Statements)? Count(CultureInfo culture, string code)
        {
            IEnumerable<IToken> rawTokens;
            try
            {
                rawTokens = Skrypton.CSharpWriter.DefaultTranslator.GetRawTokens(culture, code);
            }
            catch (Exception e) when (!(e is OutOfMemoryException)) // the errors of the literals are raised as various exceptions
            {
                return null;
            }
            int tokens = 0;
            int statements = 0;
            bool statementHasCode = false;
            foreach (IToken token in rawTokens)
            {
                if (token is AbstractEndOfStatementToken)
                {
                    if (statementHasCode)
                        statements++;
                    statementHasCode = false;
                }
                else if (!(token is CommentToken))
                {
                    tokens++;
                    statementHasCode = true;
                }
            }
            if (statementHasCode)
                statements++;
            return (tokens, statements);
        }

        public override string ToString() => string.Format(CultureInfo.InvariantCulture, "W {0:0.000} ({1} tokens, {2} statements, {3} lines, {4} characters)", Weight, Tokens, Statements, Lines, Characters);
    }
}
