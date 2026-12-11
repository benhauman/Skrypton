using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    /// <summary>
    /// This handles both Dim and ReDim statements
    /// </summary>
    public sealed class DimHandler : AbstractBlockHandler // public due to tests
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            // Note: Dim statement in VBScript can only have constant dimensions specified,
            // variables can not be used (only in ReDim statements). Strings are technically
            // valid (they will be cast to integers, as will decimals) and so is the value
            // -1 (which appears to uninitialise the array), but these are NOT going to be
            // allowed here. Similarly, constant statements are accetable (eg. 1+1), but
            // we're not going to allow them either.
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                return null;

            // Can we handle the content?
            DimType dimType;
            int tokensConsumed;
            if (!canBeHandled(tokens, out tokensConsumed, out dimType))
                return null;
            ThrowIfTheDeclarationIsInvalid(tokens, tokensConsumed, isReDim: (dimType == DimType.ReDim) || (dimType == DimType.ReDimPreserve));
            if (tokens.Count == tokensConsumed)
                throw new ArgumentException("DimHandler recognises opening AtomToken(s), but there is no following content");

            int statementLineIndex = tokens[0].LineIndex;
            // Get raw variable content (one token if just variable, three tokens if array
            // without dimensions, four tokens if 1D array, etc..)
            List<List<IToken>> variablesData = getEntryList(tokens, tokensConsumed, new EndOfStatementNewLineToken(tokens[tokensConsumed - 1].LineIndex));

            // Trim out the opening keyword(s)
            tokens.RemoveRange(0, tokensConsumed);

            // Translate DimStatement.DimVariable objects
            List<DimVariable> variables = new List<DimVariable>();
            foreach (List<IToken> variableData in variablesData)
                variables.Add(translateRawVariableData(variableData));

            // Remove all variable data from token list..
            foreach (List<IToken> entry in variablesData)
                tokens.RemoveRange(0, entry.Count);
            tokens.RemoveRange(0, variablesData.Count - 1); // Ensure that any argument separators are removed as well as the variable names / dimension

            // .. and the EndOfStatmentToken (unless this statement was the last content, in which case there will be no remaining tokens)
            if (tokens.Count > 0)
                tokens.RemoveAt(0);

            // Return final object
            if (dimType == DimType.Dim)
                return new DimStatement(statementLineIndex, variables);
            else if (dimType == DimType.ReDim)
                return new ReDimStatement(statementLineIndex, false, variables);
            else if (dimType == DimType.ReDimPreserve)
                return new ReDimStatement(statementLineIndex, true, variables);
            else if (dimType == DimType.Public)
                return new PublicVariableStatement(statementLineIndex, variables);
            else if (dimType == DimType.Private)
                return new PrivateVariableStatement(statementLineIndex, variables);
            else
                throw new InvalidOperationException($"Ended up with unexpected DimType value! Line:{statementLineIndex}");
        }

        /// <summary>
        /// Does it look like we can work with the token stream? If so, return some data
        /// regarding what statement type it is, and how many tokens were required to
        /// define that type
        /// </summary>
        private static bool canBeHandled(List<IToken> tokens, out int tokensConsumed, out DimType dimType)
        {
            // Private Const / Public Const (of the script) is a Const statement (issue #379)
            if (checkAtomTokenPattern(tokens, ["PRIVATE", "CONST"], false) || checkAtomTokenPattern(tokens, ["PUBLIC", "CONST"], false))
            {
                tokensConsumed = 0;
                dimType = DimType.Dim;
                return false;
            }
            if (checkAtomTokenPattern(tokens, "DIM", false))
            {
                tokensConsumed = 1;
                dimType = DimType.Dim;
                return true;
            }
            if (checkAtomTokenPattern(tokens, "REDIM", false))
            {
                if (checkAtomTokenPattern(tokens, ["REDIM", "PRESERVE"], false))
                {
                    tokensConsumed = 2;
                    dimType = DimType.ReDimPreserve;
                }
                else
                {
                    tokensConsumed = 1;
                    dimType = DimType.ReDim;
                }
                return true;
            }
            if (checkAtomTokenPattern(tokens, ["PUBLIC"], false))
            {
                if (!checkAtomTokenPattern(tokens, ["PUBLIC", "FUNCTION"], false)
                && !checkAtomTokenPattern(tokens, ["PUBLIC", "PROPERTY"], false)
                && !checkAtomTokenPattern(tokens, ["PUBLIC", "DEFAULT", "PROPERTY"], false)
                && !checkAtomTokenPattern(tokens, ["PUBLIC", "SUB"], false))
                {
                    tokensConsumed = 1;
                    dimType = DimType.Public;
                    return true;
                }
            }
            if (checkAtomTokenPattern(tokens, "PRIVATE", false))
            {
                if (!checkAtomTokenPattern(tokens, ["PRIVATE", "FUNCTION"], false)
                && !checkAtomTokenPattern(tokens, ["PRIVATE", "PROPERTY"], false)
                && !checkAtomTokenPattern(tokens, ["PRIVATE", "SUB"], false))
                {
                    tokensConsumed = 1;
                    dimType = DimType.Private;
                    return true;
                }
            }
            tokensConsumed = 0;
            dimType = DimType.Unknown;
            return false;
        }

        /// <summary>
        /// The message of a dimension of Dim that is not a number (VBScript error 1026): "Dim a(x)", "Dim a(1,)"
        /// </summary>
        internal const string ExpectedIntegerConstant = "Expected integer constant";

        /// <summary>
        /// The message of a ReDim without the brackets of the dimensions (VBScript error 1005): "ReDim a,"
        /// </summary>
        internal const string ExpectedOpenBrace = "Expected '('";

        /// <summary>
        /// The names of Dim / Private / Public / ReDim, as cscript (issue #422 T4) - they compiled ("Dim a,") or failed with a message of Skrypton:
        /// a name is expected first and after each "," ("Expected identifier": "Dim a,", "Dim , a", "Dim 1"); after a name "(", "," or the end of the
        /// statement ("Expected end of statement": "Dim a b", "Dim a.b"); the dimensions of Dim are numbers ("Expected integer constant": "Dim a(x)",
        /// "Dim a(1,)", "Expected ')'": "Dim a(1 2)"); ReDim needs the brackets ("Expected '('": "ReDim a,"), its dimensions are expressions
        /// ("ReDim a(1,)": "Syntax error"). A sign of a dimension ("Dim a(-1)") is left to the translation.
        /// </summary>
        private static void ThrowIfTheDeclarationIsInvalid(List<IToken> tokens, int start, bool isReDim)
        {
            int index = start;
            while (true)
            {
                IToken? token = TokenOfTheStatement(tokens, index);
                IToken previous = tokens[index - 1];
                if ((token == null) || !StatementHandler.IsIdentifier(token))
                    throw StatementHandler.ErrorAt(StatementHandler.ExpectedIdentifier, EndOrToken(tokens, index), previous);
                index++;
                token = TokenOfTheStatement(tokens, index);
                if (isReDim && !(token is OpenBrace))
                    throw StatementHandler.ErrorAt(ExpectedOpenBrace, EndOrToken(tokens, index), tokens[index - 1]);
                if (token is OpenBrace)
                {
                    int close = isReDim ? ReDimBounds(tokens, index) : DimBounds(tokens, index + 1);
                    if (close < 0)
                        return; // a sign of a dimension: left to the translation
                    index = close + 1;
                    token = TokenOfTheStatement(tokens, index);
                }
                if (token == null)
                    return;
                if (!(token is ArgumentSeparatorToken))
                    throw StatementHandler.ErrorAt(StatementHandler.ExpectedEndOfStatement, token, null);
                index++;
            }
        }

        /// <summary>
        /// The dimensions of Dim from tokens[index] (after "("): numbers separated by "," - the index of the ")", -1 at a sign
        /// </summary>
        private static int DimBounds(List<IToken> tokens, int index)
        {
            IToken? token = TokenOfTheStatement(tokens, index);
            if (token is CloseBrace)
                return index; // "Dim a()"
            while (true)
            {
                if ((token is OperatorToken) && ((token.Content == "-") || (token.Content == "+")))
                    return -1;
                if (!(token is NumericValueToken))
                    throw StatementHandler.ErrorAt(ExpectedIntegerConstant, EndOrToken(tokens, index), tokens[index - 1]);
                index++;
                token = TokenOfTheStatement(tokens, index);
                if (token is CloseBrace)
                    return index;
                if (!(token is ArgumentSeparatorToken))
                    throw StatementHandler.ErrorAt(StatementHandler.ExpectedCloseBrace, EndOrToken(tokens, index), tokens[index - 1]);
                index++;
                token = TokenOfTheStatement(tokens, index);
            }
        }

        /// <summary>
        /// The dimensions of ReDim from the "(" at tokens[open]: expressions, checked as the arguments of a call - the index of the ")"
        /// </summary>
        private static int ReDimBounds(List<IToken> tokens, int open)
        {
            IToken? first = TokenOfTheStatement(tokens, open + 1);
            if ((first == null) || (first is CloseBrace))
                throw StatementHandler.ErrorAt(StatementHandler.SyntaxError, EndOrToken(tokens, open + 1), tokens[open]); // "ReDim x()", "ReDim x(": a dimension is missing
            int depth = 0;
            int index = open;
            for (; TokenOfTheStatement(tokens, index) != null; index++)
            {
                if (tokens[index] is OpenBrace)
                    depth++;
                else if ((tokens[index] is CloseBrace) && (--depth == 0))
                    break;
            }
            bool closed = TokenOfTheStatement(tokens, index) != null;
            List<IToken> item = tokens.GetRange(open - 1, (closed ? index + 1 : index) - (open - 1)); // the name and its brackets
            StatementHandler.ThrowIfTheExpressionIsInvalid(item, EndOrToken(tokens, closed ? index + 1 : index), StatementHandler.ExpectedEndOfStatement, recoverable: false);
            if (!closed)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedCloseBrace, EndOrToken(tokens, index), tokens[index - 1]); // "ReDim a(1"
            return index;
        }

        internal enum DimType
        {
            Unknown,
            Dim,
            ReDim,
            ReDimPreserve,
            Public,
            Private
        }

        private static DimVariable translateRawVariableData(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                throw new ArgumentException("zero tokens - invalid");
            foreach (IToken token in tokens)
            {
                if (token == null)
                    throw new InvalidOperationException("Invalid token - null");
                if ((!(token is AtomToken)) && (!(token is DateLiteralToken)) && (!(token is StringToken)))
                    throw new InvalidOperationException("Invalid token - not AtomToken or StringToken");
            }

            // Get name (if no other content, we're all done!)
            var nameToken = tokens[0];
            if (tokens.Count == 1)
            {
                //IToken? recognisedType = NameToken.TryToGetAsRecognisedType(nameToken.ContentUpperX(), false, nameToken.LineIndex);
                //bool skipRecognition = (recognisedType != null) && (recognisedType is BuiltInFunctionToken binFun) && binFun.ContentUpperX().UpperText == "SPACE";
                return new DimVariable(new NameToken(false, nameToken.ContentUpperX(), nameToken.LineIndex).WithColumnOf(nameToken), null);
            }

            // Ensure next token and last token are "(" and ")"
            if (tokens.Count == 2)
                throw new InvalidOperationException("Invalid token sequence");
            if ((tokens[1].Content != "(") || (tokens[tokens.Count - 1].Content != ")"))
                throw new InvalidOperationException("Invalid token sequence");

            // If there were only three tokens, we're all done!
            if (tokens.Count == 3)
            {
                return new DimVariable(new NameToken(false, nameToken.ContentUpperX(), nameToken.LineIndex).WithColumnOf(nameToken), new List<CodeExpression>());
            }

            // Use base.getEntryList to be flexible and grab dimension declarations
            // as Statement instances
            List<CodeExpression> dimensions = new List<CodeExpression>();
            List<List<IToken>> dimStatements = getEntryList(tokens, 2, AtomToken.GetNewToken(")".ToUpperX(), hasLeadingWhiteSpace: false, nameToken.LineIndex));
            foreach (List<IToken> dimStatement in dimStatements)
            {
                dimensions.Add(new CodeExpression(dimStatement));
            }

            return new DimVariable(new NameToken(false, nameToken.ContentUpperX(), nameToken.LineIndex).WithColumnOf(nameToken), dimensions);
        }
    }
}
