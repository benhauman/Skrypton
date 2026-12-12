using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class ClassHandler : AbstractBlockHandler
    {
        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count < 3)
                return null;

            // Look for start of function declaration
            if (!checkAtomTokenPattern(tokens, "CLASS", false))
                return null;
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            using IDisposable nesting = BlockNesting.EnterClass(blockStart); // a class in a procedure or a class is Syntax error (issue #422)
            StatementHandler.ThrowIfNotAName(tokens[1], tokens[0]); // "Class If" (issue #422 F38)
            if (!(tokens[1] is AtomToken))
                return null;
            if (!(tokens[2] is AbstractEndOfStatementToken))
                return null;
            var classNameToken = tokens[1];
            tokens.RemoveRange(0, 3);

            // Get function content
            RecordASecondDefault(tokens);
            var codeBlockHandler = new CodeBlockHandler(["END", "CLASS"]);
            var functionContent = codeBlockHandler.Process(tokens, out string[]? endSequenceMet);
            if (endSequenceMet == null)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedEnd, blockStart, null);

            // Remove end sequence tokens
            tokens.RemoveRange(0, endSequenceMet.Length);
            if (tokens.Count > 0)
            {
                if (!(tokens[0] is AbstractEndOfStatementToken))
                    throw new InvalidOperationException("EndOfStatementToken missing after END CLASS");
                else
                    tokens.RemoveAt(0);
            }

            // a class with the name of a built-in value (vbCrLf, Err) is valid VBScript - an error when the script runs (Name redefined, issue #422 F48)
            NameToken className = (classNameToken is BuiltInValueToken)
                ? new EscapedNameToken(("[" + classNameToken.Content + "]").ToUpperX(), classNameToken.LineIndex)
                : new NameToken(false, classNameToken.ContentUpperX(), classNameToken.LineIndex);
            return new ClassBlock(className, functionContent);
        }

        /// <summary>
        /// A second "Public Default" member of the class (up to its End Class) is "Cannot have multiple default property/method in a Class" (1052) at
        /// the keyword after its Default, as cscript - it compiled (issue #422 F30). The structure is intact: the error is recorded where errors are
        /// collected and the parse goes on
        /// </summary>
        private static void RecordASecondDefault(List<IToken> tokens)
        {
            bool defaultSeen = false;
            bool atStatementStart = true;
            for (int index = 0; index < tokens.Count; index++)
            {
                IToken token = tokens[index];
                if (token is AbstractEndOfStatementToken)
                {
                    atStatementStart = true;
                    continue;
                }
                bool isStatementStart = atStatementStart;
                atStatementStart = false;
                if (!isStatementStart || !(token is AtomToken))
                    continue;
                if (token.Content.Equals("END", StringComparison.OrdinalIgnoreCase) && (index + 1 < tokens.Count) && tokens[index + 1].Content.Equals("CLASS", StringComparison.OrdinalIgnoreCase))
                    return;
                if (!token.Content.Equals("PUBLIC", StringComparison.OrdinalIgnoreCase) || (index + 2 >= tokens.Count) || !tokens[index + 1].Content.Equals("DEFAULT", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (defaultSeen)
                {
                    SourceProcessingException multiple = StatementHandler.ErrorAt(FunctionHandler.MultipleDefaults, tokens[index + 2], tokens[index + 1]);
                    if (!RecoverableCompilationErrors.TryRecord(multiple))
                        throw multiple;
                    return;
                }
                defaultSeen = true;
            }
        }
    }
}
