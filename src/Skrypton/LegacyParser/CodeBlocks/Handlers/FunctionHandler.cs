using Skrypton.LegacyParser.CodeBlocks.Basic;
using Skrypton.LegacyParser.Tokens;
using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Collections.Generic;

namespace Skrypton.LegacyParser.CodeBlocks.Handlers
{
    internal sealed class FunctionHandler : AbstractBlockHandler
    {
        private enum BlockType
        {
            Unknown,

            PublicSub,
            PublicDefaultSub,
            PrivateSub,

            PublicFunction,
            PublicDefaultFunction,
            PrivateFunction,

            PublicPropertyGet,
            PublicDefaultPropertyGet,
            PrivatePropertyGet,

            PublicPropertySet,
            PrivatePropertySet,

            PublicPropertyLet,
            PrivatePropertyLet
        }


        // Look for start of function declaration
        private static readonly Dictionary<string[], BlockType> MatchPatterns = new Dictionary<string[], BlockType>
        {
            // - Sub
            { ["SUB"], BlockType.PublicSub },
            { ["PUBLIC", "SUB"], BlockType.PublicSub },
            { ["PUBLIC", "DEFAULT", "SUB"], BlockType.PublicDefaultSub }, // a default Sub ("o" calls it - issue #422)
            { ["PRIVATE", "SUB"], BlockType.PrivateSub },

            // - Function
            { ["FUNCTION"], BlockType.PublicFunction },
            { ["PUBLIC", "FUNCTION"], BlockType.PublicFunction },
            { ["PUBLIC", "DEFAULT", "FUNCTION"], BlockType.PublicDefaultFunction },
            { ["PRIVATE", "FUNCTION"], BlockType.PrivateFunction },

            // - Property Get
            { ["PROPERTY", "GET"], BlockType.PublicPropertyGet },
            { ["PUBLIC", "PROPERTY", "GET"], BlockType.PublicPropertyGet },
            { ["PUBLIC", "DEFAULT", "PROPERTY", "GET"], BlockType.PublicDefaultPropertyGet },
            { ["PRIVATE", "PROPERTY", "GET"], BlockType.PrivatePropertyGet },

            // - Property Let / Set
            { ["PROPERTY", "LET"], BlockType.PublicPropertyLet },
            { ["PROPERTY", "SET"], BlockType.PublicPropertySet },
            { ["PUBLIC", "PROPERTY", "LET"], BlockType.PublicPropertyLet },
            { ["PUBLIC", "PROPERTY", "SET"], BlockType.PublicPropertySet },
            { ["PRIVATE", "PROPERTY", "LET"], BlockType.PrivatePropertyLet },
            { ["PRIVATE", "PROPERTY", "SET"], BlockType.PrivatePropertySet }
        };
        /// <summary>
        /// The message of Default without Public (VBScript error 1057): "Default Function F" (at Default), "Private Default Function F" (at Function)
        /// </summary>
        internal const string DefaultMustBePublic = "'Default' specification must also specify 'Public'";

        /// <summary>
        /// The message of Default on a Property Let / Set (VBScript error 1058), at Let / Set
        /// </summary>
        internal const string DefaultOnlyOnPropertyGet = "'Default' specification can only be on Property Get";

        /// <summary>
        /// The message of a second Default member of a class (VBScript error 1052), at the keyword after its Default
        /// </summary>
        internal const string MultipleDefaults = "Cannot have multiple default property/method in a Class";

        /// <summary>
        /// Default without Public and Default on a Property Let / Set are compilation errors, as cscript (issue #422 F30) - they failed with a message of
        /// Skrypton ("Expected end of statement", "Encountered must-handle keyword")
        /// </summary>
        /// <summary>
        /// A Const of a procedure with the name of a built-in constant (Const vbCrLf = 3) is a constant of the procedure that hides the built-in one in
        /// it, as VBScript - it was "Invalid input - encountered invalid CONST statement": the built-in values of that name up to the end of the
        /// procedure become names (issue #422)
        /// </summary>
        private static void ShadowBuiltInConstants(List<IToken> tokens)
        {
            int end = tokens.Count;
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int index = 0; index < tokens.Count; index++)
            {
                bool atStatementStart = (index == 0) || (tokens[index - 1] is AbstractEndOfStatementToken);
                if (!atStatementStart)
                    continue;
                if (tokens[index].Content.Equals("END", StringComparison.OrdinalIgnoreCase) && ((index + 1) < tokens.Count)
                    && (tokens[index + 1].Content.Equals("SUB", StringComparison.OrdinalIgnoreCase) || tokens[index + 1].Content.Equals("FUNCTION", StringComparison.OrdinalIgnoreCase) || tokens[index + 1].Content.Equals("PROPERTY", StringComparison.OrdinalIgnoreCase)))
                {
                    end = index;
                    break;
                }
                if (!tokens[index].Content.Equals("CONST", StringComparison.OrdinalIgnoreCase))
                    continue;
                // the names of the constants: after "Const" and after each "," of the statement, before "="
                for (int name = index + 1; (name < tokens.Count) && !(tokens[name] is AbstractEndOfStatementToken); name++)
                {
                    if ((tokens[name] is BuiltInValueToken) && ((name + 1) < tokens.Count) && (tokens[name + 1].Content == "=") && ((tokens[name - 1] is ArgumentSeparatorToken) || (name == index + 1)))
                        names.Add(tokens[name].Content);
                }
            }
            if (names.Count == 0)
                return;
            for (int index = 0; index < end; index++)
            {
                if ((tokens[index] is BuiltInValueToken builtIn) && names.Contains(builtIn.Content))
                    tokens[index] = new EscapedNameToken(("[" + builtIn.Content + "]").ToUpperX(), builtIn.LineIndex);
            }
        }

        private static void ThrowIfTheDefaultIsInvalid(List<IToken> tokens)
        {
            bool IsWord(int index, string word) => (tokens.Count > index) && (tokens[index] is AtomToken) && tokens[index].Content.Equals(word, StringComparison.OrdinalIgnoreCase);
            bool IsProcedure(int index) => IsWord(index, "SUB") || IsWord(index, "FUNCTION") || IsWord(index, "PROPERTY"); // not a variable "Default" ("Default = 4", "Private Default")
            if (IsWord(0, "DEFAULT") && IsProcedure(1))
                throw StatementHandler.ErrorAt(DefaultMustBePublic, tokens[0], null);
            if (IsWord(0, "PRIVATE") && IsWord(1, "DEFAULT") && IsProcedure(2))
                throw StatementHandler.ErrorAt(DefaultMustBePublic, (tokens.Count > 2) ? tokens[2] : null, tokens[1]);
            if (IsWord(0, "PUBLIC") && IsWord(1, "DEFAULT") && IsWord(2, "PROPERTY") && (IsWord(3, "LET") || IsWord(3, "SET")))
                throw StatementHandler.ErrorAt(DefaultOnlyOnPropertyGet, tokens[3], null);
        }

        /// <summary>
        /// The token list will be edited in-place as handlers are able to deal with the content, so the input list should expect to be mutated
        /// Note: This handles both FUNCTION and SUB blocks, since they are essentially the same
        /// </summary>
        public override ICodeBlock? Process(List<IToken> tokens)
        {
            if (tokens == null)
                throw new ArgumentNullException(nameof(tokens));
            if (tokens.Count == 0)
                return null;

            ThrowIfTheDefaultIsInvalid(tokens);

            bool match = false;
            int matchPatternLength = 0;
            BlockType blockType = BlockType.Unknown;
            foreach (string[] matchPattern in MatchPatterns.Keys)
            {
                if (checkAtomTokenPattern(tokens, matchPattern, false))
                {
                    match = true;
                    matchPatternLength = matchPattern.Length;
                    blockType = MatchPatterns[matchPattern];
                    break;
                }
            }
            if (!match)
                return null;
            IToken blockStart = tokens[0]; // a block that is not closed is reported at its first token (issue #422)
            using IDisposable nesting = BlockNesting.EnterProcedure(blockStart); // a procedure in a procedure is Syntax error (issue #422)

            // Now look for the rest (function name, parameters, etc..)
            // - There must be AT LEAST matchPatternLength + 1 tokens (for function
            //   name; the open/close brackets and parameters are optional)
            StatementHandler.ThrowIfNotAName((tokens.Count > matchPatternLength) ? tokens[matchPatternLength] : null, tokens[matchPatternLength - 1]); // "Sub If", "Sub (a)" (issue #422 F38)

            // - Get IsPublic and funcName (ensure funcName token is AtomToken)
            bool isPublic = (!tokens[0].Content.Equals("PRIVATE", StringComparison.OrdinalIgnoreCase));
            if (!(tokens[matchPatternLength] is AtomToken))
                return null;
            var funcNameToken = tokens[matchPatternLength];

            // - Get parameters (if specified, they're optional in VBScript) and
            //   remove the tokens we've accounted for for the function header
            List<FunctionBlock.Parameter> parameters
                = getFuncParametersAndRemoveTokens(tokens, matchPatternLength + 1);

            // Determine what the end sequence will look like..
            List<string[]> endSequences = new List<string[]>();
            switch (blockType)
            {
                case BlockType.PublicSub:
                case BlockType.PublicDefaultSub:
                case BlockType.PrivateSub:
                    endSequences.Add(["END", "SUB"]);
                    break;
                case BlockType.PublicFunction:
                case BlockType.PublicDefaultFunction:
                case BlockType.PrivateFunction:
                    endSequences.Add(["END", "FUNCTION"]);
                    break;
                case BlockType.PublicPropertyGet:
                case BlockType.PublicDefaultPropertyGet:
                case BlockType.PrivatePropertyGet:
                case BlockType.PublicPropertyLet:
                case BlockType.PrivatePropertyLet:
                case BlockType.PublicPropertySet:
                case BlockType.PrivatePropertySet:
                    endSequences.Add(["END", "PROPERTY"]);
                    break;
                default:
                    throw new InvalidOperationException("Ended up with invalid BlockType [" + blockType.ToString() + "] - how did this happen?? :S");
            }

            ShadowBuiltInConstants(tokens);

            // Get function content
            CodeBlockHandler codeBlockHandler = new CodeBlockHandler(endSequences);
            List<ICodeBlock> blockContent = codeBlockHandler.Process(tokens, out string[]? endSequenceMet);
            if (endSequenceMet == null)
                throw StatementHandler.ErrorAt(StatementHandler.ExpectedEnd, blockStart, null);

            // Remove end sequence tokens
            tokens.RemoveRange(0, endSequenceMet.Length);
            if (tokens.Count > 0)
            {
                if (!(tokens[0] is AbstractEndOfStatementToken))
                    throw new InvalidOperationException("EndOfStatementToken missing after END SUB/FUNCTION");
                else
                    tokens.RemoveAt(0);
            }

            // Return code block instance
            bool isDefault
                = ((blockType == BlockType.PublicDefaultFunction)
                || (blockType == BlockType.PublicDefaultSub)
                || (blockType == BlockType.PublicDefaultPropertyGet));

            if ((blockType == BlockType.PublicSub)
            || (blockType == BlockType.PublicDefaultSub)
            || (blockType == BlockType.PrivateSub))
                return new SubBlock(isPublic, isDefault, new NameToken(false, funcNameToken.ContentUpperX(), funcNameToken.LineIndex), parameters, blockContent);

            else if ((blockType == BlockType.PublicFunction)
            || (blockType == BlockType.PublicDefaultFunction)
            || (blockType == BlockType.PrivateFunction))
                return new FunctionBlock(isPublic, isDefault, new NameToken(false, funcNameToken.ContentUpperX(), funcNameToken.LineIndex), parameters, blockContent);

            else if ((blockType == BlockType.PublicPropertyGet)
            || (blockType == BlockType.PublicDefaultPropertyGet)
            || (blockType == BlockType.PrivatePropertyGet))
                return new PropertyBlock(isPublic, isDefault, new NameToken(false, funcNameToken.ContentUpperX(), funcNameToken.LineIndex), PropertyBlock.PropertyType.Get, parameters, blockContent);

            else if ((blockType == BlockType.PublicPropertySet)
            || (blockType == BlockType.PrivatePropertySet))
                return new PropertyBlock(isPublic, isDefault, new NameToken(false, funcNameToken.ContentUpperX(), funcNameToken.LineIndex), PropertyBlock.PropertyType.Set, parameters, blockContent);

            if ((blockType == BlockType.PublicPropertyLet)
            || (blockType == BlockType.PrivatePropertyLet))
                return new PropertyBlock(isPublic, isDefault, new NameToken(false, funcNameToken.ContentUpperX(), funcNameToken.LineIndex), PropertyBlock.PropertyType.Let, parameters, blockContent);

            else
                throw new InvalidOperationException("Unrecognised BlockType [" + blockType.ToString() + "] - how did this happen??");
        }

        private static List<FunctionBlock.Parameter> getFuncParametersAndRemoveTokens(
            List<IToken> tokens,
            int offset)
        {
            // Note: Could probably do this more easily with base.getEntryList, but wrote
            // this method before that one!

            bool byRef;
            string name;
            bool isArray;
            IToken token;
            List<FunctionBlock.Parameter> parameters
                = new List<FunctionBlock.Parameter>();

            // Check whether we have parameters defined (the entire parameters section
            // if optional - including the brackets)
            if (!isEndOfStatement(tokens, offset))
            {
                token = getTokenAtomOnly(tokens, offset);
                if (token.Content == "(")
                {
                    // Look for parameter content
                    offset++;
                    while (true)
                    {
                        // Have we reached the closing bracket?
                        token = getTokenAtomOnly(tokens, offset);
                        if (token.Content == ")")
                        {
                            // Yes - exit loop
                            offset++;
                            break;
                        }

                        // No - try to extract parameter data (this will throw an
                        // exception if the content is invalid)
                        List<IToken> paramTokens = getParamTokens(tokens, offset, out byRef, out name, out isArray);
                        if ((paramTokens == null) || (paramTokens.Count == 0))
                            throw new InvalidOperationException("Unexpected content from getParamsToken");
                        parameters.Add(new FunctionBlock.Parameter(byRef, new NameToken(false, name.ToUpperX(), paramTokens[0].LineIndex), isArray));
                        offset += paramTokens.Count;

                        // Next token should be close bracket (handled above) or
                        // parameter separator (check for now)
                        token = getTokenAtomOnly(tokens, offset);
                        if (token.Content == ",")
                        {
                            offset++;
                            if ((offset >= tokens.Count) || (tokens[offset] is CloseBrace))
                                StatementHandler.ThrowIfNotAName((offset < tokens.Count) ? tokens[offset] : null, tokens[offset - 1]); // "Sub S(a, )" (issue #422 F38)
                        }
                    }
                }
            }

            // Ensure next token is EndOfStatement
            if (!isEndOfStatement(tokens, offset))
                throw new InvalidOperationException("Expected EndOfStatementToken after function declaration");

            // Trim off handled tokens and return parameter data
            offset++;
            tokens.RemoveRange(0, offset);
            return parameters;
        }

        /// <summary>
        /// Try to determine parameter form - may have "ByRef" or "ByVal" prefix, may have
        /// "()" array declaration. If we've got here then we've determined that there should
        /// be a parameter to grab data for. Raise an exception for invalid content. Return
        /// the tokens that are required to define the detected paramter.
        /// </summary>
        private static List<IToken> getParamTokens(List<IToken> tokens, int offset, out bool byRef, out string name, out bool isArray)
        {
            // We need to return the tokens related to the current parameter so that the
            // caller knows how many tokens that have been processed
            List<IToken> paramTokens = new List<IToken>();
            //name = null;

            // Determine ByRef / ByVal (default to ByVal if not specified)
            IToken token = getTokenAtomOnly(tokens, offset);
            if (token.Content.Equals("BYREF", StringComparison.OrdinalIgnoreCase))
            {
                byRef = true;
                paramTokens.Add(token);
                offset++;
            }
            else if (token.Content.Equals("BYVAL", StringComparison.OrdinalIgnoreCase))
            {
                byRef = false;
                paramTokens.Add(token);
                offset++;
            }
            else
                byRef = true; // VBScript defaults to ByRef behaviour

            // Grab parameter name
            StatementHandler.ThrowIfNotAName((offset < tokens.Count) ? tokens[offset] : null, tokens[offset - 1]); // "Sub S(a, Loop)" (issue #422 F38)
            token = getTokenAtomOnly(tokens, offset);
            name = token.Content;
            paramTokens.Add(token);
            offset++;

            // Check for open-close brackets (ie. whether parameter is array or not)
            token = getTokenAtomOnly(tokens, offset);
            if (token.Content == "(")
            {
                paramTokens.Add(token);
                offset++;
                token = getTokenAtomOnly(tokens, offset);
                if (token.Content != ")")
                    throw new InvalidOperationException("Invalid content in function array parameter declaration");
                paramTokens.Add(token);
                offset++;
                isArray = true;
            }
            else
                isArray = false;

            return paramTokens;
        }
    }
}
