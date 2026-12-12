using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.Serialization;
using System.Transactions;

namespace Skrypton.LegacyParser.Tokens.Basic
{
    /// <summary>
    /// This token represents a single unprocessed section of script content (not string or comment) - it is not initialised directly through a constructor,
    /// instead use the static GetNewToken method which try to will return an appropriate token type (an actual AtomToken, Operator Token or one of the
    /// AbstractEndOfStatement types)
    /// </summary>
    [Serializable]
    [DataContract(Namespace = "http://vbs")]
    public abstract class AtomToken : IToken, ITokenColumn
    {
        // =======================================================================================
        // CLASS INITIALISATION - INTERNAL
        // =======================================================================================
        protected AtomToken(StringUpper contentUpper, WhiteSpaceBehaviourOptions whiteSpaceBehaviour, int lineIndex)
        {
            if (lineIndex == 0)
                throw new ArgumentException("Line index is 1 based.", nameof(lineIndex));
            // Do all this validation AGAIN because we may re-use this from inheriting classes (eg. OperatorToken)
            if (contentUpper == null)
                throw new ArgumentNullException(nameof(contentUpper));
            if (!Enum.IsDefined(typeof(WhiteSpaceBehaviourOptions), whiteSpaceBehaviour))
                throw new ArgumentOutOfRangeException(nameof(whiteSpaceBehaviour));
            if ((whiteSpaceBehaviour == WhiteSpaceBehaviourOptions.Disallow) && contentUpper.containsWhiteSpace())
                throw new ArgumentException($"Whitespace encountered in AtomToken - invalid. Line:{lineIndex}");
            if (contentUpper.Length == 0)
                throw new ArgumentException($"Blank content specified for AtomToken - invalid. Line:{lineIndex}");
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");

            Content = contentUpper.Original;
            LineIndex = lineIndex;
        }

        protected enum WhiteSpaceBehaviourOptions
        {
            Allow,
            Disallow
        }
        public static int CompareAtomTokens(AtomToken x, AtomToken y)
        {
            if (x == null) throw new ArgumentNullException(nameof(x));
            if (y == null) throw new ArgumentNullException(nameof(y));
            if (x.LineIndex != y.LineIndex)
                return 1;

            StringUpper x_Content_Upper = x.ContentUpperX();
            StringUpper y_Content_Upper = y.ContentUpperX();

            if (x_Content_Upper.Length != y_Content_Upper.Length)
                return 2;

            if (!string.Equals(x_Content_Upper.UpperText, y_Content_Upper.UpperText, StringComparison.OrdinalIgnoreCase))
                return 2;

            if (!(IsMustHandleKeyWord(x_Content_Upper) == IsMustHandleKeyWord(y_Content_Upper)))
                return 3;

            if (!(isVBScriptFunctionUpper(x_Content_Upper, out _) == isVBScriptFunctionUpper(y_Content_Upper, out _)))
                return 4;

            if (!(IsVBScriptSymbolUpper(x_Content_Upper) == IsVBScriptSymbolUpper(y_Content_Upper)))
                return 5;

            if (!(isVBScriptValueUpper(x_Content_Upper) == isVBScriptValueUpper(y_Content_Upper)))
                return 6;

            return 0; // equal
        }
        // =======================================================================================
        // CLASS INITIALISATION - PUBLIC
        // =======================================================================================
        /// <summary>
        /// This will return an AtomToken, OperatorToken, EndOfStatementNewLineToken or
        /// EndOfStatementSameLineToken if the content appears valid (it must be non-
        /// null, non-blank and contain no whitespace - unless it's a single line-
        /// return)
        /// </summary>
        public static IToken GetNewToken(StringUpper contentUpper, bool hasLeadingWhiteSpace, int lineIndex)
        {
            if (contentUpper == null) throw new ArgumentNullException(nameof(contentUpper));
            if (contentUpper.Length == 0)
                throw new ArgumentException("Blank content specified for AtomToken - invalid");

            return GetNewTokenCore(contentUpper, hasLeadingWhiteSpace, lineIndex);
        }
        internal static IToken GetNewToken(KnownTextContent content, bool hasLeadingWhiteSpace, int lineIndex)
        {
            if (content == null) throw new ArgumentNullException(nameof(content));
            return GetNewTokenCore(content.TheContentUpper, hasLeadingWhiteSpace, lineIndex);
        }
        private static IToken GetNewTokenCore(StringUpper contentUpper, bool hasLeadingWhiteSpace, int lineIndex)
        {
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");

            // a name in square brackets first: it may have white space in it ("[a b]" - it was "Whitespace encountered in atomContent", issue #422 F40)
            if (contentUpper.Original.StartsWith('[', StringComparison.Ordinal))
            {
                if (!contentUpper.Original.EndsWith(']', StringComparison.Ordinal))
                    throw new ArgumentException("If content starts with a square bracket then it must have a closing bracket to indicate an escaped-name variable");
                return new EscapedNameToken(contentUpper, lineIndex);
            }

            var recognisedType = TryToGetAsRecognisedType(contentUpper, hasLeadingWhiteSpace, lineIndex);
            if (recognisedType != null)
                return recognisedType;

            if (contentUpper.containsWhiteSpace())
                throw new ArgumentException("Whitespace in an AtomToken - invalid");

            return new NameToken(false, contentUpper, lineIndex);
        }

        /// <summary>
        /// This will try to identify the token content as a VBScript operator or comparison or built-in function or value or line return or statement
        /// separator or numeric value. If unable to match its type then it will return null - this should indicate the name of a function, property,
        /// variable, etc.. defined in the source code being processed.
        /// </summary>
        protected internal static IToken? TryToGetAsRecognisedType(StringUpper contentUpper, bool hasLeadingWhiteSpace, int lineIndex)
        {
            if (contentUpper == null) throw new ArgumentNullException(nameof(contentUpper));
            if (lineIndex < 0)
                throw new ArgumentOutOfRangeException(nameof(lineIndex), "must be zero or greater");
            if (contentUpper.Original.StartsWith('[', StringComparison.Ordinal) && contentUpper.Original.EndsWith(']', StringComparison.Ordinal))
                return null; // a name in square brackets is never a keyword ("[a b]", "[Len]" - issue #422 F40)


            if (contentUpper.Length == 1)
            {
                if (contentUpper.Original == "\n")
                    return new EndOfStatementNewLineToken(lineIndex);
                if (contentUpper.Original == ":")
                    return new EndOfStatementSameLineToken(lineIndex);
            }


            if (isMustHandleKeyWordUpper(contentUpper) || isMiscKeyWordUpper(contentUpper))
                return new KeyWordToken(contentUpper, lineIndex);
            if (isContextDependentKeywordUpper(contentUpper))
                return new MayBeKeywordOrNameToken(contentUpper, lineIndex);
            if (isVBScriptFunctionUpper(contentUpper, out _))
                return new BuiltInFunctionToken(contentUpper, lineIndex);
            if (isVBScriptValueUpper(contentUpper))
                return new BuiltInValueToken(contentUpper, lineIndex);
            if (isLogicalOperatorUpper(contentUpper))
                return new LogicalOperatorToken(contentUpper, lineIndex);
            if (isComparisonUpperX(contentUpper, out OperatorKind? cmpOp))
                return new ComparisonOperatorToken(cmpOp!.Value, contentUpper, lineIndex);
            if (isOperatorUpper(contentUpper))
                return new OperatorToken(contentUpper, lineIndex);
            if (isMemberAccessorUpper(contentUpper))
                return new MemberAccessorOrDecimalPointToken(contentUpper, hasLeadingWhiteSpace, lineIndex);
            if (isArgumentSeparatorUpper(contentUpper))
                return new ArgumentSeparatorToken(lineIndex);
            if (isOpenBraceUpper(contentUpper))
                return new OpenBrace(lineIndex);
            if (isCloseBraceUpper(contentUpper))
                return new CloseBrace(lineIndex);
            if (isTargetCurrentClassTokenUpper(contentUpper))
                return new TargetCurrentClassToken(lineIndex);

            double numericValue;
            if (double.TryParse(contentUpper.Original, out numericValue))
                return new NumericValueToken(contentUpper, lineIndex);
            if ((contentUpper.Original.StartsWith("&h", StringComparison.InvariantCultureIgnoreCase) || contentUpper.Original.StartsWith("&o", StringComparison.InvariantCultureIgnoreCase)) && TryHEX(contentUpper.Original, lineIndex, out IToken? hexToken) && hexToken != null)
            {
                //int numericHexValue;
                //if (int.TryParse(contentUpper.Original.AsSpanX(2), NumberStyles.HexNumber, null, out numericHexValue))
                //    return new NumericValueToken(numericHexValue.ToString(CultureInfo.InvariantCulture).ToUpperX(), lineIndex);
                return hexToken;
            }

            return null;
        }
        internal static bool TryHEX(string contentOriginal, int lineIndex, out IToken? token)
        {
            bool isHex = contentOriginal.StartsWith("&h", StringComparison.InvariantCultureIgnoreCase);
            if (isHex || contentOriginal.StartsWith("&o", StringComparison.InvariantCultureIgnoreCase))
            {
                // As with VBScript (issue #169): a value up to &HFFFF is a 16-bit Integer and up to &HFFFFFFFF a 32-bit Long, both two's complement
                // (&H8000 is -32768, &HFFFF -1, &H80000000 -2147483648); a trailing & (&H8000&) makes it a Long, without the 16-bit wrap. Only the
                // digits of the base (no white space) - "&H41 " is not a number.
                string digits = contentOriginal.Substring(2);
                bool isLong = digits.EndsWith("&", StringComparison.Ordinal);
                if (isLong)
                    digits = digits.Substring(0, digits.Length - 1);
                string validDigits = isHex ? "0123456789ABCDEFabcdef" : "01234567";
                if ((digits.Length > 0) && (digits.Length <= (isHex ? 8 : 11)) && digits.All(c => validDigits.IndexOf(c) >= 0))
                {
                    long parsed = 0;
                    foreach (char c in digits)
                        parsed = (parsed * (isHex ? 16 : 8)) + Convert.ToInt32(c.ToString(), isHex ? 16 : 8);
                    if (parsed <= 0xFFFFFFFFL)
                    {
                        long value = (!isLong && (parsed <= 0xFFFF)) ? (short)(ushort)parsed : (int)(uint)parsed;
                        token = new NumericValueToken(value.ToString(CultureInfo.InvariantCulture).ToUpperX(), lineIndex);
                        return true;
                    }
                }
            }

            token = null;
            return false;
        }

        /// private static string WhiteSpaceChars = new string(
        /// Enumerable.Range((int)char.MinValue, (int)char.MaxValue).Select(v => (char)v).Where(c => char.IsWhiteSpace(c)).ToArray()
        /// );

        protected static bool containsWhiteSpace(string content)
        {
            if (content == null)
                throw new ArgumentNullException(nameof(content));

            /// return content.Any(c => WhiteSpaceChars.IndexOf(c) != -1);
            for (int ix = 0; ix < content.Length; ix++)
            {
                char ccc = content[ix];
                if (char.IsWhiteSpace(ccc))
                    return true;
            }
            return false;
        }

        // =======================================================================================
        // [PRIVATE] CONTENT DETERMINATION - eg. isOperator
        // =======================================================================================
        /// <summary>
        /// This will not be null, empty, contain any null or blank values, any duplicates or any content containing whitespace. These are ordered
        /// according to the precedence that the VBScript interpreter will give to them when multiple occurences are encountered within an codeExpression
        /// (see http://msdn.microsoft.com/en-us/library/6s7zy3d1(v=vs.84).aspx).
        /// </summary>
        public static readonly string[] ArithmeticAndStringOperatorTokenValues = new List<string>
        {
            "^", "/", "\\", "*", "\"", "MOD", "+", "-", "&" // Note: "\" is integer division (see the link above)
		}.ToArray();

        /// This will not be null, empty, contain any null or blank values, any duplicates or any content containing whitespace. These are ordered
        /// according to the precedence that the VBScript interpreter will give to them when multiple occurences are encountered within an codeExpression
        /// (see http://msdn.microsoft.com/en-us/library/6s7zy3d1(v=vs.84).aspx).
        public static readonly IEnumerable<string> LogicalOperatorTokenValues = new List<string>
        {
            "NOT", "AND", "OR", "XOR"
        }.AsReadOnly();

        /// <summary>
        /// Does the content appear to represent a VBScript operator (eg. an arithermetic operator such as "*", a logical operator such as "AND" or
        /// a comparison operator such as ">")? An exception will be raised for null, blank or whitespace-containing input.
        /// </summary>
        internal static bool isOperatorUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isOperatorUpper(atomContent).HasValue;
        }

        /// <summary>
        /// Does the content appear to represent a VBScript operator (eg. AND)? An exception will be raised
        /// for null, blank or whitespace-containing input.
        /// </summary>
        internal static bool isLogicalOperatorUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isLogicalOperatorUpper(atomContent).HasValue;
        }

        /// <summary>
        /// This will not be null, empty, contain any null or blank values, any duplicates or any content containing whitespace. These are ordered
        /// according to the precedence that the VBScript interpreter will give to them when multiple occurences are encountered within an codeExpression
        /// (see http://msdn.microsoft.com/en-us/library/6s7zy3d1(v=vs.84).aspx).
        /// </summary>
        public static readonly IEnumerable<string> ComparisonTokenValues = new List<string>
        {
            "=", "<>", "<", ">", "<=", ">=", "IS",
            "EQV", "IMP"
        }.AsReadOnly();

        /// <summary>
        /// Does the content appear to represent a VBScript comparison? An exception will be raised
        /// for null, blank or whitespace-containing input.
        /// </summary>
        internal static bool isComparisonUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isComparisonUpper(atomContent).HasValue;
        }
        internal static bool isComparisonUpperX(StringUpper atomContent, out OperatorKind? op)
        {
            op = KnownTextResolver.isComparisonUpper(atomContent);
            return op.HasValue;
        }

        internal static bool isMemberAccessorUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isMemberAccessorUpper(atomContent);
        }

        private static bool isArgumentSeparatorUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isArgumentSeparatorUpper(atomContent);
        }

        private static bool isOpenBraceUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isOpenBraceUpper(atomContent);
        }

        private static bool isCloseBraceUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isCloseBraceUpper(atomContent);
        }

        private static bool isTargetCurrentClassTokenUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isTargetCurrentClassTokenUpper(atomContent);
        }

        /// <summary>
        /// Does the content appear to represent a VBScript keyword that will have to be handled by an
        /// AbstractBlockHandler - eg. a "FOR" in a loop, or the "OPTION" from "OPTION EXPLICIT" or the
        /// "RANDOMIZE" command? An exception will be raised for null, blank or whitespace-containing
        /// input.
        /// </summary>
        internal static bool isMustHandleKeyWordUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isMustHandleKeyWordUpper(atomContent);
        }

        /// <summary>
        /// There are some keywords that can be used as variable names, deeper parsing work than looking
        /// solely at its content is required to determine if a token is a NameToken or KeywordToken
        /// </summary>
        internal static bool isContextDependentKeywordUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isContextDependentKeywordUpper(atomContent);
        }

        /// <summary>
        /// Does the content appear to represent a VBScript keyword that may form part of a general
        /// statement and not have to be handled by a specific AbstractBlockHandler - eg. a "NEW"
        /// declaration for instantiating a class instance. An exception will be raised for null,
        /// blank or whitespace-containing input.
        /// </summary>
        internal static bool isMiscKeyWordUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isMiscKeyWordUpper(atomContent);
        }

        /// <summary>
        /// Does the content appear to represent a VBScript codeExpression - eg. "NOTHING". An exception will be raised for null, blank or whitespace-containing input.
        /// </summary>
        internal static bool isVBScriptValueUpper(StringUpper atomContent)
        {
            return KnownTextResolver.isVBScriptValueUpper(atomContent);
        }

        /// <summary>
        /// Does the content appear to represent a VBScript function - eg. the "ISNULL" method.
        /// An exception will be raised for null, blank or whitespace-containing input.
        /// </summary>
        internal static bool isVBScriptFunctionUpper(StringUpper atomContent, out BuiltInFunctionInfo? functionInfo)
        {
            return KnownTextResolver.isVBScriptFunctionUpper(atomContent, out functionInfo);
        }

        /// <summary>
        /// Does the content appear to represent a VBScript function that is guaranteed to return a numeric value - eg. the "CDBL" method. This does
        /// not include functions that will ever return Null (such as ABS, which returns Null if Null is provided as the argument). An exception will
        /// be raised for null, blank or whitespace-containing input.
        /// </summary>
        internal static bool isVBScriptFunctionThatAlwaysReturnsNumericContentUpper(StringUpper atomContent)
        {
            // These must ONLY include those that will never return null
            return KnownTextResolver.isVBScriptFunctionUpper(atomContent, out var func) && func!.AlwaysReturnsNumeric;
            ///// These must ONLY include those that will never return null
            /// return isType(
			/// 	atomContent,
			/// 	new string[]
			/// 	{
			/// 		"LBOUND", "UBOUND",
			/// 		"CBYTE", "CCUR", "CINT", "CLNG", "CSNG", "CDBL", "CDATE",
			/// 		"DATEADD", "DATESERIAL", "TIMESERIAL",
			/// 		"NOW", "DATE", "TIME",
			/// 		"ATN", "COS", "SIN", "TAN", "EXP", "LOG", "SQR", "RND", "ROUND",
			/// 		"HEX", "OCT", "FIX", "INT", "SNG",
			/// 		"ASC", "ASCB", "ASCW",
			/// 		"SCRIPTENGINEBUILDVERSION", "SCRIPTENGINEMAJORVERSION", "SCRIPTENGINEMINORVERSION",
			/// 		"TIMER"
			/// 	}
			/// );
		}

        // =======================================================================================
        // PUBLIC DATA ACCESS
        // =======================================================================================
        /// <summary>
        /// This will never be blank or null
        /// </summary>
        [DataMember] public string Content { get; private set; }

        [NonSerialized] StringUpper? contentUpper;
        public StringUpper ContentUpperX()

        {
            if (contentUpper == null)
                contentUpper = Content.ToUpperX();
            return contentUpper;
        }

        /// <summary>
        /// This will always be zero or greater
        /// </summary>
        [DataMember] public int LineIndex { get; private set; }

        /// <summary>
        /// The 0-based column of the token on its line in the script (-1 if unknown - a token that a rewrite created) - issue #422 T2
        /// </summary>
        int ITokenColumn.ColumnIndex { get => _columnIndex; set => _columnIndex = value; }

        private int _columnIndex = -1;

        /// <summary>
        /// Does this AtomContent describe a reserved VBScript keyword or operator?
        /// </summary>
        internal static bool IsVBScriptSymbolUpper(StringUpper ContentUpper)
        {

            {
                //string ContentUpper = Content.ToUpperInvariant();
                // Note: isContextDependentKeyword is not consulted here since it the values there are not reserved in all cases
                return
                    isMustHandleKeyWordUpper(ContentUpper) ||
                    isMiscKeyWordUpper(ContentUpper) ||
                    isComparisonUpper(ContentUpper) ||
                    isOperatorUpper(ContentUpper) ||
                    isMemberAccessorUpper(ContentUpper) ||
                    isArgumentSeparatorUpper(ContentUpper) ||
                    isOpenBraceUpper(ContentUpper) ||
                    isCloseBraceUpper(ContentUpper) ||
                    isVBScriptFunctionUpper(ContentUpper, out _) ||
                    isVBScriptValueUpper(ContentUpper);
            }
        }

        /// <summary>
        /// Does this AtomContent describe a reserved VBScript keyword that must be handled by
        /// a targeted AbstractCodeBlockHandler? (eg. "FOR", "DIM")
        /// </summary>
        internal static bool IsMustHandleKeyWord(StringUpper ContentUpper)
        {
            return isMustHandleKeyWordUpper(ContentUpper);
        }

        // <summary>
        // Does this AtomContent describe a VBScript (eg. "ABS")?
        // </summary>
        //internal static bool IsVBScriptFunctionUpper(StringUpper ContentUpper)
        //{
        //    return isVBScriptFunctionUpper(ContentUpper);
        //}
        // <summary>
        // Does this AtomContent describe a VBScript value (eg. "NOTHING")?
        // </summary>
        //internal bool IsVBScriptValueUpper(StringUpper ContentUpper)
        //{
        //    return KnownTextResolver.isVBScriptValueUpper(ContentUpper);
        //}

        public override string ToString()
        {
            return base.ToString() + ":" + Content;
        }
    }
}
