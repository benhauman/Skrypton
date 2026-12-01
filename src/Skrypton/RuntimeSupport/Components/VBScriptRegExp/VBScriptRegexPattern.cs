using System;
using System.Globalization;
using System.Linq;
using System.Text;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Translates a pattern of the VBScript RegExp object (the regular expressions of JScript 5.5, as ECMAScript 3) to a .NET pattern and a
    /// replacement string of RegExp.Replace to a .NET replacement (issue #245):
    /// - \d, \w and \s are ASCII only ([0-9], [A-Za-z0-9_], [ \f\n\r\t\v]), .NET has Unicode classes
    /// - $ is the end of the input (.NET: also before a final line feed), with Multiline also before CR, LF, U+2028 and U+2029; ^ with
    ///   Multiline also after them
    /// - an escaped letter which is not an escape is the letter (\A, \Z, \p are "A", "Z", "p"); \N is a backreference if there are N groups,
    ///   an octal escape otherwise
    /// - (?: (?= (?! are the only groups with "?" - (?&lt;name&gt;, (?&lt;=, (?#, (?i) are a syntax error
    /// - errors as VBScript: 5017 syntax error, 5018 unexpected quantifier, 5019 expected ']', 5020 expected ')', 5021 invalid range
    /// </summary>
    internal static class VBScriptRegexPattern
    {
        private const string SpaceCharacters = @" \f\n\r\t\v";
        private static readonly string LineTerminators = @"\n\r" + (char)0x2028 + (char)0x2029;
        private static readonly string LastCharacter = ((char)0xFFFF).ToString();

        internal static string ToDotNetPattern(string pattern, bool multiline)
        {
            if (pattern == null)
                throw new ArgumentNullException(nameof(pattern));

            int groupCount = CountCapturingGroups(pattern);
            var result = new StringBuilder();
            int openGroups = 0;
            bool canQuantify = false; // there is an atom to repeat (not at the start, after "(", "|", an anchor or a quantifier)
            bool afterQuantifier = false; // "a{1}{2}": a "{" after a quantifier is the character
            int index = 0;
            while (index < pattern.Length)
            {
                char c = pattern[index];
                bool wasAfterQuantifier = afterQuantifier;
                afterQuantifier = false;
                switch (c)
                {
                    case '\\':
                        index = TranslateEscape(pattern, index, groupCount, result, out canQuantify);
                        break;
                    case '[':
                        index = TranslateClass(pattern, index, result);
                        canQuantify = true;
                        break;
                    case '(':
                        index = TranslateGroupStart(pattern, index, result);
                        openGroups++;
                        canQuantify = false;
                        break;
                    case ')':
                        if (openGroups == 0)
                            throw Error(5017);
                        openGroups--;
                        result.Append(')');
                        canQuantify = true;
                        index++;
                        break;
                    case '|':
                        result.Append('|');
                        canQuantify = false;
                        index++;
                        break;
                    case '^':
                        result.Append(multiline ? "(?:^|(?<=[" + LineTerminators + "]))" : "^");
                        canQuantify = false;
                        index++;
                        break;
                    case '$':
                        result.Append(multiline ? "(?=[" + LineTerminators + @"]|\z)" : @"\z");
                        canQuantify = false;
                        index++;
                        break;
                    case '*':
                    case '+':
                    case '?':
                        if (!canQuantify)
                            throw Error(5018);
                        result.Append(c);
                        index = AppendLazyMarker(pattern, index + 1, result);
                        canQuantify = false;
                        afterQuantifier = true;
                        break;
                    case '{':
                        index = TranslateBrace(pattern, index, result, wasAfterQuantifier, ref canQuantify);
                        afterQuantifier = !canQuantify;
                        break;
                    case '.':
                        result.Append('.'); // any character but a line feed (also a carriage return, as VBScript)
                        canQuantify = true;
                        index++;
                        break;
                    default:
                        AppendLiteral(result, c);
                        canQuantify = true;
                        index++;
                        break;
                }
            }
            if (openGroups != 0)
                throw Error(5020);
            return result.ToString();
        }

        /// <summary>
        /// $$ is "$", $&amp; the match, $` and $' the text before and after it, $1..$99 a group (if there is one, otherwise the text) - $0 is "$0"
        /// </summary>
        internal static string ToDotNetReplacement(string replacement, int groupCount)
        {
            if (replacement == null)
                throw new ArgumentNullException(nameof(replacement));

            var result = new StringBuilder();
            for (int index = 0; index < replacement.Length; index++)
            {
                char c = replacement[index];
                char next = (index + 1 < replacement.Length) ? replacement[index + 1] : '\0';
                if (c != '$')
                {
                    result.Append(c);
                }
                else if ((next == '$') || (next == '&') || (next == '`') || (next == '\''))
                {
                    result.Append((next == '&') ? "$0" : ("$" + next));
                    index++;
                }
                else if ((next >= '1') && (next <= '9'))
                {
                    int group = next - '0';
                    int length = 1;
                    if ((index + 2 < replacement.Length) && char.IsDigit(replacement[index + 2]) && (((group * 10) + (replacement[index + 2] - '0')) <= groupCount))
                    {
                        group = (group * 10) + (replacement[index + 2] - '0');
                        length = 2;
                    }
                    if (group <= groupCount)
                        result.Append("${").Append(group.ToString(CultureInfo.InvariantCulture)).Append('}');
                    else
                        result.Append("$$").Append(replacement, index + 1, length);
                    index += length;
                }
                else
                {
                    result.Append("$$");
                }
            }
            return result.ToString();
        }

        internal static int CountCapturingGroups(string pattern)
        {
            if (pattern == null)
                throw new ArgumentNullException(nameof(pattern));

            int count = 0;
            bool inClass = false;
            for (int index = 0; index < pattern.Length; index++)
            {
                char c = pattern[index];
                if (c == '\\')
                    index++;
                else if (inClass)
                    inClass = c != ']';
                else if (c == '[')
                    inClass = true;
                else if ((c == '(') && !((index + 1 < pattern.Length) && (pattern[index + 1] == '?')))
                    count++;
            }
            return count;
        }

        internal static CustomException Error(int number) => new CustomException(number, VBScriptErrorInfo.RuntimeErrorSource, VBScriptErrorInfo.StandardDescription(number) ?? "");

        private static int TranslateGroupStart(string pattern, int index, StringBuilder result)
        {
            if ((index + 1 < pattern.Length) && (pattern[index + 1] == '?'))
            {
                char kind = (index + 2 < pattern.Length) ? pattern[index + 2] : '\0';
                if ((kind != ':') && (kind != '=') && (kind != '!'))
                    throw Error(5017);
                result.Append("(?").Append(kind);
                return index + 3;
            }
            result.Append('(');
            return index + 1;
        }

        /// <summary>
        /// {n}, {n,} or {n,m} is a quantifier ({2,1} is a syntax error), otherwise "{" is the character
        /// </summary>
        private static int TranslateBrace(string pattern, int index, StringBuilder result, bool afterQuantifier, ref bool canQuantify)
        {
            int end = TryReadBraceQuantifier(pattern, index, out int minimum, out int? maximum);
            if (end < 0)
            {
                result.Append(@"\{");
                canQuantify = true;
                return index + 1;
            }
            if (!canQuantify && afterQuantifier)
            {
                result.Append(@"\{").Append(pattern, index + 1, end - index - 1);
                canQuantify = true;
                return end;
            }
            if (!canQuantify)
                throw Error(5018);
            if ((maximum != null) && (maximum < minimum))
                throw Error(5017);
            result.Append(pattern, index, end - index);
            canQuantify = false;
            return AppendLazyMarker(pattern, end, result);
        }

        private static int AppendLazyMarker(string pattern, int index, StringBuilder result)
        {
            if ((index < pattern.Length) && (pattern[index] == '?'))
            {
                result.Append('?');
                return index + 1;
            }
            return index;
        }

        /// <summary>
        /// The index after the "}" of {n}, {n,} or {n,m}, or -1 if this is not a quantifier
        /// </summary>
        private static int TryReadBraceQuantifier(string pattern, int index, out int minimum, out int? maximum)
        {
            minimum = 0;
            maximum = null;
            int position = ReadDigits(pattern, index + 1);
            if ((position == index + 1) || (position >= pattern.Length))
                return -1;
            minimum = ParseCount(pattern.Substring(index + 1, position - index - 1));
            if (pattern[position] == '}')
            {
                maximum = minimum;
                return position + 1;
            }
            if (pattern[position] != ',')
                return -1;
            int maximumStart = position + 1;
            position = ReadDigits(pattern, maximumStart);
            if ((position >= pattern.Length) || (pattern[position] != '}'))
                return -1;
            if (position > maximumStart)
                maximum = ParseCount(pattern.Substring(maximumStart, position - maximumStart));
            return position + 1;
        }

        private static int ReadDigits(string text, int index)
        {
            while ((index < text.Length) && (text[index] >= '0') && (text[index] <= '9'))
                index++;
            return index;
        }

        private static int ParseCount(string digits) => int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out int value) ? value : int.MaxValue;

        private static int TranslateEscape(string pattern, int index, int groupCount, StringBuilder result, out bool canQuantify)
        {
            if (index + 1 >= pattern.Length)
                throw Error(5017); // a "\" at the end
            char c = pattern[index + 1];
            canQuantify = true;
            string? classEscape = ClassEscape(c);
            if (classEscape != null)
            {
                result.Append('[').Append(classEscape).Append(']');
                return index + 2;
            }
            if ((c == 'b') || (c == 'B'))
            {
                result.Append('\\').Append(c);
                canQuantify = false;
                return index + 2;
            }
            if ((c >= '1') && (c <= '9'))
            {
                // \N: a backreference if there are N capturing groups, otherwise an octal escape
                int position = ReadDigits(pattern, index + 1);
                int number = ParseCount(pattern.Substring(index + 1, position - index - 1));
                if (number <= groupCount)
                {
                    result.Append('\\').Append(number.ToString(CultureInfo.InvariantCulture)).Append("(?:)");
                    return position;
                }
                if (c - '0' <= groupCount)
                {
                    result.Append('\\').Append(c).Append("(?:)"); // \nm: the backreference n and then the character m
                    return index + 2;
                }
            }
            int next = ReadCharacterEscape(pattern, index, out char character);
            AppendLiteral(result, character);
            return next;
        }

        /// <summary>
        /// \d \D \w \W \s \S as the content of a character class (ASCII, as VBScript)
        /// </summary>
        private static string? ClassEscape(char c)
        {
            switch (c)
            {
                case 'd': return "0-9";
                case 'D': return @"\x00-/:-" + LastCharacter;
                case 'w': return "A-Za-z0-9_";
                case 'W': return @"\x00-/:-@\[-\^`{-" + LastCharacter;
                case 's': return SpaceCharacters;
                case 'S': return @"\x00-\x08\x0E-\x1F!-" + LastCharacter;
                default: return null;
            }
        }

        /// <summary>
        /// One character of an escape: \f \n \r \t \v, \cX, \xhh, \uhhhh, octal; another character is the character itself ("\x4" is "x")
        /// </summary>
        private static int ReadCharacterEscape(string pattern, int index, out char character)
        {
            char c = pattern[index + 1];
            switch (c)
            {
                case 'f': character = '\f'; return index + 2;
                case 'n': character = '\n'; return index + 2;
                case 'r': character = '\r'; return index + 2;
                case 't': character = '\t'; return index + 2;
                case 'v': character = '\v'; return index + 2;
                case 'c':
                    if ((index + 2 < pattern.Length) && IsAsciiLetter(pattern[index + 2]))
                    {
                        character = (char)(pattern[index + 2] % 32);
                        return index + 3;
                    }
                    character = '\\'; // "\c1" is "\" and then "c1"
                    return index + 1;
                case 'x':
                    return ReadHex(pattern, index, 2, out character);
                case 'u':
                    return ReadHex(pattern, index, 4, out character);
                default:
                    if ((c >= '0') && (c <= '7'))
                    {
                        int position = index + 1;
                        int value = 0;
                        while ((position < pattern.Length) && (position < index + 4) && (pattern[position] >= '0') && (pattern[position] <= '7') && (((value * 8) + (pattern[position] - '0')) <= 255))
                        {
                            value = (value * 8) + (pattern[position] - '0');
                            position++;
                        }
                        character = (char)value;
                        return position;
                    }
                    character = c;
                    return index + 2;
            }
        }

        private static int ReadHex(string pattern, int index, int length, out char character)
        {
            string digits = (index + 2 + length <= pattern.Length) ? pattern.Substring(index + 2, length) : "";
            if ((digits.Length == length) && digits.All(IsHexDigit))
            {
                character = (char)int.Parse(digits, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
                return index + 2 + length;
            }
            character = pattern[index + 1];
            return index + 2;
        }

        /// <summary>
        /// [...]: a range must be ascending and can not end with a class escape (5021); "]" right after "[" or "[^" is the character
        /// </summary>
        private static int TranslateClass(string pattern, int index, StringBuilder result)
        {
            int position = index + 1;
            result.Append('[');
            if ((position < pattern.Length) && (pattern[position] == '^'))
            {
                result.Append('^');
                position++;
            }
            bool first = true;
            char? previous = null; // the last character, the start of a possible range
            bool pendingRange = false;
            while (true)
            {
                if (position >= pattern.Length)
                    throw Error(5019);
                char c = pattern[position];
                if ((c == ']') && !first)
                {
                    result.Append(']');
                    return position + 1;
                }
                first = false;

                string? classEscape = null;
                char single = c;
                if (c != '\\')
                {
                    position++;
                }
                else if (position + 1 >= pattern.Length)
                {
                    throw Error(5019);
                }
                else if ((classEscape = ClassEscape(pattern[position + 1])) != null)
                {
                    position += 2;
                }
                else if (pattern[position + 1] == 'b')
                {
                    single = '\b';
                    position += 2;
                }
                else
                {
                    position = ReadCharacterEscape(pattern, position, out single);
                }

                if (pendingRange)
                {
                    if ((classEscape != null) || (single < previous))
                        throw Error(5021);
                    AppendClassCharacter(result, single);
                    previous = null;
                    pendingRange = false;
                }
                else if (classEscape != null)
                {
                    result.Append(classEscape);
                    previous = null;
                }
                else if ((c == '-') && (previous != null) && (position < pattern.Length) && (pattern[position] != ']'))
                {
                    result.Append('-');
                    pendingRange = true;
                }
                else
                {
                    AppendClassCharacter(result, single);
                    previous = single;
                }
            }
        }

        private static void AppendClassCharacter(StringBuilder result, char c)
        {
            if ((c == '\\') || (c == ']') || (c == '[') || (c == '^') || (c == '-'))
                result.Append('\\').Append(c);
            else
                AppendLiteralCharacter(result, c);
        }

        private static void AppendLiteral(StringBuilder result, char c)
        {
            if (@"\*+?|{}()[]^$.# ".IndexOf(c) >= 0)
                result.Append('\\').Append(c);
            else
                AppendLiteralCharacter(result, c);
        }

        private static void AppendLiteralCharacter(StringBuilder result, char c)
        {
            if (char.IsControl(c) || char.IsWhiteSpace(c))
                result.Append(@"\u").Append(((int)c).ToString("X4", CultureInfo.InvariantCulture));
            else
                result.Append(c);
        }

        private static bool IsAsciiLetter(char c) => ((c >= 'A') && (c <= 'Z')) || ((c >= 'a') && (c <= 'z'));

        private static bool IsHexDigit(char c) => ((c >= '0') && (c <= '9')) || ((c >= 'A') && (c <= 'F')) || ((c >= 'a') && (c <= 'f'));
    }
}
