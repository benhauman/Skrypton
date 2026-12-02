using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Schema;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The validation of a DOMDocument against its DTD (validateOnParse, validate) or the XSD schemas of its schemas collection (MSXML 6): the
    /// document is read once more by a validating reader of .NET and the first error is reported with the errorCode and the reason of MSXML 3 /
    /// MSXML 6 (verified with cscript); the line and position are those of .NET (the node, MSXML reports the end of its tag)
    /// </summary>
    internal static class MsxmlValidation
    {
        /// <summary>
        /// A validation error: the HRESULT and the reason of MSXML, the line and the position (1-based) in the text
        /// </summary>
        internal sealed class Failure
        {
            internal Failure(int code, string reason, int line, int linepos)
            {
                Code = code;
                Reason = reason;
                Line = line;
                LinePos = linepos;
            }

            internal int Code { get; }

            internal string Reason { get; }

            internal int Line { get; }

            internal int LinePos { get; }
        }

        private sealed class Element
        {
            internal Element(string name) => Name = name;

            internal string Name { get; }

            internal bool HasChildElements { get; set; }
        }

        private sealed class State
        {
            internal Failure? First { get; set; }
        }

        /// <summary>
        /// The first error of the text against its DTD (dtd) or the schemas; null if it is valid. An external DTD is read only with
        /// resolveExternals (MSXML 3 by default); one that cannot be read is the error of MSXML ("Error processing resource ..").
        /// </summary>
        internal static Failure? Validate(string text, bool msxml6, bool dtd, XmlSchemaSet? schemas, bool resolveExternals, string baseUri)
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Parse,
                ValidationType = dtd ? ValidationType.DTD : ValidationType.Schema,
                XmlResolver = resolveExternals ? new XmlUrlResolver() : null,
                CheckCharacters = false,
            };
            if (!dtd && (schemas != null))
                settings.Schemas = schemas;
            var elements = new Stack<Element>();
            var state = new State();
            string doctypeName = Regex.Match(text, @"<!DOCTYPE\s+([^\s\[>]+)").Groups[1].Value;
            settings.ValidationEventHandler += (sender, e) =>
            {
                if ((state.First != null) || (e.Severity == XmlSeverityType.Warning))
                    return;
                var reader = sender as XmlReader;
                state.First = Map(e.Message, msxml6, dtd, elements, reader, text, doctypeName, e.Exception?.LineNumber ?? 0, e.Exception?.LinePosition ?? 0);
            };
            try
            {
                using var reader = XmlReader.Create(new StringReader(text), settings, baseUri);
                while ((state.First == null) && reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.Element)
                    {
                        if (elements.Count != 0)
                            elements.Peek().HasChildElements = true;
                        if (!reader.IsEmptyElement)
                            elements.Push(new Element(NameOf(reader, dtd)));
                    }
                    else if ((reader.NodeType == XmlNodeType.EndElement) && (elements.Count != 0))
                    {
                        elements.Pop();
                    }
                }
            }
            catch (Exception e) when ((state.First != null) && ((e is ArgumentException) || (e is InvalidOperationException)))
            {
                // the reader was moved to the element of the first error (its attribute): what it reports after it does not count
            }
            catch (Exception e) when ((e is IOException) || (e is UnauthorizedAccessException) || (e is System.Net.WebException) || (e is XmlException))
            {
                if (state.First == null)
                {
                    string resource = Regex.Match(text, @"<!DOCTYPE\s+[^\s\[>]+\s+(?:SYSTEM|PUBLIC\s+(?:""[^""]*""|'[^']*'))\s+(?:""(?<u>[^""]*)""|'(?<u>[^']*)')").Groups["u"].Value;
                    state.First = new Failure(unchecked((int)0x80004005), "Unspecified error\r\nError processing resource '" + resource + "'.\r\n", 0, 0);
                }
            }
            return state.First;
        }

        // the name of the element as MSXML writes it: the qualified name for a DTD; for a schema the local name, "{namespace}local" in a namespace
        private static string NameOf(XmlReader reader, bool dtd) => dtd ? reader.Name : Qualified(reader.NamespaceURI, reader.LocalName);

        private static string Qualified(string? ns, string local) => string.IsNullOrEmpty(ns) ? local : "{" + ns + "}" + local;

        // 'name' or 'name' in namespace 'ns' (the names of a message of .NET)
        private const string NamePattern = @"'([^']*)'(?: in namespace '([^']*)')?";

        private static string NameIn(Match match, int group) => Qualified(match.Groups[group + 1].Value, match.Groups[group].Value);

        // "List of possible elements expected: 'b', 'c'." - "Expecting: b, c." (MSXML), "" if .NET names none
        private static readonly char[] Space = { ' ', ',' };

        private static string Expecting(string message)
        {
            int list = message.IndexOf("List of possible elements expected:", StringComparison.Ordinal);
            if (list < 0)
                return "";
            // the choices may be named in one string (a DTD: 'b c', a schema: 'x, y')
            string[] names = Regex.Matches(message.Substring(list), NamePattern).Cast<Match>().SelectMany(m => m.Groups[1].Value.Split(Space, StringSplitOptions.RemoveEmptyEntries).Select(n => Qualified(m.Groups[2].Value, n))).ToArray();
            return (names.Length == 0) ? "" : "Expecting: " + string.Join(", ", names) + ".\r\n";
        }

        private static Failure Map(string message, bool msxml6, bool dtd, Stack<Element> elements, XmlReader? reader, string text, string doctypeName, int line, int linepos)
        {
            Match m;
            string current = (elements.Count != 0) ? elements.Peek().Name : "";
            if ((reader != null) && (reader.NodeType == XmlNodeType.Attribute))
                reader.MoveToElement(); // the validation stops at this error: the reader may move
            string element = ((reader != null) && (reader.NodeType == XmlNodeType.Element)) ? NameOf(reader, dtd) : current;
            // MSXML reports an error of a start tag after its ">", one of an end tag at its ">"
            int afterTag = ((reader != null) && (reader.NodeType == XmlNodeType.EndElement)) ? AtTheEndOfTheTag(text, line, linepos, 0) : AfterTheTag(text, line, linepos);

            if ((m = Regex.Match(message, @"^The element " + NamePattern + " has invalid child element " + NamePattern + @"\.")).Success)
            {
                string reason = msxml6
                    ? $"Element '{NameIn(m, 3)}' is unexpected according to content model of parent element '{NameIn(m, 1)}'.\r\n"
                    : "Element content is invalid according to the DTD/Schema.\r\n";
                return new Failure(unchecked((int)0xC00CE014), reason + Expecting(message), line, afterTag);
            }
            if ((m = Regex.Match(message, @"^The element " + NamePattern + @" has incomplete content\.")).Success)
            {
                bool empty = (elements.Count == 0) || !elements.Peek().HasChildElements;
                if (empty)
                    return new Failure(unchecked((int)0xC00CE011), msxml6 ? $"Element '{NameIn(m, 1)}' cannot be empty according to the DTD/Schema.\r\n" : "Element cannot be empty according to the DTD/Schema.\r\n", line, afterTag);
                return new Failure(
                    unchecked((int)0xC00CE012),
                    msxml6 ? $"Content for element '{NameIn(m, 1)}' is incomplete according to the DTD/Schema.\r\n" + Expecting(message) : "Element content is incomplete according to the DTD/Schema.\r\n",
                    line,
                    afterTag);
            }
            if ((m = Regex.Match(message, @"^The required attribute '([^']*)' is missing\.")).Success)
                return new Failure(unchecked((int)0xC00CE020), $"Required attribute '{m.Groups[1].Value}' is missing.\r\n", line, afterTag);
            if ((m = Regex.Match(message, @"^The '([^']*)' attribute is not declared\.")).Success)
            {
                return new Failure(
                    unchecked((int)0xC00CE015),
                    msxml6 ? $"The attribute '{m.Groups[1].Value}' on the element '{element}' is not defined in the DTD/Schema.\r\n" : $"The attribute '{m.Groups[1].Value}' on this element is not defined in the DTD/Schema.\r\n",
                    line,
                    afterTag);
            }
            if ((m = Regex.Match(message, @"^'([^']*)' is not in the enumeration list\.")).Success)
                return new Failure(unchecked((int)0xC00CE017), $"Attribute '{AttributeWithValue(text, line, linepos, m.Groups[1].Value)}' has an invalid value according to the DTD/Schema.\r\n", line, afterTag);
            if ((m = Regex.Match(message, @"^The '([^']*)' attribute is invalid - The value '([^']*)' is invalid according to its datatype '(?:[^']*:)?([^':]+)'")).Success)
                return new Failure(unchecked((int)0xC00CE201), $"Error parsing '{m.Groups[2].Value}' as {m.Groups[3].Value} datatype.\r\nThe attribute '{m.Groups[1].Value}' with value '{m.Groups[2].Value}' failed to parse.\r\n", line, afterTag);
            if ((m = Regex.Match(message, @"^The '(?:(.*):)?([^':]+)' element is invalid - The value '([^']*)' is invalid according to its datatype '(?:[^']*:)?([^':]+)'")).Success)
                return new Failure(unchecked((int)0xC00CE201), $"Error parsing '{m.Groups[3].Value}' as {m.Groups[4].Value} datatype.\r\nThe element '{Qualified(m.Groups[1].Value, m.Groups[2].Value)}' with value '{m.Groups[3].Value}' failed to parse.\r\n", line, afterTag);
            if ((m = Regex.Match(message, @"^The element(?: " + NamePattern + @")? cannot contain text\.")).Success)
            {
                string within = m.Groups[1].Success ? NameIn(m, 1) : current;
                string reason = msxml6 ? $"Text is not allowed in the context of element '{within}' according to DTD/Schema.\r\n" : "Text is not allowed in this context according to DTD/Schema.\r\n";
                return new Failure(unchecked((int)0xC00CE018), reason + Expecting(message), line, linepos);
            }
            if ((m = Regex.Match(message, @"^The '(?:(.*):)?([^':]+)' element is not declared\.")).Success)
            {
                string name = dtd ? (m.Groups[1].Success ? m.Groups[1].Value + ":" : "") + m.Groups[2].Value : Qualified(m.Groups[1].Value, m.Groups[2].Value);
                return new Failure(unchecked((int)0xC00CE00D), $"The element '{name}' is used but not declared in the DTD/Schema.\r\n", line, afterTag);
            }
            if (Regex.IsMatch(message, "^(The )?[Rr]oot element name must match the DocType name"))
            {
                return new Failure(
                    unchecked((int)0xC00CE013),
                    msxml6 ? $"The name of the top most element '{element}' must match the name of the DOCTYPE declaration '{doctypeName}'.\r\n" : "The name of the top most element must match the name of the DOCTYPE declaration.\r\n",
                    line,
                    afterTag);
            }
            if (Regex.IsMatch(message, @"^The '[^']*' attribute has an invalid value according to its data type\."))
                return new Failure(unchecked((int)0xC00CE504), "A name was started with an invalid character.\r\n", line, linepos); // an ID that is no name
            return new Failure(unchecked((int)0x80004005), message + "\r\n", line, linepos);
        }

        private static int AtTheEndOfTheTag(string text, int line, int linepos, int offset)
        {
            string lineText = LineOf(text, line);
            if ((linepos < 1) || (linepos > lineText.Length))
                return linepos;
            int tagEnd = lineText.IndexOf('>', linepos - 1);
            return (tagEnd < 0) ? linepos : tagEnd + offset;
        }

        // the position after the ">" of the tag at the position (MSXML reports an error of an element at the end of its tag)
        private static int AfterTheTag(string text, int line, int linepos)
        {
            string lineText = LineOf(text, line);
            if ((linepos < 1) || (linepos > lineText.Length))
                return linepos;
            int tagEnd = lineText.IndexOf('>', linepos - 1);
            return (tagEnd < 0) ? linepos : tagEnd + 2;
        }

        // the attribute of the tag at the position that has the value (the message of .NET names only the value)
        private static string AttributeWithValue(string text, int line, int linepos, string value)
        {
            string lineText = LineOf(text, line);
            int start = (linepos >= 1) ? lineText.LastIndexOf('<', Math.Min(linepos - 1, Math.Max(0, lineText.Length - 1))) : -1;
            string tag = (start < 0) ? lineText : lineText.Substring(start);
            Match attribute = Regex.Match(tag, @"([\w:.-]+)\s*=\s*(?:""" + Regex.Escape(value) + @"""|'" + Regex.Escape(value) + "')");
            return attribute.Success ? attribute.Groups[1].Value : "";
        }

        internal static string LineOf(string text, int line)
        {
            string[] lines = Regex.Split(text ?? "", "\r\n|\n|\r");
            return ((line >= 1) && (line <= lines.Length)) ? lines[line - 1] : "";
        }
    }
}
