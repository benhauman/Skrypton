using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The MIME text of CDO.Message as CDOSYS writes it (GetStream, the pickup directory) and reads it (DataSource.OpenObject) - verified with
    /// cscript: the order of the headers, folded parameters (";" CR LF TAB), "This is a multi-part message in MIME format.", the boundaries
    /// "----=_NextPart_..", 7bit for ASCII text, quoted-printable for an HTML line longer than 76 characters or text that is not ASCII
    /// </summary>
    internal static class CdoMime
    {
        public const string Preamble = "This is a multi-part message in MIME format.\r\n";

        private static readonly string[] LineBreak = { "\r\n" };

        /// <summary>
        /// Lower case (the names of the header fields of CDO are lower case: urn:schemas:mailheader:content-type)
        /// </summary>
        public static string Lower(string text) => CultureInfo.InvariantCulture.TextInfo.ToLower(text ?? "");

        /// <summary>
        /// An address as a header writes it: "Name" &lt;a@b&gt;, or &lt;a@b&gt; without a name
        /// </summary>
        public static string HeaderAddress(string address)
        {
            (string name, string email) = Split(address);
            return (name.Length == 0) ? "<" + email + ">" : "\"" + name + "\" <" + email + ">";
        }

        /// <summary>
        /// An address as the fields (and the properties of a read message) have it: "Name" &lt;a@b&gt; - the name is the address without one
        /// </summary>
        public static string FieldAddress(string address)
        {
            (string name, string email) = Split(address);
            return "\"" + ((name.Length == 0) ? email : name) + "\" <" + email + ">";
        }

        public static string FieldAddresses(string list) => string.Join(", ", ScriptonCdoMessage.Addresses(list).Select(FieldAddress));

        /// <summary>
        /// The header value of a list of addresses: one per line, separated by "," CR LF TAB
        /// </summary>
        public static string HeaderAddresses(string list) => string.Join(",\r\n\t", ScriptonCdoMessage.Addresses(list).Select(HeaderAddress));

        public static string Email(string address) => Split(address).Email;

        public static string DisplayName(string address)
        {
            (string name, string email) = Split(address);
            return (name.Length == 0) ? email : name;
        }

        private static (string Name, string Email) Split(string address)
        {
            string text = (address ?? "").Trim();
            int open = text.LastIndexOf('<');
            int close = text.LastIndexOf('>');
            if ((open >= 0) && (close > open))
                return (text.Substring(0, open).Trim().Trim('"').Trim(), text.Substring(open + 1, close - open - 1).Trim());
            return ("", text);
        }

        /// <summary>
        /// "Name: value" for a header; a parameterised value ("text/plain", ("charset", "iso-8859-1")) is folded as CDOSYS writes it
        /// </summary>
        public static string ParameterValue(string value, IEnumerable<(string Name, string Value)> parameters) =>
            value + string.Concat(parameters.Select(p => ";\r\n\t" + p.Name + "=\"" + p.Value + "\""));

        /// <summary>
        /// The transfer encoding of a text part as CDOSYS chooses it: 7bit for ASCII (HTML: quoted-printable when a line is longer than 76
        /// characters), otherwise quoted-printable (HTML: 8bit)
        /// </summary>
        public static string TextEncoding(string text, bool html)
        {
            bool ascii = text.All(c => c < 128);
            if (!ascii)
                return html ? "8bit" : "quoted-printable";
            if (html && text.Split('\n').Any(line => line.TrimEnd('\r').Length > 76))
                return "quoted-printable";
            return "7bit";
        }

        public static string BinaryEncoding(byte[] content) =>
            content.All(b => (b < 128) && (b != 0)) && !content.Any(b => b == '\r' || b == '\n') ? "7bit" : "base64";

        public static byte[] Encode(byte[] content, string encoding)
        {
            switch (CdoMime.Lower(encoding))
            {
                case "base64":
                    return Encoding.ASCII.GetBytes(Base64Lines(Convert.ToBase64String(content)));
                case "quoted-printable":
                    return Encoding.ASCII.GetBytes(QuotedPrintable(content));
                default:
                    return content;
            }
        }

        public static byte[] Decode(string text, string encoding)
        {
            switch (CdoMime.Lower(encoding ?? ""))
            {
                case "base64":
                    return Convert.FromBase64String(new string(text.Where(c => !char.IsWhiteSpace(c)).ToArray()));
                case "quoted-printable":
                    return QuotedPrintableDecode(text);
                default:
                    return Latin1.GetBytes(text);
            }
        }

        /// <summary>
        /// Latin-1: one byte per character (the MIME text of CDO is read and written with it)
        /// </summary>
        public static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

        private static string Base64Lines(string base64)
        {
            var lines = new List<string>();
            for (int index = 0; index < base64.Length; index += 76)
                lines.Add(base64.Substring(index, Math.Min(76, base64.Length - index)));
            return string.Join("\r\n", lines);
        }

        /// <summary>
        /// Quoted-printable as CDOSYS writes it: "=XX" for "=" and bytes that are not printable ASCII, "=20" for a space at the end of a line,
        /// a soft line break ("=") at the last space before a line gets longer than 76 characters
        /// </summary>
        public static string QuotedPrintable(byte[] content)
        {
            var lines = new List<string>();
            foreach (string line in Latin1.GetString(content).Split(LineBreak, StringSplitOptions.None))
            {
                var encoded = new StringBuilder();
                for (int index = 0; index < line.Length; index++)
                {
                    char c = line[index];
                    bool trailingSpace = ((c == ' ') || (c == '\t')) && (index == line.Length - 1);
                    if ((c == '=') || (c > 126) || ((c < 32) && (c != '\t')) || trailingSpace)
                        encoded.Append('=').Append(((int)c).ToString("X2", CultureInfo.InvariantCulture));
                    else
                        encoded.Append(c);
                }
                string text = encoded.ToString();
                while (text.Length > 76)
                {
                    int split = text.LastIndexOf(' ', 74);
                    if (split <= 0)
                        split = 74;
                    lines.Add(text.Substring(0, split + 1) + "=");
                    text = text.Substring(split + 1);
                }
                lines.Add(text);
            }
            return string.Join("\r\n", lines);
        }

        private static byte[] QuotedPrintableDecode(string text)
        {
            var bytes = new List<byte>();
            string joined = Regex.Replace(text, "=\r?\n", "");
            for (int index = 0; index < joined.Length; index++)
            {
                if ((joined[index] == '=') && (index + 2 < joined.Length) && int.TryParse(joined.Substring(index + 1, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int value))
                {
                    bytes.Add((byte)value);
                    index += 2;
                }
                else
                {
                    bytes.Add((byte)joined[index]);
                }
            }
            return bytes.ToArray();
        }

        /// <summary>
        /// A new boundary as CDOSYS makes them: "----=_NextPart_000_0000_01DD8200.415A1A00"
        /// </summary>
        public static string NewBoundary(int level)
        {
            byte[] random = Guid.NewGuid().ToByteArray();
            return "----=_NextPart_" + level.ToString("000", CultureInfo.InvariantCulture) + "_" + BitConverter.ToString(random, 0, 2).Replace("-", "")
                + "_" + BitConverter.ToString(random, 2, 4).Replace("-", "") + "." + BitConverter.ToString(random, 6, 4).Replace("-", "");
        }

        /// <summary>
        /// The thread-index header of a new message (22 random bytes, Base64)
        /// </summary>
        public static string NewThreadIndex()
        {
            var bytes = new byte[22];
            Guid.NewGuid().ToByteArray().CopyTo(bytes, 0);
            Guid.NewGuid().ToByteArray().Take(6).ToArray().CopyTo(bytes, 16);
            return Convert.ToBase64String(bytes);
        }

        /// <summary>
        /// A header value with RFC 2047 words ("=?iso-8859-1?B?..?=") decoded
        /// </summary>
        public static string DecodeWords(string value) => Regex.Replace(value ?? "", @"=\?(?<charset>[^?]+)\?(?<kind>[BbQq])\?(?<text>[^?]*)\?=", m =>
        {
            Encoding encoding;
            try
            {
                encoding = Encoding.GetEncoding(m.Groups["charset"].Value);
            }
            catch (ArgumentException)
            {
                encoding = Encoding.UTF8;
            }
            string text = m.Groups["text"].Value;
            byte[] bytes = string.Equals(m.Groups["kind"].Value, "B", StringComparison.OrdinalIgnoreCase) ? Convert.FromBase64String(text) : QuotedPrintableDecode(text.Replace('_', ' '));
            return encoding.GetString(bytes);
        });

        /// <summary>
        /// A subject with RFC 2047 encoding when it is not ASCII (as CDOSYS: "=?iso-8859-1?B?..?=" of the UTF-8 bytes)
        /// </summary>
        public static string EncodeWords(string value) =>
            (value ?? "").All(c => c < 128) ? (value ?? "") : "=?iso-8859-1?B?" + Convert.ToBase64String(Encoding.UTF8.GetBytes(value!)) + "?=";

        /// <summary>
        /// The headers ("Name: value", folded lines joined) and the body of a MIME entity
        /// </summary>
        public static (List<(string Name, string Value)> Headers, string Body) ParseEntity(string text)
        {
            int end = text.IndexOf("\r\n\r\n", StringComparison.Ordinal);
            string head = (end < 0) ? text : text.Substring(0, end);
            string body = (end < 0) ? "" : text.Substring(end + 4);
            var headers = new List<(string Name, string Value)>();
            foreach (string line in Regex.Split(head, "\r\n(?![ \t])"))
            {
                int colon = line.IndexOf(':');
                if (colon > 0)
                    headers.Add((line.Substring(0, colon).Trim(), Regex.Replace(line.Substring(colon + 1), "\r\n[ \t]+", " ").Trim()));
            }
            return (headers, body);
        }

        public static string? Header(List<(string Name, string Value)> headers, string name) =>
            headers.Where(h => string.Equals(h.Name, name, StringComparison.OrdinalIgnoreCase)).Select(h => h.Value).FirstOrDefault();

        /// <summary>
        /// The value of a header without its parameters ("text/plain; charset=x" is "text/plain")
        /// </summary>
        public static string MainValue(string? value) => (value ?? "").Split(';')[0].Trim();

        public static string? Parameter(string? value, string name)
        {
            Match match = Regex.Match(value ?? "", @";\s*" + Regex.Escape(name) + @"\s*=\s*(?:""(?<v>[^""]*)""|(?<v>[^;\s]+))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            return match.Success ? match.Groups["v"].Value : null;
        }

        /// <summary>
        /// The parts of a multipart body (without the preamble and the epilogue)
        /// </summary>
        public static List<string> Parts(string body, string boundary)
        {
            var parts = new List<string>();
            string[] pieces = body.Split(new[] { "--" + boundary }, StringSplitOptions.None);
            for (int index = 1; index < pieces.Length; index++)
            {
                string piece = pieces[index];
                if (piece.StartsWith("--", StringComparison.Ordinal))
                    break;
                if (piece.StartsWith("\r\n", StringComparison.Ordinal))
                    piece = piece.Substring(2);
                if (piece.EndsWith("\r\n", StringComparison.Ordinal))
                    piece = piece.Substring(0, piece.Length - 2);
                parts.Add(piece);
            }
            return parts;
        }

        /// <summary>
        /// The quoted original of Reply / ReplyAll / Forward as CDOSYS writes it (text and HTML)
        /// </summary>
        public static (string Text, string Html) Quote(ScriptonCdoMessage original)
        {
            string sent = original.Created.ToString("dddd, MMMM d, yyyy h:mm tt", CultureInfo.GetCultureInfo("en-US"));
            var header = new List<(string Name, string Value)>
            {
                ("From", FieldAddresses(original.From)),
                ("Sent", sent),
                ("To", FieldAddresses(original.To)),
            };
            if (original.CC.Length != 0)
                header.Add(("Cc", FieldAddresses(original.CC)));
            header.Add(("Subject", original.Subject));
            string text = "\r\n-----Original Message-----\r\n" + string.Concat(header.Select(h => h.Name + ": " + h.Value + " \r\n")) + "\r\n\r\n\r\n" + original.TextBody;
            string block = "<BR>\r\n-----Original Message-----<BR>\r\n"
                + string.Concat(header.Select(h => "<B>" + h.Name + ":</B>\t" + WebUtility.HtmlEncode(h.Value).Replace("&#39;", "'") + "\r\n<BR>\r\n"))
                + "<BR>\r\n";
            string originalHtml = (original.HTMLBody.Length != 0) ? original.HTMLBody : "<html><body>" + WebUtility.HtmlEncode(original.TextBody) + "</body></html>";
            Match body = Regex.Match(originalHtml, @"<body\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
            string html = body.Success
                ? originalHtml.Substring(0, body.Index + body.Length) + block + originalHtml.Substring(body.Index + body.Length)
                : "<html><body>" + block + originalHtml + "</body></html>";
            return (text, html);
        }
    }
}
