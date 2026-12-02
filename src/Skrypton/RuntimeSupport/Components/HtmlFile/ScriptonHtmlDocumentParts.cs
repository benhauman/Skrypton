// The members are bound by name from scripts, so they must be instance members
#pragma warning disable CA1822
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The errors of MSHTML for a document without a page (verified with cscript and CreateObject("htmlfile"))
    /// </summary>
    internal static class HtmlFileErrors
    {
        /// <summary>
        /// 0x80040100 "This command is not supported." - write / open of the document, a command that MSHTML does not know, window.navigate
        /// </summary>
        internal static CustomException NotSupported() => CustomException.AsGiven(unchecked((int)0x80040100), "", "This command is not supported.");

        /// <summary>
        /// 0x80004005 "Unspecified error." - eg. domain, fileSize, the title of a document without a page
        /// </summary>
        internal static CustomException Unspecified() => CustomException.AsGiven(unchecked((int)0x80004005), "", "Unspecified error.");
    }

    /// <summary>
    /// The element collections of a document without a page (document.all, forms, images, links ...): empty
    /// </summary>
    [DefaultMember("item")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("DispHTMLElementCollection")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonHtmlElementCollection : ScriptonIReflectOnClrType, System.Collections.IEnumerable
    {
        public ScriptonHtmlElementCollection() : base(typeof(ScriptonHtmlElementCollection))
        {
        }

        [DispId(1501)] public int length => 0;

        /// <summary>
        /// item(name or index; MSHTML also takes a second index) - Nothing (there are no elements); the default member (all(0))
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public object item([In, MarshalAs(UnmanagedType.Struct)] object? name) => VBScriptConstants.Nothing;

        /// <summary>
        /// tags(tagName) - the elements with the tag: an empty collection
        /// </summary>
        [DispId(1504)]
        public object tags([In, MarshalAs(UnmanagedType.Struct)] object? tagName) => new ScriptonHtmlElementCollection();

        public System.Collections.IEnumerator GetEnumerator() => Array.Empty<object>().GetEnumerator();
    }

    /// <summary>
    /// document.styleSheets of a document without a page: empty
    /// </summary>
    [DefaultMember("item")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("DispHTMLStyleSheetsCollection")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonHtmlStyleSheetsCollection : ScriptonIReflectOnClrType, System.Collections.IEnumerable
    {
        public ScriptonHtmlStyleSheetsCollection() : base(typeof(ScriptonHtmlStyleSheetsCollection))
        {
        }

        [DispId(1001)] public int length => 0;

        [DispId(0)]
        [IsDefault]
        public object item([In, MarshalAs(UnmanagedType.Struct)] object? pvarIndex) => VBScriptConstants.Nothing;

        public System.Collections.IEnumerator GetEnumerator() => Array.Empty<object>().GetEnumerator();
    }

    /// <summary>
    /// document.location / window.location of a document without a page: about:blank
    /// </summary>
    [DefaultMember("href")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("DispHTMLLocation")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonHtmlLocation : ScriptonIReflectOnClrType
    {
        public ScriptonHtmlLocation() : base(typeof(ScriptonHtmlLocation))
        {
        }

        [DispId(0)]
        [IsDefault]
        public string href => "about:blank";

        [DispId(1)] public string protocol => "about:";
        [DispId(2)] public string host => "";
        [DispId(3)] public string hostname => "";
        [DispId(4)] public string port => "";
        [DispId(5)] public string pathname => "blank";
        [DispId(6)] public string search => "";
        [DispId(7)] public string hash => "";

        [DispId(8)] public string toString() => href;
    }

    /// <summary>
    /// document.selection: no selection (type "None")
    /// </summary>
    [SourceClassName("IHTMLSelectionObject")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonHtmlSelection : ScriptonIReflectOnClrType
    {
        public ScriptonHtmlSelection() : base(typeof(ScriptonHtmlSelection))
        {
        }

        [DispId(1003)] public string type => "None";

        [DispId(1002)]
        public void empty()
        {
        }

        [DispId(1004)]
        public void clear()
        {
        }
    }

    /// <summary>
    /// An element of document.createElement: the tag (upper case), id, className, the text (innerText, innerHTML escapes it) and outerHTML as
    /// MSHTML writes them ("\r\n&lt;DIV id=q class=c&gt;a&amp;lt;b&lt;/DIV&gt;"); a document without a page parses no markup, so innerHTML cannot
    /// be set (as MSHTML: the value is ignored)
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal abstract class ScriptonHtmlElement : ScriptonIReflectOnClrType
    {
        private string _text = "";
        private readonly List<KeyValuePair<string, string>> _attributes = new List<KeyValuePair<string, string>>();

        protected ScriptonHtmlElement(Type type, string tagName) : base(type)
        {
            _tagName = tagName.ToUpperInvariant();
        }

        private readonly string _tagName;

        [DispId(-2147417108)] public string tagName => _tagName;

        [DispId(-2147417110)]
        public string id
        {
            get => Attribute("id");
            set => SetAttributeValue("id", value);
        }

        [DispId(-2147417111)]
        public string className
        {
            get => Attribute("class");
            set => SetAttributeValue("class", value);
        }

        [DispId(-2147417083)]
        public string innerText
        {
            get => _text;
            set => _text = value ?? "";
        }

        [DispId(-2147417086)]
        public string innerHTML
        {
            get => Escape(_text);
            set
            {
                // a document without a page parses no markup: ignored, as MSHTML
            }
        }

        [DispId(-2147417084)]
        public string outerHTML
        {
            get
            {
                var html = new StringBuilder("\r\n<").Append(_tagName);
                foreach (KeyValuePair<string, string> attribute in _attributes)
                    html.Append(' ').Append(attribute.Key).Append('=').Append(Quote(attribute.Value));
                return html.Append('>').Append(innerHTML).Append("</").Append(_tagName).Append('>').ToString();
            }
        }

        private string Attribute(string name) => _attributes.FirstOrDefault(a => a.Key == name).Value ?? "";

        private void SetAttributeValue(string name, string? value)
        {
            int index = _attributes.FindIndex(a => a.Key == name);
            var attribute = new KeyValuePair<string, string>(name, value ?? "");
            if (index < 0)
                _attributes.Add(attribute);
            else
                _attributes[index] = attribute;
        }

        private static string Escape(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

        private static string Quote(string value) =>
            ((value.Length != 0) && value.All(c => char.IsLetterOrDigit(c) || (c == '-') || (c == '_') || (c == '.'))) ? value : "\"" + value.Replace("\"", "&quot;") + "\"";

        /// <summary>
        /// The element object of a tag, with the TypeName of MSHTML (div: HTMLDivElement, p: HTMLParaElement, b: HTMLPhraseElement, an unknown
        /// tag: HTMLGenericElement ...)
        /// </summary>
        internal static ScriptonHtmlElement Create(string tagName)
        {
            switch ((tagName ?? "").ToUpperInvariant())
            {
                case "DIV": return new ScriptonHtmlDivElement(tagName!);
                case "SPAN": return new ScriptonHtmlSpanElement(tagName!);
                case "P": return new ScriptonHtmlParaElement(tagName!);
                case "A": return new ScriptonHtmlAnchorElement(tagName!);
                case "TABLE": return new ScriptonHtmlTableElement(tagName!);
                case "B":
                case "I":
                case "U":
                case "EM":
                case "STRONG":
                case "CODE":
                case "SMALL":
                case "BIG":
                    return new ScriptonHtmlPhraseElement(tagName!);
                default: return new ScriptonHtmlGenericElement(tagName ?? "");
            }
        }
    }

    [SourceClassName("HTMLDivElement")]
    internal sealed class ScriptonHtmlDivElement : ScriptonHtmlElement
    {
        public ScriptonHtmlDivElement(string tagName) : base(typeof(ScriptonHtmlDivElement), tagName) { }
    }

    [SourceClassName("HTMLSpanElement")]
    internal sealed class ScriptonHtmlSpanElement : ScriptonHtmlElement
    {
        public ScriptonHtmlSpanElement(string tagName) : base(typeof(ScriptonHtmlSpanElement), tagName) { }
    }

    [SourceClassName("HTMLParaElement")]
    internal sealed class ScriptonHtmlParaElement : ScriptonHtmlElement
    {
        public ScriptonHtmlParaElement(string tagName) : base(typeof(ScriptonHtmlParaElement), tagName) { }
    }

    [SourceClassName("HTMLAnchorElement")]
    internal sealed class ScriptonHtmlAnchorElement : ScriptonHtmlElement
    {
        public ScriptonHtmlAnchorElement(string tagName) : base(typeof(ScriptonHtmlAnchorElement), tagName) { }
    }

    [SourceClassName("HTMLTable")]
    internal sealed class ScriptonHtmlTableElement : ScriptonHtmlElement
    {
        public ScriptonHtmlTableElement(string tagName) : base(typeof(ScriptonHtmlTableElement), tagName) { }
    }

    [SourceClassName("HTMLPhraseElement")]
    internal sealed class ScriptonHtmlPhraseElement : ScriptonHtmlElement
    {
        public ScriptonHtmlPhraseElement(string tagName) : base(typeof(ScriptonHtmlPhraseElement), tagName) { }
    }

    [SourceClassName("HTMLGenericElement")]
    internal sealed class ScriptonHtmlGenericElement : ScriptonHtmlElement
    {
        public ScriptonHtmlGenericElement(string tagName) : base(typeof(ScriptonHtmlGenericElement), tagName) { }
    }

    /// <summary>
    /// The colors of a document (bgColor, fgColor, linkColor ...): "#rrggbb"; a name of a color or a number (0xRRGGBB) is written as such
    /// </summary>
    internal static class HtmlColor
    {
        private static readonly Dictionary<string, string> Names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { "black", "#000000" }, { "white", "#ffffff" }, { "red", "#ff0000" }, { "green", "#008000" }, { "blue", "#0000ff" },
            { "yellow", "#ffff00" }, { "gray", "#808080" }, { "grey", "#808080" }, { "silver", "#c0c0c0" }, { "maroon", "#800000" },
            { "navy", "#000080" }, { "purple", "#800080" }, { "olive", "#808000" }, { "teal", "#008080" }, { "aqua", "#00ffff" },
            { "fuchsia", "#ff00ff" }, { "lime", "#00ff00" }, { "orange", "#ffa500" },
        };

        internal static string Normalize(object? value, string current)
        {
            if ((value is int) || (value is short) || (value is byte) || (value is double) || (value is long))
                return "#" + (Convert.ToInt64(value, CultureInfo.InvariantCulture) & 0xFFFFFF).ToString("x6", CultureInfo.InvariantCulture);
            string text = (Convert.ToString(value, CultureInfo.InvariantCulture) ?? "").Trim();
            if (Names.TryGetValue(text, out string? named))
                return named;
            string hex = text.TrimStart('#');
            if ((hex.Length == 3) && hex.All(Uri.IsHexDigit))
                hex = new string(new[] { '0', hex[0], '0', hex[1], '0', hex[2] }); // "#ABC" is #0a0b0c (as MSHTML)
            return ((hex.Length == 6) && hex.All(Uri.IsHexDigit)) ? "#" + CultureInfo.InvariantCulture.TextInfo.ToLower(hex) : current;
        }
    }
}
