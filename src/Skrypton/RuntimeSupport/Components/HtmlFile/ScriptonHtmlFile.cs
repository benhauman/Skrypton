// The members are bound by name from scripts, so they must be instance members
#pragma warning disable CA1822
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in htmlfile (an MSHTML HTMLDocument without a page) - scripts create it for parentWindow.clipboardData, which goes through the
    /// host's IHostClipboardHostService (there is no default, so the clipboard members raise an error if the host has not registered one)
    /// </summary>
    [DefaultMember("toString")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("HTMLDocument")] // TypeName(CreateObject("htmlfile")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [PropertyCallStatementError(445)] // a property as a call statement ("doc.title") is 445 Object doesn't support this action (verified with cscript - issue #422 T5)
    internal sealed class ScriptonHtmlFile : ScriptonIReflectOnClrType
    {
        public const string ProgId = "htmlfile";

        private readonly ScriptonHtmlWindow _parentWindow;
        private readonly DateTime _created = DateTime.Now;
        private readonly ScriptonHtmlLocation _location = new ScriptonHtmlLocation();
        private string _alinkColor = "#000000";
        private string _bgColor = "#000000";
        private string _fgColor = "#000000";
        private string _linkColor = "#000000";
        private string _vlinkColor = "#000000";
        private string _designMode = "Inherit";
        private static readonly string[] DesignModes = { "Inherit", "On", "Off" };

        public ScriptonHtmlFile(IRuntimeHost runtimeHost) : base(typeof(ScriptonHtmlFile))
        {
            _parentWindow = new ScriptonHtmlWindow(runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost)), this);
        }

        /// <summary>
        /// The default member ("" &amp; CreateObject("htmlfile") is "[object]", VarType 8)
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public string toString() => "[object]";

        [DispId(1034)]
        public object parentWindow => _parentWindow;

        // the document has no page: its properties are those of MSHTML for about:blank (verified with cscript)
        [DispId(1001)] public string mimeType => "";
        [DispId(1002)] public string protocol => "Unknown Protocol";
        private string _charset = "windows-1252";

        /// <summary>
        /// charset: the name of an encoding of Windows (another name is 0x80070057, as MSHTML)
        /// </summary>
        [DispId(1003)]
        public string charset
        {
            get => _charset;
            set => _charset = IsEncodingName(value) ? value : throw CustomException.AsGiven(unchecked((int)0x80070057), "", "The parameter is incorrect.\r\n");
        }
        /// <summary>
        /// defaultCharset: the encoding of the system; a value set is not kept (as MSHTML)
        /// </summary>
        [DispId(1004)] public string defaultCharset { get => "windows-1252"; set { } }
        [DispId(1005)] public string cookie { get => ""; set { } } // a document without a page keeps no cookies
        private bool _expando = true;

        /// <summary>
        /// expando: a Boolean - a number is True if not 0, a text True unless it is "" or "false" (as MSHTML)
        /// </summary>
        [DispId(1006)]
        public object expando
        {
            get => _expando;
            set => _expando = HtmlValues.ToBoolean(value);
        }
        [DispId(1007)] public string fileUpdatedDate => "";
        [DispId(1008)] public string nameProp => "";
        [DispId(1009)] public string readyState => "uninitialized";
        [DispId(1010)] public string referrer => "";
        [DispId(1011)] public string URL => "about:blank";
        [DispId(1075)] public string security => "This type of document does not have a security certificate.";

        /// <summary>
        /// The time the document was created (MM/dd/yyyy HH:mm:ss, as MSHTML)
        /// </summary>
        [DispId(1012)] public string lastModified => _created.ToString("MM/dd/yyyy HH:mm:ss", CultureInfo.InvariantCulture);

        /// <summary>
        /// The title: "" - a document without a page has no title element, setting it is 0x80004005 "Unspecified error."
        /// </summary>
        [DispId(1013)]
        public string title
        {
            get => "";
            set => throw HtmlFileErrors.Unspecified();
        }

        // 0x80004005 "Unspecified error." without a page
        [DispId(1014)] public string domain => throw HtmlFileErrors.Unspecified();
        [DispId(1015)] public string fileSize => throw HtmlFileErrors.Unspecified();
        [DispId(1016)] public string fileCreatedDate => throw HtmlFileErrors.Unspecified();
        [DispId(1017)] public string fileModifiedDate => throw HtmlFileErrors.Unspecified();

        // the colors: "#rrggbb"; a name of a color or a number is written as "#rrggbb"
        [DispId(1018)] public object alinkColor { get => _alinkColor; set => _alinkColor = HtmlColor.Normalize(value, _alinkColor); }
        [DispId(1019)] public object bgColor { get => _bgColor; set => _bgColor = HtmlColor.Normalize(value, _bgColor); }
        [DispId(1020)] public object fgColor { get => _fgColor; set => _fgColor = HtmlColor.Normalize(value, _fgColor); }
        [DispId(1021)] public object linkColor { get => _linkColor; set => _linkColor = HtmlColor.Normalize(value, _linkColor); }
        [DispId(1022)] public object vlinkColor { get => _vlinkColor; set => _vlinkColor = HtmlColor.Normalize(value, _vlinkColor); }

        /// <summary>
        /// designMode: "Inherit", "On", "Off"; another value is 0x80070057 (as MSHTML)
        /// </summary>
        [DispId(1023)]
        public string designMode
        {
            get => _designMode;
            set
            {
                string? mode = DesignModes.FirstOrDefault(m => string.Equals(m, value, StringComparison.OrdinalIgnoreCase));
                _designMode = mode ?? throw CustomException.AsGiven(unchecked((int)0x80070057), "", "Could not get the designMode property. Invalid argument.");
            }
        }

        private static bool IsEncodingName(string? name)
        {
            if (string.IsNullOrEmpty(name))
                return false;
            try
            {
                _ = System.Text.Encoding.GetEncoding(name);
                return true;
            }
            catch (ArgumentException)
            {
                return false;
            }
        }

        // the elements: a document without a page has none
        [DispId(1024)] public object activeElement => VBScriptConstants.Nothing;
        [DispId(1025)] public object body => VBScriptConstants.Nothing;
        [DispId(1026)] public object all => new ScriptonHtmlElementCollection();
        [DispId(1027)] public object anchors => new ScriptonHtmlElementCollection();
        [DispId(1028)] public object applets => new ScriptonHtmlElementCollection();
        [DispId(1029)] public object embeds => new ScriptonHtmlElementCollection();
        [DispId(1030)] public object forms => new ScriptonHtmlElementCollection();
        [DispId(1031)] public object images => new ScriptonHtmlElementCollection();
        [DispId(1032)] public object links => new ScriptonHtmlElementCollection();
        [DispId(1033)] public object plugins => new ScriptonHtmlElementCollection();
        [DispId(1035)] public object scripts => new ScriptonHtmlElementCollection();
        [DispId(1036)] public object styleSheets => new ScriptonHtmlStyleSheetsCollection();
        [DispId(1037)] public object frames => _parentWindow;
        [DispId(1038)] public object location => _location;
        [DispId(1039)] public object selection => new ScriptonHtmlSelection();

        // the event handlers: Null until set
        [DispId(1040)] public object? onreadystatechange { get; set; } = DBNull.Value;
        [DispId(1041)] public object? onafterupdate { get; set; } = DBNull.Value;
        [DispId(1042)] public object? onbeforeupdate { get; set; } = DBNull.Value;
        [DispId(1043)] public object? onclick { get; set; } = DBNull.Value;
        [DispId(1044)] public object? ondblclick { get; set; } = DBNull.Value;
        [DispId(1045)] public object? ondragstart { get; set; } = DBNull.Value;
        [DispId(1046)] public object? onerrorupdate { get; set; } = DBNull.Value;
        [DispId(1047)] public object? onhelp { get; set; } = DBNull.Value;
        [DispId(1048)] public object? onkeydown { get; set; } = DBNull.Value;
        [DispId(1049)] public object? onkeypress { get; set; } = DBNull.Value;
        [DispId(1050)] public object? onkeyup { get; set; } = DBNull.Value;
        [DispId(1051)] public object? onmousedown { get; set; } = DBNull.Value;
        [DispId(1052)] public object? onmousemove { get; set; } = DBNull.Value;
        [DispId(1053)] public object? onmouseout { get; set; } = DBNull.Value;
        [DispId(1054)] public object? onmouseover { get; set; } = DBNull.Value;
        [DispId(1055)] public object? onmouseup { get; set; } = DBNull.Value;
        [DispId(1056)] public object? onrowenter { get; set; } = DBNull.Value;
        [DispId(1057)] public object? onrowexit { get; set; } = DBNull.Value;
        [DispId(1058)] public object? onselectstart { get; set; } = DBNull.Value;

        /// <summary>
        /// write / writeln / open: 0x80040100 "This command is not supported." - an htmlfile of a script has no markup services (as MSHTML)
        /// </summary>
        [DispId(1059)] public void write([In, MarshalAs(UnmanagedType.Struct)] object? psarray) => throw HtmlFileErrors.NotSupported();
        [DispId(1060)] public void writeln([In, MarshalAs(UnmanagedType.Struct)] object? psarray) => throw HtmlFileErrors.NotSupported();

        [DispId(1061)]
        public object open(
            [In, Optional, DefaultParameterValue(null)] object? url,
            [In, Optional, DefaultParameterValue(null)] object? name,
            [In, Optional, DefaultParameterValue(null)] object? features,
            [In, Optional, DefaultParameterValue(null)] object? replace) => throw HtmlFileErrors.NotSupported();

        [DispId(1062)]
        public void close()
        {
        }

        [DispId(1063)]
        public void clear()
        {
        }

        /// <summary>
        /// createElement(eTag) - an element of the tag (not part of the document)
        /// </summary>
        [DispId(1064)] public object createElement([In, MarshalAs(UnmanagedType.BStr)] string eTag) => ScriptonHtmlElement.Create(eTag);

        /// <summary>
        /// createStyleSheet: 0x80004005 without a page
        /// </summary>
        [DispId(1065)]
        public object createStyleSheet([In, Optional, DefaultParameterValue(null)] object? bstrHref, [In, Optional, DefaultParameterValue(null)] object? lIndex) =>
            throw HtmlFileErrors.Unspecified();

        [DispId(1066)] public object elementFromPoint(int x, int y) => VBScriptConstants.Nothing;

        // the editing commands: MSHTML knows them, a document without a page cannot execute them (False); an unknown command is 0x80040100
        [DispId(1067)]
        public bool execCommand(
            [In, MarshalAs(UnmanagedType.BStr)] string cmdID,
            [In, Optional, DefaultParameterValue(null)] object? showUI,
            [In, Optional, DefaultParameterValue(null)] object? value) => false;

        [DispId(1068)] public bool execCommandShowHelp([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => false;
        [DispId(1069)] public bool queryCommandSupported([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => HtmlCommands.IsKnown(cmdID);
        [DispId(1070)] public bool queryCommandEnabled([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => HtmlCommands.Known(cmdID, false);
        [DispId(1071)] public bool queryCommandState([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => HtmlCommands.Known(cmdID, false);
        [DispId(1072)] public bool queryCommandIndeterm([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => HtmlCommands.Known(cmdID, false);
        [DispId(1073)] public object queryCommandValue([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => HtmlCommands.Known(cmdID, false);
        [DispId(1074)] public string queryCommandText([In, MarshalAs(UnmanagedType.BStr)] string cmdID) => HtmlCommands.Known(cmdID, "");
    }

    /// <summary>
    /// The conversions of the values of MSHTML properties
    /// </summary>
    internal static class HtmlValues
    {
        /// <summary>
        /// A Boolean property (expando, offscreenBuffering): a number is True if not 0, a text True unless it is "" or "false"; Null False
        /// </summary>
        internal static bool ToBoolean(object? value) => value switch
        {
            bool boolean => boolean,
            null or DBNull => false,
            string text => (text.Length != 0) && !string.Equals(text, "false", StringComparison.OrdinalIgnoreCase),
            _ => Convert.ToDouble(value, CultureInfo.InvariantCulture) != 0,
        };
    }

    /// <summary>
    /// The command identifiers of MSHTML (execCommand, queryCommand*)
    /// </summary>
    internal static class HtmlCommands
    {
        private static readonly HashSet<string> Names = new HashSet<string>(
            new[]
            {
                "2D-Position", "AbsolutePosition", "BackColor", "BlockDirLTR", "BlockDirRTL", "Bold", "BrowseMode", "ClearAuthenticationCache", "Copy",
                "CreateBookmark", "CreateLink", "Cut", "Delete", "DirLTR", "DirRTL", "EditMode", "FontName", "FontSize", "ForeColor", "FormatBlock",
                "Indent", "InlineDirLTR", "InlineDirRTL", "InsertButton", "InsertFieldset", "InsertHorizontalRule", "InsertIFrame", "InsertImage",
                "InsertInputButton", "InsertInputCheckbox", "InsertInputFileUpload", "InsertInputHidden", "InsertInputImage", "InsertInputPassword",
                "InsertInputRadio", "InsertInputReset", "InsertInputSubmit", "InsertInputText", "InsertMarquee", "InsertOrderedList", "InsertParagraph",
                "InsertSelectDropdown", "InsertSelectListbox", "InsertTextArea", "InsertUnorderedList", "Italic", "JustifyCenter", "JustifyFull",
                "JustifyLeft", "JustifyNone", "JustifyRight", "LiveResize", "MultipleSelection", "Open", "Outdent", "OverWrite", "Paste", "Print",
                "Refresh", "RemoveFormat", "RemoveParaFormat", "SaveAs", "SelectAll", "SizeToControl", "SizeToControlHeight", "SizeToControlWidth",
                "Stop", "StopImage", "StrikeThrough", "Subscript", "Superscript", "UnBookmark", "Underline", "Undo", "Unlink", "Unselect",
            },
            StringComparer.OrdinalIgnoreCase);

        internal static bool IsKnown(string? command) => (command != null) && Names.Contains(command);

        internal static T Known<T>(string? command, T value) => IsKnown(command) ? value : throw HtmlFileErrors.NotSupported();
    }

    /// <summary>
    /// document.parentWindow (VarType 9: it has no default value)
    /// </summary>
    [SourceClassName("HTMLWindow2")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonHtmlWindow : ScriptonIReflectOnClrType
    {
        private readonly IRuntimeHost _runtimeHost;
        private readonly ScriptonHtmlDataTransfer _clipboardData;
        private readonly ScriptonHtmlFile _document;
        private int _lastTimer;

        public ScriptonHtmlWindow(IRuntimeHost runtimeHost, ScriptonHtmlFile document) : base(typeof(ScriptonHtmlWindow))
        {
            _runtimeHost = runtimeHost;
            _document = document;
            _clipboardData = new ScriptonHtmlDataTransfer(runtimeHost);
        }

        [DispId(1159)]
        public object clipboardData => _clipboardData;

        [DispId(1101)] public object document => _document;
        [DispId(1102)] public object location => _document.location;

        // a window without a page: closed, no frames, its own parent and top
        [DispId(1103)] public bool closed => true;
        [DispId(1104)] public int length => 0;
        [DispId(1105)] public string name { get; set; } = "";
        [DispId(1106)] public string defaultStatus { get => ""; set { } } // no status bar
        [DispId(1107)] public string status { get => ""; set { } }
        private object _offscreenBuffering = "auto";

        /// <summary>
        /// offscreenBuffering: "auto" until it is set, then a Boolean - a number True if not 0, a text True unless it is "" (even "false"), as MSHTML
        /// </summary>
        [DispId(1108)]
        public object offscreenBuffering
        {
            get => _offscreenBuffering;
            set => _offscreenBuffering = (value is string text) ? (text.Length != 0) : HtmlValues.ToBoolean(value);
        }
        [DispId(1109)] public object? opener { get; set; }
        [DispId(1110)] public object parent => this;
        [DispId(1111)] public object self => this;
        [DispId(1112)] public object top => this;
        [DispId(1113)] public object @event => VBScriptConstants.Nothing;

        // the event handlers: Null until set
        [DispId(1114)] public object? onblur { get; set; } = DBNull.Value;
        [DispId(1115)] public object? onfocus { get; set; } = DBNull.Value;
        [DispId(1116)] public object? onload { get; set; } = DBNull.Value;
        [DispId(1117)] public object? onresize { get; set; } = DBNull.Value;
        [DispId(1118)] public object? onscroll { get; set; } = DBNull.Value;

        /// <summary>
        /// alert(message) - the message box of the host (as MsgBox)
        /// </summary>
        [DispId(1119)]
        public void alert([In, Optional, DefaultParameterValue("")] string message)
        {
            MessageBoxes().ShowMessageBox(message ?? "", MessageBoxButtons.vbOkOnly, "Message from webpage");
        }

        /// <summary>
        /// confirm(message) - the message box of the host with OK and Cancel: True for OK
        /// </summary>
        [DispId(1120)]
        public bool confirm([In, Optional, DefaultParameterValue("")] string message)
        {
            return MessageBoxes().ShowMessageBox(message ?? "", (MessageBoxButtons)1, "Message from webpage") == MessageBoxResult.vbOK;
        }

        /// <summary>
        /// prompt(message, defstr) - the input box of the host
        /// </summary>
        [DispId(1121)]
        public object prompt([In, Optional, DefaultParameterValue("")] string message, [In, Optional, DefaultParameterValue("undefined")] string defstr)
        {
            IHostInputBoxHostService inputBox = _runtimeHost.TryGetRuntimeHostService<IHostInputBoxHostService>() ?? throw new InvalidOperationException(
                $"window.prompt: the host has to register an {nameof(IHostInputBoxHostService)}");
            return inputBox.ShowInputBox(message ?? "", "Explorer User Prompt", defstr ?? "");
        }

        /// <summary>
        /// setTimeout / setInterval - the id of the timer (1, 2, ...); a window without a page runs no timers
        /// </summary>
        [DispId(1122)]
        public int setTimeout([In, MarshalAs(UnmanagedType.Struct)] object? expression, int msec, [In, Optional, DefaultParameterValue(null)] object? language) => ++_lastTimer;

        [DispId(1123)]
        public int setInterval([In, MarshalAs(UnmanagedType.Struct)] object? expression, int msec, [In, Optional, DefaultParameterValue(null)] object? language) => ++_lastTimer;

        [DispId(1124)] public void clearTimeout(int timerID) { }
        [DispId(1125)] public void clearInterval(int timerID) { }

        /// <summary>
        /// execScript: 0x80004004 "Operation aborted" - a window without a page runs no script
        /// </summary>
        [DispId(1126)]
        public object execScript([In, MarshalAs(UnmanagedType.BStr)] string code, [In, Optional, DefaultParameterValue("JScript")] string language) =>
            throw CustomException.AsGiven(unchecked((int)0x80004004), "", "Operation aborted\r\n");

        /// <summary>
        /// navigate: 0x80040100 "This command is not supported."
        /// </summary>
        [DispId(1127)] public void navigate([In, MarshalAs(UnmanagedType.BStr)] string url) => throw HtmlFileErrors.NotSupported();

        /// <summary>
        /// item(index) - the frames of the window: there are none, 0x80020003 "Member not found."
        /// </summary>
        [DispId(1128)]
        public object item([In, MarshalAs(UnmanagedType.Struct)] object? pvarIndex) => throw CustomException.AsGiven(unchecked((int)0x80020003), "", "Member not found.\r\n");

        // no window: moving, sizing, scrolling, focus and help do nothing
        [DispId(1129)] public void focus() { }
        [DispId(1130)] public void blur() { }
        [DispId(1131)] public void moveTo(int x, int y) { }
        [DispId(1132)] public void moveBy(int x, int y) { }
        [DispId(1133)] public void resizeTo(int x, int y) { }
        [DispId(1134)] public void resizeBy(int x, int y) { }
        [DispId(1135)] public void scroll(int x, int y) { }
        [DispId(1136)] public void scrollTo(int x, int y) { }
        [DispId(1137)] public void scrollBy(int x, int y) { }

        [DispId(1138)]
        public void showHelp([In, MarshalAs(UnmanagedType.BStr)] string helpURL, [In, Optional, DefaultParameterValue(null)] object? helpArg, [In, Optional, DefaultParameterValue("")] string features)
        {
        }

        /// <summary>
        /// close - the window is closed already (closed is True)
        /// </summary>
        [DispId(1139)] public void close() { }

        /// <summary>
        /// open - no window is opened: Nothing
        /// </summary>
        [DispId(1140)]
        public object open(
            [In, Optional, DefaultParameterValue("")] string url,
            [In, Optional, DefaultParameterValue("")] string name,
            [In, Optional, DefaultParameterValue("")] string features,
            [In, Optional, DefaultParameterValue(false)] bool replace) => VBScriptConstants.Nothing;

        /// <summary>
        /// showModalDialog - no dialog is shown: Empty
        /// </summary>
        [DispId(1141)]
        public object? showModalDialog(
            [In, MarshalAs(UnmanagedType.BStr)] string dialog,
            [In, Optional, DefaultParameterValue(null)] object? varArgIn,
            [In, Optional, DefaultParameterValue(null)] object? varOptions) => null;

        private IHostMessageBoxHostService MessageBoxes() => _runtimeHost.TryGetRuntimeHostService<IHostMessageBoxHostService>() ?? throw new InvalidOperationException(
            $"window.alert / confirm: the host has to register an {nameof(IHostMessageBoxHostService)}");
    }

    /// <summary>
    /// window.clipboardData (IHTMLDataTransfer) - setData / getData / clearData with the formats "Text" and "URL"
    /// </summary>
    [DefaultMember("toString")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("IHTMLDataTransfer")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonHtmlDataTransfer : ScriptonIReflectOnClrType
    {
        private readonly IRuntimeHost _runtimeHost;

        public ScriptonHtmlDataTransfer(IRuntimeHost runtimeHost) : base(typeof(ScriptonHtmlDataTransfer))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        /// <summary>
        /// The default member (VarType(clipboardData) is 8)
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public string toString() => "[object]";

        /// <summary>
        /// dropEffect / effectAllowed: "" - the clipboard is no drag and drop (a value set is not kept, as MSHTML)
        /// </summary>
        [DispId(1004)] public string dropEffect { get => ""; set { } }
        [DispId(1005)] public string effectAllowed { get => ""; set { } }

        [DispId(1001)]
        public bool setData([In, MarshalAs(UnmanagedType.BStr)] string format, [In, MarshalAs(UnmanagedType.Struct)] object? data)
        {
            return Clipboard().SetText(Format(format), ToText(data));
        }

        /// <summary>
        /// getData(format) - the text on the clipboard ("" if there is none)
        /// </summary>
        [DispId(1002)]
        public string getData([In, MarshalAs(UnmanagedType.BStr)] string format)
        {
            return Clipboard().GetText(Format(format)) ?? "";
        }

        /// <summary>
        /// clearData([format]) - all formats if there is none
        /// </summary>
        [DispId(1003)]
        public bool clearData([In, Optional, DefaultParameterValue(null)] object? format)
        {
            return Clipboard().Clear(((format == null) || (format is System.Reflection.Missing)) ? "" : Format(ToText(format)));
        }

        private IHostClipboardHostService Clipboard()
        {
            return _runtimeHost.TryGetRuntimeHostService<IHostClipboardHostService>() ?? throw new InvalidOperationException(
                $"clipboardData: using the clipboard requires the host to register an {nameof(IHostClipboardHostService)}"
            );
        }

        private static string Format(string format)
        {
            if (string.Equals(format, "Text", StringComparison.OrdinalIgnoreCase))
                return "Text";
            if (string.Equals(format, "URL", StringComparison.OrdinalIgnoreCase))
                return "URL";
            throw new ArgumentException($"clipboardData: the format '{format}' is not supported (Text and URL are)", nameof(format));
        }

        private static string ToText(object? value) => ((value == null) || (value is DBNull)) ? "" : (Convert.ToString(value, CultureInfo.InvariantCulture) ?? "");
    }
}
