// The members are bound by name from scripts, so they must be instance members
#pragma warning disable CA1822
using System;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in InternetExplorer.Application (IWebBrowser2). There is no browser window: a page that is navigated to is opened with the
    /// associated application (the default browser) through the host's IHostProcessControlHostService as soon as the browser is visible - an
    /// invisible browser only records the location (as a hidden Internet Explorer loads it without showing it). The window properties (size,
    /// bars, ..) are kept, with the defaults of Internet Explorer.
    /// </summary>
    [DefaultMember("Name")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("IWebBrowser2")] // TypeName(CreateObject("InternetExplorer.Application")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonInternetExplorerApplication : ScriptonIReflectOnClrType
    {
        public const string ProgId = "InternetExplorer.Application";

        // READYSTATE_UNINITIALIZED / READYSTATE_COMPLETE
        private const int ReadyStateUninitialized = 0;
        private const int ReadyStateComplete = 4;

        private readonly IRuntimeHost _runtimeHost;
        private bool _visible;
        private string _locationUrl = "";
        private bool _locationShown = true;
        private bool _quit;
        private readonly System.Collections.Generic.List<string> _history = new System.Collections.Generic.List<string>();
        private int _historyIndex = -1;
        private readonly System.Collections.Generic.Dictionary<string, object?> _properties = new System.Collections.Generic.Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        private ScriptonHtmlFile? _document;

        public ScriptonInternetExplorerApplication(IRuntimeHost runtimeHost) : base(typeof(ScriptonInternetExplorerApplication))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        /// <summary>
        /// The default member (VarType 8, "" &amp; ie is "Internet Explorer")
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public string Name => "Internet Explorer";

        [DispId(400)] public string FullName => Path + "IEXPLORE.EXE";

        /// <summary>
        /// The folder of Internet Explorer with a trailing backslash (Windows: "C:\Program Files (x86)\Internet Explorer\"; "" where there is
        /// no Program Files folder)
        /// </summary>
        [DispId(401)]
        public string Path
        {
            get
            {
                string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
                return (programFiles.Length == 0) ? "" : programFiles.TrimEnd('\\') + "\\Internet Explorer\\";
            }
        }

        /// <summary>
        /// The browser itself (as Internet Explorer: ie.Application Is ie)
        /// </summary>
        [DispId(200)] public object Application => this;

        /// <summary>
        /// The browser itself (a top-level browser is its own parent)
        /// </summary>
        [DispId(201)] public object Parent => this;

        /// <summary>
        /// Nothing: a top-level browser has no container
        /// </summary>
        [DispId(202)] public object Container => VBScriptConstants.Nothing;

        [DispId(204)] public bool TopLevelContainer => true;

        /// <summary>
        /// The type of the document: "HTML Document" once a page was navigated to; before that E_FAIL (0x80004005 without a description), as
        /// Internet Explorer
        /// </summary>
        [DispId(205)]
        public string Type
        {
            get
            {
                EnsureNavigated();
                return "HTML Document";
            }
        }

        /// <summary>
        /// The document of the page (an HTMLDocument - the htmlfile object; the content of the page is not loaded); before Navigate E_FAIL
        /// </summary>
        [DispId(203)]
        public object Document
        {
            get
            {
                EnsureNavigated();
                return _document ??= new ScriptonHtmlFile(_runtimeHost);
            }
        }

        [DispId(402)]
        public bool Visible
        {
            get => _visible;
            set
            {
                EnsureNotQuit();
                _visible = value;
                ShowLocation();
            }
        }

        [DispId(212)] public bool Busy => false;

        [DispId(-525)] public int ReadyState => (_locationUrl.Length == 0) ? ReadyStateUninitialized : ReadyStateComplete;

        [DispId(211)] public string LocationURL => _locationUrl;

        [DispId(210)] public string LocationName => _locationUrl;

        [DispId(551)] public bool Silent { get; set; }
        [DispId(550)] public bool Offline { get; set; }
        [DispId(552)] public bool RegisterAsBrowser { get; set; }
        [DispId(553)] public bool RegisterAsDropTarget { get; set; } = true;
        [DispId(554)] public bool TheaterMode { get; set; }
        [DispId(555)] public bool AddressBar { get; set; } = true;
        [DispId(556)] public bool Resizable { get; set; } = true;
        [DispId(406)] public bool MenuBar { get; set; } = true;
        [DispId(407)] public bool FullScreen { get; set; }
        [DispId(403)] public bool StatusBar { get; set; }
        [DispId(404)] public string StatusText { get; set; } = "";
        [DispId(405)] public int ToolBar { get; set; } = 1;
        [DispId(206)] public int Left { get; set; }
        [DispId(207)] public int Top { get; set; }
        [DispId(208)] public int Width { get; set; } = 1024;
        [DispId(209)] public int Height { get; set; } = 768;
        [DispId(-515)] public int HWND => 0;

        /// <summary>
        /// Navigate(URL, [Flags], [TargetFrameName], [PostData], [Headers]) - posting data or headers is not supported
        /// </summary>
        [DispId(104)]
        public void Navigate(
            [In, MarshalAs(UnmanagedType.BStr)] string URL,
            [In, Optional, DefaultParameterValue(null)] object? Flags,
            [In, Optional, DefaultParameterValue(null)] object? TargetFrameName,
            [In, Optional, DefaultParameterValue(null)] object? PostData,
            [In, Optional, DefaultParameterValue(null)] object? Headers)
        {
            NavigateCore("Navigate", URL, PostData, Headers);
        }

        /// <summary>
        /// Navigate2(URL, [Flags], [TargetFrameName], [PostData], [Headers])
        /// </summary>
        [DispId(500)]
        public void Navigate2(
            [In, MarshalAs(UnmanagedType.Struct)] object URL,
            [In, Optional, DefaultParameterValue(null)] object? Flags,
            [In, Optional, DefaultParameterValue(null)] object? TargetFrameName,
            [In, Optional, DefaultParameterValue(null)] object? PostData,
            [In, Optional, DefaultParameterValue(null)] object? Headers)
        {
            NavigateCore("Navigate2", Convert.ToString(URL, CultureInfo.InvariantCulture) ?? "", PostData, Headers);
        }

        /// <summary>
        /// Refresh - E_FAIL before a page was navigated to; no page is loaded, so there is nothing to reload
        /// </summary>
        [DispId(-550)]
        public void Refresh()
        {
            EnsureNotQuit();
            EnsureNavigated();
        }

        /// <summary>
        /// Refresh2([Level]) - as Refresh
        /// </summary>
        [DispId(105)]
        public void Refresh2([In, Optional, DefaultParameterValue(null)] object? Level)
        {
            EnsureNotQuit();
            EnsureNavigated();
        }

        /// <summary>
        /// GoBack - the previous page of the history; E_FAIL if there is none
        /// </summary>
        [DispId(100)]
        public void GoBack()
        {
            EnsureNotQuit();
            if (_historyIndex <= 0)
                throw Failure();
            ShowHistoryEntry(_historyIndex - 1);
        }

        /// <summary>
        /// GoForward - the next page of the history; E_FAIL if there is none
        /// </summary>
        [DispId(101)]
        public void GoForward()
        {
            EnsureNotQuit();
            if (_historyIndex >= _history.Count - 1)
                throw Failure();
            ShowHistoryEntry(_historyIndex + 1);
        }

        /// <summary>
        /// GoHome - the start page: Skrypton has no settings of Internet Explorer, so it is about:blank
        /// </summary>
        [DispId(102)]
        public void GoHome() => NavigateCore("GoHome", "about:blank", null, null);

        /// <summary>
        /// GoSearch - the search page: as GoHome, about:blank
        /// </summary>
        [DispId(103)]
        public void GoSearch() => NavigateCore("GoSearch", "about:blank", null, null);

        /// <summary>
        /// PutProperty(Property, vtValue) - a value kept with the browser under a name (GetProperty returns it)
        /// </summary>
        [DispId(302)]
        public void PutProperty([In, MarshalAs(UnmanagedType.BStr)] string Property, [In, MarshalAs(UnmanagedType.Struct)] object? vtValue)
        {
            EnsureNotQuit();
            _properties[Property ?? ""] = vtValue;
        }

        /// <summary>
        /// GetProperty(Property) - the value of PutProperty; Empty for a name without one
        /// </summary>
        [DispId(303)]
        public object? GetProperty([In, MarshalAs(UnmanagedType.BStr)] string Property)
        {
            EnsureNotQuit();
            return _properties.TryGetValue(Property ?? "", out object? value) ? value : null;
        }

        /// <summary>
        /// ClientToWindow(pcx, pcy) - its parameters are pointers to Long, which a VBScript variable cannot be passed as: Type mismatch, as with
        /// Internet Explorer
        /// </summary>
        [DispId(301)]
        public void ClientToWindow(object? pcx, object? pcy) => throw new TypeMismatchException("'ClientToWindow'");

        /// <summary>
        /// ExecWB(cmdID, cmdexecopt, [pvaIn], [pvaOut]) - accepted; there is no page to print, save, zoom, ...
        /// </summary>
        [DispId(502)]
        public void ExecWB(
            int cmdID,
            int cmdexecopt,
            [In, Optional, DefaultParameterValue(null)] object? pvaIn,
            [In, Optional, DefaultParameterValue(null)] object? pvaOut)
        {
            EnsureNotQuit();
        }

        /// <summary>
        /// QueryStatusWB(cmdID) - OLECMDF_SUPPORTED | OLECMDF_ENABLED (3) for the commands of a page, 0 before a page was navigated to
        /// </summary>
        [DispId(501)]
        public int QueryStatusWB(int cmdID)
        {
            EnsureNotQuit();
            return (_history.Count == 0) ? 0 : 3;
        }

        /// <summary>
        /// ShowBrowserBar(pvaClsid, [pvarShow], [pvarSize]) - accepted; there are no bars
        /// </summary>
        [DispId(503)]
        public void ShowBrowserBar(
            [In, MarshalAs(UnmanagedType.Struct)] object? pvaClsid,
            [In, Optional, DefaultParameterValue(null)] object? pvarShow,
            [In, Optional, DefaultParameterValue(null)] object? pvarSize)
        {
            EnsureNotQuit();
        }

        [DispId(106)]
        public void Stop()
        {
            EnsureNotQuit();
        }

        [DispId(300)]
        public void Quit()
        {
            _quit = true;
        }

        private void NavigateCore(string member, string url, object? postData, object? headers)
        {
            EnsureNotQuit();
            if (string.IsNullOrWhiteSpace(url))
                throw new ArgumentException($"InternetExplorer.{member}: a URL is required", nameof(url));
            if (!IsMissing(postData) || !IsMissing(headers))
                throw new NotSupportedException($"InternetExplorer.{member}: posting data or sending headers is not supported (the page is opened in the default browser)");
            // a new page: the pages after the current one leave the history
            if (_historyIndex < _history.Count - 1)
                _history.RemoveRange(_historyIndex + 1, _history.Count - _historyIndex - 1);
            _history.Add(url);
            ShowHistoryEntry(_history.Count - 1);
        }

        private void ShowHistoryEntry(int index)
        {
            _historyIndex = index;
            _locationUrl = _history[index];
            _document = null;
            _locationShown = false;
            ShowLocation();
        }

        private void EnsureNavigated()
        {
            if (_history.Count == 0)
                throw Failure();
        }

        // E_FAIL without a description, as Internet Explorer reports a member that needs a page
        private static CustomException Failure() => CustomException.AsGiven(unchecked((int)0x80004005), "", "");

        private void ShowLocation()
        {
            if (!_visible || _locationShown || (_locationUrl.Length == 0))
                return;
            _locationShown = true;
            IHostProcessControlHostService processControl = _runtimeHost.TryGetRuntimeHostService<IHostProcessControlHostService>() ?? throw new InvalidOperationException(
                $"InternetExplorer: showing a page requires the host to register an {nameof(IHostProcessControlHostService)}"
            );
            processControl.ShellExecute(_locationUrl, "", "", "open", 1);
        }

        private void EnsureNotQuit()
        {
            // As with a real browser that was quit: the object is disconnected from its server
            if (_quit)
                throw new InvalidOperationException("InternetExplorer: the browser has been quit (the object invoked has disconnected from its clients)");
        }

        private static bool IsMissing(object? value) => (value == null) || (value is System.Reflection.Missing) || (value is DBNull);
    }
}
