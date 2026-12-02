using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in Msxml2.ServerXMLHTTP.6.0 - also for Msxml2.XMLHTTP (and its versions; TypeName is IServerXMLHTTPRequest2 for them all with
    /// Windows VBScript - issue #102). Requests are sent through the host's IHostHttpClientHostService (or with HttpClient if the host has not
    /// registered one) - synchronously, or with open(.., True) in the background until waitForResponse. As Windows (verified with cscript): the
    /// errors of MSXML (0xC00C023E before open, 0xC00C023F before send, 0xC00C0240 after send, 0x80070057) and of WinHTTP (0x80072F45,
    /// 0x80072EFD, 0x80072EE2, ...), source "msxml6.dll"; readyState 0 - 4 and onreadystatechange (1 at open, 2, 3, 4 when the response is
    /// there - on the thread of the script), the getOption defaults, setProxy / setProxyCredentials / setTimeouts / setOption(2) go to the
    /// transport.
    /// </summary>
    [SourceClassName("IServerXMLHTTPRequest2")] // TypeName(CreateObject("Msxml2.ServerXMLHTTP.6.0")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonServerXMLHTTP60 : ScriptonIReflectOnClrType
    {
        public const string ProgId = "Msxml2.ServerXMLHTTP.6.0";

        /// <summary>
        /// The ProgIDs of this built-in (issue #102)
        /// </summary>
        public static readonly IReadOnlyCollection<string> ProgIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ProgId, "Msxml2.ServerXMLHTTP", "Msxml2.ServerXMLHTTP.3.0", "Msxml2.XMLHTTP", "Msxml2.XMLHTTP.3.0", "Msxml2.XMLHTTP.6.0", "Microsoft.XMLHTTP",
        };

        private const string ErrorSource = "msxml6.dll";
        private const int OptionUrl = -1; // SXH_OPTION_URL
        private const int OptionIgnoreServerCertificateErrorFlags = 2; // SXH_OPTION_IGNORE_SERVER_SSL_CERT_ERROR_FLAGS

        private readonly IRuntimeHost _runtimeHost;
        private readonly List<KeyValuePair<string, string>> _requestHeaders = new List<KeyValuePair<string, string>>();

        // SXH_OPTION_URL_CODEPAGE 65001, SXH_OPTION_ESCAPE_PERCENT_IN_URL False, SXH_OPTION_IGNORE_SERVER_SSL_CERT_ERROR_FLAGS 13056 (all),
        // SXH_OPTION_SELECT_CLIENT_SSL_CERT "" - the defaults of Windows
        private readonly Dictionary<int, object?> _options = new Dictionary<int, object?> { { 0, 65001 }, { 1, false }, { 2, 13056 }, { 3, "" } };
        private string? _method;
        private Uri? _url;
        private bool _async;
        private string? _user;
        private string? _password;
        private string? _proxyUser;
        private string? _proxyPassword;
        private HostHttpProxySetting _proxySetting;
        private string? _proxyServer;
        private string? _proxyBypass;
        private int[] _timeouts = { 0, 60000, 30000, 30000 }; // resolve, connect, send, receive (ms; 0 / -1 infinite)
        private Task<HostHttpResponse>? _pending;
        private bool _failed;
        private HostHttpResponse? _response;
        private object? _onReadyStateChange;

        public ScriptonServerXMLHTTP60(IRuntimeHost runtimeHost) : base(typeof(ScriptonServerXMLHTTP60))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        /// <summary>
        /// 0 (unsent), 1 (opened; also while an asynchronous request runs), 2, 3 and 4 (completed)
        /// </summary>
        [DispId(0x0000000E)]
        public int readyState { get; private set; }

        /// <summary>
        /// The procedure (GetRef) that is called whenever readyState changes - with open (1) and when the response is there (2, 3, 4), on the
        /// thread of the script (for an asynchronous request: in waitForResponse or a response member that finds it complete)
        /// </summary>
        [DispId(0x0000000E + 0x100)]
        public object? onreadystatechange
        {
            [param: MarshalAs(UnmanagedType.IDispatch)] // VBScript passes the procedure of GetRef, as to the IDispatch property of MSXML
            set => _onReadyStateChange = (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;
        }

        /// <summary>
        /// open(Method, Url, [Async], [User], [Password]) - an empty method or URL is 0x80070057, a URL that is not http / https 0x80072EE6;
        /// forgets the previous request (the options stay)
        /// </summary>
        [DispId(0x00000001)]
        public void open(string bstrMethod, string bstrUrl, [Optional] object? varAsync, [Optional] object? bstrUser, [Optional] object? bstrPassword)
        {
            if (string.IsNullOrEmpty(bstrMethod) || string.IsNullOrEmpty(bstrUrl))
                throw Error(0x80070057, "The parameter is incorrect.");
            if (!Uri.TryCreate(bstrUrl, UriKind.Absolute, out Uri? url) || ((url.Scheme != Uri.UriSchemeHttp) && (url.Scheme != Uri.UriSchemeHttps)))
                throw Error(0x80072EE6, "System error: -2147012890.");
            Reset();
            _method = bstrMethod;
            _url = url;
            object? async = Unwrap(varAsync);
            _async = !IsMissing(async) && ToBoolean(async);
            _user = ToOptionalString(bstrUser);
            _password = ToOptionalString(bstrPassword);
            ChangeState(1);
        }

        [DispId(0x00000002)]
        public void setRequestHeader(string bstrHeader, string bstrValue)
        {
            RequireOpened();
            if ((_pending != null) || (_response != null) || _failed)
                throw Error(0xC00C0240, "This method cannot be called after the send method has been called.");
            if (string.IsNullOrEmpty(bstrHeader))
                throw Error(0x80070057, "The parameter is incorrect.");
            _requestHeaders.Add(new KeyValuePair<string, string>(bstrHeader, bstrValue ?? ""));
        }

        /// <summary>
        /// send() - for .NET callers (InvokeMember without arguments)
        /// </summary>
        [DispId(0x00000005)]
        public void send() => send(null);

        [DispId(0x00000005)]
        public void send([Optional] object? varBody)
        {
            RequireOpened();
            if ((_pending != null) || (_response != null) || _failed)
                throw Error(0xC00C0240, "This method cannot be called after the send method has been called.");
            object? body = Unwrap(varBody);
            // as Windows: Accept, User-Agent (WinHTTP's), then the headers of the script; no Content-Type for a text body
            var defaults = new List<KeyValuePair<string, string>>();
            if (!HasRequestHeader("Accept"))
                defaults.Add(new KeyValuePair<string, string>("Accept", "*/*"));
            if (!HasRequestHeader("User-Agent"))
                defaults.Add(new KeyValuePair<string, string>("User-Agent", ScriptonWinHttpRequest.DefaultUserAgent));
            _requestHeaders.InsertRange(0, defaults);
            HostHttpRequest request = new HostHttpRequest(_method!, _url!, _user, _password, _requestHeaders.ToList(), IsMissing(body) ? null : ToRequestBody(body), HttpRequestSupport.TimeoutOf(_timeouts))
            {
                ProxySetting = _proxySetting,
                ProxyServer = _proxyServer,
                ProxyBypass = _proxyBypass,
                ProxyUser = _proxyUser,
                ProxyPassword = _proxyPassword,
                ClientCertificate = string.IsNullOrEmpty(Convert.ToString(_options[3], CultureInfo.InvariantCulture)) ? null : Convert.ToString(_options[3], CultureInfo.InvariantCulture),
                IgnoreServerCertificateErrors = Convert.ToInt32(_options[OptionIgnoreServerCertificateErrorFlags], CultureInfo.InvariantCulture) != 0,
            };
            IHostHttpClientHostService transport = _runtimeHost.TryGetRuntimeHostService<IHostHttpClientHostService>() ?? DefaultHostHttpClientHostService.Instance;
            if (_async)
            {
                _pending = Task.Run(() => transport.Send(request));
                return;
            }
            HostHttpResponse response;
            try
            {
                response = transport.Send(request);
            }
            catch (Exception e) when (HttpRequestSupport.ToWinHttpError(e) is (uint Number, string Message) error)
            {
                _failed = true;
                throw Error(error.Number, error.Message);
            }
            Completed(response);
        }

        [DispId(0x00000008)]
        public int status => Response(beforeOpen: 0xC00C023E).Status;

        [DispId(0x00000009)]
        public string statusText => Response(beforeOpen: 0xC00C023E).StatusText;

        /// <summary>
        /// The response body as a Byte array
        /// </summary>
        [DispId(0x0000000F)]
        public byte[] responseBody => Response(beforeOpen: 0xC00C023F, beforeSend: 0xC00C023F).Body;

        /// <summary>
        /// The response body decoded with the charset of its Content-Type (UTF-8 if there is none)
        /// </summary>
        [DispId(0x00000007)]
        public string responseText => HttpRequestSupport.Text(Response(beforeOpen: 0xC00C023F, beforeSend: 0xC00C023F));

        /// <summary>
        /// The response body parsed as XML (an empty document if it is not XML, or before send, as with MSXML)
        /// </summary>
        [DispId(0x00000006)]
        public object responseXML
        {
            get
            {
                if (_url == null)
                    throw Error(0xC00C023E, "This method cannot be called until the open method has been called.");
                var document = new ScriptonMsxml2DOMDocument60(_runtimeHost); // an MSXML 6 document (TypeName DOMDocument60, XPath), as Windows
                if ((_pending == null) && (_response != null))
                    document.load(_response.Body);
                return document;
            }
        }

        /// <summary>
        /// The response as a stream (IStream in Windows, TypeName "Unknown")
        /// </summary>
        [DispId(0x00000010 + 0x100)]
        public object responseStream => new ScriptonWinHttpResponseStream(Response(beforeOpen: 0xC00C023F, beforeSend: 0xC00C023F).Body);

        /// <summary>
        /// The value of the response header ("" if there is none, as MSXML)
        /// </summary>
        [DispId(0x00000003)]
        public string getResponseHeader(string bstrHeader) => HttpRequestSupport.Header(Response(beforeOpen: 0xC00C023E), bstrHeader) ?? "";

        /// <summary>
        /// The response headers sorted by name, each line ending with CR LF, and an empty line (as Windows)
        /// </summary>
        [DispId(0x00000004)]
        public string getAllResponseHeaders() => HttpRequestSupport.AllHeaders(Response(beforeOpen: 0xC00C023E));

        /// <summary>
        /// Forgets the request (an asynchronous one is left to complete in the background) and the response: readyState 0
        /// </summary>
        [DispId(0x0000000A)]
        public void abort()
        {
            Reset();
            _method = null;
            _url = null;
            readyState = 0;
        }

        /// <summary>
        /// setTimeouts(resolve, connect, send, receive) in milliseconds (0 / -1 infinite; less is 0x80070057) - the request takes at most
        /// connect + send + receive
        /// </summary>
        [DispId(0x0000000B)]
        public void setTimeouts(int resolveTimeout, int connectTimeout, int sendTimeout, int receiveTimeout)
        {
            int[] timeouts = { resolveTimeout, connectTimeout, sendTimeout, receiveTimeout };
            if (timeouts.Any(t => t < -1))
                throw Error(0x80070057, "The parameter is incorrect.");
            _timeouts = timeouts;
        }

        /// <summary>
        /// waitForResponse([timeoutInSeconds]) - False if an asynchronous request has not completed in time; its error (eg. 0x80072EFD) is raised
        /// here; True for a completed request; before open 0xC00C023E, before send 0x80072F45
        /// </summary>
        [DispId(0x00000010)]
        public bool waitForResponse([Optional] object? timeoutInSeconds)
        {
            if (_pending == null)
            {
                Response(beforeOpen: 0xC00C023E);
                return true;
            }
            object? timeout = Unwrap(timeoutInSeconds);
            double seconds = IsMissing(timeout) ? -1 : Convert.ToDouble(timeout, CultureInfo.InvariantCulture);
            bool completed;
            try
            {
                completed = (seconds < 0) ? _pending.Wait(System.Threading.Timeout.Infinite) : _pending.Wait(TimeSpan.FromSeconds(seconds));
            }
            catch (AggregateException)
            {
                completed = true;
            }
            if (!completed)
                return false;
            CompletePending();
            return true;
        }

        /// <summary>
        /// setOption(option, value) - 0 SXH_OPTION_URL_CODEPAGE, 1 SXH_OPTION_ESCAPE_PERCENT_IN_URL, 2 SXH_OPTION_IGNORE_SERVER_SSL_CERT_ERROR_FLAGS
        /// (not 0: certificates with errors are accepted - the default of Windows is 13056, all), 3 SXH_OPTION_SELECT_CLIENT_SSL_CERT (the client
        /// certificate); another option is 0x80070057
        /// </summary>
        [DispId(0x0000000C)]
        public void setOption(int option, object? value)
        {
            if ((option < 0) || (option > 3))
                throw Error(0x80070057, "The parameter is incorrect.");
            _options[option] = Unwrap(value);
        }

        /// <summary>
        /// getOption(option) - -1 SXH_OPTION_URL (the URL of the response, after redirects), 0 - 3 as setOption; another option is 0x80070057
        /// </summary>
        [DispId(0x0000000D)]
        public object? getOption(int option)
        {
            if (option == OptionUrl)
                return (_response?.Url ?? _url)?.AbsoluteUri ?? "";
            if ((option < 0) || (option > 3))
                throw Error(0x80070057, "The parameter is incorrect.");
            return _options[option];
        }

        /// <summary>
        /// setProxy(proxySetting, [varProxyServer], [varBypassList]) - 0 the proxy of the system, 1 none, 2 the proxy server (not for the hosts
        /// of the bypass list); another setting is 0x80070057
        /// </summary>
        [DispId(0x00000013 + 0x100)]
        public void setProxy(int proxySetting, [Optional] object? varProxyServer, [Optional] object? varBypassList)
        {
            if ((proxySetting < 0) || (proxySetting > 2))
                throw Error(0x80070057, "The parameter is incorrect.");
            _proxySetting = (HostHttpProxySetting)proxySetting;
            _proxyServer = ToOptionalString(varProxyServer);
            _proxyBypass = ToOptionalString(varBypassList);
        }

        /// <summary>
        /// setProxyCredentials(bstrUserName, bstrPassword) - after open (0x80072F44 before), as Windows
        /// </summary>
        [DispId(0x00000014 + 0x100)]
        public void setProxyCredentials(string bstrUserName, string bstrPassword)
        {
            if (_url == null)
                throw Error(0x80072F44, "This method cannot be called until the Open method has been called");
            _proxyUser = bstrUserName;
            _proxyPassword = bstrPassword;
        }

        internal static byte[]? ToRequestBody(object? body)
        {
            switch (body)
            {
                case null:
                case System.Reflection.Missing _:
                    return null;
                case byte[] bytes:
                    return bytes;
                case string text:
                    return Encoding.UTF8.GetBytes(text);
                case ScriptonMsxml2DOMDocument document:
                    return Encoding.UTF8.GetBytes(document.xml);
                default:
                    return Encoding.UTF8.GetBytes(Convert.ToString(body, CultureInfo.InvariantCulture) ?? "");
            }
        }

        /// <summary>
        /// The response - before open the error beforeOpen, before send (or while the request runs, or after it failed) the error of MSXML
        /// </summary>
        private HostHttpResponse Response(uint beforeOpen, uint beforeSend = 0x80072F45)
        {
            if (_url == null)
                throw Error(beforeOpen, (beforeOpen == 0xC00C023F) ? "This method cannot be called until the send method has been called." : "This method cannot be called until the open method has been called.");
            if (_pending != null)
            {
                if (!_pending.IsCompleted)
                    throw Error(HttpRequestSupport.NotYetAvailable, "The data necessary to complete this operation is not yet available.");
                CompletePending();
            }
            if (_failed)
                throw Error(HttpRequestSupport.NotYetAvailable, "The data necessary to complete this operation is not yet available.");
            if (_response == null)
            {
                throw (beforeSend == 0xC00C023F)
                    ? Error(beforeSend, "This method cannot be called until the send method has been called.")
                    : Error(beforeSend, "This method cannot be called until the Send method has been called");
            }
            return _response;
        }

        private void CompletePending()
        {
            Task<HostHttpResponse> pending = _pending!;
            _pending = null;
            if (pending.IsFaulted)
            {
                _failed = true;
                Exception failure = pending.Exception!.InnerException ?? pending.Exception;
                if (HttpRequestSupport.ToWinHttpError(failure) is (uint Number, string Message) error)
                    throw Error(error.Number, error.Message);
                throw failure;
            }
            Completed(pending.Result);
        }

        // the response is there: readyState 2, 3, 4
        private void Completed(HostHttpResponse response)
        {
            _response = response;
            ChangeState(2);
            ChangeState(3);
            ChangeState(4);
        }

        private void ChangeState(int state)
        {
            readyState = state;
            if (_onReadyStateChange is Delegate handler)
                handler.DynamicInvoke(new object?[handler.GetType().GetMethod("Invoke")!.GetParameters().Length]); // a procedure of GetRef: its parameters are Empty
        }

        private void Reset()
        {
            _pending = null;
            _failed = false;
            _response = null;
            _requestHeaders.Clear();
            _user = null;
            _password = null;
            _proxyUser = null;
            _proxyPassword = null;
        }

        private void RequireOpened()
        {
            if (_url == null)
                throw Error(0xC00C023E, "This method cannot be called until the open method has been called.");
        }

        private bool HasRequestHeader(string header) => _requestHeaders.Any(h => h.Key.Equals(header, StringComparison.OrdinalIgnoreCase));

        /// <summary>
        /// An error as MSXML raises it: the message and its line end, the source "msxml6.dll"
        /// </summary>
        private static CustomException Error(uint number, string message) => CustomException.AsGiven(unchecked((int)number), ErrorSource, message + "\r\n");

        private static bool ToBoolean(object? value)
        {
            if (value is string text)
                return bool.TryParse(text, out bool parsed) ? parsed : (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) && (number != 0));
            return Convert.ToBoolean(value, CultureInfo.InvariantCulture);
        }

        private static object? Unwrap(object? value) => (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;

        private static bool IsMissing(object? value) => (value == null) || (value is System.Reflection.Missing);

        private static string? ToOptionalString(object? value)
        {
            object? text = Unwrap(value);
            if (IsMissing(text) || (text is ScriptDispatchWrapper) || (text == DBNull.Value))
                return null;
            return Convert.ToString(text, CultureInfo.InvariantCulture);
        }
    }
}
