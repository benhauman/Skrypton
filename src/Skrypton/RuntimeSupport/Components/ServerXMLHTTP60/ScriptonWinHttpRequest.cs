using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Sockets;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in WinHttp.WinHttpRequest.5.1 (issue #102): requests are sent through the host's IHostHttpClientHostService (or with HttpClient
    /// if the host has not registered one) - synchronously, or with Open(.., True) in the background until WaitForResponse. As Windows (verified
    /// with cscript): the errors are WinHTTP's (0x80072F44 before Open, 0x80072F45 before Send, 0x80072EFD, 0x80072EE2, 0x80072EE7, ...; an object
    /// that was never opened has no description), the Option(n) defaults, SetProxy / SetCredentials / SetAutoLogonPolicy / SetClientCertificate /
    /// SetTimeouts / Option(6) EnableRedirects go to the transport. The events (WScript.CreateObject(.., Prefix)) are raised on the thread of
    /// the script: at the end of a synchronous Send, for an asynchronous request when WaitForResponse (or a response member) finds it complete.
    /// </summary>
    [SourceClassName("WinHttpRequest")] // TypeName(CreateObject("WinHttp.WinHttpRequest.5.1")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonWinHttpRequest : ScriptonIReflectOnClrType, IScriptEventSource
    {
        public const string ProgId = "WinHttp.WinHttpRequest.5.1";

        /// <summary>
        /// The User-Agent that WinHttpRequest sends unless the script sets one (as received from Windows' WinHttp.WinHttpRequest.5.1)
        /// </summary>
        internal const string DefaultUserAgent = "Mozilla/4.0 (compatible; Win32; WinHttp.WinHttpRequest.5)";

        private const string ErrorSource = "WinHttp.WinHttpRequest";

        // WinHttpRequestOption: the default values of Windows (Option(1) is the URL, Option(5) and Option(9) can only be set)
        private const int OptionUserAgentString = 0;
        private const int OptionUrl = 1;
        private const int OptionSelectCertificate = 5;
        private const int OptionSslErrorIgnoreFlags = 4;
        private const int OptionEnableRedirects = 6;
        private const int OptionSecureProtocols = 9;
        private const int LastOption = 19;

        private static readonly Dictionary<int, object> DefaultOptions = new Dictionary<int, object>
        {
            { 0, DefaultUserAgent }, { 2, 65001 }, { 3, false }, { 4, 0 }, { 6, true }, { 7, false }, { 8, true }, { 10, false }, { 11, true },
            { 12, false }, { 13, false }, { 14, 10 }, { 15, 65536 }, { 16, 1024000 }, { 17, true }, { 18, false }, { 19, false },
        };

        private readonly IRuntimeHost _runtimeHost;
        private readonly Dictionary<int, object?> _options = new Dictionary<int, object?>(DefaultOptions.ToDictionary(o => o.Key, o => (object?)o.Value));
        private readonly List<KeyValuePair<string, string>> _requestHeaders = new List<KeyValuePair<string, string>>();
        private bool _everOpened;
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
        private int _autoLogonPolicy = 1; // AutoLogonPolicy_OnlyIfBypassProxy
        private string? _clientCertificate;
        private int[] _timeouts = { 0, 60000, 30000, 30000 }; // resolve, connect, send, receive (ms; 0 / -1 infinite)
        private Task<HostHttpResponse>? _pending;
        private HostHttpResponse? _response;
        private Action<string, object?[]>? _events;

        public ScriptonWinHttpRequest(IRuntimeHost runtimeHost) : base(typeof(ScriptonWinHttpRequest))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        void IScriptEventSource.ConnectEvents(Action<string, object?[]> raise) => _events = raise;

        // the events of the IWinHttpRequestEvents interface (WScript.ConnectObject can find them)
        bool IScriptEventSource.ProvidesClassInfo => true;

        /// <summary>
        /// Open(Method, Url, [Async]) - a method without spaces, an http / https URL (another one is 0x80072EE6); forgets the response, the
        /// request headers and the credentials of the previous request (the options stay)
        /// </summary>
        [DispId(0x00000006)]
        public void Open(string Method, string Url, [Optional] object? Async)
        {
            if (string.IsNullOrEmpty(Method) || Method.Any(char.IsWhiteSpace) || string.IsNullOrEmpty(Url))
                throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.Open'");
            if (!Uri.TryCreate(Url, UriKind.Absolute, out Uri? url) || ((url.Scheme != Uri.UriSchemeHttp) && (url.Scheme != Uri.UriSchemeHttps)))
                throw Error(0x80072EE6, "The URL does not use a recognized protocol");
            Reset();
            _everOpened = true;
            _method = Method;
            _url = url;
            object? async = Unwrap(Async);
            _async = !IsMissing(async) && Convert.ToBoolean(async, CultureInfo.InvariantCulture);
        }

        [DispId(0x00000005)]
        public void SetRequestHeader(string Header, string Value)
        {
            if (string.IsNullOrEmpty(Header) || Header.Any(c => char.IsWhiteSpace(c) || (c == ':')))
                throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.SetRequestHeader'");
            RequireOpened();
            if ((_pending != null) || (_response != null))
                throw Error(0x80072F46, "This method cannot be called after the Send method has been called");
            _requestHeaders.Add(new KeyValuePair<string, string>(Header, Value ?? ""));
        }

        /// <summary>
        /// SetCredentials(UserName, Password, Flags) - Flags 0 (HTTPREQUEST_SETCREDENTIALS_FOR_SERVER) or 1 (FOR_PROXY); after Open, as Windows
        /// </summary>
        [DispId(0x00000003)]
        public void SetCredentials(string UserName, string Password, int Flags)
        {
            RequireOpened();
            if (Flags == 0)
            {
                _user = UserName;
                _password = Password;
            }
            else if (Flags == 1)
            {
                _proxyUser = UserName;
                _proxyPassword = Password;
            }
            else
            {
                throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.SetCredentials'");
            }
        }

        /// <summary>
        /// SetProxy(ProxySetting, [ProxyServer], [BypassList]) - 0 the proxy of the system, 1 none, 2 ProxyServer (not for the hosts of BypassList)
        /// </summary>
        [DispId(0x0000000D)]
        public void SetProxy(int ProxySetting, [Optional] object? ProxyServer, [Optional] object? BypassList)
        {
            if ((ProxySetting < 0) || (ProxySetting > 2))
                throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.SetProxy'");
            _proxySetting = (HostHttpProxySetting)ProxySetting;
            _proxyServer = ToText(ProxyServer);
            _proxyBypass = ToText(BypassList);
        }

        /// <summary>
        /// SetAutoLogonPolicy(AutoLogonPolicy) - 0 always (the credentials of the user that runs the host), 1 only if the proxy is bypassed, 2 never
        /// </summary>
        [DispId(0x00000012)]
        public void SetAutoLogonPolicy(int AutoLogonPolicy)
        {
            if ((AutoLogonPolicy < 0) || (AutoLogonPolicy > 2))
                throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.SetAutoLogonPolicy'");
            _autoLogonPolicy = AutoLogonPolicy;
        }

        /// <summary>
        /// SetClientCertificate(ClientCertificate) - "[CURRENT_USER | LOCAL_MACHINE\]store\subject", used by the transport when the server asks
        /// for a certificate (no error here for a certificate that is not there, as Windows)
        /// </summary>
        [DispId(0x00000011)]
        public void SetClientCertificate(string ClientCertificate) => _clientCertificate = ClientCertificate;

        /// <summary>
        /// SetTimeouts(ResolveTimeout, ConnectTimeout, SendTimeout, ReceiveTimeout) in milliseconds (0 / -1 infinite; less is error 5) - the
        /// request takes at most connect + send + receive
        /// </summary>
        [DispId(0x00000010)]
        public void SetTimeouts(int ResolveTimeout, int ConnectTimeout, int SendTimeout, int ReceiveTimeout)
        {
            int[] timeouts = { ResolveTimeout, ConnectTimeout, SendTimeout, ReceiveTimeout };
            if (timeouts.Any(t => t < -1))
                throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.SetTimeouts'");
            _timeouts = timeouts;
        }

        [DispId(0x0000000C)]
        public void Send([Optional] object? Body)
        {
            if (!_everOpened || (_url == null))
                throw Error(0x80072F44, "This method cannot be called until the Open method has been called");
            object? body = Unwrap(Body);
            // as Windows: Content-Type (a text body), Accept, User-Agent, then the headers of the script
            var defaults = new List<KeyValuePair<string, string>>();
            if ((body is string) && !HasRequestHeader("Content-Type"))
                defaults.Add(new KeyValuePair<string, string>("Content-Type", "text/plain; Charset=UTF-8"));
            if (!HasRequestHeader("Accept"))
                defaults.Add(new KeyValuePair<string, string>("Accept", "*/*"));
            if (!HasRequestHeader("User-Agent"))
                defaults.Add(new KeyValuePair<string, string>("User-Agent", Convert.ToString(_options[OptionUserAgentString], CultureInfo.InvariantCulture) ?? DefaultUserAgent));
            _requestHeaders.InsertRange(0, defaults);
            HostHttpRequest request = CreateRequest(IsMissing(body) ? null : ScriptonServerXMLHTTP60.ToRequestBody(body));
            IHostHttpClientHostService transport = _runtimeHost.TryGetRuntimeHostService<IHostHttpClientHostService>() ?? DefaultHostHttpClientHostService.Instance;
            _response = null;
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
            catch (Exception e) when (ToWinHttpError(e) is Exception error)
            {
                RaiseError(error);
                throw error;
            }
            Completed(response);
        }

        /// <summary>
        /// WaitForResponse([Timeout]) - waits for an asynchronous request (Timeout in seconds; missing or -1 infinite): False if it has not
        /// completed in time; its error (eg. 0x80072EFD) is raised here. True for a synchronous request.
        /// </summary>
        [DispId(0x0000000F)]
        public bool WaitForResponse([Optional] object? Timeout)
        {
            if (_pending == null)
                return true;
            object? timeout = Unwrap(Timeout);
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
        /// Abort - forgets the request (an asynchronous one is left to complete in the background) and its response
        /// </summary>
        [DispId(0x0000000E)]
        public void Abort()
        {
            Reset();
            _method = null;
            _url = null;
        }

        [DispId(0x00000007)]
        public int Status => Response.Status;

        [DispId(0x00000008)]
        public string StatusText => Response.StatusText;

        [DispId(0x00000009)]
        public string ResponseText => GetEncoding(Response).GetString(Response.Body);

        [DispId(0x0000000A)]
        public byte[] ResponseBody => Response.Body;

        /// <summary>
        /// The response as a stream (IStream in Windows, TypeName "Unknown"): scripts hand it to objects that read streams; ADODB.Stream.Write
        /// does not take it (3001, as Windows)
        /// </summary>
        [DispId(0x0000000B)]
        public object ResponseStream => new ScriptonWinHttpResponseStream(Response.Body);

        [DispId(0x00000001)]
        public string GetResponseHeader(string Header)
        {
            HostHttpResponse response = Response;
            List<string> values = response.Headers.Where(h => string.Equals(h.Key, Header, StringComparison.OrdinalIgnoreCase)).Select(h => h.Value).ToList();
            if (values.Count == 0)
                throw Error(0x80072F76, "The requested header was not found");
            return string.Join(", ", values);
        }

        /// <summary>
        /// The response headers "Name: value" sorted by name, each line ending with CR LF, and an empty line, as Windows
        /// </summary>
        [DispId(0x00000002)]
        public string GetAllResponseHeaders()
        {
            HostHttpResponse response = Response;
            var text = new StringBuilder();
            foreach (KeyValuePair<string, string> header in response.Headers.OrderBy(h => h.Key, StringComparer.OrdinalIgnoreCase))
                text.Append(header.Key).Append(": ").Append(header.Value).Append("\r\n");
            return text.Append("\r\n").ToString();
        }

        /// <summary>
        /// Option(n) - WinHttpRequestOption 0 - 19 with the defaults of Windows: 0 the User-Agent, 1 the URL (after redirects; read only), 4
        /// SslErrorIgnoreFlags (not 0: accept certificates with errors), 6 EnableRedirects; 5 and 9 can only be set; another n is error 5
        /// </summary>
        [DispId(0x00000006 + 0x100)]
        [IndexerName("Option")]
        public object? this[int Option]
        {
            get
            {
                if (Option == OptionUrl)
                {
                    if (_url == null)
                        throw Error(0x80072F44, "This method cannot be called until the Open method has been called");
                    return (_response?.Url ?? _url).AbsoluteUri;
                }
                if ((Option < 0) || (Option > LastOption) || (Option == OptionSelectCertificate) || (Option == OptionSecureProtocols))
                    throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.Option'");
                return _options.TryGetValue(Option, out object? value) ? value : null;
            }
            set
            {
                object? option = Unwrap(value);
                if ((Option < 0) || (Option > LastOption) || (Option == OptionUrl) || ((Option == OptionSelectCertificate) && IsMissing(option))
                    || ((Option == OptionSecureProtocols) && !IsSecureProtocols(option)))
                    throw new InvalidProcedureCallOrArgumentException("'WinHttpRequest.Option'");
                _options[Option] = DefaultOptions.TryGetValue(Option, out object? defaultValue) ? ConvertOption(option, defaultValue) : option;
            }
        }

        // SecureProtocols: the flags SSL2 0x8, SSL3 0x20, TLS1 0x80, TLS1.1 0x200, TLS1.2 0x800, TLS1.3 0x2000 (another value, eg. True, is error 5)
        private static bool IsSecureProtocols(object? value)
        {
            const int Known = 0x8 | 0x20 | 0x80 | 0x200 | 0x800 | 0x2000;
            if (IsMissing(value) || (value is bool) || !(value is IConvertible))
                return false;
            try
            {
                int flags = Convert.ToInt32(value, CultureInfo.InvariantCulture);
                return (flags & ~Known) == 0;
            }
            catch (FormatException)
            {
                return false;
            }
        }

        private static object? ConvertOption(object? value, object defaultValue)
        {
            try
            {
                switch (defaultValue)
                {
                    case bool _:
                        return Convert.ToBoolean(value, CultureInfo.InvariantCulture);
                    case int _:
                        return Convert.ToInt32(value, CultureInfo.InvariantCulture);
                    default:
                        return Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
                }
            }
            catch (FormatException)
            {
                return defaultValue; // Windows takes the value without an error
            }
        }

        private HostHttpRequest CreateRequest(byte[]? body)
        {
            int[] phases = { _timeouts[1], _timeouts[2], _timeouts[3] };
            TimeSpan? timeout = phases.Any(t => t <= 0) ? (TimeSpan?)System.Threading.Timeout.InfiniteTimeSpan : TimeSpan.FromMilliseconds(phases.Sum(t => (long)t));
            return new HostHttpRequest(_method!, _url!, _user, _password, _requestHeaders.ToList(), body, timeout)
            {
                FollowRedirects = Convert.ToBoolean(_options[OptionEnableRedirects], CultureInfo.InvariantCulture),
                ProxySetting = _proxySetting,
                ProxyServer = _proxyServer,
                ProxyBypass = _proxyBypass,
                ProxyUser = _proxyUser,
                ProxyPassword = _proxyPassword,
                UseDefaultCredentials = _autoLogonPolicy == 0,
                ClientCertificate = _clientCertificate,
                IgnoreServerCertificateErrors = Convert.ToInt32(_options[OptionSslErrorIgnoreFlags], CultureInfo.InvariantCulture) != 0,
            };
        }

        private HostHttpResponse Response
        {
            get
            {
                if (_pending != null)
                {
                    if (!_pending.IsCompleted)
                        throw Error(0x8000000A, "The data necessary to complete this operation is not yet available.");
                    CompletePending();
                }
                return _response ?? throw Error(0x80072F45, "This method cannot be called until the Send method has been called");
            }
        }

        private void CompletePending()
        {
            Task<HostHttpResponse> pending = _pending!;
            _pending = null;
            if (pending.IsFaulted)
            {
                Exception failure = pending.Exception!.InnerException ?? pending.Exception;
                Exception error = ToWinHttpError(failure) ?? failure;
                RaiseError(error);
                throw error;
            }
            Completed(pending.Result);
        }

        // the response is there: the events OnResponseStart, OnResponseDataAvailable, OnResponseFinished
        private void Completed(HostHttpResponse response)
        {
            _response = response;
            if (_events == null)
                return;
            string contentType = response.Headers.FirstOrDefault(h => string.Equals(h.Key, "Content-Type", StringComparison.OrdinalIgnoreCase)).Value ?? "";
            _events("OnResponseStart", new object?[] { response.Status, contentType });
            if (response.Body.Length > 0)
                _events("OnResponseDataAvailable", new object?[] { response.Body });
            _events("OnResponseFinished", Array.Empty<object?>());
        }

        private void RaiseError(Exception error) =>
            _events?.Invoke("OnError", new object?[] { (error as CustomException)?.ErrorNumber ?? error.HResult, (error as CustomException)?.ErrDescription ?? error.Message });

        /// <summary>
        /// The WinHTTP error of a failed request: the server cannot be reached 0x80072EFD, its name cannot be resolved 0x80072EE7, the time is
        /// over 0x80072EE2; null for another exception
        /// </summary>
        private CustomException? ToWinHttpError(Exception e)
        {
            for (Exception? inner = e; inner != null; inner = inner.InnerException)
            {
                if (inner is SocketException socket)
                {
                    return ((socket.SocketErrorCode == SocketError.HostNotFound) || (socket.SocketErrorCode == SocketError.NoData) || (socket.SocketErrorCode == SocketError.TryAgain))
                        ? Error(0x80072EE7, "The server name or address could not be resolved")
                        : Error(0x80072EFD, "A connection with the server could not be established");
                }
                if (inner is OperationCanceledException)
                    return Error(0x80072EE2, "The operation timed out");
                // .NET Framework: a WebException without a SocketException
                if ((inner is System.Net.WebException web) && (web.Status == System.Net.WebExceptionStatus.NameResolutionFailure))
                    return Error(0x80072EE7, "The server name or address could not be resolved");
                if ((inner is System.Net.WebException timeout) && (timeout.Status == System.Net.WebExceptionStatus.Timeout))
                    return Error(0x80072EE2, "The operation timed out");
            }
            return (e is System.Net.Http.HttpRequestException) ? Error(0x80072EFD, "A connection with the server could not be established") : null;
        }

        private void Reset()
        {
            _pending = null;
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
                throw Error(0x80072F44, "This method cannot be called until the Open method has been called");
        }

        private bool HasRequestHeader(string header) => _requestHeaders.Any(h => h.Key.Equals(header, StringComparison.OrdinalIgnoreCase));

        /// <summary>
        /// A WinHTTP error as Windows raises it: the message of the system and its line end, the source "WinHttp.WinHttpRequest" - but no
        /// description and no source while the object was never opened
        /// </summary>
        private CustomException Error(uint number, string message) =>
            _everOpened ? CustomException.AsGiven(unchecked((int)number), ErrorSource, message + "\r\n") : CustomException.AsGiven(unchecked((int)number), "", "");

        private static Encoding GetEncoding(HostHttpResponse response)
        {
            string contentType = response.Headers.FirstOrDefault(h => string.Equals(h.Key, "Content-Type", StringComparison.OrdinalIgnoreCase)).Value ?? "";
            int charsetIndex = contentType.IndexOf("charset=", StringComparison.OrdinalIgnoreCase);
            if (charsetIndex >= 0)
            {
                string charset = contentType.Substring(charsetIndex + "charset=".Length).Split(';')[0].Trim().Trim('"');
                try
                {
                    return Encoding.GetEncoding(charset);
                }
                catch (ArgumentException)
                {
                    // an unknown charset: UTF-8
                }
            }
            return Encoding.UTF8;
        }

        private static object? Unwrap(object? value) => (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;

        private static bool IsMissing(object? value) => (value == null) || (value is System.Reflection.Missing);

        private static string? ToText(object? value)
        {
            object? text = Unwrap(value);
            return IsMissing(text) ? null : Convert.ToString(text, CultureInfo.InvariantCulture);
        }
    }

    /// <summary>
    /// WinHttpRequest.ResponseStream: the response body as a stream object (an IStream in Windows - TypeName "Unknown")
    /// </summary>
    [SourceClassName("Unknown")]
    [ComVisible(true)]
    internal sealed class ScriptonWinHttpResponseStream
    {
        public ScriptonWinHttpResponseStream(byte[] body)
        {
            Body = body ?? throw new ArgumentNullException(nameof(body));
        }

        internal byte[] Body { get; }
    }
}
