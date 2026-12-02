using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The host service that the built-in Msxml2.ServerXMLHTTP.6.0 sends its requests through (like IHostFileSystemHostService for the file system).
    /// A host registers its own implementation (IRuntimeHost.TryGetRuntimeHostService) to control, proxy, log or fake HTTP traffic - if none is
    /// registered, requests are sent with System.Net.Http.HttpClient.
    /// </summary>
    public interface IHostHttpClientHostService
    {
        HostHttpResponse Send(HostHttpRequest request);
    }

    public sealed class HostHttpRequest
    {
        public HostHttpRequest(string method, Uri url, string? user, string? password, IReadOnlyList<KeyValuePair<string, string>> headers, byte[]? body, TimeSpan? timeout)
        {
            if (string.IsNullOrWhiteSpace(method))
                throw new ArgumentException("A request method (eg. GET) is required", nameof(method));
            if (url == null)
                throw new ArgumentNullException(nameof(url), "A request URL is required");

            Method = method;
            Url = url;
            User = user;
            Password = password;
            Headers = headers ?? throw new ArgumentNullException(nameof(headers));
            Body = body;
            Timeout = timeout;
        }

        public string Method { get; }
        public Uri Url { get; }
        public string? User { get; }
        public string? Password { get; }
        public IReadOnlyList<KeyValuePair<string, string>> Headers { get; }

        /// <summary>
        /// Null if the request has no body
        /// </summary>
#pragma warning disable CA1819 // The body is handed over as is (a copy per access would be wasteful)
        public byte[]? Body { get; }
#pragma warning restore CA1819

        /// <summary>
        /// Null for the service's default timeout
        /// </summary>
        public TimeSpan? Timeout { get; }

        /// <summary>
        /// Follow redirects (WinHttpRequest.Option(6) EnableRedirects; default true)
        /// </summary>
        public bool FollowRedirects { get; set; } = true;

        /// <summary>
        /// The proxy (WinHttpRequest.SetProxy): Default - the proxy of the system; Direct - none; Named - ProxyServer ("host:port"), not for
        /// the hosts of ProxyBypass (";"-separated, "&lt;local&gt;" for the names without a dot)
        /// </summary>
        public HostHttpProxySetting ProxySetting { get; set; }

        public string? ProxyServer { get; set; }

        public string? ProxyBypass { get; set; }

        /// <summary>
        /// The credentials for the proxy (WinHttpRequest.SetCredentials with the flag 1)
        /// </summary>
        public string? ProxyUser { get; set; }

        public string? ProxyPassword { get; set; }

        /// <summary>
        /// Log on with the credentials of the user that runs the host (WinHttpRequest.SetAutoLogonPolicy 0 - always)
        /// </summary>
        public bool UseDefaultCredentials { get; set; }

        /// <summary>
        /// The client certificate (WinHttpRequest.SetClientCertificate): "[CURRENT_USER | LOCAL_MACHINE\]store\subject", eg.
        /// "LOCAL_MACHINE\Personal\My Middle-Tier Certificate"; null for none
        /// </summary>
        public string? ClientCertificate { get; set; }

        /// <summary>
        /// Accept server certificates with errors (WinHttpRequest.Option(4) SslErrorIgnoreFlags not 0 - the script asks for it)
        /// </summary>
        public bool IgnoreServerCertificateErrors { get; set; }
    }

    public enum HostHttpProxySetting
    {
        Default = 0,
        Direct = 1,
        Named = 2,
    }

    public sealed class HostHttpResponse
    {
        public HostHttpResponse(int status, string statusText, IReadOnlyList<KeyValuePair<string, string>> headers, byte[] body)
            : this(status, statusText, headers, body, url: null)
        {
        }

        /// <summary>
        /// url: the URL of the response - after redirects (WinHttpRequest.Option(1)); null if it is the URL of the request
        /// </summary>
        public HostHttpResponse(int status, string statusText, IReadOnlyList<KeyValuePair<string, string>> headers, byte[] body, Uri? url)
        {
            Url = url;
            Status = status;
            StatusText = statusText ?? "";
            Headers = headers ?? throw new ArgumentNullException(nameof(headers));
            Body = body ?? throw new ArgumentNullException(nameof(body));
        }

        public int Status { get; }
        public string StatusText { get; }

        /// <summary>
        /// The URL of the response (after redirects) - null if it is the URL of the request
        /// </summary>
        public Uri? Url { get; }
        public IReadOnlyList<KeyValuePair<string, string>> Headers { get; }
#pragma warning disable CA1819 // The body is handed over as is (a copy per access would be wasteful)
        public byte[] Body { get; }
#pragma warning restore CA1819
    }
}
