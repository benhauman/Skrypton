using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography.X509Certificates;
using System.Threading;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Sends the requests of the built-in Msxml2.ServerXMLHTTP.6.0 with System.Net.Http.HttpClient (used when the host has not registered an
    /// IHostHttpClientHostService of its own). Requests are sent synchronously, as ServerXMLHTTP does with async = False.
    /// </summary>
    internal sealed class DefaultHostHttpClientHostService : IHostHttpClientHostService
    {
        public static readonly DefaultHostHttpClientHostService Instance = new DefaultHostHttpClientHostService();

        private static readonly TimeSpan DefaultTimeout = TimeSpan.FromSeconds(100);

        private static readonly char[] BypassSeparators = { ';', ' ' };

        // as WinHttp, the loopback is never sent through the proxy
        private static readonly string[] LoopbackHosts = { "localhost", "127.0.0.1", "[::1]" };

        private static readonly HttpClient SharedClient = CreateClient(new HostHttpRequest("GET", new Uri("http://localhost/"), null, null, Array.Empty<KeyValuePair<string, string>>(), null, null));

        private DefaultHostHttpClientHostService()
        {
        }

        // a handler with the settings of the request (credentials, redirects, proxy, client certificate)
        private static HttpClient CreateClient(HostHttpRequest request)
        {
#pragma warning disable CA2000 // The handler is owned (and disposed) by the HttpClient (disposeHandler: true)
            var handler = new HttpClientHandler { CheckCertificateRevocationList = true, AllowAutoRedirect = request.FollowRedirects };
#pragma warning restore CA2000
            if (!string.IsNullOrEmpty(request.User))
                handler.Credentials = new NetworkCredential(request.User, request.Password ?? "");
            else if (request.UseDefaultCredentials)
                handler.UseDefaultCredentials = true;
            if (request.ProxySetting == HostHttpProxySetting.Direct)
            {
                handler.UseProxy = false;
            }
            else if ((request.ProxySetting == HostHttpProxySetting.Named) && !string.IsNullOrEmpty(request.ProxyServer))
            {
                string[] bypass = (request.ProxyBypass ?? "").Split(BypassSeparators, StringSplitOptions.RemoveEmptyEntries);
                handler.Proxy = new WebProxy(request.ProxyServer, BypassOnLocal: bypass.Contains("<local>", StringComparer.OrdinalIgnoreCase), BypassList: bypass.Where(b => b != "<local>").Concat(LoopbackHosts).Select(ToBypassPattern).ToArray())
                {
                    Credentials = string.IsNullOrEmpty(request.ProxyUser) ? null : new NetworkCredential(request.ProxyUser, request.ProxyPassword ?? ""),
                };
                handler.UseProxy = true;
            }
            if (FindClientCertificate(request.ClientCertificate) is X509Certificate2 certificate)
            {
                handler.ClientCertificateOptions = ClientCertificateOption.Manual;
                handler.ClientCertificates.Add(certificate);
            }
            if (request.IgnoreServerCertificateErrors)
                handler.ServerCertificateCustomValidationCallback = (message, serverCertificate, chain, errors) => true; // the script asked for it (WinHttp Option(4))
            return new HttpClient(handler, disposeHandler: true) { Timeout = Timeout.InfiniteTimeSpan };
        }

        private static bool UsesSharedClient(HostHttpRequest request) =>
            string.IsNullOrEmpty(request.User) && request.FollowRedirects && (request.ProxySetting == HostHttpProxySetting.Default) && !request.UseDefaultCredentials
            && string.IsNullOrEmpty(request.ClientCertificate) && !request.IgnoreServerCertificateErrors;

        // a host of the bypass list ("*.example.com") as the regular expression of WebProxy (it matches "scheme://host[:port]")
        private static string ToBypassPattern(string host) => "^([a-z]+://)?" + System.Text.RegularExpressions.Regex.Escape(host).Replace(@"\*", ".*") + "(:[0-9]+)?$";

        /// <summary>
        /// The certificate "[CURRENT_USER | LOCAL_MACHINE\]store\subject" (the store "Personal" is "My"; the subject is a part of the subject name);
        /// null if there is none
        /// </summary>
        private static X509Certificate2? FindClientCertificate(string? selection)
        {
            if (string.IsNullOrEmpty(selection))
                return null;
            List<string> parts = selection!.Split('\\').ToList();
            StoreLocation location = StoreLocation.CurrentUser;
            if ((parts.Count > 1) && parts[0].Equals("LOCAL_MACHINE", StringComparison.OrdinalIgnoreCase))
            {
                location = StoreLocation.LocalMachine;
                parts.RemoveAt(0);
            }
            else if ((parts.Count > 1) && parts[0].Equals("CURRENT_USER", StringComparison.OrdinalIgnoreCase))
            {
                parts.RemoveAt(0);
            }
            string storeName = (parts.Count > 1) ? parts[0] : "My";
            if (storeName.Equals("Personal", StringComparison.OrdinalIgnoreCase))
                storeName = "My";
            string subject = parts[parts.Count - 1];
            using var store = new X509Store(storeName, location);
            store.Open(OpenFlags.ReadOnly);
            return store.Certificates.Cast<X509Certificate2>().FirstOrDefault(c => c.Subject.IndexOf(subject, StringComparison.OrdinalIgnoreCase) >= 0);
        }

        public HostHttpResponse Send(HostHttpRequest request)
        {
            if (request == null)
                throw new ArgumentNullException(nameof(request));

            if (UsesSharedClient(request))
                return Send(SharedClient, request);

            // credentials, redirects, a proxy or a client certificate need a handler of their own (the shared client is for the default requests)
            using HttpClient client = CreateClient(request);
            return Send(client, request);
        }

        private static HostHttpResponse Send(HttpClient client, HostHttpRequest request)
        {
            using var message = new HttpRequestMessage(new HttpMethod(request.Method), request.Url);
            message.Headers.ExpectContinue = false; // as WinHttp and MSXML (.NET Framework sends "Expect: 100-continue" with a body)
            if (request.Body != null)
                message.Content = new ByteArrayContent(request.Body);
            foreach (KeyValuePair<string, string> header in request.Headers)
            {
                if (message.Headers.TryAddWithoutValidation(header.Key, header.Value))
                    continue;

                // Content headers (eg. Content-Type) belong to the content
                message.Content ??= new ByteArrayContent(Array.Empty<byte>());
                if (header.Key.Equals("Content-Type", StringComparison.OrdinalIgnoreCase))
                    message.Content.Headers.ContentType = MediaTypeHeaderValue.Parse(header.Value);
                else
                    message.Content.Headers.TryAddWithoutValidation(header.Key, header.Value);
            }

            using var cancellation = new CancellationTokenSource(request.Timeout ?? DefaultTimeout);
            // The request is completed (synchronously) before the message and the cancellation source are disposed
#pragma warning disable CA2025 // Ensure tasks using 'IDisposable' instances complete before the instances are disposed
            using HttpResponseMessage response = client.SendAsync(message, cancellation.Token).ConfigureAwait(false).GetAwaiter().GetResult();
#pragma warning restore CA2025
            byte[] body = response.Content.ReadAsByteArrayAsync().ConfigureAwait(false).GetAwaiter().GetResult();

            List<KeyValuePair<string, string>> headers = response.Headers
                .Concat(response.Content.Headers)
                .SelectMany(h => h.Value.Select(v => new KeyValuePair<string, string>(h.Key, v)))
                .ToList();
            return new HostHttpResponse((int)response.StatusCode, response.ReasonPhrase ?? "", headers, body, response.RequestMessage?.RequestUri); // the URL after redirects
        }
    }
}
