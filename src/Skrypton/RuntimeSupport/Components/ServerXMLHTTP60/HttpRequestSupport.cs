using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Sockets;
using System.Text;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// What WinHttp.WinHttpRequest and Msxml2.ServerXMLHTTP share (both are WinHTTP in Windows): the WinHTTP errors of a failed request, the
    /// timeout of SetTimeouts, the decoding of the body and the header list of GetAllResponseHeaders
    /// </summary>
    internal static class HttpRequestSupport
    {
        public const uint CannotConnect = 0x80072EFD;
        public const uint NameNotResolved = 0x80072EE7;
        public const uint TimedOut = 0x80072EE2;
        public const uint NotYetAvailable = 0x8000000A;

        /// <summary>
        /// The WinHTTP error (number, message of the system) of an exception of the transport: the server cannot be reached 0x80072EFD, its name
        /// cannot be resolved 0x80072EE7, the time is over 0x80072EE2; null for another exception
        /// </summary>
        public static (uint Number, string Message)? ToWinHttpError(Exception e)
        {
            for (Exception? inner = e; inner != null; inner = inner.InnerException)
            {
                if (inner is SocketException socket)
                {
                    return ((socket.SocketErrorCode == SocketError.HostNotFound) || (socket.SocketErrorCode == SocketError.NoData) || (socket.SocketErrorCode == SocketError.TryAgain))
                        ? (NameNotResolved, "The server name or address could not be resolved")
                        : (CannotConnect, "A connection with the server could not be established");
                }
                if (inner is OperationCanceledException)
                    return (TimedOut, "The operation timed out");
                // .NET Framework: a WebException without a SocketException
                if ((inner is System.Net.WebException web) && (web.Status == System.Net.WebExceptionStatus.NameResolutionFailure))
                    return (NameNotResolved, "The server name or address could not be resolved");
                if ((inner is System.Net.WebException timeout) && (timeout.Status == System.Net.WebExceptionStatus.Timeout))
                    return (TimedOut, "The operation timed out");
            }
            return (e is System.Net.Http.HttpRequestException) ? (CannotConnect, "A connection with the server could not be established") : ((uint, string)?)null;
        }

        /// <summary>
        /// The timeout of the request for SetTimeouts(resolve, connect, send, receive) in milliseconds: at most connect + send + receive (0 or -1
        /// in one of them: infinite)
        /// </summary>
        public static TimeSpan TimeoutOf(int[] timeouts)
        {
            int[] phases = { timeouts[1], timeouts[2], timeouts[3] };
            return phases.Any(t => t <= 0) ? System.Threading.Timeout.InfiniteTimeSpan : TimeSpan.FromMilliseconds(phases.Sum(t => (long)t));
        }

        /// <summary>
        /// The response headers "Name: value" sorted by name, each line ending with CR LF, and an empty line, as WinHTTP
        /// </summary>
        public static string AllHeaders(HostHttpResponse response)
        {
            var text = new StringBuilder();
            foreach (KeyValuePair<string, string> header in response.Headers.OrderBy(h => h.Key, StringComparer.OrdinalIgnoreCase))
                text.Append(header.Key).Append(": ").Append(header.Value).Append("\r\n");
            return text.Append("\r\n").ToString();
        }

        public static string? Header(HostHttpResponse response, string name)
        {
            List<string> values = response.Headers.Where(h => string.Equals(h.Key, name, StringComparison.OrdinalIgnoreCase)).Select(h => h.Value).ToList();
            return (values.Count == 0) ? null : string.Join(", ", values);
        }

        /// <summary>
        /// The text of the body, decoded with the charset of Content-Type (UTF-8 without one or for an unknown one)
        /// </summary>
        public static string Text(HostHttpResponse response)
        {
            string contentType = Header(response, "Content-Type") ?? "";
            int charsetIndex = contentType.IndexOf("charset=", StringComparison.OrdinalIgnoreCase);
            Encoding encoding = Encoding.UTF8;
            if (charsetIndex >= 0)
            {
                string charset = contentType.Substring(charsetIndex + "charset=".Length).Split(';')[0].Trim().Trim('"');
                try
                {
                    encoding = Encoding.GetEncoding(charset);
                }
                catch (ArgumentException)
                {
                    // an unknown charset: UTF-8
                }
            }
            return encoding.GetString(response.Body);
        }
    }
}
