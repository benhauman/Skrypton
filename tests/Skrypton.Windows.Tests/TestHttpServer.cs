#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace Skrypton.Windows.Tests
{
    /// <summary>
    /// A small HTTP/1.1 server on the loopback for the live parity tests of the HTTP components (cscript and the command line tool send the same
    /// requests to it): /text, /notfound, /redirect (to /text), /slow (answers after 4 seconds), /echo (the method, the request headers sorted by
    /// name without Host / Connection / Content-Length / Accept-Language, the body), /auth (401 without Basic credentials, else the Authorization header),
    /// /binary (the bytes 0 1 2 255)
    /// </summary>
    internal sealed class TestHttpServer : IDisposable
    {
        private readonly TcpListener _listener = new TcpListener(IPAddress.Loopback, 0);
        private readonly CancellationTokenSource _stop = new CancellationTokenSource();

        public TestHttpServer()
        {
            _listener.Start();
            BaseUrl = "http://127.0.0.1:" + ((IPEndPoint)_listener.LocalEndpoint).Port;
            Task.Run(AcceptAsync);
        }

        public string BaseUrl { get; }

        public void Dispose()
        {
            _stop.Cancel();
            _listener.Stop();
            _stop.Dispose();
        }

        private async Task AcceptAsync()
        {
            while (!_stop.IsCancellationRequested)
            {
                TcpClient client;
                try
                {
                    client = await _listener.AcceptTcpClientAsync().ConfigureAwait(false);
                }
                catch (Exception e) when ((e is ObjectDisposedException) || (e is SocketException) || (e is InvalidOperationException))
                {
                    return;
                }
                _ = Task.Run(() => Serve(client));
            }
        }

        private static void Serve(TcpClient client)
        {
            using (client)
            {
                try
                {
                    NetworkStream stream = client.GetStream();
                    var reader = new StreamReader(stream, Encoding.ASCII, false, 1, leaveOpen: true);
                    string[] requestLine = (reader.ReadLine() ?? "").Split(' ');
                    var headers = new List<string>();
                    int length = 0;
                    for (string? line = reader.ReadLine(); !string.IsNullOrEmpty(line); line = reader.ReadLine())
                    {
                        headers.Add(line);
                        if (line.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase))
                            length = int.Parse(line.Substring("Content-Length:".Length).Trim(), System.Globalization.CultureInfo.InvariantCulture);
                    }
                    var body = new char[length];
                    for (int read = 0; read < length;)
                        read += reader.Read(body, read, length - read);
                    string path = (requestLine.Length > 1) ? requestLine[1] : "/";
                    string status = "200 OK";
                    string type = "text/plain";
                    string extra = "";
                    byte[] content = Encoding.UTF8.GetBytes("hello");
                    if (path.StartsWith("/notfound", StringComparison.Ordinal))
                    {
                        status = "404 Not Found";
                        content = Encoding.UTF8.GetBytes("missing");
                    }
                    else if (path.StartsWith("/redirect", StringComparison.Ordinal))
                    {
                        status = "302 Found";
                        extra = "Location: /text\r\n";
                        content = Array.Empty<byte>();
                    }
                    else if (path.StartsWith("/slow", StringComparison.Ordinal))
                    {
                        Thread.Sleep(4000);
                    }
                    else if (path.StartsWith("/echo", StringComparison.Ordinal))
                    {
                        IEnumerable<string> sent = headers
                            .Where(h => !h.StartsWith("Host:", StringComparison.OrdinalIgnoreCase) && !h.StartsWith("Connection:", StringComparison.OrdinalIgnoreCase) && !h.StartsWith("Content-Length:", StringComparison.OrdinalIgnoreCase)
                                && !h.StartsWith("Accept-Language:", StringComparison.OrdinalIgnoreCase)) // MSXML sends the languages of the user (eg. "en-DE")
                            .OrderBy(h => h, StringComparer.OrdinalIgnoreCase);
                        content = Encoding.UTF8.GetBytes(requestLine[0] + "|" + string.Join(";", sent) + "|" + new string(body));
                    }
                    else if (path.StartsWith("/auth", StringComparison.Ordinal))
                    {
                        string? authorization = headers.FirstOrDefault(h => h.StartsWith("Authorization: Basic", StringComparison.OrdinalIgnoreCase));
                        if (authorization == null)
                        {
                            status = "401 Unauthorized";
                            extra = "WWW-Authenticate: Basic realm=\"t\"\r\n";
                            content = Encoding.UTF8.GetBytes("no");
                        }
                        else
                        {
                            content = Encoding.UTF8.GetBytes(authorization);
                        }
                    }
                    else if (path.StartsWith("/binary", StringComparison.Ordinal))
                    {
                        type = "application/octet-stream";
                        content = new byte[] { 0, 1, 2, 255 };
                    }
                    byte[] head = Encoding.ASCII.GetBytes($"HTTP/1.1 {status}\r\nContent-Type: {type}\r\nX-Test: yes\r\n{extra}Content-Length: {content.Length}\r\nConnection: close\r\n\r\n");
                    stream.Write(head, 0, head.Length);
                    stream.Write(content, 0, content.Length);
                    stream.Flush();
                }
                catch (IOException)
                {
                    // the client went away (Abort, a timeout)
                }
            }
        }
    }
}
