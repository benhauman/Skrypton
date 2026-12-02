#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// WinHttp.WinHttpRequest.5.1: the script runs with cscript and with the command line tool against the same loopback HTTP server - the
        /// outputs must be the same (responses, headers, redirects, credentials, options, timeouts, WinHTTP errors, asynchronous requests)
        /// </summary>
        [TestMethod]
        public void WinHttpRequestAsWindows()
        {
            using var server = new TestHttpServer();
            AssertSameOutputAsCscriptForThisRun("WinHttpRequest.vbs", server.BaseUrl);
        }
    }
}
