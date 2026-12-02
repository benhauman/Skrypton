#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Msxml2.ServerXMLHTTP.6.0: the script runs with cscript and with the command line tool against the same loopback HTTP server - the
        /// outputs must be the same (responses, headers, readyState, onreadystatechange, options, proxy, timeouts, the errors of MSXML and WinHTTP, asynchronous requests)
        /// </summary>
        [TestMethod]
        public void ServerXMLHTTPAsWindows()
        {
            using var server = new TestHttpServer();
            AssertSameOutputAsCscriptForThisRun("ServerXMLHTTP.vbs", server.BaseUrl);
        }
    }
}
