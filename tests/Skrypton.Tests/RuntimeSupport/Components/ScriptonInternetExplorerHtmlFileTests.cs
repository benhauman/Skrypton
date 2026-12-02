#nullable enable
using System;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.Application;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// The built-in InternetExplorer.Application (pages are opened through IHostProcessControlHostService once the browser is visible) and htmlfile
    /// (parentWindow.clipboardData goes through IHostClipboardHostService); see ComParityTests for the comparison with Windows
    /// </summary>
    [TestClass]
    public sealed class ScriptonInternetExplorerHtmlFileTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object?> Values { get; } = new List<object?>();
            public void Report(object? value) => Values.Add(value);
        }

        private List<object?> Execute(string vbs, TestHostProcessControlHostService? processControl = null, TestClipboardHostService? clipboard = null)
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    if (processControl != null)
                        s.RegisterHostService<IHostProcessControlHostService>(() => processControl);
                    if (clipboard != null)
                        s.RegisterHostService<IHostClipboardHostService>(() => clipboard);
                    s.RegisterHostService<Skrypton.RuntimeSupport.Implementations.IHostMessageBoxHostService>(() => new TestMessageBoxHostService());
                    s.RegisterHostService<Skrypton.RuntimeSupport.Implementations.IHostInputBoxHostService>(() => new TestInputBoxHostService());
                })),
                CreateScriptControlConfiguration(false, [], [])
            );
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement(vbs);
            return collector.Values;
        }

        [TestMethod]
        public void AVisibleBrowserOpensThePageWithTheDefaultBrowser()
        {
            var processControl = new TestHostProcessControlHostService();
            Execute(
                "Dim ie : Set ie = CreateObject(\"InternetExplorer.Application\")\r\n" +
                "ie.Visible = True\r\n" +
                "ie.Navigate \"https://example.invalid/a\"\r\n",
                processControl);
            CollectionAssert.AreEqual(new[] { "shell:https://example.invalid/a||open|1" }, processControl.Started.ToArray());
        }

        [TestMethod]
        public void HistoryHomeCommandsAndTheFolderOfTheBrowser()
        {
            var processControl = new TestHostProcessControlHostService();
            var values = Execute(
                "Dim ie : Set ie = CreateObject(\"InternetExplorer.Application\")\r\n" +
                "collector.Report ie.QueryStatusWB(6)\r\n" +
                "ie.Navigate \"https://example.invalid/a\"\r\n" +
                "ie.Navigate \"https://example.invalid/b\"\r\n" +
                "ie.GoBack : collector.Report ie.LocationURL\r\n" +
                "ie.GoForward : collector.Report ie.LocationURL\r\n" +
                "ie.GoBack : ie.Navigate \"https://example.invalid/c\"\r\n" +
                "On Error Resume Next : ie.GoForward : collector.Report Hex(Err.Number) : On Error GoTo 0\r\n" +
                "ie.GoBack : collector.Report ie.LocationURL\r\n" +
                "ie.GoHome : collector.Report ie.LocationURL\r\n" +
                "collector.Report ie.QueryStatusWB(6)\r\n" +
                "ie.ExecWB 22, 0 : ie.Refresh2 3 : ie.ShowBrowserBar \"x\", True\r\n" +
                "collector.Report ie.Type & \"|\" & TypeName(ie.Document) & \"|\" & (ie.Document Is ie.Document)\r\n" +
                "collector.Report ie.Path & \"|\" & ie.FullName\r\n" +
                "ie.Visible = True\r\n",
                processControl);
            string programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
            string path = (programFiles.Length == 0) ? "" : programFiles.TrimEnd('\\') + "\\Internet Explorer\\";
            CollectionAssert.AreEqual(
                new object?[]
                {
                    0, "https://example.invalid/a", "https://example.invalid/b", "80004005", "https://example.invalid/a", "about:blank", 3,
                    "HTML Document|HTMLDocument|True", path + "|" + path + "IEXPLORE.EXE",
                },
                values.ToArray());
            CollectionAssert.AreEqual(new[] { "shell:about:blank||open|1" }, processControl.Started.ToArray(), "the current page is opened");
        }

        [TestMethod]
        public void AnInvisibleBrowserOpensThePageWhenItBecomesVisible()
        {
            const string navigate =
                "Dim ie : Set ie = CreateObject(\"InternetExplorer.Application\")\r\n" +
                "ie.Navigate \"https://example.invalid/b\"\r\n" +
                "collector.Report ie.LocationURL\r\n" +
                "collector.Report ie.ReadyState\r\n";

            var invisible = new TestHostProcessControlHostService();
            var values = Execute(navigate, invisible);
            Assert.AreEqual("https://example.invalid/b", values[0]);
            Assert.AreEqual(4, Convert.ToInt32(values[1]));
            Assert.IsEmpty(invisible.Started, "an invisible browser opens nothing");

            var visible = new TestHostProcessControlHostService();
            Execute(navigate + "ie.Visible = True\r\nie.Visible = True\r\n", visible);
            CollectionAssert.AreEqual(new[] { "shell:https://example.invalid/b||open|1" }, visible.Started.ToArray(), "opened once");
        }

        [TestMethod]
        public void NavigatingAVisibleBrowserWithoutAHostServiceRaisesAnError()
        {
            var exception = Assert.Throws<Exception>(() => Execute(
                "Dim ie : Set ie = CreateObject(\"InternetExplorer.Application\")\r\n" +
                "ie.Visible = True\r\n" +
                "ie.Navigate \"https://example.invalid\"\r\n"));
            StringAssert.Contains(exception.ToString(), nameof(IHostProcessControlHostService));
        }

        [TestMethod]
        public void ABrowserThatWasQuitCannotBeUsed()
        {
            Assert.Throws<Exception>(() => Execute(
                "Dim ie : Set ie = CreateObject(\"InternetExplorer.Application\")\r\n" +
                "ie.Quit\r\n" +
                "ie.Navigate \"about:blank\"\r\n"));
        }

        [TestMethod]
        public void ClipboardDataGoesThroughTheHostService()
        {
            var clipboard = new TestClipboardHostService();
            var values = Execute(
                "Dim h : Set h = CreateObject(\"htmlfile\")\r\n" +
                "Dim cd : Set cd = h.parentWindow.clipboardData\r\n" +
                "collector.Report cd.setData(\"text\", \"hello\")\r\n" +
                "collector.Report cd.getData(\"Text\")\r\n" +
                "cd.clearData \"Text\"\r\n" +
                "collector.Report cd.getData(\"Text\")\r\n",
                clipboard: clipboard);
            CollectionAssert.AreEqual(new object?[] { true, "hello", "" }, values.ToArray());
        }

        [TestMethod]
        public void TheDialogsOfTheWindowGoThroughTheHostAndLastModifiedIsTheCreation()
        {
            var values = Execute(
                "Dim h : Set h = CreateObject(\"htmlfile\")\r\n" +
                "Dim w : Set w = h.parentWindow\r\n" +
                "w.alert \"message\"\r\n" +
                "collector.Report w.confirm(\"sure?\")\r\n" +
                "collector.Report w.prompt(\"name?\", \"default\")\r\n" +
                "collector.Report TypeName(w.open(\"about:blank\")) & \"|\" & TypeName(w.showModalDialog(\"about:blank\"))\r\n" +
                "w.close : collector.Report w.closed\r\n" +
                "collector.Report h.lastModified\r\n");
            Assert.AreEqual(true, values[0], "OK of the test host");
            Assert.AreEqual("default", values[1], "the test host returns the default text");
            Assert.AreEqual("Nothing|Empty", values[2]);
            Assert.AreEqual(true, values[3]);
            DateTime lastModified = DateTime.ParseExact((string)values[4]!, "MM/dd/yyyy HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture);
            Assert.IsTrue(Math.Abs((DateTime.Now - lastModified).TotalMinutes) < 5);
        }

        [TestMethod]
        public void ClipboardDataWithoutAHostServiceRaisesAnError()
        {
            var exception = Assert.Throws<Exception>(() => Execute("Dim h : Set h = CreateObject(\"htmlfile\")\r\nh.parentWindow.clipboardData.setData \"Text\", \"x\"\r\n"));
            StringAssert.Contains(exception.ToString(), nameof(IHostClipboardHostService));
        }
    }
}
