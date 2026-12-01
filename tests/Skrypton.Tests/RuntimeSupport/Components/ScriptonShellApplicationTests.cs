#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.Application;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// The built-in Shell.Application: ShellExecute on the host's IHostProcessControlHostService; NameSpace / Folder / FolderItems / FolderItem over
    /// the host's IHostFileSystemHostService (a folder of the temporary folder) - the same on every platform; without an IHostShellHostService the
    /// members of the shell of the system are errors and the virtual folders Nothing (CliParityTests.ShellApplicationAsWindows compares the shell
    /// of Windows with cscript)
    /// </summary>
    [TestClass]
    public sealed class ScriptonShellApplicationTests : TestBase
    {
        public sealed class ValueCollector
        {
            public ValueCollector(string folder)
            {
                Folder = folder;
            }

            public string Folder { get; }

            public List<object> Values { get; } = new List<object>();

            public void Report(object value) => Values.Add(value);
        }

        [TestMethod]
        public void FoldersAndFilesComeFromTheFileSystem()
        {
            string folder = Path.Combine(Path.GetTempPath(), "skrypton_shell_test_" + Guid.NewGuid().ToString("N").Substring(0, 12));
            Directory.CreateDirectory(Path.Combine(folder, "sub"));
            Directory.CreateDirectory(Path.Combine(folder, "Aaa"));
            File.WriteAllText(Path.Combine(folder, "a.txt"), "hello");
            File.WriteAllText(Path.Combine(folder, "C.log"), new string('x', 2000));
            try
            {
                var collector = new ValueCollector(folder);
                IScriptControl scriptengine = CreateScriptControlClass(
                    CreateRuntimeHost(CreateTestHostServices()),
                    CreateScriptControlConfiguration(false, [], []));
                scriptengine.AddObject("collector", collector, false);
                scriptengine.ExecuteStatement(
                    "Dim sh : Set sh = CreateObject(\"Shell.Application\")\r\n" +
                    "Sub R(label) : collector.Report label & \" \" & Err.Number : Err.Clear : End Sub\r\n" +
                    "Dim f : Set f = sh.NameSpace(collector.Folder)\r\n" +
                    "collector.Report TypeName(f) & \" \" & (f = f.Title) & \" \" & TypeName(f.Self) & \" \" & (f.Self.Path = collector.Folder) & \" \" & TypeName(f.ParentFolder) & \" \" & TypeName(f.Application)\r\n" +
                    "Dim items : Set items = f.Items\r\n" +
                    "collector.Report TypeName(items) & \" \" & items.Count & \" \" & TypeName(items.Count)\r\n" +
                    "Dim it : For Each it In items : collector.Report it.Name & \" \" & it.IsFolder & \" \" & it.Size & \" \" & it.Type & \" \" & TypeName(it.ModifyDate) & \" [\" & f.GetDetailsOf(it, 1) & \"]\" : Next\r\n" +
                    "collector.Report TypeName(items.Item(9)) & \" \" & TypeName(f.ParseName(\"nosuch\")) & \" \" & f.ParseName(\"A.TXT\") & \" \" & TypeName(f.ParseName(\"sub\").GetFolder)\r\n" +
                    "collector.Report f.GetDetailsOf(Nothing, 0) & \",\" & f.GetDetailsOf(Empty, 2) & \",\" & f.GetDetailsOf(Nothing, 9)\r\n" +
                    "On Error Resume Next\r\n" +
                    "Dim x : x = f.ParseName(\"a.txt\").GetFolder : R \"GetFolder\"\r\n" +
                    "x = TypeName(sh.NameSpace(collector.Folder & \"/no/such\")) : collector.Report x\r\n" +
                    "Set x = sh.NameSpace(f.ParseName(\"a.txt\").Path) : R \"NameSpace(file)\"\r\n" +
                    "collector.Report TypeName(sh.NameSpace(17))\r\n" +
                    "sh.MinimizeAll : collector.Report \"MinimizeAll \" & (Err.Number <> 0) : Err.Clear\r\n" +
                    "On Error GoTo 0\r\n" +
                    "f.NewFolder \"made\" : f.NewFolder \"made\"\r\n" +
                    "Dim d : Set d = f.ParseName(\"made\").GetFolder\r\n" +
                    "d.CopyHere f.ParseName(\"a.txt\"), 16\r\n" +
                    "d.MoveHere f.ParseName(\"C.log\").Path, 16\r\n" +
                    "d.CopyHere f.ParseName(\"sub\"), 16\r\n" +
                    "collector.Report d.Items.Count & \" \" & f.Items.Count\r\n" +
                    "d.ParseName(\"a.txt\").Name = \"b.txt\"\r\n" +
                    "d.ParseName(\"b.txt\").ModifyDate = #1/2/2020 3:04:05 AM#\r\n" +
                    "collector.Report d.ParseName(\"b.txt\").ModifyDate\r\n");
                CollectionAssert.AreEqual(
                    new object[]
                    {
                        "Folder3 True FolderItem2 True Folder3 IShellDispatch6",
                        "FolderItems3 4 Long",
                        "a.txt False 5 TXT File Date [5 bytes]",
                        "Aaa True 0 File folder Date []",
                        "C.log False 2000 LOG File Date [1.95 KB]",
                        "sub True 0 File folder Date []",
                        "Nothing Nothing a.txt Folder3",
                        "Name,Item type,",
                        "GetFolder -2147467259",
                        "Nothing",
                        "NameSpace(file) -2147467259",
                        "Nothing",
                        "MinimizeAll True",
                        "3 4",
                        new DateTime(2020, 1, 2, 3, 4, 5),
                    },
                    collector.Values.ToArray());
            }
            finally
            {
                Directory.Delete(folder, recursive: true);
            }
        }

        private void Execute(string vbs, TestHostProcessControlHostService? processControl)
        {
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    if (processControl != null)
                        s.RegisterHostService<IHostProcessControlHostService>(() => processControl);
                })),
                CreateScriptControlConfiguration(false, [], [])
            );
            scriptengine.ExecuteStatement("Dim sh : Set sh = CreateObject(\"Shell.Application\")\r\n" + vbs);
        }

        [TestMethod]
        public void ShellExecuteGoesThroughTheHostService()
        {
            var processControl = new TestHostProcessControlHostService();
            Execute(
                "sh.ShellExecute \"https://example.invalid\"\r\n" +
                "sh.ShellExecute \"report.pdf\", \"\", \"\", \"print\", 0\r\n",
                processControl);
            CollectionAssert.AreEqual(
                new[] { "shell:https://example.invalid|||1", "shell:report.pdf||print|0" },
                processControl.Started.ToArray());
        }

        [TestMethod]
        public void WithoutAHostServiceShellExecuteRaisesAnError()
        {
            var exception = Assert.Throws<Exception>(() => Execute("sh.ShellExecute \"https://example.invalid\"\r\n", processControl: null));
            StringAssert.Contains(exception.ToString(), nameof(IHostProcessControlHostService));
        }
    }
}
