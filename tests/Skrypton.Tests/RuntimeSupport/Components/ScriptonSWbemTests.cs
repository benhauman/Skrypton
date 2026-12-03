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
    /// The built-in WMI (GetObject("winmgmts:"), WbemScripting.SWbemLocator) on the host's IHostProcessControlHostService
    /// </summary>
    [TestClass]
    public sealed class ScriptonSWbemTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();
            public void Report(object value) => Values.Add(value);
        }

        private List<object> Execute(string vbs, bool registerProcessControl = true)
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    if (registerProcessControl)
                        s.RegisterHostService<IHostProcessControlHostService>(() => new TestHostProcessControlHostService()); // processes 666 "xxx" and 4444 "IExplore.exe"
                })),
                CreateScriptControlConfiguration(false, [], [])
            );
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement(vbs);
            return collector.Values;
        }

        /// <summary>
        /// AssociatorsOf / ReferencesTo with a filter are the queries ASSOCIATORS OF / REFERENCES OF {path} WHERE ... (issue #395) - the emulation has
        /// no associations; the path of an association instance has object paths with a colon in its keys: its class is the one before the keys
        /// </summary>
        [TestMethod]
        public void AssociationFiltersAndThePathOfAnAssociation()
        {
            List<object> values = Execute((@"
Dim s, q, p
Set s = GetObject(""winmgmts:"")
collector.Report s.AssociatorsOf(""Win32_Process.Handle=666"", ""Win32_SystemProcesses"", , , , True).Count
collector.Report s.ReferencesTo(""Win32_Process.Handle=666"", ""Win32_SystemProcesses"").Count
collector.Report s.Get(""Win32_Process.Handle=666"").Associators_(, ""Win32_ComputerSystem"").Count
q = Chr(34)
Set p = CreateObject(""WbemScripting.SWbemObjectPath"")
p.Path = ""\\HOST\root\cimv2:Win32_SystemProcesses.GroupComponent="" & q & ""\\\\HOST\\root\\cimv2:Win32_ComputerSystem.Name=\"" & q & ""HOST\"" & q & q & "",PartComponent="" & q & ""\\\\HOST\\root\\cimv2:Win32_Process.Handle=\"" & q & ""4\"" & q & q
collector.Report p.Class
p.Path = ""Win32_SystemProcesses.GroupComponent="" & q & ""\\\\HOST\\root\\cimv2:Win32_ComputerSystem.Name=\"" & q & ""HOST\"" & q & q
collector.Report p.Class
p.Path = ""\\HOST\root\cimv2:Win32_Process.Handle=4""
collector.Report p.Class & "" "" & p.Namespace
").Replace("\r\n", "\n").Replace("\n", "\r\n"));
            CollectionAssert.AreEqual(new object[] { 0, 0, 0, "Win32_SystemProcesses", "Win32_SystemProcesses", @"Win32_Process root\cimv2" }, values);
        }

        [TestMethod]
        public void InstancesOfWin32Process()
        {
            var values = Execute(
                "Dim p, s\r\n" +
                "For Each p In GetObject(\"winmgmts:\").InstancesOf(\"Win32_Process\")\r\n" +
                "  s = s & p.ProcessId & \":\" & p.Name & \";\"\r\n" +
                "Next\r\n" +
                "collector.Report s\r\n" +
                "collector.Report TypeName(GetObject(\"winmgmts:\"))\r\n");
            CollectionAssert.AreEqual(new object[] { "666:xxx;4444:IExplore.exe;", "SWbemServicesEx" }, values.ToArray());
        }

        [TestMethod]
        public void ExecQueryWithWhereThroughTheLocator()
        {
            var values = Execute(
                "Dim locator : Set locator = CreateObject(\"WbemScripting.SWbemLocator\")\r\n" +
                "Dim wmi : Set wmi = locator.ConnectServer(\".\", \"root\\cimv2\")\r\n" +
                "Dim found : Set found = wmi.ExecQuery(\"SELECT * FROM Win32_Process WHERE Name = 'iexplore.exe'\")\r\n" +
                "collector.Report found.Count\r\n" +
                "collector.Report found.Item(\"Win32_Process.Handle=\"\"4444\"\"\").Name\r\n");
            CollectionAssert.AreEqual(new object[] { 1, "IExplore.exe" }, values.ToArray());
        }

        [TestMethod]
        public void UnsupportedClassAndMissingHostServiceRaiseErrors()
        {
            // a class that the emulation does not have is the error of WMI (0x80041010 Invalid class) when the set is used
            var unsupported = Assert.Throws<Exception>(() => Execute("Dim x : x = GetObject(\"winmgmts:\").InstancesOf(\"Win32_Service\").Count\r\n"));
            StringAssert.Contains(unsupported.ToString(), "Invalid class");

            var noService = Assert.Throws<Exception>(() => Execute("Dim x : x = GetObject(\"winmgmts:\").InstancesOf(\"Win32_Process\").Count\r\n", registerProcessControl: false));
            StringAssert.Contains(noService.ToString(), nameof(IHostProcessControlHostService));

            // the emulation filters by any property now (WHERE Bias = <the bias of the local time zone>)
            var filtered = Execute("collector.Report GetObject(\"winmgmts:\").ExecQuery(\"SELECT * FROM Win32_TimeZone WHERE Bias = " + (int)TimeZoneInfo.Local.BaseUtcOffset.TotalMinutes + "\").Count\r\n", registerProcessControl: false);
            CollectionAssert.AreEqual(new object[] { 1 }, filtered.ToArray());
        }

        /// <summary>
        /// Win32_TimeZone is the local time zone (issue #101) - no host service needed; Bias is the offset from UTC in minutes (60 for UTC+01:00,
        /// as with Windows WMI - CliParityTests.WmiTimeZoneIsTheOneOfWindows compares it with cscript)
        /// </summary>
        [TestMethod]
        public void Win32TimeZoneIsTheLocalTimeZone()
        {
            var values = Execute(
                "Dim svc : Set svc = GetObject(\"winmgmts:{impersonationLevel=impersonate}!\\\\.\\root\\cimv2\")\r\n" +
                "Dim col : Set col = svc.ExecQuery(\"Select * from Win32_TimeZone\")\r\n" +
                "collector.Report col.Count\r\n" +
                "Dim tz, n\r\n" +
                "For Each tz In col\r\n" +
                "    n = n + 1\r\n" +
                "    collector.Report tz.Bias\r\n" +
                "    collector.Report VarType(tz.Bias) & \"|\" & VarType(tz.DaylightDayOfWeek) & \"|\" & VarType(tz.SettingID) & \"|\" & TypeName(tz)\r\n" +
                "    collector.Report tz.Caption & \"|\" & tz.StandardName & \"|\" & tz.DaylightName\r\n" +
                "    Exit For\r\n" +
                "Next\r\n" +
                "collector.Report n\r\n" +
                "collector.Report svc.InstancesOf(\"Win32_TimeZone\").Count\r\n",
                registerProcessControl: false);
            TimeZoneInfo local = TimeZoneInfo.Local;
            CollectionAssert.AreEqual(
                new object[] { 1, (int)local.BaseUtcOffset.TotalMinutes, "3|17|1|SWbemObjectEx", local.DisplayName + "|" + local.StandardName + "|" + local.DaylightName, (short)1, 1 },
                values.ToArray());
        }

        [TestMethod]
        public void TheEmulationAnswersWithTheObjectModelOfWmi()
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s => s.RegisterHostService<IHostProcessControlHostService>(() => new TestHostProcessControlHostService()))),
                CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement(
                "Sub R(label) : collector.Report label & \" \" & Hex(Err.Number) & \" \" & Err.Description & \"|\" & Err.Source : Err.Clear : End Sub\r\n" +
                "Dim s : Set s = GetObject(\"winmgmts:\\\\.\\root\\cimv2\")\r\n" +
                "Dim c : Set c = s.Get(\"Win32_Process\")\r\n" +
                "collector.Report TypeName(c) & \" \" & c.Path_.IsClass & \" \" & c.Path_.Class & \" \" & Join(c.Derivation_, \",\") & \" \" & TypeName(c.Properties_(\"Name\").Value) & \" \" & c.Properties_(\"ProcessId\").CIMType\r\n" +
                "Dim ps : Set ps = s.ExecQuery(\"SELECT Name FROM Win32_Process WHERE ProcessId = 4444\")\r\n" +
                "collector.Report ps.Count & \" \" & ps.ItemIndex(0).Name & \" \" & ps.ItemIndex(0).Properties_.Count & \" \" & ps.ItemIndex(0).Path_.RelPath\r\n" +
                "Dim p : Set p = s.Get(\"Win32_Process.Handle=\"\"666\"\"\")\r\n" +
                "collector.Report p.Name & \" \" & p.ProcessId & \" \" & p.Path_.Keys(\"Handle\").Value & \" \" & p.CompareTo_(p.Clone_) & \" \" & (InStr(p.GetObjectText_, \"instance of Win32_Process\") > 0)\r\n" +
                "Dim o : For Each o In s.InstancesOf(\"Win32_Process\") : collector.Report o.Name : Next\r\n" +
                "On Error Resume Next\r\n" +
                "Dim x : x = s.ExecQuery(\"SELECT * FROM NoSuchClass\").Count : R \"invalid class\"\r\n" +
                "x = s.ExecQuery(\"garbage\").Count : R \"invalid query\"\r\n" +
                "Set x = s.Get(\"Win32_Process.Handle=\"\"1\"\"\") : R \"not found\"\r\n" +
                "x = p.NoSuchProperty : R \"no property\"\r\n" +
                "p.Terminate : R \"method\"\r\n" +
                "Set x = CreateObject(\"WbemScripting.SWbemLocator\").ConnectServer(\".\", \"root\\nosuch\") : R \"namespace\"\r\n" +
                "Dim d : Set d = CreateObject(\"WbemScripting.SWbemDateTime\")\r\n" +
                "d.Value = \"20211231235959.123456-300\" : collector.Report d.Year & \" \" & d.Microseconds & \" \" & d.UTC & \" \" & Year(d.GetVarDate(False)) & \" \" & Hour(d.GetVarDate(False)) & \" \" & d.Value\r\n" +
                "d.Value = \"x\" : R \"datetime\"\r\n");
            CollectionAssert.AreEqual(
                new object[]
                {
                    "SWbemObjectEx True Win32_Process CIM_Process,CIM_LogicalElement,CIM_ManagedSystemElement Null 19",
                    "1 IExplore.exe 2 Win32_Process.Handle=\"4444\"",
                    "xxx 666 666 True True",
                    "xxx",
                    "IExplore.exe",
                    "invalid class 80041010 Invalid class |SWbemObjectSet",
                    "invalid query 80041017 Invalid query |SWbemObjectSet",
                    "not found 80041002 Not found |SWbemServicesEx",
                    "no property 1B6 Object doesn't support this property or method|Microsoft VBScript runtime error",
                    "method 1B6 Object doesn't support this property or method|Microsoft VBScript runtime error",
                    "namespace 8004100E Invalid namespace |SWbemLocator",
                    "2021 123456 -300 2022 4 20211231235959.123456-300",
                    "datetime 80041021 Invalid syntax |SWbemDateTime",
                },
                collector.Values.ToArray());
        }
    }
}
