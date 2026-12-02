#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// GetObject("LDAP://...") (ADSI) on the host's IHostDirectoryHostService - see CliParityTests.LdapRootDseAsWindows for the comparison with
    /// the ADSI of Windows
    /// </summary>
    [TestClass]
    public sealed class ScriptonADsObjectTests : TestBase
    {
        public sealed class Collector
        {
            public List<string> Lines { get; } = new List<string>();
            public void Report(object? value) => Lines.Add(Convert.ToString(value, CultureInfo.InvariantCulture) ?? "");
        }

        /// <summary>
        /// A directory with RootDSE: the attributes, the paths bound, the changes written
        /// </summary>
        private sealed class TestDirectory : IHostDirectoryHostService
        {
            public Dictionary<string, object?[]> Attributes { get; } = new Dictionary<string, object?[]>(StringComparer.OrdinalIgnoreCase)
            {
                { "defaultNamingContext", new object?[] { "DC=example,DC=com" } },
                { "dnsHostName", new object?[] { "dc1.example.com" } },
                { "namingContexts", new object?[] { "DC=example,DC=com", "CN=Configuration,DC=example,DC=com" } },
            };

            public List<string> Calls { get; } = new List<string>();

            public HostDirectoryObject Bind(string adsPath)
            {
                Calls.Add("Bind " + adsPath);
                if (adsPath.Contains("NoSuch", StringComparison.Ordinal))
                    throw new HostDirectoryException(unchecked((int)0x80072030), "", "");
                return new HostDirectoryObject("RootDSE", "", adsPath, "LDAP:", "{228D9A83-C302-11CF-9AA4-00AA004A5691}", null, null);
            }

            public HostDirectoryObject OpenDSObject(HostDirectoryObject namespaceObject, string adsPath, string? userName, string? password, int flags)
            {
                Calls.Add("OpenDSObject " + adsPath + " " + userName + " " + flags);
                if (password != "secret")
                    throw new HostDirectoryException(unchecked((int)0x8007052E), "The user name or password is incorrect.\r\n", "Active Directory");
                return new HostDirectoryObject("DC=example", "domainDNS", adsPath, "LDAP://DC=com", "{0}", "LDAP://schema/domainDNS", null);
            }

            public IReadOnlyList<object?>? GetValues(HostDirectoryObject directoryObject, string name)
            {
                Calls.Add("GetValues " + name);
                return Attributes.TryGetValue(name, out object?[]? values) ? values : null;
            }

            public void SetInfo(HostDirectoryObject directoryObject, IReadOnlyList<HostDirectoryChange> changes) =>
                Calls.Add("SetInfo " + string.Join(";", changes.Select(c => c.Operation + " " + c.Name + "=" + string.Join(",", c.Values))));

            public void Refresh(HostDirectoryObject directoryObject) => Calls.Add("Refresh");
        }

        private Collector Run(string vbs, TestDirectory? directory)
        {
            var collector = new Collector();
            IScriptControl sc = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    if (directory != null)
                        s.RegisterHostService<IHostDirectoryHostService>(() => directory);
                })),
                CreateScriptControlConfiguration(false, [], []));
            sc.AddObject("collector", collector, false);
            sc.ExecuteStatement(vbs);
            return collector;
        }

        [TestMethod]
        public void RootDseOfTheDirectoryOfTheHost()
        {
            var directory = new TestDirectory();
            Collector collector = Run(
                "Sub R(l) : collector.Report l & \" \" & Hex(Err.Number) & \" [\" & Replace(Err.Description, vbCrLf, \"\") & \"] \" & Err.Source : Err.Clear : End Sub\r\n" +
                "On Error Resume Next\r\n" +
                "Dim rd : Set rd = GetObject(\"LDAP://RootDSE\")\r\n" +
                "collector.Report TypeName(rd) & \"|\" & rd.Name & \"|\" & rd.Class & \"|\" & rd.ADsPath & \"|\" & rd.Parent & \"|\" & rd.GUID\r\n" +
                "Dim s : s = rd.Schema : R \"Schema\"\r\n" +
                "collector.Report rd.Get(\"defaultNamingContext\") & \"|\" & rd.dnsHostName & \"|\" & TypeName(rd.Get(\"namingContexts\")) & \" \" & UBound(rd.Get(\"namingContexts\"))\r\n" +
                "Dim v : v = rd.GetEx(\"dnsHostName\") : collector.Report TypeName(v) & \" \" & UBound(v) & \" \" & v(0)\r\n" +
                "v = rd.Get(\"noSuch\") : R \"Get missing\"\r\n" +
                "v = rd.noSuch : R \"by name missing\"\r\n" +
                "rd.Put \"description\", \"x\" : collector.Report rd.Get(\"description\")\r\n" +
                "rd.PutEx 3, \"namingContexts\", Array(\"DC=other\") : collector.Report UBound(rd.GetEx(\"namingContexts\"))\r\n" +
                "rd.PutEx 4, \"namingContexts\", Array(\"DC=other\") : collector.Report UBound(rd.GetEx(\"namingContexts\"))\r\n" +
                "rd.PutEx 1, \"dnsHostName\", 0 : v = rd.Get(\"dnsHostName\") : R \"after clear\"\r\n" +
                "rd.SetInfo : R \"SetInfo\"\r\n" +
                "rd.GetInfo : collector.Report rd.Get(\"dnsHostName\")\r\n" +
                "Set v = GetObject(\"LDAP://CN=NoSuch,DC=example,DC=com\") : R \"no such object\"\r\n",
                directory);
            CollectionAssert.AreEqual(
                new[]
                {
                    "Object|RootDSE||LDAP://RootDSE|LDAP:|{228D9A83-C302-11CF-9AA4-00AA004A5691}",
                    "Schema 80005006 [The specified directory property is not supported] Active Directory",
                    "DC=example,DC=com|dc1.example.com|Variant() 1",
                    "Variant() 0 dc1.example.com",
                    "Get missing 8000500D [The directory property cannot be found in the cache.] Active Directory",
                    "by name missing 1B6 [Object doesn't support this property or method] Microsoft VBScript runtime error",
                    "x",
                    "2",
                    "1",
                    "after clear 8000500D [The directory property cannot be found in the cache.] Active Directory",
                    "SetInfo 0 [] ",
                    "dc1.example.com",
                    "no such object 80072030 [] ",
                },
                collector.Lines);
            CollectionAssert.Contains(directory.Calls, "SetInfo 2 description=x;3 namingContexts=DC=other;4 namingContexts=DC=other;1 dnsHostName=");
            CollectionAssert.Contains(directory.Calls, "Refresh");
        }

        /// <summary>
        /// A user validated with OpenDSObject of GetObject("LDAP:"), as scripts do: Err.Number is the HRESULT of the directory (0x8007052E,
        /// -2147023570, for a wrong user name or password)
        /// </summary>
        [TestMethod]
        public void OpenDSObjectValidatesAUser()
        {
            var directory = new TestDirectory();
            Collector collector = Run(
                "Function ValidateADUser(strUser, strPassword, ByRef strLog)\r\n" +
                "    On Error Resume Next\r\n" +
                "    ValidateADUser = 99\r\n" +
                "    Dim objRootDSE : Set objRootDSE = GetObject(\"LDAP://RootDSE\")\r\n" +
                "    Dim strBaseDN : strBaseDN = objRootDSE.Get(\"defaultNamingContext\")\r\n" +
                "    Dim objConn : Set objConn = GetObject(\"LDAP:\")\r\n" +
                "    Dim objUser : Set objUser = objConn.OpenDSObject(\"LDAP://\" & strBaseDN, strUser, strPassword, 1)\r\n" +
                "    If Err.Number = 0 Then\r\n" +
                "        ValidateADUser = 0 : strLog = \"bound \" & objUser.Class\r\n" +
                "    ElseIf Err.Number = -2147023570 Then\r\n" +
                "        ValidateADUser = 20 : strLog = Replace(Err.Description, vbCrLf, \"\") & \"|\" & Err.Source\r\n" +
                "    Else\r\n" +
                "        ValidateADUser = 40 : strLog = Err.Number & \": \" & Err.Description\r\n" +
                "    End If\r\n" +
                "End Function\r\n" +
                "Dim log, result\r\n" +
                "result = ValidateADUser(\"EXAMPLE\\john\", \"secret\", log) : collector.Report result & \" \" & log\r\n" +
                "result = ValidateADUser(\"EXAMPLE\\john\", \"wrong\", log) : collector.Report result & \" \" & log\r\n",
                directory);
            CollectionAssert.AreEqual(
                new[] { "0 bound domainDNS", "20 The user name or password is incorrect.|Active Directory" },
                collector.Lines);
            CollectionAssert.Contains(directory.Calls, "OpenDSObject LDAP://DC=example,DC=com EXAMPLE\\john 1");
        }

        [TestMethod]
        public void WithoutADirectoryTheServerIsNotOperational()
        {
            Collector collector = Run(
                "On Error Resume Next\r\n" +
                "Dim rd : Set rd = GetObject(\"LDAP://RootDSE\")\r\n" +
                "collector.Report Hex(Err.Number)\r\n",
                directory: null);
            CollectionAssert.AreEqual(new[] { "8007203A" }, collector.Lines);
        }
    }
}
