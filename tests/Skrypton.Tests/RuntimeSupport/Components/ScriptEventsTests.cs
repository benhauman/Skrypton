#nullable enable
using System;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// ScriptEvents (WScript.CreateObject(ProgID, Prefix)): the events of a built-in object call the procedures Prefix + event name of the
    /// running script; ByRef arguments are written back; events without a procedure are not raised; an object without events is not connected
    /// (CliParityTests.AdodbEventsAsAdo compares the events of ADO with cscript)
    /// </summary>
    [TestClass]
    public sealed class ScriptEventsTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();
            public void Report(object value) => Values.Add(value);
        }

        /// <summary>
        /// The host object of the test: Connect(object, prefix) as WScript.CreateObject connects
        /// </summary>
        public sealed class EventHost
        {
            public bool Connect(object source, string prefix) => ScriptEvents.Connect(source, prefix);
        }

        [TestMethod]
        public void TheEventsCallTheProceduresOfTheScript()
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.AddObject("host", new EventHost(), false);
            scriptengine.ExecuteStatement(
                "Sub rs_WillMove(adReason, adStatus, pRecordset)\r\n" +
                "  collector.Report \"WillMove \" & adReason & \" \" & adStatus & \" \" & TypeName(pRecordset)\r\n" +
                "  adStatus = 5\r\n" +
                "End Sub\r\n" +
                "Sub rs_MoveComplete(adReason, pError, adStatus, pRecordset)\r\n" +
                "  collector.Report \"MoveComplete \" & adReason & \" \" & TypeName(pError) & \" \" & adStatus\r\n" +
                "End Sub\r\n" +
                "Sub rs_WillChangeField(cFields, Fields, adStatus, pRecordset)\r\n" +
                "  collector.Report \"WillChangeField \" & cFields & \" \" & TypeName(Fields) & \" \" & Fields(0).Name\r\n" +
                "End Sub\r\n" +
                "Dim rs : Set rs = CreateObject(\"ADODB.Recordset\")\r\n" +
                "collector.Report host.Connect(rs, \"rs_\")\r\n" +
                "collector.Report host.Connect(CreateObject(\"Scripting.Dictionary\"), \"d_\")\r\n" +
                "rs.Fields.Append \"ID\", 3\r\n" +
                "rs.Open\r\n" +
                "rs.AddNew\r\n" +
                "rs(\"ID\") = 1\r\n" +
                "rs.Update\r\n" +
                "rs.MoveFirst\r\n");
            CollectionAssert.AreEqual(
                new object[]
                {
                    true,
                    false,
                    "WillMove 10 3 Recordset",
                    "MoveComplete 10 Nothing 1",
                    "WillMove 10 1 Recordset",
                    "MoveComplete 10 Nothing 1",
                    "WillMove 10 1 Recordset",
                    "MoveComplete 10 Nothing 1",
                    "WillChangeField 1 Object() ID",
                    "WillMove 12 1 Recordset",
                    "MoveComplete 12 Nothing 1",
                },
                collector.Values);
        }

        /// <summary>
        /// The events of ADODB.Connection on the test database (which reports "PRINT text" as an informational message)
        /// </summary>
        [TestMethod]
        public void TheEventsOfAConnection()
        {
            var collector = new ValueCollector();
            var database = new Skrypton.Tests.Application.TestDatabaseConnectionFactoryHostService();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s => s.RegisterHostService<Skrypton.RuntimeSupport.Components.IHostDatabaseConnectionFactoryHostService>(() => database))),
                CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.AddObject("host", new EventHost(), false);
            scriptengine.ExecuteStatement(
                "Sub cn_WillConnect(ConnectionString, UserID, Password, Options, adStatus, pConnection) : collector.Report \"WillConnect \" & ConnectionString & \" \" & UserID & \" \" & adStatus : End Sub\r\n" +
                "Sub cn_ConnectComplete(pError, adStatus, pConnection) : collector.Report \"ConnectComplete \" & TypeName(pError) & \" \" & adStatus : End Sub\r\n" +
                "Sub cn_WillExecute(Source, CursorType, LockType, Options, adStatus, pCommand, pRecordset, pConnection) : collector.Report \"WillExecute \" & Source & \" \" & TypeName(pCommand) & \" \" & TypeName(pRecordset) : End Sub\r\n" +
                "Sub cn_ExecuteComplete(RecordsAffected, pError, adStatus, pCommand, pRecordset, pConnection) : collector.Report \"ExecuteComplete \" & TypeName(pCommand) & \" \" & TypeName(pRecordset) : End Sub\r\n" +
                "Sub cn_InfoMessage(pError, adStatus, pConnection) : collector.Report \"InfoMessage \" & pError.Description & \" \" & adStatus : End Sub\r\n" +
                "Sub cn_BeginTransComplete(TransactionLevel, pError, adStatus, pConnection) : collector.Report \"BeginTransComplete \" & TransactionLevel : End Sub\r\n" +
                "Sub cn_CommitTransComplete(pError, adStatus, pConnection) : collector.Report \"CommitTransComplete\" : End Sub\r\n" +
                "Sub cn_RollbackTransComplete(pError, adStatus, pConnection) : collector.Report \"RollbackTransComplete\" : End Sub\r\n" +
                "Sub cn_Disconnect(adStatus, pConnection) : collector.Report \"Disconnect \" & adStatus : End Sub\r\n" +
                "Dim cn : Set cn = CreateObject(\"ADODB.Connection\")\r\n" +
                "host.Connect cn, \"cn_\"\r\n" +
                "cn.Open \"Provider=Test\", \"me\"\r\n" +
                "cn.Execute \"PRINT 'hello'\"\r\n" +
                "Dim cmd : Set cmd = CreateObject(\"ADODB.Command\") : Set cmd.ActiveConnection = cn : cmd.CommandText = \"SELECT 1\" : cmd.Execute\r\n" +
                "cn.BeginTrans : cn.CommitTrans\r\n" +
                "cn.BeginTrans : cn.RollbackTrans\r\n" +
                "cn.Close\r\n");
            CollectionAssert.AreEqual(
                new object[]
                {
                    "WillConnect Provider=Test me 1",
                    "ConnectComplete Nothing 1",
                    "WillExecute PRINT 'hello' Nothing Nothing",
                    "InfoMessage hello 1",
                    "ExecuteComplete Nothing Recordset",
                    "WillExecute SELECT 1 Command Nothing",
                    "ExecuteComplete Command Recordset",
                    "BeginTransComplete 1",
                    "CommitTransComplete",
                    "BeginTransComplete 1",
                    "RollbackTransComplete",
                    "Disconnect 1",
                },
                collector.Values);
        }
    }
}
