#nullable enable
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.Application;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// ADODB.Recordset of a database that is not read-only: AddNew / Update / Delete are written to the base table with INSERT / UPDATE / DELETE
    /// (at once, or at UpdateBatch with adLockBatchOptimistic) - on the test database, which records the statements
    /// </summary>
    [TestClass]
    public sealed class ScriptonADODBWriteBackTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();
            public void Report(object value) => Values.Add(value);
        }

        private static DataTable Customers(string sql)
        {
            if (!sql.StartsWith("SELECT", StringComparison.OrdinalIgnoreCase))
                return new DataTable();
            var table = new DataTable("Customers");
            table.Columns.Add("ID", typeof(int));
            table.Columns.Add("Name", typeof(string));
            table.Rows.Add(1, "Alpha");
            table.Rows.Add(2, "Beta");
            return table;
        }

        private (List<object> Values, List<string> Statements) Run(string vbs)
        {
            var database = new TestDatabaseConnectionFactoryHostService(Customers);
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s => s.RegisterHostService<IHostDatabaseConnectionFactoryHostService>(() => database))),
                CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement(
                "Dim cn : Set cn = CreateObject(\"ADODB.Connection\")\r\n" +
                "cn.Open \"Provider=Test\"\r\n" +
                "Dim rs : Set rs = CreateObject(\"ADODB.Recordset\")\r\n" + vbs);
            List<string> statements = database.ExecutedCommands
                .Where(c => !c.CommandText.StartsWith("SELECT", StringComparison.OrdinalIgnoreCase))
                .Select(c => c.CommandText + " | " + string.Join(", ", c.ExecutedParameters.Select(p => Convert.ToString(p.Value, System.Globalization.CultureInfo.InvariantCulture))))
                .ToList();
            return (collector.Values, statements);
        }

        [TestMethod]
        public void UpdateWritesTheRowsAtOnce()
        {
            (List<object> values, List<string> statements) = Run(
                "rs.Open \"SELECT ID, Name FROM Customers\", cn, 1, 3\r\n" +
                "rs.AddNew : rs(\"ID\") = 3 : rs(\"Name\") = \"Gamma\" : rs.Update\r\n" +
                "rs.MoveFirst : rs(\"Name\") = \"Alpha2\" : rs.Update\r\n" +
                "rs.MoveNext : rs.Delete\r\n" +
                "collector.Report rs.RecordCount\r\n");
            CollectionAssert.AreEqual(new object[] { 2 }, values);
            CollectionAssert.AreEqual(
                new[]
                {
                    "INSERT INTO Customers (ID, Name) VALUES (?, ?) | 3, Gamma",
                    "UPDATE Customers SET Name = ? WHERE ID = ? AND Name = ? | Alpha2, 1, Alpha",
                    "DELETE FROM Customers WHERE ID = ? AND Name = ? | 2, Beta",
                },
                statements);
        }

        [TestMethod]
        public void BatchOptimisticWritesAtUpdateBatch()
        {
            (List<object> values, List<string> statements) = Run(
                "rs.Open \"SELECT ID, Name FROM Customers\", cn, 3, 4\r\n" +
                "rs.AddNew Array(\"ID\", \"Name\"), Array(3, \"Gamma\")\r\n" +
                "rs.MoveFirst : rs(\"Name\") = \"Alpha2\" : rs.Update\r\n" +
                "collector.Report rs.EditMode\r\n" +
                "rs.Filter = 1 : collector.Report rs.RecordCount : rs.Filter = 0\r\n" +
                "collector.Report \"before\"\r\n" +
                "rs.UpdateBatch\r\n" +
                "rs.Filter = 1 : collector.Report rs.RecordCount\r\n");
            CollectionAssert.AreEqual(new object[] { 1, 2, "before", 0 }, values);
            CollectionAssert.AreEqual(
                new[]
                {
                    "UPDATE Customers SET Name = ? WHERE ID = ? AND Name = ? | Alpha2, 1, Alpha",
                    "INSERT INTO Customers (ID, Name) VALUES (?, ?) | 3, Gamma",
                },
                statements);
        }

        [TestMethod]
        public void AReadOnlyRecordsetIsNotUpdated()
        {
            (List<object> values, List<string> statements) = Run(
                "rs.Open \"SELECT ID, Name FROM Customers\", cn\r\n" +
                "collector.Report rs.Supports(&H1000400)\r\n" +
                "On Error Resume Next\r\n" +
                "rs(\"Name\") = \"x\" : collector.Report Err.Number & \" \" & Err.Source : Err.Clear\r\n" +
                "rs.AddNew : collector.Report Err.Number : Err.Clear\r\n");
            CollectionAssert.AreEqual(new object[] { false, "3251 ADODB.Recordset", 3251 }, values);
            Assert.IsEmpty(statements);
        }
    }
}
