#nullable enable
using System;
using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.Application;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// Issue #464 D14: ScriptWeight - the weight of a script is its tokens without comments and ends of statements, / 100,000: the same for the host
    /// and Skrypton, additive over the parts of a program
    /// </summary>
    [TestClass]
    public sealed class Issue464ScriptWeightTests
    {
        [TestMethod]
        [DataRow("Dim a ' a comment\r\na = 1 + 2\r\n' only a comment\r\n\r\nIf a = 3 Then a = -4", 15, 3, 5)] // Dim a | a = 1 + 2 | If a = 3 Then a = -4
        [DataRow("Sub OnSave(ByVal x)\r\n    obj.Value(\"a\") = x : obj.Save\r\nEnd Sub", 19, 4, 3)] // ":" ends a statement
        [DataRow("' only comments\r\n' and empty lines\r\n\r\n", 0, 0, 4)]
        [DataRow("", 0, 0, 0)]
        public void TokensAndStatementsWithoutCommentsAndEnds(string code, int tokens, int statements, int lines)
        {
            ScriptWeight weight = ScriptWeight.Measure(code);
            Assert.AreEqual(tokens, weight.Tokens);
            Assert.AreEqual(statements, weight.Statements);
            Assert.AreEqual(lines, weight.Lines);
            Assert.AreEqual(code.Length, weight.Characters);
            Assert.AreEqual(tokens / 100000m, weight.Weight);
        }

        [TestMethod]
        public void CommentsAndLayoutDoNotWeigh() =>
            Assert.AreEqual(
                ScriptWeight.Measure("If a = 1 Then\r\nb = 2\r\nEnd If").Weight,
                ScriptWeight.Measure("' check a\r\n\r\n   If a = 1 Then   ' one\r\n        b = 2\r\n   End If\r\n").Weight);

        [TestMethod]
        public void TheWeightOfAProgramIsTheSumOfItsParts()
        {
            string global = "Option Explicit\r\nDim total\r\ntotal = 0";
            string handler = "Sub OnSave()\r\n    total = total + 1\r\nEnd Sub";
            Assert.AreEqual(ScriptWeight.Measure(global + "\r\n" + handler).Weight, ScriptWeight.Measure(global).Weight + ScriptWeight.Measure(handler).Weight);
        }

        /// <summary>
        /// A script that can not be broken into tokens as a whole is measured line by line, without the lines that can not be
        /// </summary>
        [TestMethod]
        public void ALineThatCanNotBeBrokenIntoTokensDoesNotWeigh()
        {
            ScriptWeight weight = ScriptWeight.Measure("x = #12/45/2020#\r\ny = 1");
            Assert.AreEqual(3, weight.Tokens); // y = 1
            Assert.AreEqual(2, weight.Lines);
        }

        /// <summary>
        /// The program of the measurements on the issue: W 0.258 (25,839 tokens), as the host counted it
        /// </summary>
        [TestMethod]
        public void TheProgramOfTheMeasurementsOnTheIssue()
        {
            string script = TextResourceHelper.LoadResourceText<CncIn>("Skrypton.Tests.VbsResources.db_TrumpfData_script_609_117971_5.vbs");
            ScriptWeight weight = ScriptWeight.Measure(script, CultureInfo.InvariantCulture);
            Assert.AreEqual(25839, weight.Tokens);
            Assert.AreEqual("0.258", weight.Weight.ToString("0.000", CultureInfo.InvariantCulture));
        }
    }
}
