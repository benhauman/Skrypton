#nullable enable
using System;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.CodeTranslation.BlockTranslators;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// Issue #464 F37, F38, F41, F42: the translation of a statement looked at all the blocks of its scope (the parent of a block, the declarations
    /// before a Dim or a Const) and at all the names of its scope (each reference), and the code between strings and comments was built a character at
    /// a time - quadratic in the size of a script; now each scope is indexed once. A script twice as large takes about twice as long, not four times.
    /// </summary>
    [TestClass]
    public sealed class Issue464TranslationScaleTests
    {
        [TestMethod]
        public void ALargeLoopWithManyVariablesIsTranslatedInLinearTime()
        {
            _ = Translate(200); // the code is compiled (JIT) before it is measured
            long small = Translate(1500);
            long large = Translate(3000);
            Console.WriteLine("1500 variables: " + small + " ms, 3000 variables: " + large + " ms");
            Assert.IsLessThan((3 * small) + 300, large, "twice the statements take about twice the time (quadratic: four times)");
        }

        private static long Translate(int count)
        {
            StringBuilder script = new StringBuilder();
            script.Append("Dim items, item\r\nConst First = 1\r\n");
            for (int i = 0; i < count; i++)
                script.Append("Dim v").Append(i).Append("\r\n");
            script.Append("For Each item In items\r\n");
            for (int i = 1; i < count; i++)
                script.Append("  If v").Append(i - 1).Append(" > First Then v").Append(i).Append(" = v").Append(i - 1).Append(" + item\r\n");
            script.Append("Next\r\n");

            Stopwatch stopwatch = Stopwatch.StartNew();
            string translated = DefaultTranslator.TranslateExecutable(CultureInfo.InvariantCulture, script.ToString(), Array.Empty<string>(), Array.Empty<ExternalMemberMethodInfo>(), Array.Empty<string>());
            stopwatch.Stop();
            Assert.Contains("v" + (count - 1), translated, StringComparison.Ordinal);
            return stopwatch.ElapsedMilliseconds;
        }
    }
}
