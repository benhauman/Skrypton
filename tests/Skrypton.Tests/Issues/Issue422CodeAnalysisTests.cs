#nullable enable
using System;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.Issues
{
    /// <summary>
    /// https://github.com/benhauman/Skrypton/issues/422 T6 - CompileCode with CollectAllIssues adds the hints of the code analysis to Errors (Severity
    /// Hint, Stage Analysis): an unused variable of a procedure (SKY201), an unused private procedure of a class (SKY202), a condition that is always True
    /// or False (SKY203); the script still compiles
    /// </summary>
    [TestClass]
    public sealed class Issue422CodeAnalysisTests : TestBase
    {
        private IEagerScriptEngine CreateEngine(string body, ScriptVerificationMode mode = ScriptVerificationMode.CollectAllIssues, params (string Name, Type Type)[] hostObjects)
        {
            IEagerScriptEngine engine = new EagerScriptEngine(CreateRuntimeHost(CreateTestHostServices()), RuntimeLogger, TestCulture, new ScriptEngineConfiguration(false, null, false, [], [], treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false, mode: ScriptEngineMode.EagerScript));
            foreach ((string name, Type type) in hostObjects)
                engine.DeclareObject(name, type);
            engine.VerificationMode = mode;
            engine.SetCode(body + "\r\n' " + Guid.NewGuid().ToString("N"));
            return engine;
        }

        private static string[] Hints(IEagerScriptEngine engine) =>
            engine.Errors.Where(e => e.Severity == ScriptDiagnosticSeverity.Hint).Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Code + " " + e.Description).ToArray();

        [TestMethod]
        public void TheHintsOfAScriptThatCompiles()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Dim g\r\n" + // a variable of the script: no hint (the host or code of the run time may use it)
                "Sub S(p)\r\n" +
                "    Dim a, b, c(3)\r\n" +
                "    b = p\r\n" +
                "    If True Then b = 1\r\n" +
                "End Sub\r\n" +
                "Class C\r\n" +
                "    Private Function Unused()\r\n" +
                "        Unused = 1\r\n" +
                "    End Function\r\n" +
                "    Private Sub Used\r\n" +
                "        If 0 Then\r\n" +
                "        ElseIf False Then\r\n" +
                "        End If\r\n" +
                "    End Sub\r\n" +
                "    Private Sub Class_Initialize\r\n" +
                "        Used\r\n" +
                "    End Sub\r\n" +
                "End Class");
            engine.CompileCode().Dispose();
            CollectionAssert.AreEqual(new[]
            {
                "3:9 SKY201 The variable 'a' is declared but never used",
                "3:12 SKY209 The variable 'b' is assigned but never read",
                "3:15 SKY201 The variable 'c' is declared but never used",
                "5:8 SKY203 The condition is always True",
                "8:22 SKY202 The private procedure 'Unused' is never used",
                "12:12 SKY203 The condition is always False",
                "13:16 SKY203 The condition is always False",
            }, Hints(engine), string.Join(" | ", Hints(engine)));
            Error hint = engine.Errors.First();
            Assert.AreEqual(0, hint.Number);
            Assert.AreEqual(ScriptDiagnosticStage.Analysis, hint.Stage);
            Assert.AreEqual(1, hint.Length);
            Assert.AreEqual("    Dim a, b, c(3)", hint.Text);
        }

        /// <summary>
        /// A name that might be used is used: by any token of its procedure (a member of the With object, ReDim) or a string (Execute, GetRef)
        /// </summary>
        [TestMethod]
        public void ANameThatMightBeUsedHasNoHint()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Sub S\r\n" +
                "    Dim a, b, c, d\r\n" +
                "    ReDim a(2)\r\n" +
                "    Execute \"b = 1\"\r\n" +
                "    WScript.Echo c\r\n" +
                "    Set d = GetRef(\"M\") : d\r\n" +
                "End Sub\r\n" +
                "Class C\r\n" +
                "    Private Sub M\r\n" +
                "    End Sub\r\n" +
                "    Private Property Get P\r\n" +
                "    End Property\r\n" +
                "    Private Property Let P(v)\r\n" +
                "    End Property\r\n" +
                "    Public Sub T\r\n" +
                "        x = P\r\n" +
                "    End Sub\r\n" +
                "End Class");
            engine.CompileCode().Dispose();
            CollectionAssert.AreEqual(Array.Empty<string>(), Hints(engine), string.Join(" | ", Hints(engine)));
        }

        /// <summary>
        /// The fix of an unused variable removes it from its Dim - the whole statement if it is the only name
        /// </summary>
        [TestMethod]
        [DataRow("Sub S\r\n    Dim a\r\nEnd Sub", "Sub S\r\n    \r\nEnd Sub")]
        [DataRow("Sub S\r\n    Dim a, b\r\n    b = 1\r\nEnd Sub", "Sub S\r\n    Dim b\r\n    b = 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Dim b, a(3) ' a comment\r\n    b = 1\r\nEnd Sub", "Sub S\r\n    Dim b ' a comment\r\n    b = 1\r\nEnd Sub")]
        [DataRow("Sub S\r\n    Dim b, a, c\r\n    b = c\r\nEnd Sub", "Sub S\r\n    Dim b, c\r\n    b = c\r\nEnd Sub")]
        public void TheFixRemovesTheUnusedVariable(string body, string expected)
        {
            using IEagerScriptEngine engine = CreateEngine(body);
            engine.CompileCode().Dispose();
            Error hint = engine.Errors.Single(e => e.Code == "SKY201");
            Assert.AreEqual("SKY201", hint.Code);
            ScriptFix fix = hint.Fixes.Single();
            string[] lines = (body + "\r\n").Split(new[] { "\r\n" }, StringSplitOptions.None);
            foreach (ScriptTextEdit edit in fix.Edits)
                lines[edit.Line - 1] = lines[edit.Line - 1].Remove(edit.Column, edit.Length).Insert(edit.Column, edit.NewText);
            Assert.AreEqual(expected, string.Join("\r\n", lines.Take(lines.Length - 1)));
        }

        /// <summary>
        /// The contract of a host object (issue #422 T7)
        /// </summary>
        public interface ITypedHost
        {
            string Name { get; }

            void Log(string text);
        }

        /// <summary>
        /// Issue #422 T7: a member of a host object that its declared type does not have is a Warning (SKY204, error 438 when the line runs) - not for a
        /// late-bound host object (object) and not when the script declares the name as well
        /// </summary>
        [TestMethod]
        public void AMemberThatTheTypeOfAHostObjectDoesNotHaveIsAWarning()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "host.Log \"a\"\r\n" +
                "x = host.Nme\r\n" +
                "HOST.log host.NAME\r\n" +
                "host.Save : late.Anything\r\n" +
                "x = y.host.Missing",
                ScriptVerificationMode.CollectAllIssues,
                ("host", typeof(ITypedHost)),
                ("late", typeof(object)));
            engine.CompileCode().Dispose();
            CollectionAssert.AreEqual(new[]
            {
                "2:10 SKY204 Warning 'Nme' is not a member of 'host' (ITypedHost) - error 438 when the line runs",
                "4:6 SKY204 Warning 'Save' is not a member of 'host' (ITypedHost) - error 438 when the line runs",
            }, engine.Errors.Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Code + " " + e.Severity + " " + e.Description).ToArray());
        }

        [TestMethod]
        [DataRow("Sub S(host)\r\n    host.Save\r\nEnd Sub")]
        [DataRow("Dim host\r\nhost.Save")]
        [DataRow("Class host\r\nEnd Class")]
        public void AHostObjectThatTheScriptDeclaresAsWellHasNoWarning(string body)
        {
            using IEagerScriptEngine engine = CreateEngine(body, ScriptVerificationMode.CollectAllIssues, ("host", typeof(ITypedHost)));
            try
            {
                engine.CompileCode().Dispose();
            }
            catch (Exception e) when (engine.Error.Number != 0)
            {
                _ = e; // a name of the script and of a host object may be an error of its own
            }
            Assert.IsFalse(engine.Errors.Any(e => e.Code == "SKY204"), string.Join(" | ", engine.Errors.Select(e => e.Code + " " + e.Description)));
        }

        private static string[] Diagnostics(IEagerScriptEngine engine) =>
            engine.Errors.Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Code + " " + e.Severity + " " + e.Description).ToArray();

        /// <summary>
        /// A call of a Sub / Function of the script with another number of arguments is a Warning (SKY205, error 450 when the line runs) - not for a
        /// name that the script declares otherwise as well, a member, the return value of a Function in its body or a call with unclear arguments
        /// </summary>
        [TestMethod]
        public void ACallWithAnotherNumberOfArgumentsIsAWarning()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Sub S(a)\r\n" +
                "End Sub\r\n" +
                "Function F()\r\n" +
                "    F = 1\r\n" +
                "    x = F\r\n" +
                "End Function\r\n" +
                "Function G(a, b())\r\n" +
                "    G = a\r\n" +
                "End Function\r\n" +
                "S 1\r\n" +
                "S 1, 2\r\n" +
                "Call S()\r\n" +
                "S(1)\r\n" +
                "x = F(1) + G(1, F)\r\n" +
                "x = G\r\n" +
                "o.S\r\n" +
                "x = F()(0)\r\n" +
                "With o : .S : End With\r\n" +
                "Call S(G(1, 2))\r\n" +
                "S");
            engine.CompileCode().Dispose();
            CollectionAssert.AreEqual(new[]
            {
                "11:1 SKY205 Warning 'S' takes 1 argument, the call passes 2 - error 450 when the line runs",
                "12:6 SKY205 Warning 'S' takes 1 argument, the call passes none - error 450 when the line runs",
                "14:5 SKY205 Warning 'F' takes 0 arguments, the call passes 1 - error 450 when the line runs",
                "15:5 SKY205 Warning 'G' takes 2 arguments, the call passes none - error 450 when the line runs",
                "20:1 SKY205 Warning 'S' takes 1 argument, the call passes none - error 450 when the line runs",
            }, Diagnostics(engine), string.Join(" | ", Diagnostics(engine)));
        }

        [TestMethod]
        [DataRow("Sub S(a)\r\nEnd Sub\r\nSub T(S)\r\n    S 1, 2\r\nEnd Sub")] // a parameter of its name
        [DataRow("Sub S(a)\r\nEnd Sub\r\nClass C\r\n    Sub S\r\n    End Sub\r\n    Sub T\r\n        S\r\n    End Sub\r\nEnd Class")] // a member of its name
        public void ACallOfANameThatTheScriptDeclaresOtherwiseHasNoWarning(string body)
        {
            using IEagerScriptEngine engine = CreateEngine(body);
            engine.CompileCode().Dispose();
            Assert.IsFalse(engine.Errors.Any(e => e.Code == "SKY205"), string.Join(" | ", Diagnostics(engine)));
        }

        /// <summary>
        /// Set with a value that is not an object is a Warning (SKY206, error 424 when the line runs), a value of a Case that an earlier Case has a Hint
        /// (SKY207), a statement after Exit in its block a Hint (SKY208) - not after an Exit in a single-line If
        /// </summary>
        [TestMethod]
        public void SetOfAValueDuplicateCaseAndUnreachableCode()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Dim x, y\r\n" +
                "Set x = 5\r\n" +
                "Set x = -1.5\r\n" +
                "Set x = \"a\"\r\n" +
                "Set x = Null\r\n" +
                "Set x = Nothing\r\n" +
                "Set x = y\r\n" +
                "Select Case x\r\n" +
                "    Case 1, \"a\", -2\r\n" +
                "    Case 2, 1.0, \"A\"\r\n" +
                "        Select Case y\r\n" +
                "            Case 1\r\n" +
                "        End Select\r\n" +
                "    Case \"a\", -2, y\r\n" +
                "    Case Else\r\n" +
                "End Select\r\n" +
                "Sub S\r\n" +
                "    For Each y In x\r\n" +
                "        Exit For\r\n" +
                "        x = 1\r\n" +
                "    Next\r\n" +
                "    If x Then Exit Sub\r\n" +
                "    x = 2\r\n" +
                "    If x Then\r\n" +
                "        Exit Sub\r\n" +
                "    End If\r\n" +
                "    Exit Sub\r\n" +
                "    x = 3 : x = 4\r\n" +
                "End Sub");
            engine.CompileCode().Dispose();
            CollectionAssert.AreEqual(new[]
            {
                "2:9 SKY206 Warning Set needs an object, 5 is not one - error 424 when the line runs",
                "3:9 SKY206 Warning Set needs an object, -1.5 is not one - error 424 when the line runs",
                "4:9 SKY206 Warning Set needs an object, \"a\" is not one - error 424 when the line runs",
                "5:9 SKY206 Warning Set needs an object, Null is not one - error 424 when the line runs",
                "10:13 SKY207 Hint An earlier Case of this Select has the value already - it never matches here",
                "14:10 SKY207 Hint An earlier Case of this Select has the value already - it never matches here",
                "14:15 SKY207 Hint An earlier Case of this Select has the value already - it never matches here",
                "20:9 SKY208 Hint The statement never runs - it follows Exit For",
                "28:5 SKY208 Hint The statement never runs - it follows Exit Sub",
            }, Diagnostics(engine), string.Join(" | ", Diagnostics(engine)));
        }

        /// <summary>
        /// A variable of a procedure that is assigned but never read is a Hint (SKY209), an If or a loop without a statement a Hint (SKY210)
        /// </summary>
        [TestMethod]
        public void AssignedButNeverReadAndEmptyBlocks()
        {
            using IEagerScriptEngine engine = CreateEngine(
                "Sub S(p)\r\n" +
                "    Dim a, b, c, d, e, f, g\r\n" +
                "    a = 1 : Set b = p\r\n" +
                "    c = 1 : c = c + 1\r\n" +
                "    d = 1 : p.M d\r\n" +
                "    e = 1 : e(0) = 2\r\n" +
                "    f = 1 : Execute \"p = f\"\r\n" +
                "    For g = 1 To 2\r\n" +
                "    Next\r\n" +
                "    If p Then\r\n" +
                "    End If\r\n" +
                "    If p Then\r\n" +
                "    Else\r\n" +
                "    End If\r\n" +
                "    Do While p : Loop\r\n" +
                "    While p\r\n" +
                "        p = 1\r\n" +
                "    Wend\r\n" +
                "End Sub");
            engine.CompileCode().Dispose();
            CollectionAssert.AreEqual(new[]
            {
                "2:9 SKY209 Hint The variable 'a' is assigned but never read",
                "2:12 SKY209 Hint The variable 'b' is assigned but never read",
                "8:5 SKY210 Hint The loop has no statement",
                "10:5 SKY210 Hint The If has no statement",
                "15:5 SKY210 Hint The loop has no statement",
            }, Diagnostics(engine), string.Join(" | ", Diagnostics(engine)));
        }

        private static string Apply(string body, ScriptFix fix)
        {
            string[] lines = body.Split(new[] { "\r\n" }, StringSplitOptions.None);
            foreach (ScriptTextEdit edit in fix.Edits.OrderByDescending(e => e.Line).ThenByDescending(e => e.Column))
                lines[edit.Line - 1] = lines[edit.Line - 1].Remove(edit.Column, edit.Length).Insert(edit.Column, edit.NewText);
            return string.Join("\r\n", lines);
        }

        private Error NeverReadHint(string body, string name)
        {
            using IEagerScriptEngine engine = CreateEngine(body);
            engine.CompileCode().Dispose();
            return engine.Errors.Single(e => (e.Code == "SKY209") && e.Description.Contains("'" + name + "'", StringComparison.Ordinal));
        }

        /// <summary>
        /// Issue #455: the fix of a variable that is never read removes it with its assignments when no value does anything (preferred) - else, when the
        /// other values are calls, it keeps the calls as call statements with the arguments as they are ("x = f(a)" is "f a": ByRef stays ByRef)
        /// </summary>
        [TestMethod]
        [DataRow("Function G(hlContext)\r\n    Dim retval: retval = 0\r\nEnd Function", "retval", "Remove 'retval' and its assignments", true, "Function G(hlContext)\r\n    \r\nEnd Function")]
        [DataRow("Sub S(p)\r\n    Dim a, b\r\n    a = 1 : b = p\r\n    a = \"x\" & 2 ' why\r\n    Set a = Nothing\r\n    p.M : a = vbCrLf\r\n    a = -1 : p.N\r\nEnd Sub", "a", "Remove 'a' and its assignments", true, "Sub S(p)\r\n    Dim b\r\n    b = p\r\n     ' why\r\n    \r\n    p.M\r\n    p.N\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim o\r\n    Set o = p\r\n    p.M\r\nEnd Sub", "o", "Remove 'o' and its assignments", true, "Sub S(p)\r\n    \r\n    \r\n    p.M\r\nEnd Sub")]
        [DataRow("Sub S(obj)\r\n    Dim r: r = obj.Save()\r\nEnd Sub", "r", "Remove 'r', keep the call", false, "Sub S(obj)\r\n    obj.Save\r\nEnd Sub")]
        [DataRow("Function F(ByRef a)\r\n    a = a + 1\r\nEnd Function\r\nSub S(a)\r\n    Dim r\r\n    r = F(a)\r\nEnd Sub", "r", "Remove 'r', keep the call", false, "Function F(ByRef a)\r\n    a = a + 1\r\nEnd Function\r\nSub S(a)\r\n    \r\n    F a\r\nEnd Sub")]
        [DataRow("Sub S(o)\r\n    Dim r\r\n    r = 0 : r = o.M(1, (2)) : o.N\r\n    Set r = o.P.Q\r\nEnd Sub", "r", "Remove 'r', keep the calls", false, "Sub S(o)\r\n    \r\n    o.M 1, (2) : o.N\r\n    o.P.Q\r\nEnd Sub")]
        public void TheFixOfAVariableThatIsNeverRead(string body, string name, string title, bool isPreferred, string expected)
        {
            ScriptFix fix = NeverReadHint(body, name).Fixes.Single();
            Assert.AreEqual(title, fix.Title);
            Assert.AreEqual(isPreferred, fix.IsPreferred);
            Assert.AreEqual(expected, Apply(body, fix));
        }

        /// <summary>
        /// Issue #455: no fix when an assignment is in a single-line If or a With block or on more than one line, or its value may do something that is
        /// not a call statement (an operator, a variable without Set - its default member -, an element of an array, a built-in function, a name in a
        /// class - a member of the class -, "f(1)(2)")
        /// </summary>
        [TestMethod]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    If p Then r = 1\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    If p Then p.M : r = 1\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    With p\r\n        r = 1\r\n    End With\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    r = _\r\n        1\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    r = p + 1\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    r = p\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r, a(2)\r\n    r = a(1)\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    r = Len(p)\r\nEnd Sub")]
        [DataRow("Sub S(p)\r\n    Dim r\r\n    r = 1 : r = p.M(1)(2)\r\nEnd Sub")]
        [DataRow("Function F(x)\r\nEnd Function\r\nClass C\r\n    Function F(x)\r\n    End Function\r\n    Sub S\r\n        Dim r\r\n        r = F(1)\r\n    End Sub\r\nEnd Class")]
        public void NoFixOfAVariableThatIsNeverReadWhenItWouldChangeTheScript(string body)
        {
            Assert.IsEmpty(NeverReadHint(body, "r").Fixes);
        }

        /// <summary>
        /// The hints are part of a verification only (FastFailOnFirstErrors, to execute a script, does not analyse it) and they come with the errors
        /// </summary>
        [TestMethod]
        public void TheHintsAreOfAVerificationOnlyAndComeWithTheErrors()
        {
            using (IEagerScriptEngine fast = CreateEngine("Sub S\r\n    Dim a\r\nEnd Sub", ScriptVerificationMode.FastFailOnFirstErrors))
            {
                fast.CompileCode().Dispose();
                Assert.IsEmpty(fast.Errors);
            }
            using IEagerScriptEngine engine = CreateEngine("Sub S\r\n    Dim a\r\n    x = 1 : 42\r\nEnd Sub");
            Assert.Throws<Exception>(() => engine.CompileCode());
            CollectionAssert.AreEqual(new[] { "2:9 SKY201 Hint", "3:13 1024 Error" }, engine.Errors.Select(e => e.Line + ":" + (e.Column + 1) + " " + e.Code + " " + e.Severity).ToArray());
            Assert.AreEqual(ScriptDiagnosticSeverity.Error, engine.Error.Severity, "Error is the error, not a hint");
        }
    }
}
