using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using Skrypton.RuntimeSupport;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// IScriptControl.Error - describes the error raised by the most recent ExecuteStatement call, like MSScriptControl's Error object (see issue #47)
    /// </summary>
    internal sealed class ScriptControlError : Error
    {
        internal const string RuntimeErrorSource = "Microsoft VBScript runtime error";
        internal const string CompilationErrorSource = "Microsoft VBScript compilation error";

        public int Number { get; private set; }
        public string Source { get; private set; } = "";
        public string Description { get; private set; } = "";
        public string? HelpFile { get; private set; }
        public int HelpContext { get; private set; }
        public string Text { get; private set; } = "";
        public int Line { get; private set; }
        public int Column { get; private set; }

        /// <summary>
        /// An error of the script (compiling or running it) - warnings and hints are other diagnostics
        /// </summary>
        public ScriptDiagnosticSeverity Severity => ScriptDiagnosticSeverity.Error;

        public string Code => _code ?? Number.ToString(System.Globalization.CultureInfo.InvariantCulture);

        private string? _code;

        public int Length { get; private set; }

        public ScriptDiagnosticStage Stage { get; private set; }

        public IReadOnlyList<ScriptFix> Fixes { get; private set; } = Array.Empty<ScriptFix>();

        public void Clear()
        {
            Number = 0;
            Source = "";
            Description = "";
            HelpFile = null;
            HelpContext = 0;
            Text = "";
            Line = 0;
            Column = 0;
            Length = 0;
            Stage = ScriptDiagnosticStage.Unknown;
            _code = null;
            Fixes = Array.Empty<ScriptFix>();
        }

        /// <summary>
        /// Populate from an exception raised while translating, compiling or running a script. If programAssemblyIfCompiled is null then the
        /// error happened before the program could be run (so it is a compilation error). The source line map (1-based C# line to VBScript source
        /// line index) is used to report the VBScript line of a runtime error.
        /// </summary>
        internal void SetFrom(Exception exception, Assembly? programAssemblyIfCompiled, IReadOnlyDictionary<int, int>? sourceLineMap, string? scriptContent, string? csCode = null)
        {
            if (exception == null)
                throw new ArgumentNullException(nameof(exception));

            Exception error = Unwrap(exception);
            bool isCompilationError = programAssemblyIfCompiled == null;
            SpecificVBScriptException? specificError = error as SpecificVBScriptException;

            // runtime errors: number and source as Windows VBScript reports them (Err.Raise keeps its own source, issue #85)
            Skrypton.RuntimeSupport.Exceptions.VBScriptErrorInfo? runtimeError = isCompilationError ? null : Skrypton.RuntimeSupport.Exceptions.VBScriptErrorInfo.From(error);
            Number = isCompilationError ? CompilationErrorNumber(error) : ((specificError != null) ? specificError.ErrorNumber : runtimeError!.Number);
            // Err.Raise vbObjectError + 5 has no source (cscript reports "(null)" - issue #258)
            bool sourceAsGiven = (error is Skrypton.RuntimeSupport.Exceptions.CustomException custom) && custom.IsAsGiven;
            Source = isCompilationError ? CompilationErrorSource : (((runtimeError!.Source.Length > 0) || sourceAsGiven) ? runtimeError.Source : RuntimeErrorSource);
            if (error is Skrypton.RuntimeSupport.ScriptAbortedException)
                Source = "ScriptControl"; // the time limit (Timeout) - an error of the control, not of VBScript
            Description = GetDescription(error);
            HelpFile = null;
            HelpContext = 0;
            Column = 0;
            int csLine = 0;
            Line = isCompilationError ? Skrypton.LegacyParser.CompilationErrorLine.Get(error) : TryGetSourceLine(error, programAssemblyIfCompiled!, sourceLineMap, out csLine); // a compilation error: the line of the failing statement (issue #200)
            if (error is Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException undefined)
            {
                // found by the translation, but a runtime error of VBScript (with the line of the variable)
                Source = RuntimeErrorSource;
                Line = undefined.ScriptLine;
            }
            // the column of the statement on the line (0-based, as MSScriptControl's Error.Column - issue #87)
            Column = (Line > 0) ? ScriptStatementColumns.Find(GetSourceLine(scriptContent, Line), GetSourceLine(csCode, csLine), (error as Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException)?.HostTarget) : 0;
            if ((error is Skrypton.LegacyParser.SourceProcessingException) && (error.Message == "Expected statement") && (Line > 0))
            {
                // a statement that is only a value: error 1024 (Expected statement, as VBScript), the column of that statement (Dim x : x = 1 : 42 - 17,
                // issue #407)
                foreach ((int column, string text) in ScriptStatementColumns.Split(GetSourceLine(scriptContent, Line)))
                {
                    if (Regex.IsMatch(text, @"^([0-9""#(+\-&.]|(True|False|Nothing|Empty|Null)\b)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                    {
                        Column = column;
                        break;
                    }
                }
            }
            if ((error is Skrypton.LegacyParser.SourceProcessingException) && (error.Message == Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedEquals) && (Line > 0))
            {
                // Set without "=": error 1011, the column of the token where the "=" was expected (after the target of the statement - issue #420)
                string sourceLine = GetSourceLine(scriptContent, Line);
                string unexpected = (error.Data[Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedEqualsAtDataKey] as string) ?? "";
                Match target = Regex.Match(sourceLine.Substring(Math.Min(Column, sourceLine.Length)), @"^\s*(Set|Let)\s+[\w.]+(\([^)]*\))?\s*", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                int after = Math.Min(Column, sourceLine.Length) + (target.Success ? target.Length : 0);
                int at = (unexpected.Length > 0) ? sourceLine.IndexOf(unexpected, after, StringComparison.OrdinalIgnoreCase) : -1;
                Column = (at >= 0) ? at : after;
            }
            if ((error is Skrypton.CSharpWriter.CodeTranslation.NameRedefinedException redefined) && (Line > 0))
            {
                // "Name redefined" is reported at the name (Dim y, x: the column of x - issue #268)
                Match name = Regex.Match(GetSourceLine(scriptContent, Line), @"(?<![\w])" + Regex.Escape(redefined.Name.Content) + @"(?![\w])", RegexOptions.IgnoreCase);
                if (name.Success)
                    Column = name.Index;
            }
            Length = 0;
            if (isCompilationError && (Skrypton.LegacyParser.CompilationErrorLine.GetColumn(error) >= 0))
            {
                Column = Skrypton.LegacyParser.CompilationErrorLine.GetColumn(error); // the column of the token where the error is (issue #422 T2)
                Length = Skrypton.LegacyParser.CompilationErrorLine.GetLength(error);
            }
            Stage = GetStage(error, isCompilationError);
            _code = error.Data[Skrypton.LegacyParser.CompilationErrorLine.CodeDataKey] as string; // a rule of Skrypton (SKY102), else the number
            Text = (Line > 0) ? GetSourceLineText(scriptContent, Line) : "";
            Fixes = (isCompilationError || (error is Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException)) ? ScriptFixes.For(error, scriptContent, Line, Column) : Array.Empty<ScriptFix>(); // issue #422 T3d
        }

        /// <summary>
        /// The number of an error of the parser or of the translation as VBScript has it - when the script is compiled and in code of the run time
        /// (Execute / Eval - issue #422 T3): two values next to each other in an expression (x = s essi on(..)) 1025, inside brackets 1006 (issue #422
        /// T3d), a condition without Then 1017, a For without To 1013, a declaration: a name missing 1010, a dimension of Dim not a number 1026, ReDim
        /// without "(" 1005 (issue #422 T4), a statement that is only a value 1024 (issue #407), Set without "=" 1011 (issue #420), Name redefined 1041
        /// (issue #416); 1002 (Syntax error) for an error without a number of VBScript
        /// </summary>
        internal static int CompilationErrorNumber(Exception error)
        {
            if (error is SpecificVBScriptException specificError)
                return specificError.ErrorNumber;
            if (error is Skrypton.CSharpWriter.CodeTranslation.NameRedefinedException)
                return 1041;
            if (!(error is Skrypton.LegacyParser.SourceProcessingException))
                return 1002;
            switch (error.Message)
            {
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedStatement:
                    return 1024;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedEnd: // the block structure (issue #422)
                    return 1014;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedLoop:
                    return 1019;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedNext:
                    return 1020;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedWend:
                    return 1018;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.LoopWithoutDo:
                    return 1038;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.UnexpectedNext:
                    return 1055;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.UnterminatedStringConstant:
                    return 1033;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.InvalidExitStatement:
                    return 1039;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.MustBeFirstStatementOnTheLine:
                    return 1042;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedEquals:
                    return 1011;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedEndOfStatement:
                    return 1025;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedCloseBrace:
                    return 1006;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedThen:
                    return 1017;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedTo:
                    return 1013;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.ExpectedIdentifier:
                    return 1010;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.DimHandler.ExpectedIntegerConstant:
                    return 1026;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.DimHandler.ExpectedOpenBrace:
                    return 1005;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.FunctionHandler.MultipleDefaults: // issue #422 F30
                    return 1052;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.FunctionHandler.DefaultMustBePublic:
                    return 1057;
                case Skrypton.LegacyParser.CodeBlocks.Handlers.FunctionHandler.DefaultOnlyOnPropertyGet:
                    return 1058;
                default:
                    return 1002;
            }
        }

        /// <summary>
        /// The description of VBScript of an error of the parser or of the translation with its number (CompilationErrorNumber): "Syntax error" for 1002
        /// </summary>
        internal static string CompilationErrorDescription(Exception error, int number)
        {
            if (number == 1002)
                return "Syntax error";
            if (error is Skrypton.CSharpWriter.CodeTranslation.NameRedefinedException)
                return "Name redefined";
            return (error is SpecificVBScriptException specificError) ? specificError.HostDescription : error.Message;
        }

        /// <summary>
        /// The stage that raised the error: a run, the parser (SourceProcessingException), the C# compiler (CompilationFailedException) or the
        /// translation (issue #422 T3)
        /// </summary>
        private static ScriptDiagnosticStage GetStage(Exception error, bool isCompilationError)
        {
            if (!isCompilationError)
                return ScriptDiagnosticStage.Run;
            if (error is Skrypton.LegacyParser.SourceProcessingException)
                return ScriptDiagnosticStage.Parse;
            return (error is CompilationFailedException) ? ScriptDiagnosticStage.Compile : ScriptDiagnosticStage.Translate;
        }

        private static Exception Unwrap(Exception exception)
        {
            while ((exception is TargetInvocationException || exception is AggregateException) && (exception.InnerException != null))
                exception = exception.InnerException;
            return exception;
        }

        private static string GetDescription(Exception error)
        {
            // Err.Raise and .NET exceptions: as the Err object has them; VBScript errors: with what VBScript names when it reports them to the host
            // ("Object required: 'name'", not in Err.Description - issue #84)
            if (!(error is SpecificVBScriptException) && (error.Data[Skrypton.RuntimeSupport.Exceptions.VBScriptErrorInfo.MemberNameDataKey] is string memberName))
                return Skrypton.RuntimeSupport.Exceptions.VBScriptErrorInfo.From(error).Description + ": '" + memberName + "'"; // issue #258
            if ((error is Skrypton.RuntimeSupport.Exceptions.CustomException custom) && (custom.HostTarget != null))
                return Skrypton.RuntimeSupport.Exceptions.VBScriptErrorInfo.From(error).Description + ": '" + custom.HostTarget + "'"; // 450 of a procedure of the script names it (issue #422 T1)
            if ((error is Skrypton.RuntimeSupport.Exceptions.CustomException) || !(error is SpecificVBScriptException))
                return Skrypton.RuntimeSupport.Exceptions.VBScriptErrorInfo.From(error).Description;
            if (((SpecificVBScriptException)error).HostTarget != null)
                return ((SpecificVBScriptException)error).HostDescription;

            // SpecificVBScriptException messages are "<basic description>: <additional information>" and the basic description is what
            // MSScriptControl reports (eg. "Division by zero")
            if (error is SpecificVBScriptException)
            {
                int separatorIndex = error.Message.IndexOf(": ", StringComparison.Ordinal);
                return (separatorIndex > 0) ? error.Message.Substring(0, separatorIndex) : error.Message;
            }
            return error.Message;
        }

        /// <summary>
        /// Find the innermost stack frame in the compiled script program and map its C# line back to the 1-based VBScript line (0 if unknown)
        /// </summary>
        private static int TryGetSourceLine(Exception error, Assembly programAssembly, IReadOnlyDictionary<int, int>? sourceLineMap, out int csLineOfError)
        {
            csLineOfError = 0;
            if ((sourceLineMap == null) || (sourceLineMap.Count == 0))
                return 0;

            StackFrame[] frames = new StackTrace(error, fNeedFileInfo: true).GetFrames() ?? Array.Empty<StackFrame>();
            foreach (StackFrame frame in frames)
            {
                MethodBase? method = frame.GetMethod();
                if ((method?.DeclaringType == null) || (method.DeclaringType.Assembly != programAssembly))
                    continue;
                int csLine = frame.GetFileLineNumber();
                if (csLine <= 0)
                    continue;

                // The statement that this C# line belongs to started on the closest mapped line at or before it
                int scriptLine = CompiledScript.ScriptLineOf(csLine, sourceLineMap);
                if (scriptLine == 0)
                    continue;
                csLineOfError = csLine;
                return scriptLine;
            }
            return 0;
        }

        private static string GetSourceLine(string? content, int line)
        {
            if (string.IsNullOrEmpty(content))
                return "";
            string[] lines = content!.Replace("\r\n", "\n").Split('\n');
            return ((line >= 1) && (line <= lines.Length)) ? lines[line - 1] : "";
        }

        private static string GetSourceLineText(string? scriptContent, int line)
        {
            if (string.IsNullOrEmpty(scriptContent))
                return "";
            string[] lines = scriptContent!.Replace("\r\n", "\n").Split('\n');
            return ((line >= 1) && (line <= lines.Length)) ? lines[line - 1].Trim() : "";
        }
    }
}
