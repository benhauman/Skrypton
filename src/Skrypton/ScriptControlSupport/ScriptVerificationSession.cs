using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Skrypton.CSharpWriter;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A verification session in this domain (issue #464 D13-A): the parts are joined into one program, which is verified as CompileCode verifies with
    /// CollectAllIssues - the hints of the code analysis, the translation with its further errors, the diagnostics of the C# compiler - but without an
    /// assembly (D12-A). Each part is parsed on its own first: a part whose blocks do not parse (an If without its End If) is reported with its own
    /// errors and is left out of the program as empty lines, so that its error stays in the part (F31). What depends only on the text of a part (its
    /// parse errors, its weight) is kept by that text for the next Verify.
    /// </summary>
    internal sealed class ScriptVerificationSession : IScriptVerificationSession
    {
        private readonly CultureInfo _culture;
        private readonly ScriptEngineConfiguration _configuration;
        private readonly (string Name, Type Type, bool AddMembers)[] _declarations;
        private readonly Dictionary<string, Type> _declaredObjects;
        private readonly Dictionary<string, PartFacts> _parts = new Dictionary<string, PartFacts>(StringComparer.Ordinal); // by the text of a part
        private readonly IncrementalCSharpCheck _csharp = new IncrementalCSharpCheck();
        private string? _lastSignature;
        private ScriptVerification? _last;
        private bool _disposed;

        internal ScriptVerificationSession(CultureInfo culture, ScriptEngineConfiguration configuration, IEnumerable<(string Name, Type Type, bool AddMembers)> declarations)
        {
            _culture = culture;
            _configuration = configuration;
            _declarations = declarations.ToArray();
            _declaredObjects = _declarations.ToDictionary(d => d.Name, d => d.Type, StringComparer.OrdinalIgnoreCase);
        }

        public ScriptVerification Verify(IReadOnlyList<ScriptPart> parts)
        {
            if (_disposed) throw new ObjectDisposedException(nameof(IScriptVerificationSession));
            if (parts == null) throw new ArgumentNullException(nameof(parts));
            if (parts.Any(p => p == null)) throw new ArgumentException("A part is null", nameof(parts));
            string? twice = parts.GroupBy(p => p.Name, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1)?.Key;
            if (twice != null) throw new ArgumentException($"Two parts have the name '{twice}'", nameof(parts));

            string signature = string.Concat(parts.Select(p => p.Name.Length.ToString(CultureInfo.InvariantCulture) + ":" + p.Name + p.Code.Length.ToString(CultureInfo.InvariantCulture) + ":" + p.Code));
            if ((signature == _lastSignature) && (_last != null))
                return new ScriptVerification(_last.Errors, _last.Weight, _last.Weight); // nothing changed: nothing is verified again

            // the program: the parts in their order, a part that does not parse as empty lines
            List<ScriptPartError> errors = new List<ScriptPartError>();
            List<(ScriptPart Part, int FirstLine, int Lines)> layout = new List<(ScriptPart Part, int FirstLine, int Lines)>();
            StringBuilder program = new StringBuilder();
            int line = 1;
            decimal weight = 0;
            Dictionary<string, PartFacts> used = new Dictionary<string, PartFacts>(StringComparer.Ordinal);
            foreach (ScriptPart part in parts)
            {
                if (!used.TryGetValue(part.Code, out PartFacts? facts) && !_parts.TryGetValue(part.Code, out facts))
                    facts = new PartFacts(part.Code, _culture);
                used[part.Code] = facts;
                weight += facts.Weight;
                if (line > 1)
                    program.Append("\r\n");
                if (facts.ParseErrors.Count == 0)
                    program.Append(facts.Text);
                else
                {
                    program.Append(string.Join("\r\n", new string[facts.Lines]));
                    errors.AddRange(facts.ParseErrors.Select(e => ScriptPartError.InPart(part.Name, e, 0, facts.Lines)));
                }
                layout.Add((part, line, facts.Lines));
                line += facts.Lines;
            }
            _parts.Clear();
            foreach (KeyValuePair<string, PartFacts> facts in used)
                _parts.Add(facts.Key, facts.Value);

            string code = program.ToString();
            string[] programLines = code.Split('\n');
            foreach (Error error in VerifyProgram(code))
            {
                (ScriptPart Part, int FirstLine, int Lines) at = layout.FirstOrDefault(l => (error.Line >= l.FirstLine) && (error.Line < l.FirstLine + l.Lines));
                (int Column, int Length)? name = AtTheUndefinedName(error, programLines);
                errors.Add((at.Part == null) ? ScriptPartError.InPart(null, error, 0, 0, name) : ScriptPartError.InPart(at.Part.Name, error, at.FirstLine - 1, at.Lines, name));
            }

            Dictionary<string, int> order = parts.Select((p, index) => (p.Name, index)).ToDictionary(p => p.Name, p => p.index, StringComparer.OrdinalIgnoreCase);
            ScriptVerification result = new ScriptVerification(
                errors.OrderBy(e => (e.Part == null) ? -1 : order[e.Part]).ThenBy(e => e.Line).ThenBy(e => e.Column).ToArray(),
                weight,
                0m);
            _lastSignature = signature;
            _last = result;
            return result;
        }

        private static readonly Regex UndefinedVariable = new Regex("^Variable is undefined: '(?<name>[^']+)'$", RegexOptions.CultureInvariant);

        /// <summary>
        /// A "Variable is undefined" error is at its name in a verification (issue #464 D18-B), so that an editor can underline it and two of one
        /// statement differ - a run reports the column of the statement, as cscript (the name is the first one on the line from there)
        /// </summary>
        private static (int Column, int Length)? AtTheUndefinedName(Error error, string[] programLines)
        {
            Match undefined = UndefinedVariable.Match(error.Description);
            if (!undefined.Success || (error.Line < 1) || (error.Line > programLines.Length))
                return null;
            string name = undefined.Groups["name"].Value;
            string text = programLines[error.Line - 1].TrimEnd('\r');
            Match at = new Regex(@"(?<![\w])" + Regex.Escape(name) + @"(?![\w])", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant).Match(text, Math.Max(0, Math.Min(error.Column, text.Length)));
            return at.Success ? (at.Index, name.Length) : null;
        }

        /// <summary>
        /// The errors, warnings and hints of the program, as EagerScriptEngine.Errors after CompileCode with CollectAllIssues - without an assembly
        /// </summary>
        private IReadOnlyList<Error> VerifyProgram(string code)
        {
            ScriptCompileErrors errors = new ScriptCompileErrors();
            errors.AddHints(ScriptCodeAnalysis.Analyze(_culture, code, _declaredObjects)); // the hints of the code analysis (issue #422 T6, T7)
            CompiledScriptSource source = EagerScriptEngine.CreateSource(code, _culture, _configuration, _declarations, _declaredObjects);
            try
            {
                CompiledScript.Verify(source, _csharp);
            }
            catch (Exception e) when (!(e is OutOfMemoryException))
            {
                errors.Error.SetFrom(e, null, null, code);
                errors.CollectFurtherErrors(e, code, changed => CompiledScript.Translate(source.WithScriptContent(changed), new ScriptControlClass.ScriptTranslationIssuesCollector(), out _, out _, collectsErrors: true));
            }
            return errors.All;
        }

        public void Dispose()
        {
            _disposed = true;
            _parts.Clear();
            _last = null;
            _lastSignature = null;
        }

        /// <summary>
        /// What depends only on the text of a part: its lines, its weight and the errors of its blocks when it is parsed on its own
        /// </summary>
        private sealed class PartFacts
        {
            public PartFacts(string code, CultureInfo culture)
            {
                string[] lines = code.Replace("\r\n", "\n").Split('\n');
                Text = string.Join("\r\n", lines);
                Lines = lines.Length;
                Weight = ScriptWeight.Measure(code, culture).Weight;
                ParseErrors = ParseOnItsOwn(Text, culture);
            }

            public string Text { get; }

            public int Lines { get; }

            public decimal Weight { get; }

            public IReadOnlyList<Error> ParseErrors { get; }

            /// <summary>
            /// The errors of the blocks of a part (the parser, with its further errors) - none if it parses
            /// </summary>
            private static IReadOnlyList<Error> ParseOnItsOwn(string code, CultureInfo culture)
            {
                ScriptCompileErrors errors = new ScriptCompileErrors();
                try
                {
                    Parse(code, culture);
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    errors.Error.SetFrom(e, null, null, code);
                    errors.CollectFurtherErrors(e, code, changed => Parse(changed, culture));
                }
                return errors.All;
            }

            private static void Parse(string code, CultureInfo culture)
            {
                using IDisposable collection = Skrypton.LegacyParser.RecoverableCompilationErrors.Collect(out List<Exception> recorded);
                try
                {
                    _ = DefaultTranslator.Parse(culture, code);
                }
                catch (Exception fatal) when ((recorded.Count > 0) && !(fatal is OutOfMemoryException))
                {
                    throw Skrypton.LegacyParser.RecoverableCompilationErrors.WithFurtherErrors(recorded, fatal);
                }
                if (recorded.Count > 0)
                    throw Skrypton.LegacyParser.RecoverableCompilationErrors.WithFurtherErrors(recorded, null);
            }
        }
    }
}
