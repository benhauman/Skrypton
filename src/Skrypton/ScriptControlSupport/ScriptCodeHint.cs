using System;
using System.Collections.Generic;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A hint of the code analysis (issue #422 T6): an unclean place of a script that compiles - an entry of IEagerScriptEngine.Errors with the
    /// Severity Hint (Warning: it fails when the line runs - T7), the Stage Analysis and a code of Skrypton (SKY2nn); it has no VBScript error number
    /// </summary>
    internal sealed class ScriptCodeHint : Error
    {
        internal const string HintSource = "Skrypton code analysis";

        internal ScriptCodeHint(string code, string description, int line, int column, int length, string text, IReadOnlyList<ScriptFix> fixes, ScriptDiagnosticSeverity severity = ScriptDiagnosticSeverity.Hint)
        {
            Code = code ?? throw new ArgumentNullException(nameof(code));
            Description = description ?? throw new ArgumentNullException(nameof(description));
            Line = line;
            Column = column;
            Length = length;
            Text = text ?? "";
            Fixes = fixes ?? Array.Empty<ScriptFix>();
            Severity = severity;
        }

        public int Number => 0;

        public string Source { get; private set; } = HintSource;

        public string Description { get; private set; }

        public string? HelpFile => null;

        public int HelpContext => 0;

        public string Text { get; private set; }

        public int Line { get; private set; }

        public int Column { get; private set; }

        public ScriptDiagnosticSeverity Severity { get; }

        public string Code { get; private set; }

        public int Length { get; private set; }

        public ScriptDiagnosticStage Stage => ScriptDiagnosticStage.Analysis;

        public IReadOnlyList<ScriptFix> Fixes { get; private set; }

        public void Clear()
        {
            Source = "";
            Description = "";
            Text = "";
            Line = 0;
            Column = 0;
            Length = 0;
            Code = "";
            Fixes = Array.Empty<ScriptFix>();
        }
    }
}
