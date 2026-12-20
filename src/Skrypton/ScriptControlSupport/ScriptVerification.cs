using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A verification session (issue #464 D13-A): one per editor session of a program. It lives in the verification domain of the engine's scenario
    /// and keeps what it can reuse there. Verify takes the parts of the program each time; it never emits or loads an assembly (D12-A) and always
    /// collects all the issues (ScriptVerificationMode.CollectAllIssues). Dispose it at the end of the editor session.
    /// </summary>
    public interface IScriptVerificationSession : IDisposable
    {
        /// <summary>
        /// The errors, warnings and hints of the program of the parts (D15-A): the parts are joined in their order into one program (D19-A), the
        /// positions are those in the parts. A block that is not closed in a part gives errors in that part only (F31). The same parts as the last
        /// call return its result without work.
        /// </summary>
        ScriptVerification Verify(IReadOnlyList<ScriptPart> parts);
    }

    /// <summary>
    /// A part of a program (issue #464 D15-A): the global script or a handler, VBScript as the host stores it, with the name the host gives it
    /// </summary>
    public sealed class ScriptPart
    {
        public ScriptPart(string name, string code)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
            Name = name;
            Code = code ?? throw new ArgumentNullException(nameof(code));
        }

        public string Name { get; }

        public string Code { get; }
    }

    /// <summary>
    /// The result of IScriptVerificationSession.Verify: the errors, warnings and hints by part, and the weight of the program (ScriptWeight) with how
    /// much of it was reused from the session rather than verified again
    /// </summary>
    public sealed class ScriptVerification
    {
        internal ScriptVerification(IReadOnlyList<ScriptPartError> errors, decimal weight, decimal reusedWeight)
        {
            Errors = errors;
            Weight = weight;
            ReusedWeight = reusedWeight;
        }

        /// <summary>
        /// By part (in the order of the parts), line and column - first those of no part (Part null)
        /// </summary>
        public IReadOnlyList<ScriptPartError> Errors { get; }

        /// <summary>
        /// The weight of the program: the sum of the weights of its parts (ScriptWeight)
        /// </summary>
        public decimal Weight { get; }

        /// <summary>
        /// The weight of the parts that were not verified again
        /// </summary>
        public decimal ReusedWeight { get; }

        internal object?[] ToValues() => new object?[] { Errors.Select(e => e.ToValues()).ToArray(), Weight, ReusedWeight };

        internal static ScriptVerification FromValues(object?[] values) =>
            new ScriptVerification(((object?[])values[0]!).Cast<object?[]>().Select(ScriptPartError.FromValues).ToArray(), (decimal)values[1]!, (decimal)values[2]!);
    }

    /// <summary>
    /// An error, warning or hint of a verification session (issue #464 D20-A): an Error with the part it is in - Line, Column and the edits of the
    /// Fixes are positions in that part. Part is null for an error of no part (Line 0).
    /// </summary>
    public sealed class ScriptPartError : Error
    {
        private ScriptPartError(string? part, object?[] values)
        {
            Part = part;
            Number = (int)values[0]!;
            Source = (string?)values[1] ?? "";
            Description = (string?)values[2] ?? "";
            HelpFile = (string?)values[3];
            HelpContext = (int)values[4]!;
            Text = (string?)values[5] ?? "";
            Line = (int)values[6]!;
            Column = (int)values[7]!;
            Severity = (ScriptDiagnosticSeverity)(int)values[8]!;
            Code = (string?)values[9] ?? "";
            Length = (int)values[10]!;
            Stage = (ScriptDiagnosticStage)(int)values[11]!;
            Fixes = ((object?[])values[12]!).Cast<object?[]>()
                .Select(fix => new ScriptFix((string)fix[0]!, (bool)fix[1]!, ((object?[])fix[2]!).Cast<object?[]>().Select(edit => new ScriptTextEdit((int)edit[0]!, (int)edit[1]!, (int)edit[2]!, (string)edit[3]!)).ToArray()))
                .ToArray();
        }

        /// <summary>
        /// The name of the part (ScriptPart.Name), null for an error of no part
        /// </summary>
        public string? Part { get; }

        public int Number { get; private set; }
        public string Source { get; private set; }
        public string Description { get; private set; }
        public string? HelpFile { get; private set; }
        public int HelpContext { get; private set; }
        public string Text { get; private set; }
        public int Line { get; private set; }
        public int Column { get; private set; }
        public ScriptDiagnosticSeverity Severity { get; private set; }
        public string Code { get; private set; }
        public int Length { get; private set; }
        public ScriptDiagnosticStage Stage { get; private set; }
        public IReadOnlyList<ScriptFix> Fixes { get; private set; }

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
            Severity = ScriptDiagnosticSeverity.Error;
            Code = "";
            Length = 0;
            Stage = ScriptDiagnosticStage.Unknown;
            Fixes = Array.Empty<ScriptFix>();
        }

        /// <summary>
        /// The error of a part at a line of the part (the error, its line and the lines of the edits of its fixes moved by lineOffset: the line of the
        /// program minus the line of the part) - a fix with an edit outside of the part is left out
        /// </summary>
        internal static ScriptPartError InPart(string? part, Error error, int lineOffset, int partLines, (int Column, int Length)? at = null)
        {
            object?[] values = ScriptDomainProtocol.ToValues(error);
            if (at is (int column, int length))
            {
                values[7] = column;
                values[10] = length;
            }
            if (part == null)
                return new ScriptPartError(null, values);
            values[6] = error.Line - lineOffset;
            values[12] = error.Fixes
                .Where(fix => fix.Edits.All(edit => (edit.Line - lineOffset >= 1) && (edit.Line - lineOffset <= partLines)))
                .Select(fix => new object?[] { fix.Title, fix.IsPreferred, fix.Edits.Select(edit => new object?[] { edit.Line - lineOffset, edit.Column, edit.Length, edit.NewText }).ToArray() })
                .ToArray();
            return new ScriptPartError(part, values);
        }

        internal object?[] ToValues() => new object?[] { Part, ScriptDomainProtocol.ToValues(this) };

        internal static ScriptPartError FromValues(object?[] values) => new ScriptPartError((string?)values[0], (object?[])values[1]!);
    }
}
