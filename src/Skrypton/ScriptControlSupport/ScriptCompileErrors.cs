using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The errors, warnings and hints of a compilation of a script (issues #409, #422): the error (Error), the further errors of a verification
    /// (CollectAllIssues) and the hints of the code analysis - of an EagerScriptEngine and of a verification session (issue #464), which report the same
    /// </summary>
    internal sealed class ScriptCompileErrors
    {
        /// <summary>
        /// The most errors of the script that CompileCode reports (issue #409)
        /// </summary>
        internal const int MaximumCompileErrors = 20;

        private readonly List<Error> _furtherErrors = new List<Error>();
        private readonly List<Error> _hints = new List<Error>();

        /// <summary>
        /// The first error (Number 0: none)
        /// </summary>
        internal ScriptControlError Error { get; } = new ScriptControlError();

        /// <summary>
        /// The error, the further errors and the hints, by line and column - no hint on a line with an error: its statements are unclear ("f 1, 2 3" -
        /// not a call with two arguments)
        /// </summary>
        internal IReadOnlyList<Error> All
        {
            get
            {
                Error[] errors = (Error.Number == 0) ? Array.Empty<Error>() : new Error[] { Error }.Concat(_furtherErrors).ToArray();
                HashSet<int> linesWithErrors = new HashSet<int>(errors.Select(e => e.Line));
                return errors.Concat(_hints.Where(h => !linesWithErrors.Contains(h.Line))).OrderBy(e => e.Line).ThenBy(e => e.Column).ToList();
            }
        }

        internal void Clear()
        {
            Error.Clear();
            _furtherErrors.Clear();
            _hints.Clear();
        }

        internal void AddHints(IEnumerable<Error> hints) => _hints.AddRange(hints);

        /// <summary>
        /// The errors after the first one (Error): the translation records the errors that it can go on after (issue #422 T3c) - they come with the
        /// first one; after a fatal error the script is translated again without the line of that error (an empty line - the lines keep their
        /// numbers) until it translates or MaximumCompileErrors are found. The errors come in the order the parser meets them; a fatal error on a line
        /// that has an error already, or without a line, ends the search. Only the translation runs (no compilation, no assembly): translate raises the
        /// error of a code, as the first one was raised.
        /// </summary>
        internal void CollectFurtherErrors(Exception first, string code, Action<string> translate)
        {
            string[] lines = code.Replace("\r\n", "\n").Split('\n');
            int fatalLine = AddFurtherErrors(first, code);
            if (first is CompilationFailedException)
                return; // an error of the C# compiler: the whole script translated, without the line it translates again (issue #464)
            while ((fatalLine > 0) && (fatalLine <= lines.Length) && (_furtherErrors.Count + 1 < MaximumCompileErrors))
            {
                lines[fatalLine - 1] = "";
                string changed = string.Join("\r\n", lines);
                try
                {
                    translate(changed);
                    return; // the rest translates
                }
                catch (Exception e) when (!(e is OutOfMemoryException)) // the translation raises the error of the script as various exceptions
                {
                    int known = _furtherErrors.Count;
                    int nextFatalLine = AddFurtherErrors(e, changed);
                    if ((_furtherErrors.Count == known) || (nextFatalLine == fatalLine))
                        return;
                    fatalLine = nextFatalLine;
                }
            }
        }

        /// <summary>
        /// Add the errors of a translation (the raised one and the ones recorded with it) that are not known yet - the line of its fatal error (one
        /// that the translation could not go on after), 0 if there is none
        /// </summary>
        private int AddFurtherErrors(Exception raised, string code)
        {
            int fatalLine = 0;
            foreach (Exception error in Skrypton.LegacyParser.RecoverableCompilationErrors.AllOf(raised))
            {
                ScriptControlError entry = new ScriptControlError();
                entry.SetFrom(error, null, null, code);
                if (!Skrypton.LegacyParser.RecoverableCompilationErrors.IsRecoverable(error))
                    fatalLine = entry.Line;
                bool known = new[] { Error }.Concat(_furtherErrors).Any(e => (e.Line == entry.Line) && (e.Column == entry.Column) && (e.Number == entry.Number) && (e.Description == entry.Description)); // two undefined variables of one statement are two errors (issue #464)
                if (!known && (_furtherErrors.Count + 1 < MaximumCompileErrors))
                    _furtherErrors.Add(entry);
            }
            return fatalLine;
        }
    }
}
