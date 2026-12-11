using System;
using System.Collections.Generic;
using System.Linq;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A fix of an Error (issue #422 T3d): text edits of the script that a script editor can preview, apply ("fix") or apply without asking
    /// ("auto fix" - only an IsPreferred fix). Skrypton only proposes it; the editor applies it and verifies the script again.
    /// </summary>
    public sealed class ScriptFix
    {
        public ScriptFix(string title, bool isPreferred, IReadOnlyList<ScriptTextEdit> edits)
        {
            Title = title ?? throw new ArgumentNullException(nameof(title));
            IsPreferred = isPreferred;
            Edits = (edits ?? throw new ArgumentNullException(nameof(edits))).ToArray();
        }

        /// <summary>
        /// What the fix does, for the editor ("Remove the space: oMailRequest")
        /// </summary>
        public string Title { get; }

        /// <summary>
        /// Whether it is the one obvious fix - an editor may apply it without asking ("auto fix", "fix all")
        /// </summary>
        public bool IsPreferred { get; }

        /// <summary>
        /// The edits of the script, applied together (they do not overlap)
        /// </summary>
        public IReadOnlyList<ScriptTextEdit> Edits { get; }
    }
}
