using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The fixes that Skrypton proposes for an error of the script (issue #422 T3d) - from what the parser or the translator recorded on the exception
    /// and the names of the script:
    /// <list type="bullet">
    /// <item>a name with a space in it (Set oMa ilRequest = .., x = s essi on(..)): remove the space - offered when the joined name is used elsewhere
    /// in the script, preferred then</item>
    /// <item>Variable is undefined (Option Explicit): the declared name that is closest (preferred when there is exactly one), or a Dim before the line</item>
    /// <item>an empty last argument (x = f(1, )): remove the comma - not preferred, an argument may be missing instead</item>
    /// </list>
    /// </summary>
    internal static class ScriptFixes
    {
        /// <summary>
        /// The Data key of a name with spaces in it: int[] { start column, end column } (0-based, end exclusive) on the line of the error
        /// </summary>
        internal const string SplitNameDataKey = "Skrypton.SplitName";

        /// <summary>
        /// The Data key of the names that are not declared (Option Explicit): string[] - they are no fix of each other (issue #464 F35)
        /// </summary>
        internal const string UndefinedNamesDataKey = "Skrypton.UndefinedNames";

        private static readonly Regex StringLiteral = new Regex("\"(?:[^\"]|\"\")*\"", RegexOptions.CultureInvariant);
        private static readonly Regex Identifier = new Regex(@"(?<![\w\[])[A-Za-z][A-Za-z0-9_]*", RegexOptions.CultureInvariant);

        internal static IReadOnlyList<ScriptFix> For(Exception error, string? scriptContent, int line, int column)
        {
            if (string.IsNullOrEmpty(scriptContent) || (line < 1))
                return Array.Empty<ScriptFix>();
            string[] lines = scriptContent!.Replace("\r\n", "\n").Split('\n');
            if (line > lines.Length)
                return Array.Empty<ScriptFix>();
            List<ScriptFix> fixes = new List<ScriptFix>();
            if ((error.Data[SplitNameDataKey] is int[] range) && (range.Length == 2) && (range[0] >= 0) && (range[1] <= lines[line - 1].Length) && (range[0] < range[1]))
                AddJoinFix(fixes, lines, line, range[0], range[1]);
            if ((error.Data[Skrypton.LegacyParser.CodeBlocks.Handlers.StatementHandler.EmptyArgumentDataKey] is int[] comma) && (comma.Length == 2) && (comma[0] >= 0) && (comma[1] <= lines[line - 1].Length) && (comma[0] < comma[1]))
                fixes.Add(new ScriptFix("Remove the empty last argument", isPreferred: false, new[] { new ScriptTextEdit(line, comma[0], comma[1] - comma[0], "") })); // issue #422 T4
            if ((error is Skrypton.RuntimeSupport.Exceptions.VariableIsUndefinedException undefined) && (undefined.HostTarget != null))
                AddUndefinedVariableFixes(fixes, lines, line, column, undefined.HostTarget, (error.Data[UndefinedNamesDataKey] as string[]) ?? Array.Empty<string>());
            return fixes;
        }

        private static void AddJoinFix(List<ScriptFix> fixes, string[] lines, int line, int start, int end)
        {
            string joined = Regex.Replace(lines[line - 1].Substring(start, end - start), @"\s+", "");
            // only a name that the script uses elsewhere - "x = a b" may as well be "x = a + b"
            if (!NamesOfTheScript(lines).Contains(joined))
                return;
            fixes.Add(new ScriptFix("Remove the space: " + joined, isPreferred: true, new[] { new ScriptTextEdit(line, start, end - start, joined) }));
        }

        private static void AddUndefinedVariableFixes(List<ScriptFix> fixes, string[] lines, int line, int column, string name, string[] undefinedNames)
        {
            string text = lines[line - 1];
            // the error is at the statement (as cscript): the name is the first one on the line from there
            Match at = new Regex(@"(?<![\w])" + Regex.Escape(name) + @"(?![\w])",RegexOptions.IgnoreCase | RegexOptions.CultureInvariant).Match(text, Math.Max(0, Math.Min(column, text.Length)));
            if (!at.Success)
                return;
            column = at.Index;
            // the closest name of the script - a typing error (oMailRequestXXX for oMailRequest): at most a quarter of the name differs
            int maximumDistance = Math.Max(1, name.Length / 4);
            var candidates = NamesOfTheScript(lines)
                .Where(candidate => !string.Equals(candidate, name, StringComparison.OrdinalIgnoreCase))
                .Where(candidate => !undefinedNames.Contains(candidate, StringComparer.OrdinalIgnoreCase)) // a name that is not declared either is no fix (issue #464 F35)
                .Select(candidate => new { Name = candidate, Distance = Distance(candidate.ToUpperInvariant(), name.ToUpperInvariant()) })
                .Where(candidate => candidate.Distance <= maximumDistance)
                .OrderBy(candidate => candidate.Distance)
                .ThenBy(candidate => candidate.Name, StringComparer.OrdinalIgnoreCase)
                .ToArray();
            bool oneClosest = (candidates.Length > 0) && ((candidates.Length == 1) || (candidates[1].Distance > candidates[0].Distance));
            foreach (var candidate in candidates.Take(3))
                fixes.Add(new ScriptFix("Use " + candidate.Name, isPreferred: oneClosest && (candidate == candidates[0]), new[] { new ScriptTextEdit(line, column, name.Length, candidate.Name) }));
            // or declare it: a Dim with the indentation of the line, before it
            string indentation = text.Substring(0, text.Length - text.TrimStart().Length);
            fixes.Add(new ScriptFix("Declare " + name + " with Dim", isPreferred: false, new[] { new ScriptTextEdit(line, 0, 0, indentation + "Dim " + name + "\r\n") }));
        }

        /// <summary>
        /// The names of the script (case-insensitive): the identifiers outside of strings and comments
        /// </summary>
        private static HashSet<string> NamesOfTheScript(string[] lines)
        {
            HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string line in lines)
            {
                string code = StringLiteral.Replace(line, "\"\"");
                int comment = code.IndexOf('\'');
                if (comment >= 0)
                    code = code.Substring(0, comment);
                foreach (Match match in Identifier.Matches(code))
                    names.Add(match.Value);
            }
            return names;
        }

        /// <summary>
        /// The Levenshtein distance of two names
        /// </summary>
        private static int Distance(string a, string b)
        {
            int[] previous = Enumerable.Range(0, b.Length + 1).ToArray();
            for (int i = 1; i <= a.Length; i++)
            {
                int[] current = new int[b.Length + 1];
                current[0] = i;
                for (int j = 1; j <= b.Length; j++)
                    current[j] = Math.Min(Math.Min(current[j - 1] + 1, previous[j] + 1), previous[j - 1] + ((a[i - 1] == b[j - 1]) ? 0 : 1));
                previous = current;
            }
            return previous[b.Length];
        }
    }
}
