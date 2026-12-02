// Moved from the test project as-is; it was written without nullable reference type annotations
#nullable disable
// The members are bound by name from scripts (so they must stay instance members) and the names mirror the COM type library
#pragma warning disable CA1822, CA1008, CA1711, CA1716, CA1309, CA1859
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using System.Text.RegularExpressions;
using System.Globalization;
using System.Security.Authentication;

namespace Skrypton.RuntimeSupport.Components
{
    [SourceClassName("IRegExp2")] // TypeName(CreateObject("VBScript.RegExp")) is "IRegExp2" (as with Windows VBScript)
    [ComVisible(true)] // Required because .NET can auto‑implement IDispatch when (1):COM‑visible:true, (2): interface mode:AutoDispatch and (3): DISPID(0) & DISPIDs used
    [ClassInterface(ClassInterfaceType.AutoDispatch)]

    internal sealed class ScriptonVBScriptRegExp : IRegExp2
    {
        // =============================
        //   Fields stored VBScript-style
        // =============================
        private string _pattern = "";
        private bool _ignoreCase;
        private bool _global;      // In VBScript RegExp, Replace only replaces the first match unless you set Global = true.
        private bool _multiline;   // VBScript uses MultiLine flag
        private int _compare;          // 0 = Binary; 1 = Text (culture-aware)


        // =============================
        //      Properties
        // =============================

        public string Pattern
        {
            get => _pattern;
            set => _pattern = value ?? "";
        }

        public bool IgnoreCase
        {
            get => _ignoreCase;
            set => _ignoreCase = value;
        }

        public bool Global
        {
            get => _global;
            set => _global = value;
        }

        /// <summary>
        /// Multiline (IRegExp2): a Boolean, as Global and IgnoreCase (False by default)
        /// </summary>
        public bool Multiline
        {
            get => _multiline;
            set => _multiline = value;
        }

        public int Compare
        {
            get => _compare;
            set => _compare = value;
        }

        // =============================
        //     Core Method: Build Regex
        // =============================
        private Regex BuildRegex()
        {
            // The pattern as VBScript reads it (JScript regular expressions: ASCII \d \w \s, $ and ^ with CR / LF, the errors 5017 - 5021) - issue #245
            var opts = RegexOptions.CultureInvariant;
            if (_ignoreCase)
                opts |= RegexOptions.IgnoreCase;
            string pattern = VBScriptRegexPattern.ToDotNetPattern(_pattern, _multiline);
            try
            {
                return new Regex(pattern, opts);
            }
            catch (ArgumentException e)
            {
                throw new CustomException(5017, VBScriptErrorInfo.RuntimeErrorSource, VBScriptErrorInfo.StandardDescription(5017) + ": " + e.Message);
            }
        }

        // =============================
        //     VBScript: Test()
        // =============================
        public bool Test(string input)
        {
            return BuildRegex().IsMatch(input ?? "");
        }

        // =============================
        //   VBScript: Execute()
        // =============================
        public IMatchCollection Execute(string input)
        {
            if (input == null)
                input = "";

            // Global False (the default): only the first match, as VBScript (Test and Replace also stop at the first one)
            Regex regex = BuildRegex();
            if (_global)
                return new MyMatchCollection(regex.Matches(input).Cast<Match>().ToList());
            Match first = regex.Match(input);
            return new MyMatchCollection(first.Success ? new List<Match> { first } : new List<Match>());
        }

        // =============================
        //   VBScript: Replace()
        // =============================
        public string Replace(string input, string replacement)
        {
            if (input == null)
                input = "";
            if (replacement == null)
                replacement = "";

            var regex = BuildRegex();

            // $0 is the text "$0", $& the match (issue #245)
            replacement = VBScriptRegexPattern.ToDotNetReplacement(replacement, VBScriptRegexPattern.CountCapturingGroups(_pattern));
            return regex.Replace(input, replacement, _global ? -1 : 1);
        }
    }
    [SourceClassName("IMatch2")]
    [ComVisible(true)]
    internal sealed class MyMatch : IMatch
    {
        private readonly Match _m;

        public MyMatch(Match m) => _m = m;

        [DispId(0)]
        [IsDefault]
        public string Value => _m.Value;
        public int FirstIndex => _m.Index;
        public int Length => _m.Length;
        public ISubMatches SubMatches => new MySubMatches(_m);
    }

    [SourceClassName("IMatchCollection2")]
    [ComVisible(true)]
    internal sealed class MyMatchCollection : IMatchCollection
    {
        private readonly IReadOnlyList<Match> _matches;

        public MyMatchCollection(IReadOnlyList<Match> matches)
            => _matches = matches;

        public int Count => _matches.Count;

        /// <summary>
        /// The default member: matches(i)
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public IMatch this[int index] => ((index >= 0) && (index < _matches.Count)) ? new MyMatch(_matches[index]) : throw new InvalidProcedureCallOrArgumentException("Item"); // error 5 (issue #245)

        public System.Collections.IEnumerator GetEnumerator()
        {
            foreach (Match m in _matches)
                yield return new MyMatch(m);
        }
    }

    [SourceClassName("ISubMatches")]
    [ComVisible(true)]
    internal sealed class MySubMatches : ISubMatches
    {
        private readonly GroupCollection _groups;

        public MySubMatches(Match m) => _groups = m.Groups;

        public int Count => Math.Max(0, _groups.Count - 1);

        // An optional group that did not take part in the match is Empty (as with Windows VBScript), not an empty string
        [DispId(0)]
        [IsDefault]
        public object this[int index] => _groups[index + 1].Success ? _groups[index + 1].Value : null;

        public System.Collections.IEnumerator GetEnumerator()
        {
            for (int i = 1; i < _groups.Count; i++)
                yield return _groups[i].Value;
        }
    }

    public enum RegExpFlags
    {
        // VBScript uses Boolean properties instead of a single flag enum.
        // This enum is left empty intentionally.
    }

    //[ComImport]
    //[Guid("3F4DACA3-160D-11D2-A8E9-00104B365C9F")]
    //[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRegExp
    {
        // Properties
        string Pattern { get; set; }
        bool IgnoreCase { get; set; }
        bool Global { get; set; }

        // Methods
        bool Test(string input);
        IMatchCollection Execute(string input);
        string Replace(string input, string replacement);
    }

    //[ComImport]
    //[Guid("3F4DACA4-160D-11D2-A8E9-00104B365C9F")]
    //[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRegExp2 : IRegExp
    {
        //// Basic settings
        //string Pattern { get; set; }
        //bool IgnoreCase { get; set; }
        //bool Global { get; set; }

        // New in IRegExp2
        bool Multiline { get; set; }
        int Compare { get; set; }

        // Methods
        //bool Test(string input);
        //IMatchCollection Execute(string input);
        //string Replace(string input, string replacement);
    }
    //[ComImport]
    //[Guid("3F4DACA1-160D-11D2-A8E9-00104B365C9F")]
    //[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IMatch
    {
        string Value { get; }
        int FirstIndex { get; }
        int Length { get; }
        ISubMatches SubMatches { get; }
    }

    //[ComImport]
    //[Guid("3F4DACA0-160D-11D2-A8E9-00104B365C9F")]
    //[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IMatchCollection
    {
        int Count { get; }
        IMatch this[int index] { get; }
        System.Collections.IEnumerator GetEnumerator();
    }

    //[ComImport]
    //[Guid("3F4DACA2-160D-11D2-A8E9-00104B365C9F")]
    //[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface ISubMatches
    {
        int Count { get; }
        object this[int index] { get; }
        System.Collections.IEnumerator GetEnumerator();
    }
}
