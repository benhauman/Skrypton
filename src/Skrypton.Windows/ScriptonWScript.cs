// The members are bound by name from scripts, so they must be instance members with the names of the Windows Script Host (Arguments,
// TextStream, ..)
#pragma warning disable CA1822, CA1716, CA1720, CA1710, CA1711
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.Windows
{
    /// <summary>
    /// The WScript object of the Windows Script Host for scripts run by ScriptonScriptRunner (as with cscript.exe): Echo, Arguments, Quit, Sleep,
    /// StdIn / StdOut / StdErr, CreateObject, GetObject, ConnectObject / DisconnectObject and the script and host names
    /// </summary>
    [VBScriptTypeName("Object")] // TypeName(WScript) (as with Windows Script Host)
    [ReceivesNothing] // Echo Nothing is error 13, as Windows Script Host (issue #288)
    public sealed class ScriptonWScript
    {
        private readonly Func<string, object> _createObject;
        private readonly Func<string, string, object> _getObject;
        private readonly Func<object?, object?> _toEchoValue;

        public ScriptonWScript(string scriptFullName, IReadOnlyList<string> arguments, TextWriter standardOutput, TextWriter standardError, TextReader standardInput, Func<string, object> createObject, Func<string, string, object> getObject, Func<object?, object?> toEchoValue)
        {
            ScriptFullName = scriptFullName ?? throw new ArgumentNullException(nameof(scriptFullName));
            StdOut = new ScriptonWScriptTextStream(standardOutput ?? throw new ArgumentNullException(nameof(standardOutput)), null);
            Arguments = new ScriptonWScriptArguments(arguments ?? throw new ArgumentNullException(nameof(arguments)), System.IO.Path.GetFileName(scriptFullName), StdOut);
            StdErr = new ScriptonWScriptTextStream(standardError ?? throw new ArgumentNullException(nameof(standardError)), null);
            StdIn = new ScriptonWScriptTextStream(null, standardInput ?? throw new ArgumentNullException(nameof(standardInput)));
            _createObject = createObject ?? throw new ArgumentNullException(nameof(createObject));
            _getObject = getObject ?? throw new ArgumentNullException(nameof(getObject));
            _toEchoValue = toEchoValue ?? throw new ArgumentNullException(nameof(toEchoValue));
        }

        public string Name => "Windows Script Host";

        public string Version => "5.812";

        /// <summary>
        /// The build number of Windows Script Host: the last part of the file version of the system's cscript.exe (as Windows; 0 if there is none)
        /// </summary>
        public int BuildVersion
        {
            get
            {
                string cscript = System.IO.Path.Combine(Environment.SystemDirectory, "cscript.exe");
                return File.Exists(cscript) ? System.Diagnostics.FileVersionInfo.GetVersionInfo(cscript).FilePrivatePart : 0;
            }
        }

        public string FullName => Assembly.GetEntryAssembly()?.Location ?? "";

        public string Path => System.IO.Path.GetDirectoryName(FullName) ?? "";

        public string ScriptFullName { get; }

        public string ScriptName => System.IO.Path.GetFileName(ScriptFullName);

        public bool Interactive { get; set; } = true;

        public int Timeout { get; set; }

        public ScriptonWScriptArguments Arguments { get; }

        public ScriptonWScriptTextStream StdOut { get; }

        public ScriptonWScriptTextStream StdErr { get; }

        public ScriptonWScriptTextStream StdIn { get; }

        /// <summary>
        /// Echo [Arg1] [,Arg2] .. - the values separated by spaces, on a line of their own
        /// </summary>
        public void Echo() => StdOut.EchoLine("");
        public void Echo(object? a) => EchoValues(a);
        public void Echo(object? a, object? b) => EchoValues(a, b);
        public void Echo(object? a, object? b, object? c) => EchoValues(a, b, c);
        public void Echo(object? a, object? b, object? c, object? d) => EchoValues(a, b, c, d);
        public void Echo(object? a, object? b, object? c, object? d, object? e) => EchoValues(a, b, c, d, e);
        public void Echo(object? a, object? b, object? c, object? d, object? e, object? f) => EchoValues(a, b, c, d, e, f);
        public void Echo(object? a, object? b, object? c, object? d, object? e, object? f, object? g) => EchoValues(a, b, c, d, e, f, g);
        public void Echo(object? a, object? b, object? c, object? d, object? e, object? f, object? g, object? h) => EchoValues(a, b, c, d, e, f, g, h);

        private void EchoValues(params object?[] values)
        {
            // Nothing is not a value: error 13, as Windows Script Host (issue #288) - it wrote an empty line
            if (values.Any(value => (value is ScriptDispatchWrapper nothing) && (nothing.WrappedObject == null)))
                throw new TypeMismatchException("Nothing in Echo"); // no name, as Windows Script Host
            StdOut.EchoLine(string.Join(" ", values.Select(value => ToEchoText(_toEchoValue(value)))));
        }

        /// <summary>
        /// A value as WScript.Echo writes it: as StdOut.Write, but a Boolean is -1 / 0 and Null is "null" (as with Windows Script Host - issue #119),
        /// and only up to its first Chr(0) (issue #152)
        /// </summary>
        internal static string ToEchoText(object? value)
        {
            switch (value)
            {
                case bool boolean:
                    return boolean ? "-1" : "0";
                case DBNull _:
                    return "null";
                default:
                    string text = ToText(value);
                    int end = text.IndexOf('\0');
                    return (end < 0) ? text : text.Substring(0, end);
            }
        }

        /// <summary>
        /// Quit [ExitCode] - ends the script
        /// </summary>
        public void Quit() => throw new ScriptQuitException(0);

        public void Quit(object? exitCode) => throw new ScriptQuitException((exitCode == null) ? 0 : Convert.ToInt32(exitCode, CultureInfo.InvariantCulture));

        public void Sleep(object milliseconds) => Thread.Sleep(Convert.ToInt32(milliseconds, CultureInfo.InvariantCulture));

        public object CreateObject(string progId) => _createObject(progId);

        /// <summary>
        /// CreateObject(ProgID, Prefix) - the events of the object call the procedures Prefix + event name of the script (Sub cn_ConnectComplete
        /// ..; events without a procedure are not raised); an object without events is 0x80020009 "Could not connect object.", as Windows Script
        /// Host. The built-in objects with events: ADODB.Connection, ADODB.Recordset.
        /// </summary>
        public object CreateObject(string progId, string prefix)
        {
            object instance = _createObject(progId);
            if (!string.IsNullOrEmpty(prefix) && !Skrypton.RuntimeSupport.ScriptEvents.Connect(instance, prefix))
                throw Skrypton.RuntimeSupport.ScriptEvents.CouldNotConnect();
            return instance;
        }

        /// <summary>
        /// ConnectObject(Object, Prefix) - as CreateObject(ProgID, Prefix) for an object that exists. As Windows Script Host: Nothing is error 5,
        /// a value that is not an object 13, an object whose events WSH cannot find 0x80020009 "Could not connect object." - also the ADODB
        /// objects (they have no IProvideClassInfo; CreateObject(ProgID, Prefix) connects them).
        /// </summary>
        public void ConnectObject(object? obj, string prefix) => ScriptEvents.ConnectObject(obj, prefix);

        /// <summary>
        /// DisconnectObject(Object) - its events no longer call the procedures of the script (nothing for an object that is not connected).
        /// Nothing is 0x80004003 (E_POINTER), a value that is not an object 13, as Windows Script Host.
        /// </summary>
        public void DisconnectObject(object? obj) => ScriptEvents.DisconnectObject(obj);

        public object GetObject(string pathName) => _getObject(pathName, "");

        public object GetObject(string pathName, string progId) => _getObject(pathName, progId);

        internal static string ToText(object? value)
        {
            switch (value)
            {
                case null:
                    return "";
                case DBNull _:
                    return "Null";
                case bool boolean:
                    return boolean ? "True" : "False";
                case DateTime date:
                    return (date.TimeOfDay == TimeSpan.Zero) ? date.ToString("d", CultureInfo.CurrentCulture) : ((date.Date == new DateTime(1899, 12, 30)) ? date.ToString("T", CultureInfo.CurrentCulture) : date.ToString("G", CultureInfo.CurrentCulture));
                // 15 significant digits of a Double and 7 of a Single, as VBScript converts them to text (1 / 3 is 0.333333333333333 - issue #119)
                case double _:
                case float _:
                case decimal _:
                    return VBScriptNumberText.TryFormat(value, CultureInfo.CurrentCulture)!; // 0.00001, not 1E-05 (issue #234)
                case IFormattable formattable:
                    return formattable.ToString(null, CultureInfo.CurrentCulture);
                default:
                    return value.ToString() ?? "";
            }
        }
    }

    /// <summary>
    /// WScript.Arguments - Item(i) (0-based, the default member), Count, Length, Named, Unnamed, ShowUsage
    /// </summary>
    [DefaultMember("Item")]
    [System.Runtime.InteropServices.ComVisible(true)] // the binder follows DefaultMember for COM visible types (WScript.Arguments(0))
    [VBScriptTypeName("Object")] // TypeName(WScript.Arguments) (as with Windows Script Host)
    public sealed class ScriptonWScriptArguments : IEnumerable<string>
    {
        private readonly IReadOnlyList<string> _arguments;
        private readonly string _scriptName;
        private readonly ScriptonWScriptTextStream _output;

        public ScriptonWScriptArguments(IReadOnlyList<string> arguments, string scriptName, ScriptonWScriptTextStream output)
        {
            _arguments = arguments ?? throw new ArgumentNullException(nameof(arguments));
            _scriptName = scriptName ?? throw new ArgumentNullException(nameof(scriptName));
            _output = output ?? throw new ArgumentNullException(nameof(output));
            Named = new ScriptonWScriptNamedArguments(_arguments.Where(IsNamed).Select(ToNamed).ToList());
            Unnamed = new ScriptonWScriptUnnamedArguments(_arguments.Where(a => !IsNamed(a)).ToList());
        }

        public string Item(object index) => _arguments[Index(index, _arguments.Count, "WScript.Arguments")];

        public int Count() => _arguments.Count;

        public int Length => _arguments.Count;

        /// <summary>
        /// The arguments "/name", "/name:value", "/name+", "/name-" (as Windows Script Host: "/q" is Empty, "/e:" "", "/f+" True, "/g-" False,
        /// "/h:x:y" "x:y")
        /// </summary>
        public ScriptonWScriptNamedArguments Named { get; }

        /// <summary>
        /// The arguments that do not start with "/" (also "-c:3"), in their order
        /// </summary>
        public ScriptonWScriptUnnamedArguments Unnamed { get; }

        /// <summary>
        /// Writes the usage of the script - for a .vbs (no .wsf &lt;runtime&gt; element) "Usage: name.vbs", as Windows Script Host
        /// </summary>
        public void ShowUsage() => _output.EchoLine("Usage: " + _scriptName); // as Echo, it does not count in StdOut.Line

        public IEnumerator<string> GetEnumerator() => _arguments.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        internal static int Index(object index, int count, string collection)
        {
            if ((index is string text) && !double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out _))
                throw new TypeMismatchException(collection); // a name is not an index (error 13, as Windows Script Host)
            int i = Convert.ToInt32(index, CultureInfo.CurrentCulture);
            if ((i < 0) || (i >= count))
                throw new SubscriptOutOfRangeException(collection);
            return i;
        }

        private static bool IsNamed(string argument) => argument.StartsWith("/", StringComparison.Ordinal) && (argument.Length > 1);

        private static KeyValuePair<string, object?> ToNamed(string argument)
        {
            string text = argument.Substring(1);
            int colon = text.IndexOf(':');
            if (colon >= 0)
                return new KeyValuePair<string, object?>(text.Substring(0, colon), text.Substring(colon + 1));
            if (text.EndsWith("+", StringComparison.Ordinal))
                return new KeyValuePair<string, object?>(text.Substring(0, text.Length - 1), true);
            if (text.EndsWith("-", StringComparison.Ordinal))
                return new KeyValuePair<string, object?>(text.Substring(0, text.Length - 1), false);
            return new KeyValuePair<string, object?>(text, null);
        }
    }

    /// <summary>
    /// WScript.Arguments.Named - Item(name) (the default member; not case-sensitive, the first of the name; Empty for a name that is not there),
    /// Exists, Count, Length; For Each lists the names (also twice for a name given twice), as Windows Script Host
    /// </summary>
    [DefaultMember("Item")]
    [System.Runtime.InteropServices.ComVisible(true)]
    [VBScriptTypeName("Object")]
    public sealed class ScriptonWScriptNamedArguments : IEnumerable<string>
    {
        private readonly IReadOnlyList<KeyValuePair<string, object?>> _arguments;

        public ScriptonWScriptNamedArguments(IReadOnlyList<KeyValuePair<string, object?>> arguments)
        {
            _arguments = arguments ?? throw new ArgumentNullException(nameof(arguments));
        }

        public object? Item(object? name)
        {
            string key = Convert.ToString(name, CultureInfo.InvariantCulture) ?? "";
            return _arguments.FirstOrDefault(a => string.Equals(a.Key, key, StringComparison.OrdinalIgnoreCase)).Value;
        }

        public bool Exists(object? name)
        {
            string key = Convert.ToString(name, CultureInfo.InvariantCulture) ?? "";
            return _arguments.Any(a => string.Equals(a.Key, key, StringComparison.OrdinalIgnoreCase));
        }

        public int Count() => _arguments.Count;

        public int Length => _arguments.Count;

        public IEnumerator<string> GetEnumerator() => _arguments.Select(a => a.Key).GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>
    /// WScript.Arguments.Unnamed - Item(i) (0-based, the default member), Count, Length; For Each lists them
    /// </summary>
    [DefaultMember("Item")]
    [System.Runtime.InteropServices.ComVisible(true)]
    [VBScriptTypeName("Object")]
    public sealed class ScriptonWScriptUnnamedArguments : IEnumerable<string>
    {
        private readonly IReadOnlyList<string> _arguments;

        public ScriptonWScriptUnnamedArguments(IReadOnlyList<string> arguments)
        {
            _arguments = arguments ?? throw new ArgumentNullException(nameof(arguments));
        }

        public string Item(object index) => _arguments[ScriptonWScriptArguments.Index(index, _arguments.Count, "WScript.Arguments.Unnamed")];

        public int Count() => _arguments.Count;

        public int Length => _arguments.Count;

        public IEnumerator<string> GetEnumerator() => _arguments.GetEnumerator();

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>
    /// WScript.StdOut / StdErr (Write, WriteLine, WriteBlankLines) and WScript.StdIn (Read, ReadLine, ReadAll, Skip, SkipLine, AtEndOfLine,
    /// AtEndOfStream); Line and Column count what was written or read (1-based, as Windows Script Host)
    /// </summary>
    [VBScriptTypeName("TextStream")] // TypeName(WScript.StdOut) (as with Windows Script Host)
    public sealed class ScriptonWScriptTextStream
    {
        private readonly TextWriter? _writer;
        private readonly TextReader? _reader;

        public ScriptonWScriptTextStream(TextWriter? writer, TextReader? reader)
        {
            _writer = writer;
            _reader = reader;
        }

        public int Line { get; private set; } = 1;

        public int Column { get; private set; } = 1;

        private TextWriter Writer => _writer ?? throw new InvalidOperationException("Bad file mode (the stream is for reading)");

        private TextReader Reader => _reader ?? throw new InvalidOperationException("Bad file mode (the stream is for writing)");

        public void Write(object? text) => Written(ScriptonWScript.ToText(text));

        public void WriteLine() => Written(Environment.NewLine);

        public void WriteLine(object? text) => Written(ScriptonWScript.ToText(text) + Environment.NewLine);

        public void WriteBlankLines(object lines)
        {
            for (int i = Convert.ToInt32(lines, CultureInfo.InvariantCulture); i > 0; i--)
                WriteLine();
        }

        public string Read(object characters)
        {
            var buffer = new char[Convert.ToInt32(characters, CultureInfo.InvariantCulture)];
            int read = Reader.Read(buffer, 0, buffer.Length);
            return Counted(new string(buffer, 0, read));
        }

        public string ReadLine()
        {
            string? line = Reader.ReadLine();
            if (line != null)
            {
                Counted(line);
                Line++;
                Column = 1;
            }
            return line ?? "";
        }

        public string ReadAll() => Counted(Reader.ReadToEnd());

        public void Skip(object characters) => Read(characters);

        public void SkipLine() => ReadLine();

        public bool AtEndOfLine
        {
            get
            {
                int next = Reader.Peek();
                return (next < 0) || (next == '\r') || (next == '\n');
            }
        }

        public bool AtEndOfStream => Reader.Peek() < 0;

        public void Close()
        {
            _writer?.Flush();
        }

        /// <summary>
        /// A line of WScript.Echo: as Windows Script Host it does not count in Line / Column of StdOut
        /// </summary>
        internal void EchoLine(string text) => Writer.WriteLine(text);

        private void Written(string text)
        {
            Writer.Write(text);
            Counted(text);
        }

        // a line feed starts a new line; a carriage return is not a column
        private string Counted(string text)
        {
            foreach (char c in text)
            {
                if (c == '\n')
                {
                    Line++;
                    Column = 1;
                }
                else if (c != '\r')
                {
                    Column++;
                }
            }
            return text;
        }
    }
}
