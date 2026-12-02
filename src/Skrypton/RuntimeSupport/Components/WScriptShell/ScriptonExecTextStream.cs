// The members are bound by name from scripts, so they must be instance members
#pragma warning disable CA1822
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// WshScriptExec.StdIn / StdOut / StdErr of an application that runs (IHostProcessExecHostService): a TextStream that writes to its standard
    /// input or reads its output while it runs - reading waits for the output (AtEndOfStream: until there is a character or the output ends), as
    /// WSH. Reading the input or writing the output is 54 Bad file mode; a stream that was closed is 91; writing to an application that has
    /// ended is 0x800700E8 (verified with cscript).
    /// </summary>
    [SourceClassName("TextStream")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonExecTextStream : ScriptonIReflectOnClrType
    {
        private TextReader? _reader;
        private TextWriter? _writer;
        private readonly bool _isWriter;
        private readonly Func<bool>? _hasEnded;
        private int _peek = NotPeeked;
        private const int NotPeeked = -2;

        private ScriptonExecTextStream(TextReader? reader, TextWriter? writer, Func<bool>? hasEnded) : base(typeof(ScriptonExecTextStream))
        {
            _hasEnded = hasEnded;
            _reader = reader;
            _writer = writer;
            _isWriter = writer != null;
        }

        internal static ScriptonExecTextStream ForReading(TextReader reader) => new ScriptonExecTextStream(reader ?? throw new ArgumentNullException(nameof(reader)), null, null);

        /// <param name="hasEnded">whether the application has ended: writing to it is then 0x800700E8 (.NET Framework does not report the closed pipe)</param>
        internal static ScriptonExecTextStream ForWriting(TextWriter writer, Func<bool>? hasEnded = null) => new ScriptonExecTextStream(null, writer ?? throw new ArgumentNullException(nameof(writer)), hasEnded);

        [DispId(-529)] public int Line { get; private set; } = 1;

        [DispId(-530)] public int Column { get; private set; } = 1;

        [DispId(10002)] public bool AtEndOfStream => Peek() == -1;

        [DispId(10003)]
        public bool AtEndOfLine
        {
            get
            {
                int next = Peek();
                return (next == -1) || (next == '\r') || (next == '\n');
            }
        }

        [DispId(10004)]
        public string Read(int Characters)
        {
            var text = new StringBuilder();
            for (int i = 0; i < Characters; i++)
            {
                int c = Next();
                if (c == -1)
                    break;
                text.Append((char)c);
            }
            return text.ToString();
        }

        [DispId(10005)]
        public string ReadLine()
        {
            var text = new StringBuilder();
            for (int c = Next(); (c != -1) && (c != '\n'); c = Next())
                text.Append((char)c);
            return text.ToString().TrimEnd('\r');
        }

        [DispId(10006)]
        public string ReadAll()
        {
            var text = new StringBuilder();
            for (int c = Next(); c != -1; c = Next())
                text.Append((char)c);
            return text.ToString();
        }

        [DispId(10007)]
        public void Write([In, MarshalAs(UnmanagedType.BStr)] string Text) => WriteCore(Text ?? "");

        [DispId(10008)]
        public void WriteLine([In, Optional, DefaultParameterValue("")] string Text) => WriteCore((Text ?? "") + "\r\n");

        [DispId(10009)]
        public void WriteBlankLines(int Lines)
        {
            for (int i = 0; i < Lines; i++)
                WriteCore("\r\n");
        }

        [DispId(10010)]
        public void Skip(int Characters) => _ = Read(Characters);

        [DispId(10011)]
        public void SkipLine() => _ = ReadLine();

        [DispId(10012)]
        public void Close()
        {
            try
            {
                _writer?.Dispose();
            }
            catch (IOException)
            {
                // the application has ended: its input is closed already
            }
            finally
            {
                _writer = null;
                _reader = null;
            }
        }

        private TextReader Reader()
        {
            if (_isWriter)
                throw BadFileMode();
            return _reader ?? throw new ObjectVariableNotSetException("'TextStream'");
        }

        private int Peek()
        {
            if (_peek == NotPeeked)
                _peek = Reader().Read();
            return _peek;
        }

        private int Next()
        {
            int c = Peek();
            _peek = (c == -1) ? -1 : NotPeeked;
            Advance(c);
            return c;
        }

        private void WriteCore(string text)
        {
            if (!_isWriter)
                throw BadFileMode();
            TextWriter writer = _writer ?? throw new ObjectVariableNotSetException("'TextStream'");
            try
            {
                if (_hasEnded?.Invoke() == true)
                    throw new IOException("The pipe is being closed.");
                writer.Write(text);
                writer.Flush();
            }
            catch (IOException)
            {
                throw CustomException.AsGiven(unchecked((int)0x800700E8), "", ""); // the pipe is being closed: the application has ended
            }
            foreach (char c in text)
                Advance(c);
        }

        private void Advance(int c)
        {
            if (c == '\n')
            {
                Line++;
                Column = 1;
            }
            else if (c != -1)
            {
                Column++;
            }
        }

        private static CustomException BadFileMode() => new CustomException(54, VBScriptErrorInfo.RuntimeErrorSource, "Bad file mode");
    }
}
