using Skrypton.RuntimeSupport.Attributes;
using Skrypton.ScriptControlSupport;
using System;

namespace Skrypton.RuntimeSupport
{
    public sealed class ErrorDetails : IScriptError
    {
        public static readonly ErrorDetails NoError = new ErrorDetails(0, "", "", "", null);

        public ErrorDetails(int number, string source, string text, string description, Exception? originalExceptionIfKnown)
        {
            _number = number;
            _source = source ?? "";
            Text = text ?? "";
            _description = description ?? "";
            OriginalExceptionIfKnown = originalExceptionIfKnown;
        }

        /// <summary>
        /// The Err object of a script: assigning Number, Description, Source, HelpFile or HelpContext changes the current error of the run (issue #252)
        /// </summary>
        internal ErrorDetails(int number, string source, string text, string description, Exception? originalExceptionIfKnown, Action<ErrorDetails> onChange)
            : this(number, source, text, description, originalExceptionIfKnown)
        {
            _onChange = onChange;
        }

        internal ErrorDetails WithHelp(string? helpFile, int helpContext)
        {
            _helpFile = helpFile;
            _helpContext = helpContext;
            return this;
        }

        private readonly Action<ErrorDetails>? _onChange;
        private int _number;
        private string _source;
        private string _description;
        private string? _helpFile;
        private int _helpContext;

        /// <summary>
        /// This will be zero if there is no current error
        /// </summary>
        [IsDefault]
        public int Number
        {
            get => _number;
            set { _number = value; _onChange?.Invoke(this); }
        }

        /// <summary>
        /// This will be a blank string if there is no current error
        /// </summary>
        public string Source
        {
            get => _source;
            set { _source = value ?? ""; _onChange?.Invoke(this); }
        }

        /// <summary>
        /// This will be a blank string if there is no current error
        /// </summary>
        public string Description
        {
            get => _description;
            set { _description = value ?? ""; _onChange?.Invoke(this); }
        }
        public string Text { get; private set; }

        /// <summary>
        /// This will be non-null Number is non-zero and if the exception was caught and translated into an ErrorDetails instance, but it may be null even
        /// if Number is non-zero (if the error was created with a RAISEERROR call)
        /// </summary>
        public Exception? OriginalExceptionIfKnown { get; private set; }

        public string? HelpFile
        {
            get => _helpFile;
            set { _helpFile = value; _onChange?.Invoke(this); }
        }
        public int HelpContext
        {
            get => _helpContext;
            set { _helpContext = value; _onChange?.Invoke(this); }
        }
        public int Line { get; }
        public int Column { get; }
        public void Clear()
        {
            //!?!?!
        }
    }
}
