using System;
using System.Runtime.Serialization;

namespace Skrypton.RuntimeSupport.Exceptions
{
    /// <summary>
    /// Error 500, "Variable is undefined: 'name'" - a variable that is not declared in a script with Option Explicit (with VBScript's rule for
    /// undeclared variables, see ScriptControlConfiguration.UndeclaredVariablesAreErrors and issue #86). ScriptLine is the 1-based line.
    /// </summary>
    [Serializable]
#pragma warning disable CA1032 // the variable and the line are required
    public sealed class VariableIsUndefinedException : SpecificVBScriptException
#pragma warning restore CA1032
    {
        private const string BASIC_ERROR_DESCRIPTION = "Variable is undefined";

        public VariableIsUndefinedException(string variableName, int scriptLine)
            : base(BASIC_ERROR_DESCRIPTION, $"'{variableName}' (line {scriptLine})", innerException: null)
        {
            HostTarget = variableName;
            ScriptLine = scriptLine;
        }

        /// <summary>
        /// All the variables that are not declared (the translation finds all of them) and what to fix - for the user (eg. the command line tool
        /// writes it after the error, which is the one of VBScript: the first variable)
        /// </summary>
        public VariableIsUndefinedException(string variableName, int scriptLine, string details)
            : this(variableName, scriptLine)
        {
            Details = details ?? "";
        }

        public string Details { get; } = "";

        public override int ErrorNumber { get { return 500; } }

        public int ScriptLine { get; }

        /// <summary>
        /// A copy (eg. from a script domain - issue #459): Details and ScriptLine are kept
        /// </summary>
        private VariableIsUndefinedException(SerializationInfo info, StreamingContext context) : base(info, context)
        {
            Details = info.GetString(nameof(Details)) ?? "";
            ScriptLine = info.GetInt32(nameof(ScriptLine));
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(Details), Details);
            info.AddValue(nameof(ScriptLine), ScriptLine);
            base.GetObjectData(info, context);
        }
    }
}
