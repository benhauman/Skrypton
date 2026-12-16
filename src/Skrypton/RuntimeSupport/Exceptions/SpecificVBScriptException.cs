using System;
using System.Runtime.Serialization;
using System.Text.RegularExpressions;

namespace Skrypton.RuntimeSupport
{
    [Serializable]
    public abstract class SpecificVBScriptException : Exception
    {
        protected SpecificVBScriptException() { }
        protected SpecificVBScriptException(string message) : base(message) { }
        protected SpecificVBScriptException(string message, Exception innerException) : base(message, innerException) { }

        protected SpecificVBScriptException(string basicErrorDescription, string? additionalInformationIfAny, Exception? innerException)
            : base(GetMessage(basicErrorDescription, additionalInformationIfAny), innerException)
        {
            _basicDescription = basicErrorDescription;
            // A built-in function that raises the error passes its name ("'Mid'", "'CInt' (detail)") - VBScript names it when it reports the error to the
            // host ("Invalid procedure call or argument: 'Mid'" - issues #84, #258)
            Match functionName = (additionalInformationIfAny == null) ? Match.Empty : FunctionNameInformation.Match(additionalInformationIfAny);
            if (functionName.Success)
                HostTarget = functionName.Groups[1].Value;
        }

        private readonly string? _basicDescription;

        private static readonly Regex FunctionNameInformation = new Regex(@"^'([A-Za-z][A-Za-z0-9]*)'(?:\s*\(.*\))?$", RegexOptions.Compiled);

        /// <summary>
        /// The description of the error without the additional information (eg. "Type mismatch") - Err.Description
        /// </summary>
        public string BasicDescription
        {
            get
            {
                if (_basicDescription != null)
                    return _basicDescription;
                int separator = Message.IndexOf(": ", StringComparison.Ordinal);
                return (separator > 0) ? Message.Substring(0, separator) : Message;
            }
        }

        /// <summary>
        /// What Windows VBScript names when it reports the (unhandled) error to the host - "Object required: 'name'", "Type mismatch: 'CInt'",
        /// "Subscript out of range: '[number: 5]'" - or null if it names nothing (issue #84). Err.Description never has it.
        /// </summary>
        public string? HostTarget { get; internal set; }

        /// <summary>
        /// The description of the error as Windows VBScript reports it to the host (cscript, MSScriptControl's Error.Description)
        /// </summary>
        public string HostDescription => (HostTarget == null) ? BasicDescription : BasicDescription + ": '" + HostTarget + "'";

        /// <summary>
        /// A copy (eg. from a script domain - issue #459): the basic description and HostTarget are kept
        /// </summary>
        protected SpecificVBScriptException(SerializationInfo info, StreamingContext context) : base(info, context)
        {
            _basicDescription = info.GetString(nameof(BasicDescription));
            HostTarget = info.GetString(nameof(HostTarget));
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(BasicDescription), _basicDescription);
            info.AddValue(nameof(HostTarget), HostTarget);
            base.GetObjectData(info, context);
        }

        public abstract int ErrorNumber { get; }

        private static string GetMessage(string basicErrorDescription, string? additionalInformationIfAny)
        {
            if (basicErrorDescription == null)
                throw new ArgumentNullException(nameof(basicErrorDescription));

            var message = basicErrorDescription;
            if (!string.IsNullOrWhiteSpace(additionalInformationIfAny))
                message += ": " + additionalInformationIfAny!.Trim();
            return message;
        }
    }
}
