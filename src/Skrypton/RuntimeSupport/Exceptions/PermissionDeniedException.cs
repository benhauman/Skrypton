using System;
using System.Runtime.Serialization;

namespace Skrypton.RuntimeSupport.Exceptions
{
    /// <summary>
    /// Error 70, Permission denied - eg. MsgBox / InputBox of a ScriptControl whose AllowUI is False (the host gets "Permission denied: 'MsgBox'",
    /// as MSScriptControl)
    /// </summary>
    [Serializable]
    public sealed class PermissionDeniedException : SpecificVBScriptException
    {
        private const string BASIC_ERROR_DESCRIPTION = "Permission denied";

        [Obsolete("do not use it")] public PermissionDeniedException() : this(null, innerException: null) { }
        [Obsolete("do not use it")] public PermissionDeniedException(Exception innerException) : this(null, innerException) { }

        public PermissionDeniedException(string? additionalInformationIfAny) : this(additionalInformationIfAny, innerException: null) { }
        public PermissionDeniedException(string? additionalInformationIfAny, Exception? innerException)
            : base(BASIC_ERROR_DESCRIPTION, additionalInformationIfAny, innerException) { }

        public override int ErrorNumber { get { return 70; } }

        private PermissionDeniedException(SerializationInfo info, StreamingContext context) : base(info, context) { }
    }
}
