using System;
using System.Runtime.Serialization;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// An error of the script that an EagerScriptEngine raised inside a script domain (ScriptDomainScenario.DomainPerVersion and SharedDomain - issues
    /// #419, #457): the error of the compilation or of the run, with the name of its type in the domain; IEagerScriptEngine.Error and Errors describe
    /// it. Serializable, so that it crosses AppDomains.
    /// </summary>
    [Serializable]
    public sealed class IsolatedScriptException : Exception
    {
        public IsolatedScriptException()
            : this("", "")
        {
        }

        public IsolatedScriptException(string message)
            : this("", message)
        {
        }

        public IsolatedScriptException(string message, Exception innerException)
            : base(message, innerException)
        {
            ExceptionTypeName = "";
        }

        /// <summary>
        /// The exception of the domain: the full name of its type there and its message
        /// </summary>
        internal IsolatedScriptException(string exceptionTypeName, string message)
            : base(message)
        {
            ExceptionTypeName = exceptionTypeName;
        }

        private IsolatedScriptException(SerializationInfo info, StreamingContext context)
            : base(info, context)
        {
            ExceptionTypeName = info.GetString(nameof(ExceptionTypeName)) ?? "";
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(ExceptionTypeName), ExceptionTypeName);
            base.GetObjectData(info, context);
        }

        /// <summary>
        /// The full name of the type of the exception inside the domain (eg. Skrypton.ScriptControlSupport.CompilationFailedException) - empty if the
        /// exception was not raised in a domain
        /// </summary>
        public string ExceptionTypeName { get; }
    }
}
