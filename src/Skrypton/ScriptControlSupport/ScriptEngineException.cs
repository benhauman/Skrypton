using System;
using System.Runtime.Serialization;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// An error of the compilation or of the run of a script that the script engine raised, with the full name of its original type (issues #419, #457,
    /// #459); IEagerScriptEngine.Error and Errors describe it. The script domains (ScriptDomainScenario.DomainPerVersion and SharedDomain) raise it in
    /// the host when the original exception can not cross from the domain. Serializable.
    /// </summary>
    [Serializable]
    public sealed class ScriptEngineException : Exception
    {
        public ScriptEngineException()
            : this("", "", null)
        {
        }

        public ScriptEngineException(string message)
            : this("", message, null)
        {
        }

        public ScriptEngineException(string message, Exception innerException)
            : base(message, innerException)
        {
            OriginalTypeName = "";
        }

        /// <summary>
        /// The exception of a script domain: the full name of its type there, its message and the chain that came from the domain (the original
        /// exception as a copy, or its deputy - issue #459)
        /// </summary>
        internal ScriptEngineException(string originalTypeName, string message, Exception? innerException)
            : base(message, innerException)
        {
            OriginalTypeName = originalTypeName;
        }

        private ScriptEngineException(SerializationInfo info, StreamingContext context)
            : base(info, context)
        {
            OriginalTypeName = info.GetString(nameof(OriginalTypeName)) ?? "";
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(OriginalTypeName), OriginalTypeName);
            base.GetObjectData(info, context);
        }

        /// <summary>
        /// The full name of the original type of the exception that the engine raised (eg. Skrypton.ScriptControlSupport.CompilationFailedException) -
        /// empty if there was no other type
        /// </summary>
        public string OriginalTypeName { get; }
    }
}
