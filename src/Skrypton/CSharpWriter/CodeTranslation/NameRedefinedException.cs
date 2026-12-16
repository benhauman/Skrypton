using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Globalization;
using System.Runtime.Serialization;

namespace Skrypton.CSharpWriter.CodeTranslation
{
    [Serializable]
    public sealed class NameRedefinedException : Exception
    {
#pragma warning disable IDE0051 // CA1032 wants the standard exception constructors - they are private so that they are not used
        [Obsolete("do not use it")] private NameRedefinedException() : this(null!, innerException: null) { }
        [Obsolete("do not use it")] private NameRedefinedException(string message) : this(message, innerException: null) { }
        [Obsolete("do not use it")] private NameRedefinedException(string message, Exception? innerException) : base(message, innerException) { Name = new NameToken("", 0); }
#pragma warning restore IDE0051
        public NameRedefinedException(NameToken name) : base(GetMessage(name))
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
        }

        /// <summary>
        /// A copy (eg. from a script domain - issue #459): Name is kept
        /// </summary>
        private NameRedefinedException(SerializationInfo info, StreamingContext context) : base(info, context)
        {
            Name = (NameToken?)info.GetValue(nameof(Name), typeof(NameToken)) ?? new NameToken("", 0);
        }

        public override void GetObjectData(SerializationInfo info, StreamingContext context)
        {
            if (info == null) throw new ArgumentNullException(nameof(info));
            info.AddValue(nameof(Name), Name);
            base.GetObjectData(info, context);
        }

        /// <summary>
        /// This will never be null
        /// </summary>
        public NameToken Name { get; private set; }

        private static string GetMessage(NameToken name)
        {
            if (name == null)
                throw new ArgumentNullException(nameof(name));

            return "Name redefined"; // the description of VBScript - the line is recorded (CompilationErrorLine), the name is Name (issue #268)
        }
    }
}
