using Skrypton.LegacyParser.Tokens.Basic;
using System;
using System.Runtime.Serialization;

namespace Skrypton.CSharpWriter.CodeTranslation.Extensions
{
    /// <summary>
    /// An undeclared name that a statement of the script uses (an implicit global variable) - in a procedure it is that global variable only if a
    /// statement of the script used it before the procedure is called, otherwise a local variable of the call (issue #226). The objects of the host
    /// (AddObject) are external dependencies too, but always the global reference.
    /// </summary>
    [DataContract(Namespace = "http://vbs")]
    public sealed class ImplicitGlobalNameToken : NameToken
    {
        public ImplicitGlobalNameToken(NameToken name) : base((name ?? throw new ArgumentNullException(nameof(name))).ContentUpperX(), name.LineIndex)
        {
        }
    }
}
