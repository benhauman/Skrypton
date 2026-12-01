using System;
using System.Runtime.Serialization;

namespace Skrypton.LegacyParser.Tokens.Basic
{
    /// <summary>
    /// A name in the code of Execute in a procedure (inlined - issue #256). VBScript creates a name that the procedure does not have yet as a global
    /// variable there (not as a local variable of the procedure); a local variable of the procedure (Dim, a parameter, or a name that the procedure
    /// used before) is the local variable.
    /// </summary>
    [DataContract(Namespace = "http://vbs")]
    public sealed class ExecuteCodeNameToken : NameToken
    {
        public ExecuteCodeNameToken(NameToken name) : base((name ?? throw new ArgumentNullException(nameof(name))).ContentUpperX(), name.LineIndex)
        {
        }
    }
}
