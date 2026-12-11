using System;
using System.Runtime.Serialization;

namespace Skrypton.ScriptControlSupport;

[Serializable]
public sealed class CompilationFailedException : Exception
{
    [Obsolete("do not use it")]
    public CompilationFailedException()
    {
    }
    public CompilationFailedException(string message) : base(message)
    {
    }
    public CompilationFailedException(string message, Exception innerException)
        : base(message, innerException) { }

    private CompilationFailedException(SerializationInfo info, StreamingContext context) : base(info, context) { }

    private const string CSharpLineDataKey = "Skrypton.CSharpErrorLine";

    /// <summary>
    /// The error of the C# compiler with the 1-based line of the program of its first error (in Data: the type of the exception stays) - the
    /// translation maps it to the line of the script (issue #422 T5)
    /// </summary>
    internal static CompilationFailedException AtLine(string message, int csLine)
    {
        CompilationFailedException exception = new CompilationFailedException(message);
        if (csLine > 0)
            exception.Data[CSharpLineDataKey] = csLine;
        return exception;
    }

    /// <summary>
    /// The 1-based line of the C# program of the first error, 0 if it is not known
    /// </summary>
    internal int CSharpLine => (Data[CSharpLineDataKey] is int line) ? line : 0;
}