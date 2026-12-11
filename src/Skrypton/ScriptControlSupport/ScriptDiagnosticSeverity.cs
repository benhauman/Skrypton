namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The severity of an Error (issue #422 T3) - only errors make CompileCode fail
    /// </summary>
    public enum ScriptDiagnosticSeverity
    {
        /// <summary>
        /// Not set
        /// </summary>
        Unknown = 0,

        Error = 1,
        Warning = 2,
        Hint = 3,
    }
}
