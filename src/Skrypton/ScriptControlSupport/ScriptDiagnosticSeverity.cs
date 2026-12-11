namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The severity of an Error (issue #422 T3) - only errors make CompileCode fail
    /// </summary>
    public enum ScriptDiagnosticSeverity
    {
        Error = 0,
        Warning = 1,
        Hint = 2,
    }
}
