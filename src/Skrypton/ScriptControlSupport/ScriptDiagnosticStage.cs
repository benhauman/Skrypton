namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The stage that found an Error (issue #422 T3)
    /// </summary>
    public enum ScriptDiagnosticStage
    {
        /// <summary>
        /// Breaking the script into statements (syntax)
        /// </summary>
        Parse = 0,

        /// <summary>
        /// Translating the statements (names, declarations, statements that are only a value)
        /// </summary>
        Translate = 1,

        /// <summary>
        /// Compiling the translated program (a C# error - a statement that Skrypton can not translate yet)
        /// </summary>
        Compile = 2,

        /// <summary>
        /// Running the script (RunGlobalCode, CallProcedure)
        /// </summary>
        Run = 3,
    }
}
