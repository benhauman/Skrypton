namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The stage that found an Error (issue #422 T3)
    /// </summary>
    public enum ScriptDiagnosticStage
    {
        /// <summary>
        /// Not set (an Error without a script error)
        /// </summary>
        Unknown = 0,

        /// <summary>
        /// Breaking the script into statements (syntax)
        /// </summary>
        Parse = 1,

        /// <summary>
        /// Translating the statements (names, declarations, statements that are only a value)
        /// </summary>
        Translate = 2,

        /// <summary>
        /// Compiling the translated program (a C# error - a statement that Skrypton can not translate yet)
        /// </summary>
        Compile = 3,

        /// <summary>
        /// Running the script (RunGlobalCode, CallProcedure)
        /// </summary>
        Run = 4,

        /// <summary>
        /// Analysing the code (only with CollectAllIssues): hints of unclean places - an unused variable or procedure, a condition that is always True or
        /// False (issue #422 T6)
        /// </summary>
        Analysis = 5,
    }
}
