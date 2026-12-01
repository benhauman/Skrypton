using System.Collections.Generic;

namespace Skrypton.CSharpWriter.CodeTranslation.BlockTranslators
{
    internal interface ITranslatorOptions
    {
        bool AcceptTranslationError(string errorKey);
        void UndeclaredNamedReferenceDetected(string errorKey, string referenceName, int lineIndex);

        /// <summary>
        /// The script has "Option Explicit" - undeclared variables are errors (VBScript: "Variable is undefined")
        /// </summary>
        void OptionExplicitDetected();

        /// <summary>
        /// VBScript's rule for undeclared variables is used (see DefaultTranslatorOptions) - an undeclared variable with Option Explicit is then
        /// VBScript's error 500 "Variable is undefined"
        /// </summary>
        bool UsesVBScriptRuleForUndeclaredVariables { get; }

        /// <summary>
        /// An undeclared variable with Option Explicit: the translation goes on and reports all of them at the end - the first one as VBScript
        /// ("Variable is undefined"), then all of them with their line and where (what to fix)
        /// </summary>
        void UndefinedVariableDetected(string variableName, int lineIndex, string usedIn);

        /// <summary>
        /// The undeclared variables with Option Explicit (UndefinedVariableDetected), in the order of the translation
        /// </summary>
        IReadOnlyList<(string VariableName, int LineIndex, string UsedIn)> UndefinedVariables { get; }

        /// <summary>
        /// The translated code checks at the start of every loop iteration and procedure whether the run is to be aborted (time limit, cancellation -
        /// issue #202): true for the executable program, false for the rendering without scaffolding
        /// </summary>
        bool EmitsExecutionChecks { get; }
    }
}
