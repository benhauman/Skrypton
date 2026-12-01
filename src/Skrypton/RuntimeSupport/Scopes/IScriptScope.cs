using System;

namespace Skrypton.RuntimeSupport.Scopes
{
    /// <summary>
    /// A scope that code of the run time (Execute / ExecuteGlobal / Eval with code that is built when the script runs - issue #256) runs in: the
    /// variables and procedures by name. There are two levels only: the global scope of the script and the scope of one call of a procedure (a
    /// frame) - Execute in Execute runs in the same scope.
    /// </summary>
    public interface IScriptScope
    {
        /// <summary>
        /// Whether the variable exists in this scope
        /// </summary>
        bool HasVariable(string variableName);

        /// <summary>
        /// The value of the variable (Empty - null - if it does not exist)
        /// </summary>
        object? GetVariableValue(string variableName);

        /// <summary>
        /// x = value (a variable that does not exist is created)
        /// </summary>
        void LetVariableValue(string variableName, object? value);

        /// <summary>
        /// Set x = obj (a variable that does not exist is created)
        /// </summary>
        void SetVariableReference(string variableName, object? obj);
    }

    /// <summary>
    /// The global scope of the script: its global variables (Dim at script level, the undeclared names of the script) and the objects of the host.
    /// The owner of the scope (the run of the script) disposes it.
    /// </summary>
    public interface IGlobalScriptScope : IScriptScope, IDisposable
    {
        /// <summary>
        /// Dim x at script level - ExecuteGlobal "Dim x"
        /// </summary>
        void DeclareGlobalVariable(string variableName);
    }
}
