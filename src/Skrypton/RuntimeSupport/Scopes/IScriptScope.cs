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

        /// <summary>
        /// New C - a class that code of the run time defined (ExecuteGlobal "Class C ..") - 506 Class not defined, if there is none
        /// </summary>
        object CreateClassInstance(string className);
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

        /// <summary>
        /// A Sub / Function that code of the run time defines (ExecuteGlobal "Sub P ..") - a procedure of the script from now on (the delegate of
        /// the compiled code; a later definition replaces it)
        /// </summary>
        void DefineGlobalProcedure(string procedureName, Delegate procedure);

        /// <summary>
        /// A Class that code of the run time defines - a class of the script from now on (New creates an instance with the factory; a later
        /// definition replaces it)
        /// </summary>
        void DefineGlobalClass(string className, Func<object> createInstance);
    }

    /// <summary>
    /// The scope of one call of a procedure of the script (Sub / Function / Property): its parameters, its local variables and the global scope.
    /// The procedure creates it (using) and disposes it when the call ends - also with an error; a disposed scope cannot be used.
    /// </summary>
    public interface IProcedureScriptScope : IScriptScope, IDisposable
    {
        IGlobalScriptScope GlobalScope { get; }

        /// <summary>
        /// Execute "Dim x" in a procedure: a local variable of the call
        /// </summary>
        void DeclareLocalVariable(string variableName);

        /// <summary>
        /// A Class that Execute defines in the procedure: a class of this call only (as VBScript: New outside of the call is 506 Class not defined)
        /// </summary>
        void DefineLocalClass(string className, Func<object> createInstance);
    }

    /// <summary>
    /// The scope of one call of a method of a VBScript class: also the members of the instance (Me) - a name resolves to a local variable or parameter,
    /// a member of the class, a global variable
    /// </summary>
    public interface IClassMethodScriptScope : IProcedureScriptScope
    {
        /// <summary>
        /// Me - never null
        /// </summary>
        object ClassInstance { get; }
    }
}
