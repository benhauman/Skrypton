using System;

namespace Skrypton.RuntimeSupport.Scopes
{
    /// <summary>
    /// The scope of one call of a method of a VBScript class (issue #256): the scope of the call (local variables, parameters, the members of the
    /// class, the global scope) and Me
    /// </summary>
    internal sealed class ClassMethodScriptScope : IClassMethodScriptScope
    {
        private readonly ProcedureScriptScope _procedureScope;

        internal ClassMethodScriptScope(ProcedureScriptScope procedureScope, ScriptClassBase classInstance)
        {
            _procedureScope = procedureScope ?? throw new ArgumentNullException(nameof(procedureScope));
            ClassInstance = classInstance ?? throw new ArgumentNullException(nameof(classInstance));
        }

        public object ClassInstance { get; }

        public IGlobalScriptScope GlobalScope => _procedureScope.GlobalScope;

        public bool HasVariable(string variableName) => _procedureScope.HasVariable(variableName);

        public object? GetVariableValue(string variableName) => _procedureScope.GetVariableValue(variableName);

        public void LetVariableValue(string variableName, object? value) => _procedureScope.LetVariableValue(variableName, value);

        public void SetVariableReference(string variableName, object? obj) => _procedureScope.SetVariableReference(variableName, obj);

        public object CreateClassInstance(string className) => _procedureScope.CreateClassInstance(className);

        public void DeclareLocalVariable(string variableName) => _procedureScope.DeclareLocalVariable(variableName);

        public void DefineLocalClass(string className, Func<object> createInstance) => _procedureScope.DefineLocalClass(className, createInstance);

        public void Dispose() => _procedureScope.Dispose();
    }
}
