using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport.Scopes
{
    /// <summary>
    /// A local variable or a parameter of a procedure for its scope (issue #256): the translated procedure gives its name (nameof - the compiler checks
    /// it) and how to read and write it. Created by GlobalReferencesBase.Local.
    /// </summary>
    public sealed class ScriptLocalVariable
    {
        internal ScriptLocalVariable(string name, Func<object?> getValue, Action<object?> setValue)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
            Name = name;
            GetValue = getValue ?? throw new ArgumentNullException(nameof(getValue));
            SetValue = setValue ?? throw new ArgumentNullException(nameof(setValue));
        }

        internal string Name { get; }

        internal Func<object?> GetValue { get; }

        internal Action<object?> SetValue { get; }
    }

    /// <summary>
    /// The scope of one call of a procedure of the script (issue #256). A name resolves, as in VBScript: a local variable or parameter of the procedure,
    /// a local variable that the procedure created (#226 frame) or that code of the run time declared (Dim), otherwise the global scope - a name that
    /// exists nowhere is created there as a global variable.
    /// </summary>
    internal sealed class ProcedureScriptScope : IProcedureScriptScope
    {
        private readonly GlobalReferencesBase _globalScope;
        private readonly Dictionary<string, ScriptLocalVariable> _locals = new Dictionary<string, ScriptLocalVariable>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, object?> _declaredByCode = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, object?>? _frame;
        private readonly ScriptClassBase? _classInstance; // a method of a class: its members (Me)
        private bool _disposed;

        internal ProcedureScriptScope(GlobalReferencesBase globalScope, EnvironmentReferencesBase environment, IEnumerable<ScriptLocalVariable> locals, ScriptClassBase? classInstance = null)
        {
            _globalScope = globalScope ?? throw new ArgumentNullException(nameof(globalScope));
            _frame = (environment ?? throw new ArgumentNullException(nameof(environment))).CurrentProcedureFrame;
            _classInstance = classInstance;
            foreach (ScriptLocalVariable local in locals ?? throw new ArgumentNullException(nameof(locals)))
                _locals[local.Name] = local;
        }

        public IGlobalScriptScope GlobalScope
        {
            get
            {
                ThrowIfDisposed();
                return _globalScope;
            }
        }

        public bool HasVariable(string variableName)
        {
            ThrowIfDisposed();
            string name = DefaultRuntimeSupportClassFactory.RewriteName(variableName);
            return _locals.ContainsKey(name) || _declaredByCode.ContainsKey(name) || ((_frame != null) && _frame.ContainsKey(name)) || ((_classInstance != null) && _classInstance.HasMember(name)) || _globalScope.HasVariable(variableName);
        }

        public object? GetVariableValue(string variableName)
        {
            ThrowIfDisposed();
            string name = DefaultRuntimeSupportClassFactory.RewriteName(variableName);
            if (_locals.TryGetValue(name, out ScriptLocalVariable? local))
                return local.GetValue();
            if (_declaredByCode.TryGetValue(name, out object? declared))
                return declared;
            if ((_frame != null) && _frame.TryGetValue(name, out object? frameValue))
                return frameValue;
            if ((_classInstance != null) && _classInstance.TryGetMember(name, out object? memberValue))
                return memberValue; // a member of the class (Me)
            return _globalScope.GetVariableValue(variableName);
        }

        public void LetVariableValue(string variableName, object? value)
        {
            ThrowIfDisposed();
            string name = DefaultRuntimeSupportClassFactory.RewriteName(variableName);
            if (_locals.TryGetValue(name, out ScriptLocalVariable? local))
                local.SetValue(value);
            else if (_declaredByCode.ContainsKey(name))
                _declaredByCode[name] = value;
            else if ((_frame != null) && _frame.ContainsKey(name))
                _frame[name] = value;
            else if ((_classInstance == null) || !_classInstance.TrySetMember(name, value))
                _globalScope.LetVariableValue(variableName, value); // a name that the procedure (or its class) does not have: a global variable (as VBScript)
        }

        // the value is assigned by the code that runs (Let / Set rules of the statement) - the variable stores it
        public void SetVariableReference(string variableName, object? obj) => LetVariableValue(variableName, obj);

        private readonly Dictionary<string, Func<object>> _localClasses = new Dictionary<string, Func<object>>(StringComparer.OrdinalIgnoreCase);

        public void DefineLocalClass(string className, Func<object> createInstance)
        {
            ThrowIfDisposed();
            _localClasses[className ?? throw new ArgumentNullException(nameof(className))] = createInstance ?? throw new ArgumentNullException(nameof(createInstance));
        }

        public object CreateClassInstance(string className)
        {
            ThrowIfDisposed();
            if (_localClasses.TryGetValue(className ?? "", out Func<object>? createInstance))
                return createInstance(); // a Class that Execute defined in this call
            return _globalScope.CreateClassInstance(className!);
        }

        public void DeclareLocalVariable(string variableName)
        {
            ThrowIfDisposed();
            string name = DefaultRuntimeSupportClassFactory.RewriteName(variableName);
            if (!_locals.ContainsKey(name) && !_declaredByCode.ContainsKey(name) && !((_frame != null) && _frame.ContainsKey(name)))
                _declaredByCode[name] = null;
        }

        private void ThrowIfDisposed()
        {
            if (_disposed)
                throw new ObjectDisposedException(nameof(ProcedureScriptScope), "The call of the procedure has ended");
        }

        public void Dispose()
        {
            _disposed = true;
            _locals.Clear();
            _declaredByCode.Clear();
        }
    }
}
