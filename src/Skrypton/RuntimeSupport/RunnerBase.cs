using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;

namespace Skrypton.RuntimeSupport
{
    public abstract class RunnerBase
    {
        internal IProvideVBScriptCompatFunctionalityToIndividualRequests CompatLayer { get; } // rename it to '_'
        protected RunnerBase(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer)
        {
            CompatLayer = compatLayer ?? throw new ArgumentNullException(nameof(compatLayer));
        }

        public abstract EnvironmentReferencesBase CreateEnvironmentReferencesInstance();

        public static RunnerBase CreateRunnerInstanceForType(Type runnerType, IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer)
        {
            return (RunnerBase)Activator.CreateInstance(runnerType, [compatLayer]);
        }

        public abstract GlobalReferencesBase Run(EnvironmentReferencesBase environmentReferences);
    }

    public abstract class RunnerBaseT<TEnvironmentReferences, TGlobalReferences> : RunnerBase
        where TEnvironmentReferences : EnvironmentReferencesBase, new()
        where TGlobalReferences : GlobalReferencesBase
    {
        protected RunnerBaseT(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer) : base(compatLayer)
        {
        }
        public override EnvironmentReferencesBase CreateEnvironmentReferencesInstance()
        {
            return new TEnvironmentReferences();
        }

        protected abstract TGlobalReferences CreateGlobalReferences(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, TEnvironmentReferences environmentReferences);

        public override GlobalReferencesBase Run(EnvironmentReferencesBase environmentReferences)
        {
            TGlobalReferences globalReferences = CreateGlobalReferences(CompatLayer, (TEnvironmentReferences)environmentReferences);
            Go(CompatLayer, (TEnvironmentReferences)environmentReferences, globalReferences);
            return globalReferences;
        }

        protected abstract void Go(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, TEnvironmentReferences environmentReferences, TGlobalReferences globalReferences);
    }

    public abstract class EnvironmentReferencesBase
    {
        private readonly Dictionary<string, object> _externalReferences = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _hostReferences = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        protected EnvironmentReferencesBase()
        {

        }

        public void InitializeExternalReference(string referenceName, object reference)
        {
            if (string.IsNullOrEmpty(referenceName)) throw new ArgumentException("Value cannot be null or empty.", nameof(referenceName));
            // the C# name of the reference, as the translation names its property: "out" (a C# keyword) is the verbatim identifier @out, its name "out" (issue #301, #422 F49)
            referenceName = DefaultRuntimeSupportClassFactory.RewriteName(referenceName);
            _externalReferences[referenceName] = reference ?? throw new ArgumentNullException(nameof(reference)); // Use DBValue.Null for nulls.
            _hostReferences.Add(referenceName); // an object of the host (AddObject) - the script may not replace it
            _existingGlobals.Add(referenceName); // a procedure uses it, never a local variable (issue #226)
        }

        // The global variables of the script that exist (issue #226): the objects of the host and every undeclared name that a statement of the
        // script itself used (read or written) - not one that only a procedure used. An undeclared name in a procedure is the global variable if
        // it exists when the procedure is called, otherwise a local variable of that call (a frame of the procedure).
        private readonly HashSet<string> _existingGlobals = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Stack<Dictionary<string, object?>?> _procedureFrames = new Stack<Dictionary<string, object?>?>(); // null: code of the script (ExecuteGlobal)

        /// <summary>
        /// The local variables of the call of the procedure that runs now (#226 frame) - null in the code of the script
        /// </summary>
        internal Dictionary<string, object?>? CurrentProcedureFrame => (_procedureFrames.Count > 0) ? _procedureFrames.Peek() : null;

        /// <summary>
        /// Called when a procedure (Sub, Function, Property, method of a class) starts, with the undeclared names it uses: each name that is not a
        /// global variable yet is a local variable of this call (issue #226). Disposing the result (a using declaration in the procedure) ends the call,
        /// also with an error.
        /// </summary>
        public IDisposable EnterProcedure(params string[] undeclaredNames)
        {
            if (undeclaredNames == null)
                throw new ArgumentNullException(nameof(undeclaredNames));
            var locals = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (string name in undeclaredNames)
            {
                if (!_existingGlobals.Contains(name) && !((_callingScope != null) && _callingScope.HasVariable(name))) // code of the run time: also a global of the scope that runs it (#256)
                    locals[name] = null;
            }
            _procedureFrames.Push(locals);
            return new ProcedureFrame(this);
        }

        /// <summary>
        /// Called when a procedure ends (also with an error): its local variables are gone
        /// </summary>
        private void ExitProcedure()
        {
            if (_procedureFrames.Count > 0)
                _procedureFrames.Pop();
        }

        private sealed class ProcedureFrame : IDisposable
        {
            private EnvironmentReferencesBase? _environment;

            internal ProcedureFrame(EnvironmentReferencesBase environment) => _environment = environment;

            public void Dispose()
            {
                _environment?.ExitProcedure();
                _environment = null;
            }
        }

        /// <summary>
        /// Called when code of the script runs in a procedure - the statements of ExecuteGlobal (issue #256): its undeclared names are the global
        /// variables. Disposing the result ends it.
        /// </summary>
        public IDisposable EnterGlobalCode()
        {
            _procedureFrames.Push(null);
            return new ProcedureFrame(this);
        }

        private bool TryGetLocals(string referenceName, out Dictionary<string, object?> locals)
        {
            if ((_procedureFrames.Count > 0) && (_procedureFrames.Peek() is Dictionary<string, object?> frame) && frame.ContainsKey(referenceName))
            {
                locals = frame;
                return true;
            }
            // a statement of the script, or a name that is not a local variable of the procedure (a name that the code of Execute created - issue
            // #256): the name is a global variable from now on
            _existingGlobals.Add(referenceName);
            locals = null!;
            return false;
        }

        protected object? GetExternalReferenceAsObject([CallerMemberName] string referenceName = "")
        {
            if (string.IsNullOrEmpty(referenceName)) throw new ArgumentException("Value cannot be null or empty.", nameof(referenceName));
            if (TryGetLocals(referenceName, out Dictionary<string, object?> locals))
                return locals[referenceName];
            if (_externalReferences.TryGetValue(referenceName, out object reference))
                return reference;
            if (_callingScope != null)
                return _callingScope.GetVariableValue(referenceName); // code of the run time: a name of the scope that runs it (issue #256)
            return null;//?!?
        }

        // Code of the run time (Execute / ExecuteGlobal / Eval - issue #256): the names that are not its own are the names of the scope that runs it
        private Scopes.IScriptScope? _callingScope;

        /// <summary>
        /// The scope that runs this code of the run time - null for a script (issue #256)
        /// </summary>
        internal Scopes.IScriptScope? CallingScope => _callingScope;

        internal void SetCallingScope(Scopes.IScriptScope callingScope) => _callingScope = callingScope ?? throw new ArgumentNullException(nameof(callingScope));

        /// <summary>
        /// A variable of the script by its VBScript name (the global scope of the script - issue #256)
        /// </summary>
        internal object? GetVariable(string variableName) => GetExternalReferenceAsObject(DefaultRuntimeSupportClassFactory.RewriteName(variableName));

        internal void SetVariable(string variableName, object? value) => RestoreExternalReferenceAsObject(value!, DefaultRuntimeSupportClassFactory.RewriteName(variableName));

        internal bool HasVariable(string variableName)
        {
            string referenceName = DefaultRuntimeSupportClassFactory.RewriteName(variableName);
            return _externalReferences.ContainsKey(referenceName) || _existingGlobals.Contains(referenceName);
        }

        internal void DeclareVariable(string variableName) => _existingGlobals.Add(DefaultRuntimeSupportClassFactory.RewriteName(variableName));

        /// <summary>
        /// The undeclared global variables of the script that have a value (not the objects of the host)
        /// </summary>
        internal IEnumerable<KeyValuePair<string, object>> GetScriptVariables() => _externalReferences.Where(reference => !_hostReferences.Contains(reference.Key)).ToArray();

        /// <summary>
        /// The names of the variables of the environment that have a value (also the objects of the host)
        /// </summary>
        internal IEnumerable<string> GetVariableNames() => _externalReferences.Keys.ToArray();
        protected void RestoreExternalReferenceAsObject(object newInstance, [CallerMemberName] string referenceName = "")
        {
            if (string.IsNullOrEmpty(referenceName)) throw new ArgumentException("Value cannot be null or empty.", nameof(referenceName));
            if (TryGetLocals(referenceName, out Dictionary<string, object?> locals))
            {
                locals[referenceName] = newInstance;
                return;
            }
            object? current = GetExternalReferenceAsObject(referenceName);
            // The objects of the host are not replaced: an assignment to one is applied to its default property (issue #299, as MSScriptControl);
            // the other environment references are the undeclared variables of the script, which are assigned like any variable (issue #86: "s = s
            // & i" in a loop failed with "not same")
            if ((current != null) && _hostReferences.Contains(referenceName))
            {
                if (!ReferenceEquals(current, newInstance))
                    HostObjectAssignment.AssignToDefaultProperty(current, newInstance);
            }
            else if ((_callingScope != null) && !_externalReferences.ContainsKey(referenceName))
            {
                _callingScope.LetVariableValue(referenceName, newInstance); // code of the run time: a variable of the scope that runs it (issue #256)
            }
            else
            {
                if (newInstance == null)
                    _externalReferences.Remove(referenceName);
                else
                    _externalReferences[referenceName] = newInstance;
            }
        }
    }
    /// <summary>
    /// The global references of the script (its procedures, the variables that it declares at script level) - the global scope that code of the
    /// run time runs in (Execute / ExecuteGlobal / Eval - issue #256). The run of the script disposes it.
    /// </summary>
    public abstract class GlobalReferencesBase : Scopes.IGlobalScriptScope
    {
        private readonly EnvironmentReferencesBase _environment;

        /// <summary>
        /// The environment of the script (its implicit variables and the frames of the calls - #226)
        /// </summary>
        internal EnvironmentReferencesBase Environment => _environment;
        private readonly Dictionary<string, (Func<object?> GetValue, Action<object?> SetValue)> _declaredVariables = new Dictionary<string, (Func<object?>, Action<object?>)>(StringComparer.OrdinalIgnoreCase);
        private bool _disposed;

        protected GlobalReferencesBase(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, EnvironmentReferencesBase env)
        {
            _environment = env ?? throw new ArgumentNullException(nameof(env));
            ScriptEvents.ScriptStarts(this); // the procedures that receive the events of WScript.CreateObject(ProgID, Prefix)
        }

        /// <summary>
        /// The run of the script has ended (the global object is disposed)
        /// </summary>
        internal bool IsDisposed => _disposed;

        /// <summary>
        /// A variable that the script declares at script level (Dim) - the translation registers it (nameof) when the script has code of the run time
        /// </summary>
        /// <summary>
        /// The scope of the call of a procedure that has code of the run time (Execute / Eval - issue #256): the procedure creates it after its local
        /// variables (using) - its own frame (#226) must be the current one
        /// </summary>
        protected Scopes.IProcedureScriptScope CreateProcedureScope(params Scopes.ScriptLocalVariable[] locals)
        {
            ThrowIfDisposed();
            return new Scopes.ProcedureScriptScope(this, _environment, locals);
        }

        /// <summary>
        /// A local variable or a parameter of a procedure for its scope - the name is the name of the C# variable (nameof)
        /// </summary>
        protected static Scopes.ScriptLocalVariable Local(string name, Func<object?> getValue, Action<object?> setValue) => new Scopes.ScriptLocalVariable(name, getValue, setValue);

        protected void RegisterGlobalVariable(string variableName, Func<object?> getValue, Action<object?> setValue)
        {
            if (string.IsNullOrEmpty(variableName)) throw new ArgumentException("Value cannot be null or empty.", nameof(variableName));
            _declaredVariables[variableName] = (getValue ?? throw new ArgumentNullException(nameof(getValue)), setValue ?? throw new ArgumentNullException(nameof(setValue)));
        }

        public bool HasVariable(string variableName)
        {
            ThrowIfDisposed();
            return _declaredVariables.ContainsKey(DefaultRuntimeSupportClassFactory.RewriteName(variableName)) || _environment.HasVariable(variableName);
        }

        public object? GetVariableValue(string variableName)
        {
            ThrowIfDisposed();
            if (_declaredVariables.TryGetValue(DefaultRuntimeSupportClassFactory.RewriteName(variableName), out var declared))
                return declared.GetValue();
            return _environment.GetVariable(variableName);
        }

        public void LetVariableValue(string variableName, object? value)
        {
            ThrowIfDisposed();
            if (_declaredVariables.TryGetValue(DefaultRuntimeSupportClassFactory.RewriteName(variableName), out var declared))
                declared.SetValue(value);
            else
                _environment.SetVariable(variableName, value);
        }

        // the value is assigned by the code that runs (Let / Set rules of the statement) - the variable stores it
        public void SetVariableReference(string variableName, object? obj) => LetVariableValue(variableName, obj);

        private readonly Dictionary<string, Func<object>> _definedClasses = new Dictionary<string, Func<object>>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// A class that code of the run time defines (ExecuteGlobal "Class C .." - issue #256): New C creates an instance with the factory
        /// </summary>
        public void DefineGlobalClass(string className, Func<object> createInstance)
        {
            ThrowIfDisposed();
            if (string.IsNullOrEmpty(className)) throw new ArgumentException("Value cannot be null or empty.", nameof(className));
            if (createInstance == null)
                throw new ArgumentNullException(nameof(createInstance));
            if (_definedClasses.ContainsKey(className))
                throw new Exceptions.CustomException(1041, "", "Name redefined"); // a Class cannot be defined again (unlike a Sub / Function - as VBScript)
            _definedClasses[className] = createInstance;
        }

        /// <summary>
        /// New C of a class that the script does not have: a class that code of the run time defined - in this script, or in the scope that runs
        /// this code of the run time; otherwise 506 Class not defined (as VBScript)
        /// </summary>
        public object CreateClassInstance(string className)
        {
            ThrowIfDisposed();
            if (_definedClasses.TryGetValue(className ?? "", out Func<object>? createInstance))
                return createInstance();
            if (_environment.CallingScope != null)
                return _environment.CallingScope.CreateClassInstance(className!);
            throw new Exceptions.CustomException(506, "", ""); // Class not defined
        }

        /// <summary>
        /// A procedure that code of the run time defines: a global of the script with the delegate as its value - the calls of the script (to an
        /// unknown name: the environment), its procedures (an existing global, not a local of their frame) and other code of the run time find it
        /// </summary>
        public void DefineGlobalProcedure(string procedureName, Delegate procedure)
        {
            ThrowIfDisposed();
            _environment.DeclareVariable(procedureName);
            _environment.SetVariable(procedureName, procedure ?? throw new ArgumentNullException(nameof(procedure)));
        }

        public void DeclareGlobalVariable(string variableName)
        {
            ThrowIfDisposed();
            if (!HasVariable(variableName))
                _environment.DeclareVariable(variableName);
        }

        /// <summary>
        /// The names of the global variables of the script (declared, undeclared and the objects of the host) - code of the run time is translated
        /// with them (its procedures use them, not local variables of the same name)
        /// </summary>
        internal string[] GetGlobalNames()
        {
            ThrowIfDisposed();
            return _declaredVariables.Keys.Concat(_environment.GetVariableNames()).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }

        /// <summary>
        /// The names of the procedures of the script (Sub / Function) - the public methods of the translated script
        /// </summary>
        internal string[] GetProcedureNames()
        {
            ThrowIfDisposed();
            return GetType().GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
                .Where(method => !method.IsSpecialName)
                .Select(method => method.Name)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }

        /// <summary>
        /// A ScriptControl session gets a new program (issue #302): the values of the global variables of this one go to the new one - the declared
        /// (Dim) ones and the undeclared ones of the environment (not the objects of the host: the new environment has them)
        /// </summary>
        internal void CopyVariablesTo(GlobalReferencesBase target)
        {
            if (target == null)
                throw new ArgumentNullException(nameof(target));
            ThrowIfDisposed();
            foreach (KeyValuePair<string, (Func<object?> GetValue, Action<object?> SetValue)> declared in _declaredVariables)
                target.LetVariableValue(declared.Key, declared.Value.GetValue());
            foreach (KeyValuePair<string, object> variable in _environment.GetScriptVariables())
                target.LetVariableValue(variable.Key, variable.Value);
        }

        private void ThrowIfDisposed()
        {
            if (_disposed)
                throw new ObjectDisposedException(GetType().Name, "The run of the script has ended");
        }

        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        protected virtual void Dispose(bool disposing)
        {
            if (_disposed)
                return;
            if (disposing)
                _declaredVariables.Clear();
            _disposed = true;
            ScriptEvents.ScriptEnds(this);
        }

        //internal bool MembersCollected { get; set; }
        //private readonly Dictionary<string, bool> _methodNames = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        //internal void CollectMembers()
        //{
        //    if (!MembersCollected)
        //    {
        //        var declaringType = GetType();

        //        var mis = declaringType.GetMethods(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.DeclaredOnly);
        //        foreach(MethodInfo mi in mis)
        //        {

        //        }


        //        MembersCollected = true;
        //    }

        //}

        internal MethodInfo GetMethodInfoByNameAndArgs(string methodName, object[] args)
        {
            var declaringType = GetType();

            var mis = declaringType.GetMethods(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.DeclaredOnly);

            MethodInfo? candidate = null;
            foreach (MethodInfo mi in mis)
            {
                if (string.Equals(mi.Name, methodName, StringComparison.OrdinalIgnoreCase))
                {
                    if (args.Length <= mi.GetParameters().Length)
                    {
                        if (args.Length > 0)
                        {
                            // validate parameter types if their type are acceptable.
                            throw NotSupportedExceptionFactory.Create($"Calling the script procedure '{mi.Name}' with arguments is not supported (args: {args.Length})");
                        }
                        if (mi.GetParameters().Length > 0)
                        {
                            throw NotSupportedExceptionFactory.Create($"The script procedure '{mi.Name}' has {mi.GetParameters().Length} parameter(s) - calling a procedure with parameters is not supported");
                        }



                        if (candidate == null)
                        {
                            candidate = mi;
                        }
                        else
                        {
                            if (candidate.GetParameters().Length > mi.GetParameters().Length)
                            {
                                candidate = mi; // this method accepts less arguments, take it
                            }
                        }
                    }
                }

            }

            if (candidate == null)
                throw new InvalidOperationException($"Method '{methodName}'() could not be found");
            return candidate;
        }
    }
    public abstract class GlobalReferencesBaseT<TEnvironmentReferences> : GlobalReferencesBase where TEnvironmentReferences : EnvironmentReferencesBase
    {
        protected GlobalReferencesBaseT(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, TEnvironmentReferences env)
            : base(compatLayer, env)
        {

        }
    }
}
