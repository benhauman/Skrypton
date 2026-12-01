using System;
using System.Collections.Generic;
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
            // the C# name of the reference, as the translation names its property: "out" (a C# keyword) is "rewritten_out" (issue #301)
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
                if (!_existingGlobals.Contains(name))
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
            return null;//?!?
        }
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
            else
            {
                if (newInstance == null)
                    _externalReferences.Remove(referenceName);
                else
                    _externalReferences[referenceName] = newInstance;
            }
        }
    }
    public abstract class GlobalReferencesBase
    {
        protected GlobalReferencesBase(IProvideVBScriptCompatFunctionalityToIndividualRequests compatLayer, EnvironmentReferencesBase env)
        {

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
