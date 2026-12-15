using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;
using Operations = Skrypton.Windows.IsolatedScriptDomainEntry.Operations;
using Reply = Skrypton.Windows.IsolatedScriptDomainEntry.Reply;

namespace Skrypton.Windows
{
    /// <summary>
    /// The engine of the host for an engine in a ScriptDomain (issues #419, #457) - an EagerScriptEngine of ScriptDomainScenario.DomainPerVersion or
    /// SharedDomain passes its work to it: it translates, compiles and runs the script inside the domain, with the copy of Skrypton of the domain -
    /// nothing of it stays in the domain of the host once the domain is unloaded. The CompiledCodeHandle of CompileCode creates further engines of the
    /// version in the same domain. Exceptions of the engine are raised with their message: InvalidOperationException, ArgumentException,
    /// ObjectDisposedException and ScriptAbortedException (TimedOut) as they are, the others (the errors of the script) as IsolatedScriptException -
    /// Error and Errors describe them. A cancellation token of the host cancels the run in the domain. On the .NET Framework the bound objects, the
    /// arguments and the results cross the AppDomain boundary: MarshalByRefObject objects are called in the domain of the host, the other values must
    /// be serializable.
    /// </summary>
    internal sealed class IsolatedScriptEngine : IEagerScriptEngine
    {
        private static long _lastCall;

        private readonly ScriptDomain _domain;
        private Func<string, object?[], object?[]>? _channel;
        private Error _error = new IsolatedScriptError(null);
        private IReadOnlyList<Error> _errors = Array.Empty<Error>();

        internal IsolatedScriptEngine(ScriptDomain domain, Func<string, object?[], object?[]> channel)
        {
            _domain = domain;
            _channel = channel;
        }

        public void DeclareObject(string name, Type type, bool addMembers = false) => Call(Operations.DeclareObject, name, type, addMembers);

        public void SetCode(string code) => Call(Operations.SetCode, code);

        /// <summary>
        /// Phase 3, in the domain - the handle creates further engines of the version in the domain (each with a runtime host that the
        /// WindowsRuntimeHostSetup of the host passed to CreateEngine builds there)
        /// </summary>
        public CompiledCodeHandle CompileCode()
        {
            object?[] version = (object?[])Call(Operations.CompileCode)!;
            return new CompiledCodeHandle(new IsolatedCodeVersion(_domain, (string)version[0]!, (bool)version[1]!, new IsolatedScriptProcedures((object?[])version[2]!), (Func<string, object?[], object?[]>)version[3]!));
        }

        public void BindObject(string name, object instance) => Call(Operations.BindObject, name, instance);

        public Procedures Procedures => new IsolatedScriptProcedures((object?[])Call(Operations.Procedures)!);

        public bool ContainsProcedure(string name) => (bool)Call(Operations.ContainsProcedure, name)!;

        public void RunGlobalCode() => RunGlobalCode(CancellationToken.None);

        public void RunGlobalCode(CancellationToken cancellationToken)
        {
            long call = Interlocked.Increment(ref _lastCall);
            object?[] reply = Cancellable(call, () => Send(Operations.RunGlobalCode, new object?[] { call }), cancellationToken);
            ThrowIfFailed(reply);
        }

        public object? CallProcedure(string name, params object?[] args) => CallProcedure(name, CancellationToken.None, args);

        /// <summary>
        /// Call a Sub or Function of the script - a ByRef parameter that the procedure changes updates its element of args (also on the .NET
        /// Framework, where args is copied into the domain and back)
        /// </summary>
        public object? CallProcedure(string name, CancellationToken cancellationToken, params object?[] args)
        {
            object?[] arguments = args ?? Array.Empty<object?>();
            long call = Interlocked.Increment(ref _lastCall);
            object?[] reply = Cancellable(call, () => Send(Operations.CallProcedure, new object?[] { name, arguments, call }), cancellationToken);
            object?[] returned = (object?[])((object?[])reply[Reply.Arguments]!)[1]!;
            if (!ReferenceEquals(returned, arguments))
                Array.Copy(returned, arguments, Math.Min(returned.Length, arguments.Length));
            ThrowIfFailed(reply);
            return reply[Reply.Result];
        }

        public ScriptVerificationMode VerificationMode
        {
            get => (ScriptVerificationMode)(int)Call(Operations.GetVerificationMode)!;
            set => Call(Operations.SetVerificationMode, (int)value);
        }

        public TimeSpan ExecutionTimeLimit
        {
            get => (TimeSpan)Call(Operations.GetExecutionTimeLimit)!;
            set => Call(Operations.SetExecutionTimeLimit, value);
        }

        /// <summary>
        /// The error of the most recent operation - kept by the host, so it can be read after the domain is unloaded
        /// </summary>
        public Error Error => _error;

        public IReadOnlyList<Error> Errors => _errors;

        public void Dispose()
        {
            Func<string, object?[], object?[]>? channel = _channel;
            if (channel == null)
                return;
            if (!_domain.IsUnloaded)
                _ = channel(Operations.Dispose, Array.Empty<object?>());
            Detach();
        }

        /// <summary>
        /// Drop the channel (the domain is unloaded or the engine disposed): nothing of the domain is referenced any more
        /// </summary>
        internal void Detach()
        {
            _channel = null;
            _domain.Remove(this);
        }

        /// <summary>
        /// A run that the token of the host cancels: the cancellation goes to the channel from the thread that cancels, for this call
        /// </summary>
        private object?[] Cancellable(long call, Func<object?[]> run, CancellationToken cancellationToken)
        {
            Func<string, object?[], object?[]> channel = GetChannel();
            using CancellationTokenRegistration registration = cancellationToken.Register(() =>
            {
                if (!_domain.IsUnloaded)
                    _ = channel(Operations.Cancel, new object?[] { call });
            });
            return run();
        }

        private object? Call(string operation, params object?[] arguments)
        {
            object?[] reply = Send(operation, arguments);
            ThrowIfFailed(reply);
            return reply[Reply.Result];
        }

        private Func<string, object?[], object?[]> GetChannel() => ((_channel != null) && !_domain.IsUnloaded) ? _channel : throw new ObjectDisposedException(nameof(IsolatedScriptEngine));

        private object?[] Send(string operation, object?[] arguments)
        {
            object?[] reply = GetChannel()(operation, arguments);
            _error = new IsolatedScriptError((object?[]?)reply[Reply.Error]);
            _errors = ((object?[])reply[Reply.Errors]!).Select(values => (Error)new IsolatedScriptError((object?[]?)values)).ToList();
            return reply;
        }

        internal static void ThrowIfFailed(object?[] reply)
        {
            if (!(reply[Reply.Failure] is object?[] failure))
                return;
            string typeName = (string?)failure[0] ?? "";
            string message = (string?)failure[1] ?? "";
            if ((failure.Length > 2) && (failure[2] is bool timedOut))
                throw new ScriptAbortedException(timedOut); // the time limit or the cancellation of the host (issue #457)
            switch (typeName)
            {
                case "System.InvalidOperationException":
                    throw new InvalidOperationException(message);
                case "System.ObjectDisposedException":
                    throw new ObjectDisposedException(nameof(IsolatedScriptEngine), message);
                case "System.ArgumentException":
                case "System.ArgumentNullException":
                case "System.ArgumentOutOfRangeException":
                    throw new ArgumentException(message);
                default:
                    throw new IsolatedScriptException(typeName, message);
            }
        }

        /// <summary>
        /// A compiled version in the domain (the CompiledCodeHandle of CompileCode): further engines of it are created in the domain
        /// </summary>
        private sealed class IsolatedCodeVersion : ICompiledCodeVersion
        {
            private readonly ScriptDomain _domain;
            private Func<string, object?[], object?[]>? _channel;

            public IsolatedCodeVersion(ScriptDomain domain, string key, bool reused, Procedures procedures, Func<string, object?[], object?[]> channel)
            {
                _domain = domain;
                Key = key;
                Reused = reused;
                Procedures = procedures;
                _channel = channel;
                domain.AddVersion(this); // the domain stays until the version is released
            }

            public string Key { get; }

            public bool Reused { get; }

            public Procedures Procedures { get; }

            /// <summary>
            /// A new engine of the version in the domain - it runs with a runtime host that the WindowsRuntimeHostSetup of runtimeHost builds inside the
            /// domain (WindowsRuntimeHost.Create; the default Windows host for another host) and logs to the trace listeners of the domain (runtimeHost
            /// and runtimeLogger can not cross into it)
            /// </summary>
            public IEagerScriptEngine CreateEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger)
            {
                Func<string, object?[], object?[]> channel = ((_channel != null) && !_domain.IsUnloaded) ? _channel : throw new ObjectDisposedException(nameof(CompiledCodeHandle));
                object?[] reply = channel(Operations.CreateEngine, new object?[] { WindowsRuntimeHostSetup.Describe((runtimeHost as WindowsRuntimeHost)?.Setup) });
                ThrowIfFailed(reply);
                return _domain.Add((Func<string, object?[], object?[]>)reply[Reply.Result]!);
            }

            public void Release()
            {
                Func<string, object?[], object?[]>? channel = _channel;
                _channel = null;
                try
                {
                    if ((channel != null) && !_domain.IsUnloaded)
                        ThrowIfFailed(channel(Operations.Release, Array.Empty<object?>()));
                }
                finally
                {
                    _domain.RemoveVersion(this);
                }
            }
        }

        /// <summary>
        /// An Error of the engine in the domain, copied to the host (Number, Source, Description, HelpFile, HelpContext, Text, Line, Column, Severity,
        /// Code, Length, Stage)
        /// </summary>
        private sealed class IsolatedScriptError : Error
        {
            public IsolatedScriptError(object?[]? values)
            {
                if (values == null)
                {
                    Clear();
                    return;
                }
                Number = (int)values[0]!;
                Source = (string?)values[1] ?? "";
                Description = (string?)values[2] ?? "";
                HelpFile = (string?)values[3];
                HelpContext = (int)values[4]!;
                Text = (string?)values[5] ?? "";
                Line = (int)values[6]!;
                Column = (int)values[7]!;
                Severity = (ScriptDiagnosticSeverity)(int)values[8]!;
                Code = (string?)values[9] ?? "";
                Length = (int)values[10]!;
                Stage = (ScriptDiagnosticStage)(int)values[11]!;
                Fixes = ((object?[])values[12]!).Cast<object?[]>()
                    .Select(fix => new ScriptFix((string)fix[0]!, (bool)fix[1]!, ((object?[])fix[2]!).Cast<object?[]>().Select(edit => new ScriptTextEdit((int)edit[0]!, (int)edit[1]!, (int)edit[2]!, (string)edit[3]!)).ToArray()))
                    .ToArray();
            }

            public int Number { get; private set; }
            public string Source { get; private set; } = "";
            public string Description { get; private set; } = "";
            public string? HelpFile { get; private set; }
            public int HelpContext { get; private set; }
            public string Text { get; private set; } = "";
            public int Line { get; private set; }
            public int Column { get; private set; }
            public ScriptDiagnosticSeverity Severity { get; private set; }
            public string Code { get; private set; } = "";
            public int Length { get; private set; }
            public ScriptDiagnosticStage Stage { get; private set; }
            public IReadOnlyList<ScriptFix> Fixes { get; private set; } = Array.Empty<ScriptFix>();

            public void Clear()
            {
                Number = 0;
                Source = "";
                Description = "";
                HelpFile = null;
                HelpContext = 0;
                Text = "";
                Line = 0;
                Column = 0;
                Severity = ScriptDiagnosticSeverity.Error;
                Code = "";
                Length = 0;
                Stage = ScriptDiagnosticStage.Unknown;
                Fixes = Array.Empty<ScriptFix>();
            }
        }

        /// <summary>
        /// The Subs and Functions of the script, copied to the host (by name, case-insensitive, or by 1-based index)
        /// </summary>
        private sealed class IsolatedScriptProcedures : Procedures
        {
            private readonly Procedure[] _procedures;

            public IsolatedScriptProcedures(object?[] values)
            {
                _procedures = values.Cast<object?[]>().Select(v => (Procedure)new IsolatedScriptProcedure((string)v[0]!, (int)v[1]!, (bool)v[2]!)).ToArray();
            }

            public int Count => _procedures.Length;

            public Procedure this[object Index]
            {
                get
                {
                    if (Index is string name)
                        return _procedures.FirstOrDefault(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? throw new KeyNotFoundException("The script has no Sub or Function '" + name + "'");
                    int index = Convert.ToInt32(Index, CultureInfo.InvariantCulture);
                    return ((index >= 1) && (index <= _procedures.Length)) ? _procedures[index - 1] : throw new ArgumentOutOfRangeException(nameof(Index));
                }
            }

            public IEnumerator<Procedure> GetEnumerator() => ((IEnumerable<Procedure>)_procedures).GetEnumerator();

            IEnumerator IEnumerable.GetEnumerator() => _procedures.GetEnumerator();

            IEnumerator IScriptProcedureCollection.GetEnumerator() => _procedures.GetEnumerator();
        }

        private sealed class IsolatedScriptProcedure : Procedure
        {
            public IsolatedScriptProcedure(string name, int numArgs, bool hasReturnValue)
            {
                Name = name;
                NumArgs = numArgs;
                HasReturnValue = hasReturnValue;
            }

            public string Name { get; }
            public int NumArgs { get; }
            public bool HasReturnValue { get; }
        }
    }
}
