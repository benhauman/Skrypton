using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;
using Reply = Skrypton.ScriptControlSupport.ScriptDomainProtocol.Reply;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The proxy of an EagerScriptEngine in a script domain (issues #419, #457, #459) - not an engine: the EagerScriptEngine of the host
    /// (ScriptDomainScenario.DomainPerVersion or SharedDomain) checks each call as in the primary domain and passes it to the proxy, which sends it
    /// through the channel of the domain (a delegate with BCL values only, ScriptDomainProtocol) to the engine there, which translates, compiles and runs
    /// the script with the copy of Skrypton of the domain. A failure in the domain is raised as ScriptEngineException with the chain that the domain
    /// service read back (copies, deputies and the original instances of the host objects' exceptions - IHostScriptDomainHostService.ReadFailure), an
    /// abort as ScriptAbortedException (TimedOut); Error and Errors describe them. A cancellation token of the host cancels the run in the domain. On
    /// the .NET Framework the bound objects, the arguments and the results cross the AppDomain boundary: MarshalByRefObject objects are called in the
    /// domain of the host, the other values must be serializable.
    /// </summary>
    internal sealed class ScriptDomainEngineProxy : IDisposable
    {
        private static long _lastCall;

        private readonly IHostScriptDomainHostService _domainService;
        private readonly IRuntimeLogger _runtimeLogger;
        private Func<string, object?[], object?[]>? _channel;
        private Error _error = new DomainError(null);
        private IReadOnlyList<Error> _errors = Array.Empty<Error>();

        internal ScriptDomainEngineProxy(IHostScriptDomainHostService domainService, IRuntimeLogger runtimeLogger, Func<string, object?[], object?[]> channel)
        {
            _domainService = domainService;
            _runtimeLogger = runtimeLogger;
            _channel = channel;
        }

        public void DeclareObject(string name, Type type, bool addMembers) => Call(ScriptDomainProtocol.DeclareObject, name, type, addMembers);

        public void SetCode(string code) => Call(ScriptDomainProtocol.SetCode, code);

        public void SetVerificationMode(ScriptVerificationMode mode) => Call(ScriptDomainProtocol.SetVerificationMode, (int)mode);

        public void SetExecutionTimeLimit(TimeSpan limit) => Call(ScriptDomainProtocol.SetExecutionTimeLimit, limit);

        /// <summary>
        /// Phase 3, in the domain - the version there, behind a CompiledCodeHandle: its engines are EagerScriptEngines with the proxies of new engines of
        /// the version in the domain (each with a runtime host that the domain service builds there from the runtime host of CreateEngine)
        /// </summary>
        public ICompiledCodeVersion CompileCode(CultureInfo culture, ScriptEngineConfiguration configuration, IReadOnlyDictionary<string, Type> declaredObjects)
        {
            object?[] version = (object?[])Call(ScriptDomainProtocol.CompileCode)!;
            return new DomainVersion(_domainService, culture, configuration, declaredObjects, (string)version[0]!, (bool)version[1]!, new DomainProcedures((object?[])version[2]!), (Func<string, object?[], object?[]>)version[3]!);
        }

        /// <summary>
        /// A verification session in the domain (issue #464), behind the channel of the session there
        /// </summary>
        public IScriptVerificationSession StartVerificationSession() => new DomainVerificationSession(_domainService, (Func<string, object?[], object?[]>)Call(ScriptDomainProtocol.StartVerificationSession)!);

        public void BindObject(string name, object instance) => Call(ScriptDomainProtocol.BindObject, name, instance);

        /// <summary>
        /// Run the global code in the domain - a run (IHostScriptDomainHostService.EnterRun), so that the exceptions of the host objects reach the host
        /// as their original instances, and what the engine there logs goes to the runtime logger of the host (ScriptDomainLog)
        /// </summary>
        public void RunGlobalCode(CancellationToken cancellationToken)
        {
            long call = Interlocked.Increment(ref _lastCall);
            Exception? failure;
            using (_domainService.EnterRun())
            using (ScriptDomainLog.Enter(_runtimeLogger, _domainService))
            {
                object?[] reply = Cancellable(call, () => Send(ScriptDomainProtocol.RunGlobalCode, new object?[] { call }), cancellationToken);
                failure = ReadFailure(_domainService, reply);
            }
            if (failure != null)
                throw failure;
        }

        /// <summary>
        /// Call a Sub or Function of the script - a ByRef parameter that the procedure changes updates its element of args (also on the .NET
        /// Framework, where args is copied into the domain and back); a run as RunGlobalCode
        /// </summary>
        public object? CallProcedure(string name, object?[] args, CancellationToken cancellationToken)
        {
            long call = Interlocked.Increment(ref _lastCall);
            object?[] reply;
            Exception? failure;
            using (_domainService.EnterRun())
            using (ScriptDomainLog.Enter(_runtimeLogger, _domainService))
            {
                reply = Cancellable(call, () => Send(ScriptDomainProtocol.CallProcedure, new object?[] { name, args, call }), cancellationToken);
                failure = ReadFailure(_domainService, reply);
            }
            object?[] returned = (object?[])((object?[])reply[Reply.Arguments]!)[1]!;
            if (!ReferenceEquals(returned, args))
                Array.Copy(returned, args, Math.Min(returned.Length, args.Length));
            if (failure != null)
                throw failure;
            return reply[Reply.Result];
        }

        /// <summary>
        /// The error of the most recent operation - kept by the host, so it can be read after the domain is unloaded
        /// </summary>
        public Error Error => _error;

        public IReadOnlyList<Error> Errors => _errors;

        /// <summary>
        /// Close the channel: the engine in the domain is disposed, nothing of the domain is referenced any more
        /// </summary>
        public void Dispose()
        {
            Func<string, object?[], object?[]>? channel = _channel;
            _channel = null;
            if (channel != null)
                _ = channel(ScriptDomainProtocol.Close, Array.Empty<object?>());
        }

        /// <summary>
        /// A run that the token of the host cancels: the cancellation goes to the channel from the thread that cancels, for this call
        /// </summary>
        private object?[] Cancellable(long call, Func<object?[]> run, CancellationToken cancellationToken)
        {
            Func<string, object?[], object?[]> channel = GetChannel();
            using CancellationTokenRegistration registration = cancellationToken.Register(() => channel(ScriptDomainProtocol.Cancel, new object?[] { call }));
            return run();
        }

        private object? Call(string operation, params object?[] arguments)
        {
            object?[] reply = Send(operation, arguments);
            Exception? failure = ReadFailure(_domainService, reply);
            if (failure != null)
                throw failure;
            return reply[Reply.Result];
        }

        private Func<string, object?[], object?[]> GetChannel() => _channel ?? throw new ObjectDisposedException(nameof(EagerScriptEngine));

        private object?[] Send(string operation, object?[] arguments)
        {
            object?[] reply = GetChannel()(operation, arguments);
            _error = new DomainError((object?[]?)reply[Reply.Error]);
            _errors = ((object?[])reply[Reply.Errors]!).Select(values => (Error)new DomainError((object?[]?)values)).ToList();
            return reply;
        }

        /// <summary>
        /// The exception of the failure of a reply, null if the operation succeeded: an abort (the time limit or the cancellation of the host - issue
        /// #457) as ScriptAbortedException, any other failure as ScriptEngineException with the chain that the domain service reads back (issue #459) -
        /// the engine of the host checked the call before, so a failure here is one of the domain, never one of the use of the engine
        /// </summary>
        private static Exception? ReadFailure(IHostScriptDomainHostService domainService, object?[] reply)
        {
            if (!(reply[Reply.Failure] is object?[] failure))
                return null;
            if (failure[2] is bool timedOut)
                return new ScriptAbortedException(timedOut);
            return new ScriptEngineException((string?)failure[0] ?? "", (string?)failure[1] ?? "", (failure[3] is object chain) ? domainService.ReadFailure(chain) : null);
        }

        /// <summary>
        /// A compiled version in the domain (behind the CompiledCodeHandle of CompileCode): its engines are EagerScriptEngines with the proxies of new
        /// engines of the version in the domain; Release closes its channel (the version in the domain is released)
        /// </summary>
        private sealed class DomainVersion : ICompiledCodeVersion
        {
            private readonly IHostScriptDomainHostService _domainService;
            private readonly CultureInfo _culture;
            private readonly ScriptEngineConfiguration _configuration;
            private readonly IReadOnlyDictionary<string, Type> _declaredObjects;
            private Func<string, object?[], object?[]>? _channel;

            public DomainVersion(IHostScriptDomainHostService domainService, CultureInfo culture, ScriptEngineConfiguration configuration, IReadOnlyDictionary<string, Type> declaredObjects, string key, bool reused, Procedures procedures, Func<string, object?[], object?[]> channel)
            {
                _domainService = domainService;
                _culture = culture;
                _configuration = configuration;
                _declaredObjects = declaredObjects;
                Key = key;
                Reused = reused;
                Procedures = procedures;
                _channel = channel;
            }

            public string Key { get; }

            public bool Reused { get; }

            public Procedures Procedures { get; }

            /// <summary>
            /// A new engine of the version - in the domain it runs with a runtime host that the domain builds from the description of runtimeHost
            /// (IHostScriptDomainHostService.DescribeRuntimeHost); what the engine there logs goes to runtimeLogger (ScriptDomainLog). The engine of the
            /// host checks its calls with the declared objects and the procedures of the version (issue #459).
            /// </summary>
            public IEagerScriptEngine CreateEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger)
            {
                Func<string, object?[], object?[]> channel = _channel ?? throw new ObjectDisposedException(nameof(CompiledCodeHandle));
                object?[] reply = channel(ScriptDomainProtocol.CreateEngine, new object?[] { _domainService.DescribeRuntimeHost(runtimeHost) });
                Exception? failure = ReadFailure(_domainService, reply);
                if (failure != null)
                    throw failure;
                ScriptDomainEngineProxy engine = new ScriptDomainEngineProxy(_domainService, runtimeLogger, (Func<string, object?[], object?[]>)reply[Reply.Result]!);
                return new EagerScriptEngine(runtimeHost, runtimeLogger, _culture, _configuration, engine, _declaredObjects, Procedures);
            }

            public void Release()
            {
                Func<string, object?[], object?[]>? channel = _channel;
                _channel = null;
                if (channel == null)
                    return;
                Exception? failure = ReadFailure(_domainService, channel(ScriptDomainProtocol.Close, Array.Empty<object?>()));
                if (failure != null)
                    throw failure;
            }
        }

        /// <summary>
        /// A verification session in the domain (issue #464): Verify sends the parts through the channel of the session and copies the result to the
        /// host; Dispose closes the channel (the session there is disposed)
        /// </summary>
        private sealed class DomainVerificationSession : IScriptVerificationSession
        {
            private readonly IHostScriptDomainHostService _domainService;
            private Func<string, object?[], object?[]>? _channel;

            public DomainVerificationSession(IHostScriptDomainHostService domainService, Func<string, object?[], object?[]> channel)
            {
                _domainService = domainService;
                _channel = channel;
            }

            public ScriptVerification Verify(IReadOnlyList<ScriptPart> parts)
            {
                if (parts == null) throw new ArgumentNullException(nameof(parts));
                if (parts.Any(p => p == null)) throw new ArgumentException("A part is null", nameof(parts));
                Func<string, object?[], object?[]> channel = _channel ?? throw new ObjectDisposedException(nameof(IScriptVerificationSession));
                object?[] reply = channel(ScriptDomainProtocol.Verify, new object?[] { parts.Select(p => new object?[] { p.Name, p.Code }).ToArray() });
                Exception? failure = ReadFailure(_domainService, reply);
                if (failure != null)
                    throw failure;
                return ScriptVerification.FromValues((object?[])reply[Reply.Result]!);
            }

            public void Dispose()
            {
                Func<string, object?[], object?[]>? channel = _channel;
                _channel = null;
                if (channel != null)
                    _ = channel(ScriptDomainProtocol.Close, Array.Empty<object?>());
            }
        }

        /// <summary>
        /// An Error of the engine in the domain, copied to the host (Number, Source, Description, HelpFile, HelpContext, Text, Line, Column, Severity,
        /// Code, Length, Stage, Fixes)
        /// </summary>
        private sealed class DomainError : Error
        {
            public DomainError(object?[]? values)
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
        private sealed class DomainProcedures : Procedures
        {
            private readonly Procedure[] _procedures;

            public DomainProcedures(object?[] values)
            {
                _procedures = values.Cast<object?[]>().Select(v => (Procedure)new DomainProcedure((string)v[0]!, (int)v[1]!, (bool)v[2]!)).ToArray();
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

        private sealed class DomainProcedure : Procedure
        {
            public DomainProcedure(string name, int numArgs, bool hasReturnValue)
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
