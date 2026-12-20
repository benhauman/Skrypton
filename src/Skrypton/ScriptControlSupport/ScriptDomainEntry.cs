using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using Skrypton.RuntimeSupport;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The entry of the copy of Skrypton inside a script domain (issue #457) - not for consumers: the domain service of a runtime host
    /// (IHostScriptDomainHostService) starts an engine in its domain through it, by name, because the copy in the domain is another instance of this
    /// assembly. Only BCL types cross: values and the channel delegate.
    /// </summary>
    public static class ScriptDomainEntry
    {
        /// <summary>
        /// An EagerScriptEngine in this domain (in its primary domain) and its channel: engineStart are the values that the EagerScriptEngine of the host
        /// gave the domain service (IHostScriptDomainHostService.OpenChannel), runtimeHostDescription the values of
        /// IHostScriptDomainHostService.DescribeRuntimeHost, from which createRuntimeHost builds the runtime host of the engine here (and of each further
        /// engine of its version). writeFailure writes the exception of a failure for IHostScriptDomainHostService.ReadFailure in the host (issue #459),
        /// with the runtime host of the engine (its exception data collectors), or null for a failure without an engine.
        /// </summary>
        public static Func<string, object?[], object?[]> CreateEngineChannel(object?[] engineStart, object?[] runtimeHostDescription, Func<object?[], IRuntimeHost> createRuntimeHost, Func<IRuntimeHost?, Exception, object> writeFailure)
        {
            if ((engineStart == null) || (engineStart.Length != 3)) throw new ArgumentException("The start values of an EagerScriptEngine are expected", nameof(engineStart));
            if (runtimeHostDescription == null) throw new ArgumentNullException(nameof(runtimeHostDescription));
            if (createRuntimeHost == null) throw new ArgumentNullException(nameof(createRuntimeHost));
            if (writeFailure == null) throw new ArgumentNullException(nameof(writeFailure));
            CultureInfo culture = CultureInfo.GetCultureInfo((string)engineStart[0]!);
            ScriptEngineConfiguration configuration = ScriptEngineConfiguration.InsideScriptDomain((object?[])engineStart[1]!);
            DomainServices services = new DomainServices(createRuntimeHost, writeFailure, (Action<object?[]>)engineStart[2]!);
            IRuntimeHost runtimeHost = createRuntimeHost(runtimeHostDescription);
            return new EngineDispatcher(new EagerScriptEngine(runtimeHost, new DomainLogger(runtimeHost, services), culture, configuration), runtimeHost, services).Invoke;
        }

        /// <summary>
        /// What the dispatchers of a domain get from the domain service: the runtime host of an engine from its description, and the writing of a failure
        /// </summary>
        private sealed class DomainServices
        {
            private readonly Func<IRuntimeHost?, Exception, object> _writeFailure;
            private readonly Action<object?[]> _log;

            public DomainServices(Func<object?[], IRuntimeHost> createRuntimeHost, Func<IRuntimeHost?, Exception, object> writeFailure, Action<object?[]> log)
            {
                CreateRuntimeHost = createRuntimeHost;
                _writeFailure = writeFailure;
                _log = log;
            }

            public Func<object?[], IRuntimeHost> CreateRuntimeHost { get; }

            /// <summary>
            /// The failure of a reply: the type name and the message of the exception, for an abort whether it timed out, and the chain as the domain
            /// service writes it - the failure stays when the writing fails (the chain is null then)
            /// </summary>
            public object?[] Failure(IRuntimeHost? runtimeHost, Exception exception)
            {
                return new object?[] { exception.GetType().FullName, exception.Message, ScriptAbortedException.Find(exception)?.TimedOut, Write(runtimeHost, exception) };
            }

            /// <summary>
            /// Log an exception of an engine of the domain to the runtime logger of its engine in the host (ScriptDomainLog), synchronously: the type name
            /// and the message of the exception and its chain - a log that does not reach the host goes to the trace listeners of the domain, it never
            /// changes the run
            /// </summary>
            public void Log(IRuntimeHost runtimeHost, Exception exception)
            {
                try
                {
                    _log(new object?[] { exception.GetType().FullName, exception.Message, Write(runtimeHost, exception) });
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    System.Diagnostics.Trace.WriteLine(exception, "Skrypton");
                    System.Diagnostics.Trace.WriteLine(e, "Skrypton");
                }
            }

            /// <summary>
            /// The chain of an exception as the domain service writes it, null when the writing fails (the failure or the log stays)
            /// </summary>
            private object? Write(IRuntimeHost? runtimeHost, Exception exception)
            {
                try
                {
                    return _writeFailure(runtimeHost, exception);
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    return null;
                }
            }
        }

        /// <summary>
        /// An engine inside the domain, called through its channel (the Invoke delegate). On the .NET Framework the delegate crosses the AppDomain
        /// boundary as a reference: the dispatcher is a MarshalByRefObject without a lease, it lives until the channel is closed or the domain unloaded.
        /// </summary>
        private sealed class EngineDispatcher : MarshalByRefObject
        {
            private readonly IEagerScriptEngine _engine;
            private readonly IRuntimeHost _runtimeHost;
            private readonly DomainServices _services;
            private CancellationTokenSource? _running; // the cancellation of the running RunGlobalCode / CallProcedure (Operations.Cancel)
            private long _runningCall; // the call id of _running
            private long _cancelledCall; // the call id that the host cancelled - also before the call started
            private readonly object _cancelLock = new object();

            public EngineDispatcher(IEagerScriptEngine engine, IRuntimeHost runtimeHost, DomainServices services)
            {
                _engine = engine;
                _runtimeHost = runtimeHost;
                _services = services;
            }

            public override object? InitializeLifetimeService() => null;

            public object?[] Invoke(string operation, object?[] arguments)
            {
                if (operation == ScriptDomainProtocol.Cancel)
                {
                    // from another thread of the host, while the engine runs (or before the call started): no reply of the engine state
                    lock (_cancelLock)
                    {
                        _cancelledCall = (long)arguments[0]!;
                        if (_runningCall == _cancelledCall)
                            _running?.Cancel();
                    }
                    return new object?[] { null, null, arguments, null, Array.Empty<object?>() };
                }
                object?[]? failure = null;
                object? result = null;
                try
                {
                    result = Run(operation, arguments);
                }
                catch (Exception e) when (!(e is OutOfMemoryException)) // the exception of the engine goes to the host with its chain (issue #459)
                {
                    failure = _services.Failure(_runtimeHost, e);
                }
                return new object?[] { failure, result, arguments, ScriptDomainProtocol.ToValues(_engine.Error), _engine.Errors.Select(ScriptDomainProtocol.ToValues).ToArray() };
            }

            private object? Run(string operation, object?[] arguments)
            {
                switch (operation)
                {
                    case ScriptDomainProtocol.DeclareObject:
                        _engine.DeclareObject((string)arguments[0]!, (Type)arguments[1]!, (bool)arguments[2]!);
                        return null;
                    case ScriptDomainProtocol.SetCode:
                        _engine.SetCode((string)arguments[0]!);
                        return null;
                    case ScriptDomainProtocol.CompileCode:
                        CompiledCodeHandle handle = _engine.CompileCode();
                        return new object?[] { handle.Key, handle.Reused, ScriptDomainProtocol.ToValues(handle.Procedures), (Func<string, object?[], object?[]>)new VersionDispatcher(handle, _services).Invoke };
                    case ScriptDomainProtocol.StartVerificationSession:
                        return (Func<string, object?[], object?[]>)new SessionDispatcher(_engine.StartVerificationSession(), _services).Invoke;
                    case ScriptDomainProtocol.BindObject:
                        _engine.BindObject((string)arguments[0]!, arguments[1]!);
                        return null;
                    case ScriptDomainProtocol.RunGlobalCode:
                        return Cancellable((long)arguments[0]!, token =>
                        {
                            _engine.RunGlobalCode(token);
                            return null;
                        });
                    case ScriptDomainProtocol.CallProcedure:
                        return Cancellable((long)arguments[2]!, token => _engine.CallProcedure((string)arguments[0]!, token, (object?[])arguments[1]!));
                    case ScriptDomainProtocol.SetVerificationMode:
                        _engine.VerificationMode = (ScriptVerificationMode)(int)arguments[0]!;
                        return null;
                    case ScriptDomainProtocol.SetExecutionTimeLimit:
                        _engine.ExecutionTimeLimit = (TimeSpan)arguments[0]!;
                        return null;
                    case ScriptDomainProtocol.Close:
                        _engine.Dispose();
                        return null;
                    default:
                        throw new ArgumentException("Unknown operation: " + operation, nameof(operation));
                }
            }

            private object? Cancellable(long call, Func<CancellationToken, object?> run)
            {
                using CancellationTokenSource cancellation = new CancellationTokenSource();
                lock (_cancelLock)
                {
                    _running = cancellation;
                    _runningCall = call;
                    if (_cancelledCall == call)
                        cancellation.Cancel(); // cancelled before it started
                }
                try
                {
                    return run(cancellation.Token);
                }
                finally
                {
                    lock (_cancelLock)
                    {
                        _runningCall = 0;
                        _running = null;
                    }
                }
            }
        }

        /// <summary>
        /// A compiled version inside the domain (the CompiledCodeHandle of CompileCode), called through its channel: it creates further engines of the
        /// version in the domain (each with the runtime host of its description) and releases the version when the channel is closed
        /// </summary>
        private sealed class VersionDispatcher : MarshalByRefObject
        {
            private readonly CompiledCodeHandle _handle;
            private readonly DomainServices _services;

            public VersionDispatcher(CompiledCodeHandle handle, DomainServices services)
            {
                _handle = handle;
                _services = services;
            }

            public override object? InitializeLifetimeService() => null;

            /// <summary>
            /// The reply: the failure (as the engine channel) and the result - the channel of a new engine for CreateEngine
            /// </summary>
            public object?[] Invoke(string operation, object?[] arguments)
            {
                try
                {
                    switch (operation)
                    {
                        case ScriptDomainProtocol.CreateEngine:
                            IRuntimeHost runtimeHost = _services.CreateRuntimeHost((object?[])arguments[0]!);
                            IEagerScriptEngine engine = _handle.CreateEngine(runtimeHost, new DomainLogger(runtimeHost, _services));
                            return new object?[] { null, (Func<string, object?[], object?[]>)new EngineDispatcher(engine, runtimeHost, _services).Invoke };
                        case ScriptDomainProtocol.Close:
                            _handle.Dispose();
                            return new object?[] { null, null };
                        default:
                            throw new ArgumentException("Unknown operation: " + operation, nameof(operation));
                    }
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    return new object?[] { _services.Failure(null, e), null };
                }
            }
        }

        /// <summary>
        /// A verification session inside the domain (issue #464), called through its channel: Verify with the parts (name and code each), Close disposes
        /// the session. The reply: the failure (as the engine channel) and the result - the values of the ScriptVerification for Verify.
        /// </summary>
        private sealed class SessionDispatcher : MarshalByRefObject
        {
            private readonly IScriptVerificationSession _session;
            private readonly DomainServices _services;
            private readonly object _lock = new object();

            public SessionDispatcher(IScriptVerificationSession session, DomainServices services)
            {
                _session = session;
                _services = services;
            }

            public override object? InitializeLifetimeService() => null;

            public object?[] Invoke(string operation, object?[] arguments)
            {
                try
                {
                    lock (_lock)
                    {
                        switch (operation)
                        {
                            case ScriptDomainProtocol.Verify:
                                ScriptPart[] parts = ((object?[])arguments[0]!).Cast<object?[]>().Select(p => new ScriptPart((string)p[0]!, (string)p[1]!)).ToArray();
                                return new object?[] { null, _session.Verify(parts).ToValues() };
                            case ScriptDomainProtocol.Close:
                                _session.Dispose();
                                return new object?[] { null, null };
                            default:
                                throw new ArgumentException("Unknown operation: " + operation, nameof(operation));
                        }
                    }
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    return new object?[] { _services.Failure(null, e), null };
                }
            }
        }

        /// <summary>
        /// The runtime logger of an engine of the domain: the runtime logger of its engine in the host (issue #459 S1)
        /// </summary>
        private sealed class DomainLogger : IRuntimeLogger
        {
            private readonly IRuntimeHost _runtimeHost;
            private readonly DomainServices _services;

            public DomainLogger(IRuntimeHost runtimeHost, DomainServices services)
            {
                _runtimeHost = runtimeHost;
                _services = services;
            }

            public void LogException(Exception exception) => _services.Log(_runtimeHost, exception);
        }
    }

    /// <summary>
    /// The protocol of the channels of a script domain (issue #457): the operations (a channel is closed by Close), the positions of a reply and the
    /// values of errors and procedures. A reply of an engine channel: the failure (null, or the type name and the message of the exception, for an
    /// aborted run whether it timed out, and its chain as the domain service wrote it - issue #459), the result, the arguments (ByRef arguments of
    /// CallProcedure changed), the Error and the Errors of the engine.
    /// The result of CompileCode: the key, Reused, the procedures and the channel of the version; the result of CreateEngine of a version: the channel
    /// of the new engine.
    /// </summary>
    internal static class ScriptDomainProtocol
    {
        internal const string DeclareObject = nameof(DeclareObject);
        internal const string SetCode = nameof(SetCode);
        internal const string CompileCode = nameof(CompileCode);
        internal const string BindObject = nameof(BindObject);
        internal const string RunGlobalCode = nameof(RunGlobalCode);
        internal const string CallProcedure = nameof(CallProcedure);
        internal const string Cancel = nameof(Cancel);
        internal const string SetVerificationMode = nameof(SetVerificationMode);
        internal const string SetExecutionTimeLimit = nameof(SetExecutionTimeLimit);
        internal const string CreateEngine = nameof(CreateEngine);
        internal const string StartVerificationSession = nameof(StartVerificationSession);
        internal const string Verify = nameof(Verify);

        /// <summary>
        /// The last operation of every channel (an engine is disposed, a version released) - the name that IHostScriptDomainHostService documents
        /// </summary>
        internal const string Close = "Close";

        /// <summary>
        /// The positions of a reply
        /// </summary>
        internal static class Reply
        {
            internal const int Failure = 0;
            internal const int Result = 1;
            internal const int Arguments = 2;
            internal const int Error = 3;
            internal const int Errors = 4;
        }

        /// <summary>
        /// The start values of an engine in a domain: the name of the culture, the configuration and the channel of its log (ScriptDomainLog)
        /// </summary>
        internal static object?[] EngineStart(CultureInfo culture, ScriptEngineConfiguration configuration) => new object?[] { culture.Name, configuration.ToValues(), ScriptDomainLog.Receiver };

        internal static object?[] ToValues(Procedures procedures) => procedures.Select(p => new object?[] { p.Name, p.NumArgs, p.HasReturnValue }).ToArray();

        internal static object?[] ToValues(Error error) => new object?[] { error.Number, error.Source, error.Description, error.HelpFile, error.HelpContext, error.Text, error.Line, error.Column, (int)error.Severity, error.Code, error.Length, (int)error.Stage, error.Fixes.Select(fix => new object?[] { fix.Title, fix.IsPreferred, fix.Edits.Select(edit => new object?[] { edit.Line, edit.Column, edit.Length, edit.NewText }).ToArray() }).ToArray() };
    }
}
