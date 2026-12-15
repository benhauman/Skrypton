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
        /// engine of its version)
        /// </summary>
        public static Func<string, object?[], object?[]> CreateEngineChannel(object?[] engineStart, object?[] runtimeHostDescription, Func<object?[], IRuntimeHost> createRuntimeHost)
        {
            if ((engineStart == null) || (engineStart.Length != 2)) throw new ArgumentException("The start values of an EagerScriptEngine are expected", nameof(engineStart));
            if (runtimeHostDescription == null) throw new ArgumentNullException(nameof(runtimeHostDescription));
            if (createRuntimeHost == null) throw new ArgumentNullException(nameof(createRuntimeHost));
            CultureInfo culture = CultureInfo.GetCultureInfo((string)engineStart[0]!);
            ScriptEngineConfiguration configuration = ScriptEngineConfiguration.FromValues((object?[])engineStart[1]!, ScriptDomainScenario.PrimaryDomain);
            return new EngineDispatcher(new EagerScriptEngine(createRuntimeHost(runtimeHostDescription), new TraceRuntimeLogger(), culture, configuration), createRuntimeHost).Invoke;
        }

        /// <summary>
        /// An engine inside the domain, called through its channel (the Invoke delegate). On the .NET Framework the delegate crosses the AppDomain
        /// boundary as a reference: the dispatcher is a MarshalByRefObject without a lease, it lives until the channel is closed or the domain unloaded.
        /// </summary>
        private sealed class EngineDispatcher : MarshalByRefObject
        {
            private readonly IEagerScriptEngine _engine;
            private readonly Func<object?[], IRuntimeHost> _createRuntimeHost;
            private CancellationTokenSource? _running; // the cancellation of the running RunGlobalCode / CallProcedure (Operations.Cancel)
            private long _runningCall; // the call id of _running
            private long _cancelledCall; // the call id that the host cancelled - also before the call started
            private readonly object _cancelLock = new object();

            public EngineDispatcher(IEagerScriptEngine engine, Func<object?[], IRuntimeHost> createRuntimeHost)
            {
                _engine = engine;
                _createRuntimeHost = createRuntimeHost;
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
                catch (Exception e) when (!(e is OutOfMemoryException)) // the exception of the engine goes to the host as its type name and message
                {
                    failure = ScriptDomainProtocol.Failure(e);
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
                        return new object?[] { handle.Key, handle.Reused, ScriptDomainProtocol.ToValues(handle.Procedures), (Func<string, object?[], object?[]>)new VersionDispatcher(handle, _createRuntimeHost).Invoke };
                    case ScriptDomainProtocol.BindObject:
                        _engine.BindObject((string)arguments[0]!, arguments[1]!);
                        return null;
                    case ScriptDomainProtocol.Procedures:
                        return ScriptDomainProtocol.ToValues(_engine.Procedures);
                    case ScriptDomainProtocol.ContainsProcedure:
                        return _engine.ContainsProcedure((string)arguments[0]!);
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
            private readonly Func<object?[], IRuntimeHost> _createRuntimeHost;

            public VersionDispatcher(CompiledCodeHandle handle, Func<object?[], IRuntimeHost> createRuntimeHost)
            {
                _handle = handle;
                _createRuntimeHost = createRuntimeHost;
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
                            IEagerScriptEngine engine = _handle.CreateEngine(_createRuntimeHost((object?[])arguments[0]!), new TraceRuntimeLogger());
                            return new object?[] { null, (Func<string, object?[], object?[]>)new EngineDispatcher(engine, _createRuntimeHost).Invoke };
                        case ScriptDomainProtocol.Close:
                            _handle.Dispose();
                            return new object?[] { null, null };
                        default:
                            throw new ArgumentException("Unknown operation: " + operation, nameof(operation));
                    }
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    return new object?[] { ScriptDomainProtocol.Failure(e), null };
                }
            }
        }

        /// <summary>
        /// The runtime logger of the engines of the domain: the trace listeners of the domain
        /// </summary>
        private sealed class TraceRuntimeLogger : IRuntimeLogger
        {
            public void LogException(Exception exception) => System.Diagnostics.Trace.WriteLine(exception, "Skrypton");
        }
    }

    /// <summary>
    /// The protocol of the channels of a script domain (issue #457): the operations (a channel is closed by Close), the positions of a reply and the
    /// values of errors and procedures. A reply of an engine channel: the failure (null, or the type name and the message of the exception and, for an
    /// aborted run, whether it timed out), the result, the arguments (ByRef arguments of CallProcedure changed), the Error and the Errors of the engine.
    /// The result of CompileCode: the key, Reused, the procedures and the channel of the version; the result of CreateEngine of a version: the channel
    /// of the new engine.
    /// </summary>
    internal static class ScriptDomainProtocol
    {
        internal const string DeclareObject = nameof(DeclareObject);
        internal const string SetCode = nameof(SetCode);
        internal const string CompileCode = nameof(CompileCode);
        internal const string BindObject = nameof(BindObject);
        internal const string Procedures = nameof(Procedures);
        internal const string ContainsProcedure = nameof(ContainsProcedure);
        internal const string RunGlobalCode = nameof(RunGlobalCode);
        internal const string CallProcedure = nameof(CallProcedure);
        internal const string Cancel = nameof(Cancel);
        internal const string SetVerificationMode = nameof(SetVerificationMode);
        internal const string SetExecutionTimeLimit = nameof(SetExecutionTimeLimit);
        internal const string CreateEngine = nameof(CreateEngine);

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
        /// The start values of an engine in a domain: the name of the culture and the configuration
        /// </summary>
        internal static object?[] EngineStart(CultureInfo culture, ScriptEngineConfiguration configuration) => new object?[] { culture.Name, configuration.ToValues() };

        internal static object?[] Failure(Exception e) => new object?[] { e.GetType().FullName, e.Message, ScriptAbortedException.Find(e)?.TimedOut };

        internal static object?[] ToValues(Procedures procedures) => procedures.Select(p => new object?[] { p.Name, p.NumArgs, p.HasReturnValue }).ToArray();

        internal static object?[] ToValues(Error error) => new object?[] { error.Number, error.Source, error.Description, error.HelpFile, error.HelpContext, error.Text, error.Line, error.Column, (int)error.Severity, error.Code, error.Length, (int)error.Stage, error.Fixes.Select(fix => new object?[] { fix.Title, fix.IsPreferred, fix.Edits.Select(edit => new object?[] { edit.Line, edit.Column, edit.Length, edit.NewText }).ToArray() }).ToArray() };
    }
}
