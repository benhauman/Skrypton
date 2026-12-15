using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows
{
    /// <summary>
    /// The entry of a script domain (issues #419, #457) - it runs inside the domain, with the copy of Skrypton of the domain. Not for hosts: an
    /// EagerScriptEngine of ScriptDomainScenario.DomainPerVersion or SharedDomain calls it through the script domain service of WindowsRuntimeHost (on
    /// .NET through the copy of Skrypton.Windows in the load context, on the .NET Framework through AppDomain.DoCallBack).
    /// </summary>
    public static class IsolatedScriptDomainEntry
    {
        /// <summary>
        /// Create an EagerScriptEngine inside the domain and return its channel - only BCL types cross the boundary (CultureInfo, values, delegates):
        /// the configuration of ScriptEngineConfiguration.ToValues (the engine runs in the primary domain of the script domain) and the runtime host
        /// of WindowsRuntimeHostSetup.Describe
        /// </summary>
        public static Func<string, object?[], object?[]> CreateEngineChannel(CultureInfo culture, object?[] configuration, object?[] host)
        {
            if (culture == null) throw new ArgumentNullException(nameof(culture));
            if (configuration == null) throw new ArgumentNullException(nameof(configuration));
            if ((host == null) || (host.Length != 3)) throw new ArgumentException("The values of WindowsRuntimeHostSetup.Describe are expected", nameof(host));
            ScriptEngineConfiguration inTheDomain = ScriptEngineConfiguration.FromValues(configuration, ScriptDomainScenario.PrimaryDomain);
            return new EngineDispatcher(new EagerScriptEngine(WindowsRuntimeHost.FromDescription(host), new TraceRuntimeLogger(), culture, inTheDomain)).Invoke;
        }
#if NETFRAMEWORK

        internal const string CultureKey = "Skrypton.Isolated.Culture";
        internal const string ConfigurationKey = "Skrypton.Isolated.Configuration";
        internal const string HostKey = "Skrypton.Isolated.Host";
        internal const string ChannelKey = "Skrypton.Isolated.Channel";

        /// <summary>
        /// AppDomain.DoCallBack of ScriptDomain.CreateEngine: the arguments and the channel go through the data of the AppDomain
        /// </summary>
        internal static void CreateEngineChannelInCurrentDomain()
        {
            AppDomain domain = AppDomain.CurrentDomain;
            domain.SetData(ChannelKey, CreateEngineChannel((CultureInfo)domain.GetData(CultureKey), (object?[])domain.GetData(ConfigurationKey), (object?[])domain.GetData(HostKey)));
        }
#endif

        /// <summary>
        /// The operations of IsolatedScriptEngine and of its compiled versions, sent through the channels
        /// </summary>
        internal static class Operations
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
            internal const string GetVerificationMode = nameof(GetVerificationMode);
            internal const string SetVerificationMode = nameof(SetVerificationMode);
            internal const string GetExecutionTimeLimit = nameof(GetExecutionTimeLimit);
            internal const string SetExecutionTimeLimit = nameof(SetExecutionTimeLimit);
            internal const string Dispose = nameof(Dispose);

            // the channel of a compiled version (the result of CompileCode)
            internal const string CreateEngine = nameof(CreateEngine);
            internal const string Release = nameof(Release);
        }

        /// <summary>
        /// The positions of the reply of an engine channel: the failure (null, or the type name and the message of the exception and, for an
        /// aborted run, whether it timed out), the result, the
        /// arguments (ByRef arguments of CallProcedure changed), the Error and the Errors of the engine (each: Number, Source, Description, HelpFile,
        /// HelpContext, Text, Line, Column, Severity, Code, Length, Stage, Fixes: each Title, IsPreferred, Edits - Line, Column, Length, NewText). The result of CompileCode: the key, Reused, the procedures and the channel of the version.
        /// </summary>
        internal static class Reply
        {
            internal const int Failure = 0;
            internal const int Result = 1;
            internal const int Arguments = 2;
            internal const int Error = 3;
            internal const int Errors = 4;
        }

        private static object?[] ProceduresToValues(Procedures procedures) => procedures.Select(p => new object?[] { p.Name, p.NumArgs, p.HasReturnValue }).ToArray();

        private static object?[] Failure(Exception e) => new object?[] { e.GetType().FullName, e.Message, Skrypton.RuntimeSupport.ScriptAbortedException.Find(e)?.TimedOut };

        /// <summary>
        /// An engine inside the domain, called through its Invoke delegate. On the .NET Framework the delegate crosses the AppDomain boundary as a
        /// reference: the channel is a MarshalByRefObject that lives as long as the domain.
        /// </summary>
        private sealed class EngineDispatcher
#if NETFRAMEWORK
            : MarshalByRefObject
#endif
        {
            private readonly IEagerScriptEngine _engine;
            private CancellationTokenSource? _running; // the cancellation of the running RunGlobalCode / CallProcedure (Operations.Cancel)
            private long _runningCall; // the call id of _running
            private long _cancelledCall; // the call id that the host cancelled - also before the call started
            private readonly object _cancelLock = new object();

            public EngineDispatcher(IEagerScriptEngine engine)
            {
                _engine = engine;
            }
#if NETFRAMEWORK

            /// <summary>
            /// No lease: the channel lives until the engine is disposed or the AppDomain is unloaded
            /// </summary>
            public override object? InitializeLifetimeService() => null;
#endif

            public object?[] Invoke(string operation, object?[] arguments)
            {
                if (operation == Operations.Cancel)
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
                    failure = Failure(e);
                }
                return new object?[] { failure, result, arguments, ToValues(_engine.Error), _engine.Errors.Select(ToValues).ToArray() };
            }

            private object? Run(string operation, object?[] arguments)
            {
                switch (operation)
                {
                    case Operations.DeclareObject:
                        _engine.DeclareObject((string)arguments[0]!, (Type)arguments[1]!, (bool)arguments[2]!);
                        return null;
                    case Operations.SetCode:
                        _engine.SetCode((string)arguments[0]!);
                        return null;
                    case Operations.CompileCode:
                        CompiledCodeHandle handle = _engine.CompileCode();
                        return new object?[] { handle.Key, handle.Reused, ProceduresToValues(handle.Procedures), (Func<string, object?[], object?[]>)new VersionDispatcher(handle).Invoke };
                    case Operations.BindObject:
                        _engine.BindObject((string)arguments[0]!, arguments[1]!);
                        return null;
                    case Operations.Procedures:
                        return ProceduresToValues(_engine.Procedures);
                    case Operations.ContainsProcedure:
                        return _engine.ContainsProcedure((string)arguments[0]!);
                    case Operations.RunGlobalCode:
                        return Cancellable((long)arguments[0]!, token =>
                        {
                            _engine.RunGlobalCode(token);
                            return null;
                        });
                    case Operations.CallProcedure:
                        return Cancellable((long)arguments[2]!, token => _engine.CallProcedure((string)arguments[0]!, token, (object?[])arguments[1]!));
                    case Operations.GetVerificationMode:
                        return (int)_engine.VerificationMode;
                    case Operations.SetVerificationMode:
                        _engine.VerificationMode = (ScriptVerificationMode)(int)arguments[0]!;
                        return null;
                    case Operations.GetExecutionTimeLimit:
                        return _engine.ExecutionTimeLimit;
                    case Operations.SetExecutionTimeLimit:
                        _engine.ExecutionTimeLimit = (TimeSpan)arguments[0]!;
                        return null;
                    case Operations.Dispose:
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

            private static object?[] ToValues(Error error) => new object?[] { error.Number, error.Source, error.Description, error.HelpFile, error.HelpContext, error.Text, error.Line, error.Column, (int)error.Severity, error.Code, error.Length, (int)error.Stage, error.Fixes.Select(fix => new object?[] { fix.Title, fix.IsPreferred, fix.Edits.Select(edit => new object?[] { edit.Line, edit.Column, edit.Length, edit.NewText }).ToArray() }).ToArray() };
        }

        /// <summary>
        /// A compiled version inside the domain (the CompiledCodeHandle of CompileCode): it creates further engines of the version in the domain and
        /// releases the version
        /// </summary>
        private sealed class VersionDispatcher
#if NETFRAMEWORK
            : MarshalByRefObject
#endif
        {
            private readonly CompiledCodeHandle _handle;

            public VersionDispatcher(CompiledCodeHandle handle)
            {
                _handle = handle;
            }
#if NETFRAMEWORK

            /// <summary>
            /// No lease: the channel lives until the version is released or the AppDomain is unloaded
            /// </summary>
            public override object? InitializeLifetimeService() => null;
#endif

            /// <summary>
            /// The reply: the failure (as the engine channel) and the result - the channel of a new engine for CreateEngine (its argument: the runtime
            /// host of WindowsRuntimeHostSetup.Describe)
            /// </summary>
            public object?[] Invoke(string operation, object?[] arguments)
            {
                try
                {
                    switch (operation)
                    {
                        case Operations.CreateEngine:
                            return new object?[] { null, (Func<string, object?[], object?[]>)new EngineDispatcher(_handle.CreateEngine(WindowsRuntimeHost.FromDescription((object?[])arguments[0]!), new TraceRuntimeLogger())).Invoke };
                        case Operations.Release:
                            _handle.Dispose();
                            return new object?[] { null, null };
                        default:
                            throw new ArgumentException("Unknown operation: " + operation, nameof(operation));
                    }
                }
                catch (Exception e) when (!(e is OutOfMemoryException))
                {
                    return new object?[] { Failure(e), null };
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
}
