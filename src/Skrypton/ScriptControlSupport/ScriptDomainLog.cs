using System;
using System.Collections.Generic;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The bridge from the runtime logger of an engine in a script domain to the IRuntimeLogger of its engine in the host (issue #459 S1): the engine in
    /// the domain logs synchronously, on the thread of the run, through the receiver of the host (one per domain of the host - it never expires); the
    /// receiver gives the exception to the logger of the innermost run of the thread (ScriptDomainEngineProxy). The exception arrives as the domain
    /// service reads it back (IHostScriptDomainHostService.ReadFailure): a copy, a deputy or the original instance of an exception of a host object. A
    /// logger that fails never changes the run.
    /// </summary>
    internal sealed class ScriptDomainLog : MarshalByRefObject
    {
        [ThreadStatic]
        private static List<Run>? _runs;

        private ScriptDomainLog()
        {
        }

        /// <summary>
        /// The receiver of this domain, as the channel that the engines in a script domain log to (the start values of an engine)
        /// </summary>
        internal static Action<object?[]> Receiver { get; } = new ScriptDomainLog().Log;

        public override object? InitializeLifetimeService() => null;

        /// <summary>
        /// A run of an engine in a script domain on this thread: what its engine logs meanwhile goes to logger
        /// </summary>
        internal static IDisposable Enter(IRuntimeLogger logger, IHostScriptDomainHostService domainService)
        {
            Run run = new Run(logger, domainService);
            (_runs ??= new List<Run>()).Add(run);
            return run;
        }

        /// <summary>
        /// The entry of a log in the domain: the type name and the message of the exception and its chain as the domain service wrote it (null when the
        /// writing failed) - a log outside a run of the thread is dropped
        /// </summary>
        private void Log(object?[] entry)
        {
            if ((_runs == null) || (_runs.Count == 0))
                return;
            Run run = _runs[_runs.Count - 1];
            try
            {
                Exception exception = (entry[2] is object chain) ? run.DomainService.ReadFailure(chain) : new ScriptEngineException((string?)entry[0] ?? "", (string?)entry[1] ?? "", null);
                run.Logger.LogException(exception);
            }
            catch (Exception e) when (!(e is OutOfMemoryException)) // a logger that fails never changes the run
            {
                System.Diagnostics.Trace.WriteLine(e, "Skrypton");
            }
        }

        private sealed class Run : IDisposable
        {
            public Run(IRuntimeLogger logger, IHostScriptDomainHostService domainService)
            {
                Logger = logger;
                DomainService = domainService;
            }

            public IRuntimeLogger Logger { get; }

            public IHostScriptDomainHostService DomainService { get; }

            public void Dispose() => _ = _runs?.Remove(this);
        }
    }
}
