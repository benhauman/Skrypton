using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows
{
    /// <summary>
    /// The script domains of EagerScriptEngine on Windows (issue #457) - registered by WindowsRuntimeHost.CreateDefault. The domains are shared by the
    /// engines of the process: a pool for each scenario and setup of the domains (WindowsRuntimeHostSetup: DomainName, ApplicationBase,
    /// ConfigurationFile). Each engine runs with a runtime host that the WindowsRuntimeHostSetup of its host builds inside the domain.
    /// </summary>
    internal sealed class WindowsHostScriptDomainHostService : IHostScriptDomainHostService
    {
        public Func<string, object?[], object?[]> OpenChannel(string versionKey, ScriptEngineConfiguration configuration, object?[] engineStart, IRuntimeHost runtimeHost)
        {
            if (versionKey == null) throw new ArgumentNullException(nameof(versionKey));
            if (configuration == null) throw new ArgumentNullException(nameof(configuration));
            if (engineStart == null) throw new ArgumentNullException(nameof(engineStart));
            if (configuration.DomainScenario == ScriptDomainScenario.PrimaryDomain)
                throw new ArgumentException("The primary domain is not a script domain", nameof(configuration));
            WindowsRuntimeHostSetup? setup = (runtimeHost as WindowsRuntimeHost)?.Setup;
            return ScriptDomainPool.For(configuration, setup).OpenChannel(versionKey, engineStart, WindowsRuntimeHostSetup.Describe(setup));
        }

        /// <summary>
        /// The WindowsRuntimeHostSetup of the host (WindowsRuntimeHost.Create; the default Windows host for another host) - the domain builds the runtime
        /// host of the engine from it with WindowsRuntimeHost.FromDescription
        /// </summary>
        public object?[] DescribeRuntimeHost(IRuntimeHost runtimeHost) => WindowsRuntimeHostSetup.Describe((runtimeHost as WindowsRuntimeHost)?.Setup);

        /// <summary>
        /// .NET Framework: the exceptions that the host objects throw during the run are kept for ReadFailure (issue #459). .NET: nothing to keep,
        /// they cross as the instances themselves.
        /// </summary>
        public IDisposable EnterRun()
        {
#if NETFRAMEWORK
            return ScriptDomainExceptions.HostRun.Enter();
#else
            return NoRun.Instance;
#endif
        }

        public Exception ReadFailure(object failure) => ScriptDomainExceptions.Read(failure ?? throw new ArgumentNullException(nameof(failure)));
#if !NETFRAMEWORK

        private sealed class NoRun : IDisposable
        {
            internal static readonly NoRun Instance = new NoRun();

            public void Dispose()
            {
            }
        }
#endif
    }

    /// <summary>
    /// The script domains of a scenario (issue #457): the current domain takes the new versions until it has its maximum (DomainPerVersion: one,
    /// SharedDomain: MaximumVersionsPerDomain); then it is retired - it takes no new versions and is unloaded once its engines are disposed and its
    /// versions released - and a new domain becomes the current one. A version that the current domain has already is compiled there again (the
    /// cache of the domain reuses it).
    /// </summary>
    internal sealed class ScriptDomainPool
    {
        private static readonly Dictionary<string, ScriptDomainPool> Pools = new Dictionary<string, ScriptDomainPool>(StringComparer.Ordinal);
        private static int _lastDomainNumber;

        private readonly object _lock = new object();
        private readonly int _maximumVersions;
        private readonly string _name;
        private readonly string _applicationBase;
        private readonly string? _configurationFile;
        private ScriptDomain? _current;

        private ScriptDomainPool(int maximumVersions, string name, string applicationBase, string? configurationFile)
        {
            _maximumVersions = maximumVersions;
            _name = name;
            _applicationBase = applicationBase;
            _configurationFile = configurationFile;
        }

        internal static ScriptDomainPool For(ScriptEngineConfiguration configuration, WindowsRuntimeHostSetup? setup)
        {
            int maximumVersions = (configuration.DomainScenario == ScriptDomainScenario.DomainPerVersion) ? 1 : configuration.MaximumVersionsPerDomain;
            string name = string.IsNullOrEmpty(setup?.DomainName) ? "Skrypton script domain" : setup!.DomainName;
            string applicationBase = string.IsNullOrEmpty(setup?.ApplicationBase) ? Path.GetDirectoryName(typeof(ScriptDomainPool).Assembly.Location)! : setup!.ApplicationBase!;
            string? configurationFile = setup?.ConfigurationFile;
            string key = string.Join("\n", configuration.DomainScenario, maximumVersions, name, applicationBase, configurationFile);
            lock (Pools)
            {
                if (!Pools.TryGetValue(key, out ScriptDomainPool? pool))
                {
                    pool = new ScriptDomainPool(maximumVersions, name, applicationBase, configurationFile);
                    Pools.Add(key, pool);
                }
                return pool;
            }
        }

        /// <summary>
        /// The channel of a new engine in the current domain for the version - a new current domain if the version is new and the current one is full or unloaded
        /// </summary>
        internal Func<string, object?[], object?[]> OpenChannel(string versionKey, object?[] engineStart, object?[] runtimeHostDescription)
        {
            lock (_lock)
            {
                ScriptDomain? current = _current;
                bool isNew = (current == null) || current.IsUnloaded || (!current.HasVersion(versionKey) && (current.VersionCount >= _maximumVersions));
                if (isNew)
                {
                    current?.Retire();
                    current = new ScriptDomain(_name + " " + System.Threading.Interlocked.Increment(ref _lastDomainNumber).ToString(CultureInfo.InvariantCulture), _applicationBase, _configurationFile);
                    _current = current;
                }
                current!.AddVersionKey(versionKey);
                return current.OpenChannel(engineStart, runtimeHostDescription);
            }
        }
    }
}
