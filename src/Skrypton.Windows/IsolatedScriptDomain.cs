using System;
using System.Collections.Generic;
using System.Globalization;
using Skrypton.ScriptControlSupport;
#if !NETFRAMEWORK
using System.Reflection;
#endif

namespace Skrypton.Windows
{
    /// <summary>
    /// A domain of its own for IEagerScriptEngines (issue #419), created and unloaded by the host: on the .NET Framework an AppDomain, on .NET a
    /// collectible AssemblyLoadContext with its own copy of Skrypton, Skrypton.Windows and Roslyn. Every engine of the domain, its compiled versions,
    /// the caches and the statics of Skrypton live in the domain and go with Unload - for verification and simulation runs of a script that leave
    /// nothing in the domain that created it. The domain can be created from any domain (the primary one or another isolated one): its assemblies are
    /// resolved as set up by IsolatedScriptDomainSetup, the other assemblies (the types of the host objects) as in the creating domain.
    /// </summary>
    public sealed class IsolatedScriptDomain : IDisposable
    {
        private readonly object _lock = new object();
        private readonly List<IsolatedScriptEngine> _engines = new List<IsolatedScriptEngine>();
#if NETFRAMEWORK
        private AppDomain? _domain;
#else
        private IsolatedLoadContext? _loadContext;
        private Func<CultureInfo, object?[], Func<string, object?[], object?[]>>? _createEngineChannel;
#endif

        /// <summary>
        /// Create a domain from the current domain (the primary one or another isolated one), as set up by the host
        /// </summary>
        public static IsolatedScriptDomain CreateScriptDomain(IsolatedScriptDomainSetup setup)
        {
            if (setup == null) throw new ArgumentNullException(nameof(setup));
            return new IsolatedScriptDomain(setup);
        }

        private IsolatedScriptDomain(IsolatedScriptDomainSetup setup)
        {
            Name = setup.GetName();
            string applicationBase = setup.GetApplicationBase();
#if NETFRAMEWORK
            AppDomainSetup domainSetup = new AppDomainSetup
            {
                ApplicationBase = applicationBase,
                ConfigurationFile = setup.ConfigurationFile ?? AppDomain.CurrentDomain.SetupInformation.ConfigurationFile,
            };
            _domain = AppDomain.CreateDomain(Name, null, domainSetup);
#else
            _ = setup.ConfigurationFile; // the binding redirects of the .NET Framework only
            _loadContext = new IsolatedLoadContext(Name, applicationBase);
            // the entry of the copy of Skrypton.Windows in the load context - its signature has BCL types only, so the delegate binds across the contexts
            Assembly entryAssembly = _loadContext.LoadFromAssemblyName(typeof(IsolatedScriptDomainEntry).Assembly.GetName());
            MethodInfo createEngineChannel = entryAssembly.GetType(typeof(IsolatedScriptDomainEntry).FullName!, throwOnError: true)!.GetMethod(nameof(IsolatedScriptDomainEntry.CreateEngineChannel))!;
            _createEngineChannel = createEngineChannel.CreateDelegate<Func<CultureInfo, object?[], Func<string, object?[], object?[]>>>();
#endif
        }

        public string Name { get; }

        /// <summary>
        /// Whether Unload (or Dispose) was called - the engines of the domain can not be used any more
        /// </summary>
        public bool IsUnloaded { get; private set; }

        /// <summary>
        /// Create an IEagerScriptEngine in the domain (phase 1: DeclareObject, then SetCode) - it translates, compiles and runs the script in the
        /// domain. Exceptions of the engine are raised with their message: InvalidOperationException, ArgumentException and ObjectDisposedException
        /// as they are, the others (the errors of the script) as IsolatedScriptException - Error and Errors describe them. On the .NET Framework the bound
        /// objects, the arguments and the results cross the AppDomain boundary: MarshalByRefObject objects are called in the domain of the host, the
        /// other values must be serializable.
        /// </summary>
        public IEagerScriptEngine CreateEngine(CultureInfo culture, IsolatedScriptEngineOptions options)
        {
            if (culture == null) throw new ArgumentNullException(nameof(culture));
            if (options == null) throw new ArgumentNullException(nameof(options));
            lock (_lock)
            {
#if NETFRAMEWORK
                if (IsUnloaded)
                    throw new ObjectDisposedException(nameof(IsolatedScriptDomain));
                _domain!.SetData(IsolatedScriptDomainEntry.CultureKey, culture);
                _domain.SetData(IsolatedScriptDomainEntry.OptionsKey, options.ToValues());
                _domain.DoCallBack(IsolatedScriptDomainEntry.CreateEngineChannelInCurrentDomain);
                Func<string, object?[], object?[]> channel = (Func<string, object?[], object?[]>)_domain.GetData(IsolatedScriptDomainEntry.ChannelKey);
                _domain.SetData(IsolatedScriptDomainEntry.ChannelKey, null);
#else
                ObjectDisposedException.ThrowIf(IsUnloaded, this);
                Func<string, object?[], object?[]> channel = _createEngineChannel!(culture, options.ToValues());
#endif
                return Add(channel);
            }
        }

        /// <summary>
        /// The engine of the host for a channel of the domain (CreateEngine and CompiledCodeHandle.CreateEngine) - detached at Unload
        /// </summary>
        internal IsolatedScriptEngine Add(Func<string, object?[], object?[]> channel)
        {
            lock (_lock)
            {
                IsolatedScriptEngine engine = new IsolatedScriptEngine(this, channel);
                if (IsUnloaded)
                {
                    engine.Detach();
                    return engine;
                }
                _engines.Add(engine);
                return engine;
            }
        }

        /// <summary>
        /// Unload the domain: its engines, their compiled versions and the copy of Skrypton go (on .NET once nothing references them - the engines of
        /// the host drop their references here)
        /// </summary>
        public void Unload()
        {
            IsolatedScriptEngine[] engines;
            lock (_lock)
            {
                if (IsUnloaded)
                    return;
                IsUnloaded = true;
                engines = _engines.ToArray();
            }
            foreach (IsolatedScriptEngine engine in engines)
                engine.Detach();
#if NETFRAMEWORK
            AppDomain domain = _domain!;
            _domain = null;
            AppDomain.Unload(domain);
#else
            _createEngineChannel = null;
            IsolatedLoadContext loadContext = _loadContext!;
            _loadContext = null;
            loadContext.Unload();
#endif
        }

        public void Dispose() => Unload();

        internal void Remove(IsolatedScriptEngine engine)
        {
            lock (_lock)
            {
                _ = _engines.Remove(engine);
            }
        }
    }
}
