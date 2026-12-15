using System;
using System.Collections.Generic;
using System.Globalization;
#if !NETFRAMEWORK
using System.Reflection;
#endif

namespace Skrypton.Windows
{
    /// <summary>
    /// A script domain of ScriptDomainPool (issues #419, #457): on the .NET Framework an AppDomain, on .NET a collectible AssemblyLoadContext with its own
    /// copy of Skrypton, Skrypton.Windows and Roslyn. Every engine in the domain, its compiled versions, the caches and the statics of Skrypton live in
    /// the domain and go with Unload. A retired domain (full, or its version is replaced) is unloaded once its engines are disposed and its versions
    /// released.
    /// </summary>
    internal sealed class ScriptDomain
    {
        private readonly object _lock = new object();
        private readonly List<ScriptDomainEngineProxy> _proxies = new List<ScriptDomainEngineProxy>();
        private readonly HashSet<object> _versions = new HashSet<object>();
        private readonly HashSet<string> _versionKeys = new HashSet<string>(StringComparer.Ordinal);
        private bool _isRetired;
#if NETFRAMEWORK
        private AppDomain? _domain;
#else
        private IsolatedLoadContext? _loadContext;
        private Func<CultureInfo, object?[], object?[], Func<string, object?[], object?[]>>? _createEngineChannel;
#endif

        internal ScriptDomain(string name, string applicationBase, string? configurationFile)
        {
            Name = name;
#if NETFRAMEWORK
            AppDomainSetup domainSetup = new AppDomainSetup
            {
                ApplicationBase = applicationBase,
                ConfigurationFile = configurationFile ?? AppDomain.CurrentDomain.SetupInformation.ConfigurationFile,
            };
            _domain = AppDomain.CreateDomain(Name, null, domainSetup);
#else
            _ = configurationFile; // the binding redirects of the .NET Framework only
            _loadContext = new IsolatedLoadContext(Name, applicationBase);
            // the entry of the copy of Skrypton.Windows in the load context - its signature has BCL types only, so the delegate binds across the contexts
            Assembly entryAssembly = _loadContext.LoadFromAssemblyName(typeof(IsolatedScriptDomainEntry).Assembly.GetName());
            MethodInfo createEngineChannel = entryAssembly.GetType(typeof(IsolatedScriptDomainEntry).FullName!, throwOnError: true)!.GetMethod(nameof(IsolatedScriptDomainEntry.CreateEngineChannel))!;
            _createEngineChannel = createEngineChannel.CreateDelegate<Func<CultureInfo, object?[], object?[], Func<string, object?[], object?[]>>>();
#endif
        }

        public string Name { get; }

        /// <summary>
        /// Whether the domain is unloaded - its engines can not be used any more
        /// </summary>
        public bool IsUnloaded { get; private set; }

        /// <summary>
        /// The versions that the pool gave to the domain (their keys)
        /// </summary>
        internal int VersionCount
        {
            get
            {
                lock (_lock)
                {
                    return _versionKeys.Count;
                }
            }
        }

        internal bool HasVersion(string versionKey)
        {
            lock (_lock)
            {
                return _versionKeys.Contains(versionKey);
            }
        }

        internal void AddVersionKey(string versionKey)
        {
            lock (_lock)
            {
                _ = _versionKeys.Add(versionKey);
            }
        }

        /// <summary>
        /// The proxy of an engine in phase 1 inside the domain - with the configuration (ScriptEngineConfiguration.ToValues) and the runtime host
        /// (WindowsRuntimeHostSetup.Describe) of the host
        /// </summary>
        internal ScriptDomainEngineProxy CreateEngineProxy(CultureInfo culture, object?[] configuration, object?[] hostDescription)
        {
            lock (_lock)
            {
#if NETFRAMEWORK
                if (IsUnloaded)
                    throw new ObjectDisposedException(Name);
                _domain!.SetData(IsolatedScriptDomainEntry.CultureKey, culture);
                _domain.SetData(IsolatedScriptDomainEntry.ConfigurationKey, configuration);
                _domain.SetData(IsolatedScriptDomainEntry.HostKey, hostDescription);
                _domain.DoCallBack(IsolatedScriptDomainEntry.CreateEngineChannelInCurrentDomain);
                Func<string, object?[], object?[]> channel = (Func<string, object?[], object?[]>)_domain.GetData(IsolatedScriptDomainEntry.ChannelKey);
                _domain.SetData(IsolatedScriptDomainEntry.ChannelKey, null);
                _domain.SetData(IsolatedScriptDomainEntry.HostKey, null);
#else
                ObjectDisposedException.ThrowIf(IsUnloaded, this);
                Func<string, object?[], object?[]> channel = _createEngineChannel!(culture, configuration, hostDescription);
#endif
                return Add(channel);
            }
        }

        /// <summary>
        /// The proxy of the engine of a channel of the domain (CreateEngineProxy and the CreateEngineProxy of a version) - detached at Unload
        /// </summary>
        internal ScriptDomainEngineProxy Add(Func<string, object?[], object?[]> channel)
        {
            lock (_lock)
            {
                ScriptDomainEngineProxy proxy = new ScriptDomainEngineProxy(this, channel);
                if (IsUnloaded)
                {
                    proxy.Detach();
                    return proxy;
                }
                _proxies.Add(proxy);
                return proxy;
            }
        }

        internal void Remove(ScriptDomainEngineProxy proxy)
        {
            lock (_lock)
            {
                _ = _proxies.Remove(proxy);
            }
            UnloadIfDone();
        }

        /// <summary>
        /// A compiled version of the domain that the host holds (a CompiledCodeHandle) - the domain stays until it is released
        /// </summary>
        internal void AddVersion(object version)
        {
            lock (_lock)
            {
                _ = _versions.Add(version);
            }
        }

        internal void RemoveVersion(object version)
        {
            lock (_lock)
            {
                _ = _versions.Remove(version);
            }
            UnloadIfDone();
        }

        /// <summary>
        /// The domain takes no further versions: it is unloaded once the proxies of its engines are disposed and its versions released (now, if there are none)
        /// </summary>
        internal void Retire()
        {
            lock (_lock)
            {
                _isRetired = true;
            }
            UnloadIfDone();
        }

        private void UnloadIfDone()
        {
            lock (_lock)
            {
                if (!_isRetired || IsUnloaded || (_proxies.Count > 0) || (_versions.Count > 0))
                    return;
            }
            Unload();
        }

        /// <summary>
        /// Unload the domain: its engines, their compiled versions and the copy of Skrypton go (on .NET once nothing references them - the engines of
        /// the host drop their references here)
        /// </summary>
        internal void Unload()
        {
            ScriptDomainEngineProxy[] proxies;
            lock (_lock)
            {
                if (IsUnloaded)
                    return;
                IsUnloaded = true;
                proxies = _proxies.ToArray();
                _proxies.Clear();
                _versions.Clear();
            }
            foreach (ScriptDomainEngineProxy proxy in proxies)
                proxy.Detach();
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
    }
}
