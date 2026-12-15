using System;
using System.Collections.Generic;
using System.Globalization;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A compiled version of an IEagerScriptEngine script (issue #190), returned by CompileCode. It creates engines of the version without passing
    /// the code again and is thread-safe. Dispose it to retire the version: once the last engine created from it is disposed too, the version is
    /// released (on .NET its code load context is unloaded, on the .NET Framework only the reference goes). The version is in the process-wide cache
    /// of EagerScriptEngine or, in ScriptDomainScenario.DomainPerVersion and SharedDomain, in a script domain (issue #457) - CreateEngine gives an
    /// EagerScriptEngine either way.
    /// </summary>
    public sealed class CompiledCodeHandle : IDisposable
    {
        private readonly object _lock = new object();
        private ICompiledCodeVersion? _version; // null once disposed, so that a disposed handle does not keep the program

        internal CompiledCodeHandle(EagerScriptCache.Entry entry, bool reused, CultureInfo culture, ScriptEngineConfiguration configuration, IReadOnlyDictionary<string, Type> declaredObjects)
            : this(new CachedVersion(entry, reused, culture, configuration, declaredObjects))
        {
        }

        /// <summary>
        /// A handle of a compiled version in a script domain (issue #457): its engines are EagerScriptEngines that pass their work to the proxies of
        /// engines in the domain
        /// </summary>
        internal CompiledCodeHandle(IScriptDomainVersionProxy version, CultureInfo culture, ScriptEngineConfiguration configuration)
            : this(new DomainVersion(version, culture, configuration))
        {
        }

        private CompiledCodeHandle(ICompiledCodeVersion version)
        {
            _version = version ?? throw new ArgumentNullException(nameof(version));
            Key = version.Key;
            Reused = version.Reused;
            Procedures = version.Procedures;
        }

        /// <summary>
        /// The cache key of the version: a SHA-256 of the code, the culture, the declared objects (names, types, addMembers) and the options
        /// </summary>
        public string Key { get; }

        /// <summary>
        /// Whether CompileCode reused the version (no parse, no translation, no compile) because a handle or an engine of it was still alive
        /// </summary>
        public bool Reused { get; }

        /// <summary>
        /// The Subs and Functions of the compiled script
        /// </summary>
        public Procedures Procedures { get; }

        /// <summary>
        /// A new engine of this version, ready to bind the declared objects and call procedures (phase 4) - dispose it when the run is done
        /// </summary>
        public IEagerScriptEngine CreateEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger)
        {
            if (runtimeHost == null) throw new ArgumentNullException(nameof(runtimeHost));
            if (runtimeLogger == null) throw new ArgumentNullException(nameof(runtimeLogger));
            lock (_lock)
            {
                return (_version ?? throw new ObjectDisposedException(nameof(CompiledCodeHandle))).CreateEngine(runtimeHost, runtimeLogger);
            }
        }

        public void Dispose()
        {
            ICompiledCodeVersion? version;
            lock (_lock)
            {
                version = _version;
                _version = null;
            }
            version?.Release();
        }

        /// <summary>
        /// The version of the process-wide cache (EagerScriptCache) - each engine created from it holds a reference of the entry
        /// </summary>
        private sealed class CachedVersion : ICompiledCodeVersion
        {
            private readonly EagerScriptCache.Entry _entry;
            private readonly CultureInfo _culture;
            private readonly ScriptEngineConfiguration _configuration;
            private readonly IReadOnlyDictionary<string, Type> _declaredObjects;

            public CachedVersion(EagerScriptCache.Entry entry, bool reused, CultureInfo culture, ScriptEngineConfiguration configuration, IReadOnlyDictionary<string, Type> declaredObjects)
            {
                _entry = entry;
                Reused = reused;
                _culture = culture;
                _configuration = configuration;
                _declaredObjects = declaredObjects;
            }

            public string Key => _entry.Key;

            public bool Reused { get; }

            public Procedures Procedures => _entry.Script.Value.Procedures;

            public IEagerScriptEngine CreateEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger)
            {
                EagerScriptCache.AddReference(_entry);
                return new EagerScriptEngine(runtimeHost, runtimeLogger, _culture, _configuration, _entry, _declaredObjects);
            }

            public void Release() => EagerScriptCache.Release(_entry);
        }

        /// <summary>
        /// A version in a script domain (issue #457) - each engine created from it is an EagerScriptEngine with the proxy of a new engine of the version
        /// in the domain
        /// </summary>
        private sealed class DomainVersion : ICompiledCodeVersion
        {
            private readonly IScriptDomainVersionProxy _version;
            private readonly CultureInfo _culture;
            private readonly ScriptEngineConfiguration _configuration;

            public DomainVersion(IScriptDomainVersionProxy version, CultureInfo culture, ScriptEngineConfiguration configuration)
            {
                _version = version;
                _culture = culture;
                _configuration = configuration;
            }

            public string Key => _version.Key;

            public bool Reused => _version.Reused;

            public Procedures Procedures => _version.Procedures;

            public IEagerScriptEngine CreateEngine(IRuntimeHost runtimeHost, IRuntimeLogger runtimeLogger) =>
                new EagerScriptEngine(runtimeHost, runtimeLogger, _culture, _configuration, _version.CreateEngineProxy(runtimeHost));

            public void Release() => _version.Release();
        }
    }
}
