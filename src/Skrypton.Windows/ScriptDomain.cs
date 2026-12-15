using System;
using System.Collections.Generic;
#if !NETFRAMEWORK
using System.Reflection;
#endif

namespace Skrypton.Windows
{
    /// <summary>
    /// A script domain of ScriptDomainPool (issues #419, #457): on the .NET Framework an AppDomain, on .NET a collectible AssemblyLoadContext with its own
    /// copy of Skrypton, Skrypton.Windows and Roslyn. Every engine in the domain, its compiled versions, the caches and the statics of Skrypton live in
    /// the domain and go with Unload. The domain counts its open channels (of engines and versions); a retired domain (full, or its version is
    /// replaced) is unloaded once they are all closed.
    /// </summary>
    internal sealed class ScriptDomain
    {
        /// <summary>
        /// The operation that closes a channel (IHostScriptDomainHostService)
        /// </summary>
        private const string CloseOperation = "Close";

        private readonly object _lock = new object();
        private readonly HashSet<TrackedChannel> _channels = new HashSet<TrackedChannel>();
        private readonly HashSet<string> _versionKeys = new HashSet<string>(StringComparer.Ordinal);
        private bool _isRetired;
#if NETFRAMEWORK
        private AppDomain? _domain;
#else
        private IsolatedLoadContext? _loadContext;
        private Func<object?[], object?[], Func<string, object?[], object?[]>>? _createEngineChannel;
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
            Assembly entryAssembly = _loadContext.LoadFromAssemblyName(typeof(WindowsScriptDomainEntry).Assembly.GetName());
            MethodInfo createEngineChannel = entryAssembly.GetType(typeof(WindowsScriptDomainEntry).FullName!, throwOnError: true)!.GetMethod(nameof(WindowsScriptDomainEntry.CreateEngineChannel))!;
            _createEngineChannel = createEngineChannel.CreateDelegate<Func<object?[], object?[], Func<string, object?[], object?[]>>>();
#endif
        }

        public string Name { get; }

        /// <summary>
        /// Whether the domain is unloaded - its channels can not be used any more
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
        /// The channel of a new engine in the domain (WindowsScriptDomainEntry.CreateEngineChannel there) - tracked: the channels in its replies too
        /// </summary>
        internal Func<string, object?[], object?[]> OpenChannel(object?[] engineStart, object?[] runtimeHostDescription)
        {
            lock (_lock)
            {
#if NETFRAMEWORK
                if (IsUnloaded)
                    throw new ObjectDisposedException(Name);
                _domain!.SetData(WindowsScriptDomainEntry.StartKey, engineStart);
                _domain.SetData(WindowsScriptDomainEntry.HostKey, runtimeHostDescription);
                _domain.DoCallBack(WindowsScriptDomainEntry.CreateEngineChannelInCurrentDomain);
                Func<string, object?[], object?[]> channel = (Func<string, object?[], object?[]>)_domain.GetData(WindowsScriptDomainEntry.ChannelKey);
                _domain.SetData(WindowsScriptDomainEntry.ChannelKey, null);
                _domain.SetData(WindowsScriptDomainEntry.HostKey, null);
#else
                ObjectDisposedException.ThrowIf(IsUnloaded, this);
                Func<string, object?[], object?[]> channel = _createEngineChannel!(engineStart, runtimeHostDescription);
#endif
                return Track(channel);
            }
        }

        private Func<string, object?[], object?[]> Track(Func<string, object?[], object?[]> channel)
        {
            lock (_lock)
            {
                TrackedChannel tracked = new TrackedChannel(this, channel);
                if (IsUnloaded)
                    tracked.Detach();
                else
                    _ = _channels.Add(tracked);
                return tracked.Invoke;
            }
        }

        private void Closed(TrackedChannel channel)
        {
            lock (_lock)
            {
                _ = _channels.Remove(channel);
            }
            UnloadIfDone();
        }

        /// <summary>
        /// The domain takes no further versions: it is unloaded once its channels are closed (now, if there are none)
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
                if (!_isRetired || IsUnloaded || (_channels.Count > 0))
                    return;
            }
            Unload();
        }

        /// <summary>
        /// Unload the domain: its engines, their compiled versions and the copy of Skrypton go (on .NET once nothing references them - the channels of
        /// the host drop their references here)
        /// </summary>
        private void Unload()
        {
            TrackedChannel[] channels;
            lock (_lock)
            {
                if (IsUnloaded)
                    return;
                IsUnloaded = true;
                channels = new TrackedChannel[_channels.Count];
                _channels.CopyTo(channels);
                _channels.Clear();
            }
            foreach (TrackedChannel channel in channels)
                channel.Detach();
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

        /// <summary>
        /// A channel of the domain as the host sees it: it passes the calls on, tracks the channels in the replies (the result, or the elements of the
        /// result) and is closed by the operation Close; once detached (closed, or the domain unloaded) it references nothing of the domain
        /// </summary>
        private sealed class TrackedChannel
        {
            private readonly ScriptDomain _domain;
            private Func<string, object?[], object?[]>? _channel;

            public TrackedChannel(ScriptDomain domain, Func<string, object?[], object?[]> channel)
            {
                _domain = domain;
                _channel = channel;
            }

            public object?[] Invoke(string operation, object?[] arguments)
            {
                Func<string, object?[], object?[]> channel = _channel ?? throw new ObjectDisposedException(_domain.Name);
                if (operation == CloseOperation)
                {
                    try
                    {
                        return channel(operation, arguments);
                    }
                    finally
                    {
                        Detach();
                        _domain.Closed(this);
                    }
                }
                object?[] reply = channel(operation, arguments);
                if ((reply.Length > 1) && (reply[1] is Func<string, object?[], object?[]> result))
                    reply[1] = _domain.Track(result);
                else if ((reply.Length > 1) && (reply[1] is object?[] values))
                {
                    for (int index = 0; index < values.Length; index++)
                    {
                        if (values[index] is Func<string, object?[], object?[]> inResult)
                            values[index] = _domain.Track(inResult);
                    }
                }
                return reply;
            }

            public void Detach() => _channel = null;
        }
    }
}
