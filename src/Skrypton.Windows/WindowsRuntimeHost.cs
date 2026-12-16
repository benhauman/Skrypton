using System;
using System.Collections.Generic;
using System.Linq;
using Skrypton.RuntimeSupport.Components;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.Windows
{
    /// <summary>
    /// An IRuntimeHost with the host services of Windows - scripts behave as with cscript.exe: WScript.Shell starts processes, Shell.Application and
    /// InternetExplorer.Application open files and URLs, htmlfile uses the clipboard, MsgBox / InputBox show dialogs, ADODB connects through OLE
    /// DB providers and Outlook.Application stores, sends and shows items with Outlook. Every service can be replaced (Register).
    /// </summary>
    public sealed class WindowsRuntimeHost : IRuntimeHost
    {
        private readonly Dictionary<Type, object> _services = new Dictionary<Type, object>();

        /// <summary>
        /// A host without services (the built-in components use their defaults or raise errors) - see CreateDefault
        /// </summary>
        public WindowsRuntimeHost()
        {
        }

        /// <summary>
        /// A host with all Windows host services
        /// </summary>
        public static WindowsRuntimeHost CreateDefault()
        {
            var processControl = new WindowsHostProcessControlHostService();
            return new WindowsRuntimeHost()
                .Register<IHostProcessControlHostService>(processControl)
                .Register<IHostProcessExecHostService>(processControl)
                .Register<IHostWindowActivationHostService>(processControl)
                .Register<IHostClipboardHostService>(new WindowsHostClipboardHostService())
                .Register<IHostMessageBoxHostService>(new WindowsHostMessageBoxHostService())
                .Register<IHostInputBoxHostService>(new WindowsHostInputBoxHostService())
                .Register<IHostDatabaseConnectionFactoryHostService>(new WindowsHostOleDbConnectionFactoryHostService())
                .Register<IHostOutlookHostService>(new WindowsHostOutlookHostService())
                .Register<IHostEnvironmentVariablesHostService>(new WindowsHostEnvironmentVariablesHostService())
                .Register<IHostEventLogHostService>(new WindowsHostEventLogHostService())
                .Register<IHostRegistryHostService>(new WindowsHostRegistryHostService())
                .Register<IHostFileSystemHostService>(new WindowsHostFileSystemHostService())
                .Register<IHostShortcutHostService>(new WindowsHostShortcutHostService())
                .Register<IHostSendKeysHostService>(new WindowsHostSendKeysHostService())
                .Register<IHostShellHostService>(new WindowsHostShellHostService())
                .Register<IHostScriptletTypeLibHostService>(new WindowsHostScriptletTypeLibHostService())
                .Register<IHostWmiHostService>(new WindowsHostWmiHostService())
                .Register<IHostDirectoryHostService>(new WindowsHostDirectoryHostService())
                .Register<Skrypton.ScriptControlSupport.IHostCodeLoadContextHostService>(new WindowsHostCodeLoadContextHostService())
                .Register<Skrypton.ScriptControlSupport.IHostScriptDomainHostService>(new WindowsHostScriptDomainHostService());
        }

        /// <summary>
        /// A host with the Windows host services as the setup says (issue #457): without its unregistered services, with the services that its
        /// configurator registers. An EagerScriptEngine in a script domain (ScriptDomainScenario.DomainPerVersion, SharedDomain) runs with a host that
        /// the same setup builds inside the domain.
        /// </summary>
        public static WindowsRuntimeHost Create(WindowsRuntimeHostSetup setup)
        {
            if (setup == null) throw new ArgumentNullException(nameof(setup));
            WindowsRuntimeHost host = Build(setup.UnregisteredHostServices, setup.ConfiguratorType, setup.ConfiguratorState);
            host.Setup = setup;
            return host;
        }

        /// <summary>
        /// The host of an engine inside a script domain: the values of WindowsRuntimeHostSetup.Describe, the types resolved in the domain
        /// </summary>
        internal static WindowsRuntimeHost FromDescription(object?[] description)
        {
            Type[] unregistered = ((string[])description[0]!).Select(name => Type.GetType(name, throwOnError: true)!).ToArray();
            string? configuratorTypeName = (string?)description[1];
            return Build(unregistered, (configuratorTypeName == null) ? null : Type.GetType(configuratorTypeName, throwOnError: true), description[2]);
        }

        private static WindowsRuntimeHost Build(IEnumerable<Type> unregistered, Type? configuratorType, object? state)
        {
            WindowsRuntimeHost host = CreateDefault();
            foreach (Type service in unregistered)
                host._services.Remove(service ?? throw new ArgumentException("An unregistered host service is null", nameof(unregistered)));
            if (configuratorType != null)
            {
                if (!typeof(IWindowsRuntimeHostConfigurator).IsAssignableFrom(configuratorType) || (configuratorType.GetConstructor(Type.EmptyTypes) == null))
                    throw new ArgumentException($"The configurator {configuratorType.FullName} must implement {nameof(IWindowsRuntimeHostConfigurator)} and have a public constructor without parameters", nameof(configuratorType));
                ((IWindowsRuntimeHostConfigurator)Activator.CreateInstance(configuratorType)!).Configure(host, state);
            }
            return host;
        }

        /// <summary>
        /// The setup of Create (null for another host) - the script domains build the hosts of their engines from it
        /// </summary>
        internal WindowsRuntimeHostSetup? Setup { get; private set; }

        /// <summary>
        /// Register (or replace) a host service
        /// </summary>
        public WindowsRuntimeHost Register<TService>(TService service) where TService : class
        {
            _services[typeof(TService)] = service ?? throw new ArgumentNullException(nameof(service));
            return this;
        }

        /// <summary>
        /// Let CreateObject create the registered COM classes of these ProgIDs (opt-in, issue #103) - built-ins and object factories still come
        /// first; other ProgIDs raise error 429
        /// </summary>
        public WindowsRuntimeHost RegisterComActivation(params string[] allowedProgIds)
        {
            return Register<IHostComActivationHostService>(new WindowsHostComActivationHostService(allowedProgIds));
        }

        /// <summary>
        /// The values that the deputy (DeputyException) of an exception of type TException keeps when the exception can not cross from a script domain
        /// to the host (issue #459) - for a type that the host can not make serializable yet: making it serializable is the solution, the collector is
        /// a stopgap. Register it in the configurator of the WindowsRuntimeHostSetup, which runs in each script domain. Collectors run base class first;
        /// a value of a more derived type replaces the one of the same name. Refused: a serializable type (it crosses as a copy, the collector would
        /// never run), a second collector of the type, and on .NET any (exceptions cross as the instances themselves there); an EagerScriptEngine in
        /// ScriptDomainScenario.PrimaryDomain refuses a host with collectors.
        /// </summary>
        public WindowsRuntimeHost RegisterExceptionDataCollector<TException>(Func<TException, IExceptionDataCollector, IExceptionDataCollector> collect) where TException : Exception
        {
            if (collect == null) throw new ArgumentNullException(nameof(collect));
            if (!ScriptDomainExceptions.HasDeputies)
                throw new InvalidOperationException("On .NET an exception crosses a script domain as the instance itself (the types of the host are shared with the domain): no deputy, no collector");
            if (ScriptDomainExceptions.IsSerializable(typeof(TException)))
                throw new ArgumentException($"{typeof(TException).FullName} is serializable: it crosses a script domain as a copy, a collector would never run - fix its serialization instead", nameof(collect));
            if (!(TryGetRuntimeHostService<Skrypton.ScriptControlSupport.IHostExceptionDataHostService>() is WindowsHostExceptionDataHostService collectors))
            {
                collectors = new WindowsHostExceptionDataHostService();
                _ = Register<Skrypton.ScriptControlSupport.IHostExceptionDataHostService>(collectors);
            }
            collectors.Add(typeof(TException), (exception, collector) => collect((TException)exception, collector));
            return this;
        }

        /// <summary>
        /// Remove a host service (the built-in components then use their default or raise an error)
        /// </summary>
        public WindowsRuntimeHost Unregister<TService>() where TService : class
        {
            _services.Remove(typeof(TService));
            return this;
        }

        public TService? TryGetRuntimeHostService<TService>() where TService : class
        {
            return _services.TryGetValue(typeof(TService), out object? service) ? (TService)service : null;
        }
    }
}
