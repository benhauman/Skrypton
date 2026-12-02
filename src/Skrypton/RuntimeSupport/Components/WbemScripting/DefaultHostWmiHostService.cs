using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The WMI of Skrypton when the host has registered no IHostWmiHostService: the local computer, root\cimv2, the classes Win32_Process (the
    /// processes of the host's IHostProcessControlHostService - querying processes is a decision for the host, an error without one) and
    /// Win32_TimeZone (the time zone of the process). Other classes are 0x80041010 (invalid class) / 0x80041002 (not found), as WMI; methods,
    /// Put and Delete are 0x80041024 (the provider is not capable of the operation).
    /// </summary>
    internal sealed class DefaultHostWmiHostService : IHostWmiHostService
    {
        private const string Process = "Win32_Process";
        private const string TimeZone = ScriptonWin32TimeZone.ClassName;

        private static readonly Regex Select = new Regex(
            @"^\s*SELECT\s+(?<properties>.+?)\s+FROM\s+(?<class>\w+)(\s+WHERE\s+(?<property>\w+)\s*=\s*(?:'(?<value>[^']*)'|""(?<value>[^""]*)""|(?<value>\d+)))?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);

        private readonly IRuntimeHost _runtimeHost;

        public DefaultHostWmiHostService(IRuntimeHost runtimeHost)
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        public void Connect(HostWmiScope scope)
        {
            if (scope.Server != ".")
                throw new HostWmiException(unchecked((int)0x800706BA), "The RPC server is unavailable. ");
            if (!string.Equals(scope.Namespace, @"root\cimv2", StringComparison.OrdinalIgnoreCase))
                throw new HostWmiException(unchecked((int)0x8004100E), "Invalid namespace ");
        }

        public HostWmiObject GetObject(HostWmiScope scope, string path)
        {
            string className = WmiPath.ClassOf(path);
            if (!IsKnown(className))
                throw NotFound();
            if (WmiPath.Relative(path).IndexOf('=') < 0)
                return Class(className);
            string relative = WmiPath.Normalize(path);
            return Instances(className).FirstOrDefault(i => string.Equals(WmiPath.Normalize(i.RelPath), relative, StringComparison.OrdinalIgnoreCase)) ?? throw NotFound();
        }

        private static readonly Regex Association = new Regex(@"^\s*(?<kind>ASSOCIATORS|REFERENCES)\s+OF\s*\{(?<path>[^}]*)\}", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public IReadOnlyList<HostWmiObject> ExecQuery(HostWmiScope scope, string query)
        {
            // ASSOCIATORS OF {path} / REFERENCES OF {path} (AssociatorsOf / ReferencesTo with a filter - issue #395): the emulation has no associations
            Match association = Association.Match(query ?? "");
            if (association.Success)
                return association.Groups["kind"].Value.Equals("ASSOCIATORS", StringComparison.OrdinalIgnoreCase)
                    ? AssociatorsOf(scope, association.Groups["path"].Value)
                    : ReferencesTo(scope, association.Groups["path"].Value);
            Match match = Select.Match(query ?? "");
            if (!match.Success)
                throw new HostWmiException(unchecked((int)0x80041017), "Invalid query ");
            string className = match.Groups["class"].Value;
            if (!IsKnown(className))
                throw InvalidClass();
            IEnumerable<HostWmiObject> instances = Instances(className);
            if (match.Groups["property"].Success)
            {
                string property = match.Groups["property"].Value;
                string value = match.Groups["value"].Value;
                instances = instances.Where(i => string.Equals(Convert.ToString(i.Properties.FirstOrDefault(p => string.Equals(p.Name, property, StringComparison.OrdinalIgnoreCase))?.Value, CultureInfo.InvariantCulture), value, StringComparison.OrdinalIgnoreCase));
            }
            string selected = match.Groups["properties"].Value.Trim();
            if (selected == "*")
                return instances.ToList();
            // only the selected properties (and the keys, which the path needs), as WMI
            HashSet<string> names = new HashSet<string>(selected.Split(',').Select(n => n.Trim()), StringComparer.OrdinalIgnoreCase);
            return instances.Select(i => Only(i, names)).ToList();
        }

        public IReadOnlyList<HostWmiObject> InstancesOf(HostWmiScope scope, string className) => IsKnown(className) ? Instances(className) : throw InvalidClass();

        public IReadOnlyList<HostWmiObject> SubclassesOf(HostWmiScope scope, string superclass) =>
            (superclass.Length == 0) ? new[] { Class(Process), Class(TimeZone) } : (IReadOnlyList<HostWmiObject>)Array.Empty<HostWmiObject>();

        public IReadOnlyList<HostWmiObject> AssociatorsOf(HostWmiScope scope, string path)
        {
            _ = GetObject(scope, path);
            return Array.Empty<HostWmiObject>();
        }

        public IReadOnlyList<HostWmiObject> ReferencesTo(HostWmiScope scope, string path)
        {
            _ = GetObject(scope, path);
            return Array.Empty<HostWmiObject>();
        }

        public HostWmiObject ExecMethod(HostWmiScope scope, string path, string method, IReadOnlyList<HostWmiProperty> inParameters)
        {
            _ = GetObject(scope, path);
            throw NotCapable();
        }

        public string Put(HostWmiScope scope, HostWmiObject instance) => throw NotCapable();

        public void Delete(HostWmiScope scope, string path)
        {
            _ = GetObject(scope, path);
            throw NotCapable();
        }

        private static bool IsKnown(string className) =>
            string.Equals(className, Process, StringComparison.OrdinalIgnoreCase) || string.Equals(className, TimeZone, StringComparison.OrdinalIgnoreCase);

        private List<HostWmiObject> Instances(string className)
        {
            if (string.Equals(className, TimeZone, StringComparison.OrdinalIgnoreCase))
                return new List<HostWmiObject> { TimeZoneObject(ScriptonWin32TimeZone.FromLocal()) };
            IHostProcessControlHostService processControl = _runtimeHost.TryGetRuntimeHostService<IHostProcessControlHostService>()
                ?? throw new InvalidOperationException($"SWbemServices: querying processes requires the host to register an {nameof(IHostProcessControlHostService)}");
            var processes = new List<HostWmiObject>();
            processControl.ProcessesCollect((processId, processName) =>
            {
                processes.Add(ProcessObject(processId, processName ?? ""));
                return true;
            });
            return processes;
        }

        private static HostWmiObject Class(string className)
        {
            HostWmiObject instance = string.Equals(className, TimeZone, StringComparison.OrdinalIgnoreCase) ? TimeZoneObject(ScriptonWin32TimeZone.FromLocal()) : ProcessObject(0, "");
            HostWmiObject wmiClass = ScriptonSWbemObject.Copy(instance, instance.ClassName, isClass: true, relPath: instance.ClassName);
            foreach (HostWmiProperty property in wmiClass.Properties)
                property.Value = null;
            return wmiClass;
        }

        private static HostWmiObject ProcessObject(int processId, string name)
        {
            string handle = processId.ToString(CultureInfo.InvariantCulture);
            var process = new HostWmiObject(Process, isClass: false)
            {
                RelPath = Process + ".Handle=\"" + handle + "\"",
                Server = Environment.MachineName.ToUpperInvariant(),
                Namespace = @"ROOT\cimv2",
                Derivation = new[] { "CIM_Process", "CIM_LogicalElement", "CIM_ManagedSystemElement" },
            };
            process.Properties.Add(new HostWmiProperty("Caption", name, 8) { Origin = "CIM_ManagedSystemElement", IsLocal = false });
            process.Properties.Add(new HostWmiProperty("Description", name, 8) { Origin = "CIM_ManagedSystemElement", IsLocal = false });
            process.Properties.Add(new HostWmiProperty("Handle", handle, 8) { Origin = "CIM_Process", IsLocal = false, IsKey = true });
            process.Properties.Add(new HostWmiProperty("Name", name, 8) { Origin = "CIM_ManagedSystemElement", IsLocal = false });
            process.Properties.Add(new HostWmiProperty("ProcessId", processId, 19) { Origin = Process });
            return process;
        }

        private static HostWmiObject TimeZoneObject(ScriptonWin32TimeZone zone)
        {
            var timeZone = new HostWmiObject(TimeZone, isClass: false)
            {
                RelPath = TimeZone + ".StandardName=\"" + zone.StandardName + "\"",
                Server = Environment.MachineName.ToUpperInvariant(),
                Namespace = @"ROOT\cimv2",
                Derivation = new[] { "CIM_Setting" },
            };
            void Add(string name, object? value, int cimType) => timeZone.Properties.Add(new HostWmiProperty(name, value, cimType) { Origin = TimeZone, IsKey = name == "StandardName" });
            Add("Bias", zone.Bias, 3);
            Add("Caption", zone.Caption, 8);
            Add("DaylightBias", zone.DaylightBias, 3);
            Add("DaylightDay", zone.DaylightDay, 19);
            Add("DaylightDayOfWeek", zone.DaylightDayOfWeek, 17);
            Add("DaylightHour", zone.DaylightHour, 19);
            Add("DaylightMillisecond", zone.DaylightMillisecond, 19);
            Add("DaylightMinute", zone.DaylightMinute, 19);
            Add("DaylightMonth", zone.DaylightMonth, 19);
            Add("DaylightName", zone.DaylightName, 8);
            Add("DaylightSecond", zone.DaylightSecond, 19);
            Add("DaylightYear", zone.DaylightYear, 19);
            Add("Description", zone.Description, 8);
            Add("SettingID", null, 8);
            Add("StandardBias", zone.StandardBias, 19);
            Add("StandardDay", zone.StandardDay, 19);
            Add("StandardDayOfWeek", zone.StandardDayOfWeek, 17);
            Add("StandardHour", zone.StandardHour, 19);
            Add("StandardMillisecond", zone.StandardMillisecond, 19);
            Add("StandardMinute", zone.StandardMinute, 19);
            Add("StandardMonth", zone.StandardMonth, 19);
            Add("StandardName", zone.StandardName, 8);
            Add("StandardSecond", zone.StandardSecond, 19);
            Add("StandardYear", zone.StandardYear, 19);
            return timeZone;
        }

        private static HostWmiObject Only(HostWmiObject instance, HashSet<string> names)
        {
            HostWmiObject copy = ScriptonSWbemObject.Copy(instance, instance.ClassName, isClass: false, relPath: instance.RelPath);
            foreach (HostWmiProperty property in copy.Properties.ToList())
            {
                if (!names.Contains(property.Name) && !property.IsKey)
                    copy.Properties.Remove(property);
            }
            return copy;
        }

        private static HostWmiException NotFound() => new HostWmiException(unchecked((int)0x80041002), "Not found ");

        private static HostWmiException InvalidClass() => new HostWmiException(unchecked((int)0x80041010), "Invalid class ");

        private static HostWmiException NotCapable() => new HostWmiException(unchecked((int)0x80041024), "Provider is not capable of the attempted operation ");
    }
}
