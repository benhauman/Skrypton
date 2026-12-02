using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// The WMI of Windows for the built-in WbemScripting objects: the system's WbemScripting.SWbemLocator (late bound) answers, its objects are
    /// read into HostWmiObject (path, derivation, properties, methods with their parameters, qualifiers of classes, MOF text). The errors keep
    /// the HRESULT of WMI with the descriptions of WMI.
    /// </summary>
    public sealed class WindowsHostWmiHostService : IHostWmiHostService
    {
        private static readonly Dictionary<int, string> Descriptions = new Dictionary<int, string>
        {
            { unchecked((int)0x80041001), "Generic failure " },
            { unchecked((int)0x80041002), "Not found " },
            { unchecked((int)0x80041003), "Access denied " },
            { unchecked((int)0x80041008), "Invalid parameter " },
            { unchecked((int)0x8004100C), "Not supported " },
            { unchecked((int)0x8004100E), "Invalid namespace " },
            { unchecked((int)0x80041010), "Invalid class " },
            { unchecked((int)0x80041011), "Invalid query language " },
            { unchecked((int)0x80041017), "Invalid query " },
            { unchecked((int)0x80041024), "Provider is not capable of the attempted operation " },
            { unchecked((int)0x800706BA), "The RPC server is unavailable. " },
        };

        private readonly Dictionary<string, object> _services = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, List<HostWmiMethod>> _methods = new Dictionary<string, List<HostWmiMethod>>(StringComparer.OrdinalIgnoreCase);

        public void Connect(HostWmiScope scope) => Wmi(() => Services(scope));

        public HostWmiObject GetObject(HostWmiScope scope, string path) => Wmi(() => Read(scope, Call(Services(scope), "Get", path)!));

        public IReadOnlyList<HostWmiObject> ExecQuery(HostWmiScope scope, string query) => Wmi(() => ReadAll(scope, Call(Services(scope), "ExecQuery", query)));

        public IReadOnlyList<HostWmiObject> InstancesOf(HostWmiScope scope, string className) => Wmi(() => ReadAll(scope, Call(Services(scope), "InstancesOf", className)));

        public IReadOnlyList<HostWmiObject> SubclassesOf(HostWmiScope scope, string superclass) => Wmi(() => ReadAll(scope, Call(Services(scope), "SubclassesOf", superclass)));

        public IReadOnlyList<HostWmiObject> AssociatorsOf(HostWmiScope scope, string path) => Wmi(() => ReadAll(scope, Call(Services(scope), "AssociatorsOf", path)));

        public IReadOnlyList<HostWmiObject> ReferencesTo(HostWmiScope scope, string path) => Wmi(() => ReadAll(scope, Call(Services(scope), "ReferencesTo", path)));

        public HostWmiObject ExecMethod(HostWmiScope scope, string path, string method, IReadOnlyList<HostWmiProperty> inParameters) => Wmi(() =>
        {
            object services = Services(scope);
            object target = Call(services, "Get", path)!;
            object methodObject = Call(Get(target, "Methods_")!, "Item", method)!;
            object? inDefinition = Get(methodObject, "InParameters");
            object? inInstance = null;
            if (inDefinition != null)
            {
                inInstance = Call(inDefinition, "SpawnInstance_");
                foreach (HostWmiProperty parameter in inParameters)
                    Set(Call(Get(inInstance!, "Properties_")!, "Item", parameter.Name)!, "Value", parameter.Value);
            }
            object? result = Call(services, "ExecMethod", path, method, inInstance ?? Type.Missing);
            return (result == null) ? new HostWmiObject("__PARAMETERS", isClass: false) : Read(scope, result);
        });

        public string Put(HostWmiScope scope, HostWmiObject instance) => Wmi(() =>
        {
            object services = Services(scope);
            object target = (instance.RelPath.Length != 0) ? Call(services, "Get", instance.RelPath)! : Call(Call(services, "Get", instance.ClassName)!, "SpawnInstance_")!;
            object properties = Get(target, "Properties_")!;
            foreach (HostWmiProperty property in instance.Properties.Where(p => p.Value != null))
                Set(Call(properties, "Item", property.Name)!, "Value", property.Value);
            object path = Call(target, "Put_")!;
            return Convert.ToString(Get(path, "Path"), CultureInfo.InvariantCulture) ?? "";
        });

        public void Delete(HostWmiScope scope, string path) => Wmi(() => Call(Services(scope), "Delete", path));

        private object Services(HostWmiScope scope)
        {
            string key = scope.Server + "|" + scope.Namespace + "|" + scope.User;
            if (!_services.TryGetValue(key, out object? services))
            {
                Type type = Type.GetTypeFromProgID("WbemScripting.SWbemLocator") ?? throw new HostWmiException(unchecked((int)0x80041001), "Generic failure ");
                object locator = Activator.CreateInstance(type)!;
                services = Call(locator, "ConnectServer", scope.Server, scope.Namespace, scope.User ?? "", scope.Password ?? "", scope.Locale ?? "", scope.Authority ?? "")!;
                _services[key] = services;
            }
            return services;
        }

        private List<HostWmiObject> ReadAll(HostWmiScope scope, object? set)
        {
            if (set == null)
                return new List<HostWmiObject>();
            _ = Get(set, "Count"); // the query runs: its error (eg. an invalid class) is a COMException here, not in the enumeration
            return ((IEnumerable)set).Cast<object>().Select(o => Read(scope, o)).ToList();
        }

        /// <summary>
        /// A WMI object as data - the methods of a class are read once per class; the qualifiers of the properties only for a class (they are
        /// many COM calls)
        /// </summary>
        private HostWmiObject Read(HostWmiScope scope, object wmiObject)
        {
            object path = Get(wmiObject, "Path_")!;
            bool isClass = Convert.ToBoolean(Get(path, "IsClass"), CultureInfo.InvariantCulture);
            string className = Convert.ToString(Get(path, "Class"), CultureInfo.InvariantCulture) ?? "";
            var data = new HostWmiObject(className, isClass)
            {
                RelPath = Convert.ToString(Get(path, "RelPath"), CultureInfo.InvariantCulture) ?? "",
                Server = Convert.ToString(Get(path, "Server"), CultureInfo.InvariantCulture) ?? "",
                Namespace = Convert.ToString(Get(path, "Namespace"), CultureInfo.InvariantCulture) ?? "",
            };
            // the rest when the script uses it: counting the processes must not read all their properties (the late bound calls are slow)
            data.LoadLater(loaded => ReadDetails(scope, wmiObject, loaded, isClass, className));
            return data;
        }

        private void ReadDetails(HostWmiScope scope, object wmiObject, HostWmiObject data, bool isClass, string className)
        {
            data.Derivation = ((Get(wmiObject, "Derivation_") as object[]) ?? Array.Empty<object>()).Select(d => Convert.ToString(d, CultureInfo.InvariantCulture) ?? "").ToList();
            foreach (object property in (IEnumerable)Get(wmiObject, "Properties_")!)
            {
                var item = new HostWmiProperty(
                    Convert.ToString(Get(property, "Name"), CultureInfo.InvariantCulture) ?? "",
                    Get(property, "Value"),
                    Convert.ToInt32(Get(property, "CIMType"), CultureInfo.InvariantCulture))
                {
                    IsArray = Convert.ToBoolean(Get(property, "IsArray"), CultureInfo.InvariantCulture),
                    IsLocal = Convert.ToBoolean(Get(property, "IsLocal"), CultureInfo.InvariantCulture),
                    Origin = Convert.ToString(Get(property, "Origin"), CultureInfo.InvariantCulture) ?? "",
                };
                if (isClass)
                    ReadQualifiers(Get(property, "Qualifiers_"), item.Qualifiers);
                data.Properties.Add(item);
            }
            if (isClass)
                ReadQualifiers(Get(wmiObject, "Qualifiers_"), data.Qualifiers);
            if (className.Length != 0)
            {
                if (!_methods.TryGetValue(className, out List<HostWmiMethod>? methods))
                {
                    methods = new List<HostWmiMethod>();
                    foreach (object method in (IEnumerable)Get(wmiObject, "Methods_")!)
                    {
                        var item = new HostWmiMethod(Convert.ToString(Get(method, "Name"), CultureInfo.InvariantCulture) ?? "", Convert.ToString(Get(method, "Origin"), CultureInfo.InvariantCulture) ?? "");
                        if (Get(method, "InParameters") is object inParameters)
                            item.InParameters = Read(scope, inParameters);
                        if (Get(method, "OutParameters") is object outParameters)
                            item.OutParameters = Read(scope, outParameters);
                        methods.Add(item);
                    }
                    _methods[className] = methods;
                }
                foreach (HostWmiMethod method in methods)
                    data.Methods.Add(method);
            }
            data.ObjectText = Convert.ToString(Call(wmiObject, "GetObjectText_"), CultureInfo.InvariantCulture) ?? "";
        }

        private static void ReadQualifiers(object? qualifiers, IList<HostWmiQualifier> into)
        {
            if (qualifiers == null)
                return;
            foreach (object qualifier in (IEnumerable)qualifiers)
            {
                into.Add(new HostWmiQualifier(Convert.ToString(Get(qualifier, "Name"), CultureInfo.InvariantCulture) ?? "", Get(qualifier, "Value"))
                {
                    IsLocal = Convert.ToBoolean(Get(qualifier, "IsLocal"), CultureInfo.InvariantCulture),
                    IsAmended = Convert.ToBoolean(Get(qualifier, "IsAmended"), CultureInfo.InvariantCulture),
                    PropagatesToInstance = Convert.ToBoolean(Get(qualifier, "PropagatesToInstance"), CultureInfo.InvariantCulture),
                    PropagatesToSubclass = Convert.ToBoolean(Get(qualifier, "PropagatesToSubclass"), CultureInfo.InvariantCulture),
                    IsOverridable = Convert.ToBoolean(Get(qualifier, "IsOverridable"), CultureInfo.InvariantCulture),
                });
            }
        }

        private const int DispatchException = unchecked((int)0x80020009); // DISP_E_EXCEPTION

        /// <summary>
        /// The error of the last WMI call (SWbemLastError.StatusCode): late binding reports DISP_E_EXCEPTION instead of the error of WMI
        /// </summary>
        private static int? LastStatusCode()
        {
            try
            {
                Type? type = Type.GetTypeFromProgID("WbemScripting.SWbemLastError");
                object? lastError = (type == null) ? null : Activator.CreateInstance(type);
                return (lastError == null) ? null : Convert.ToInt32(Get(lastError, "StatusCode"), CultureInfo.InvariantCulture);
            }
            catch (COMException)
            {
                return null;
            }
        }

        private static object? Get(object target, string name) => target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, null, CultureInfo.InvariantCulture);

        private static void Set(object target, string name, object? value) => target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { value }, CultureInfo.InvariantCulture);

        private static object? Call(object target, string name, params object?[] arguments) =>
            target.GetType().InvokeMember(name, BindingFlags.InvokeMethod | BindingFlags.GetProperty, null, target, arguments, CultureInfo.InvariantCulture);

        /// <summary>
        /// The errors of WMI as HostWmiException (the HRESULT, the description of WMI)
        /// </summary>
        private static T Wmi<T>(Func<T> call)
        {
            try
            {
                return call();
            }
            catch (Exception e) when ((e is COMException) || (e.InnerException is COMException))
            {
                COMException com = (e as COMException) ?? (COMException)e.InnerException!;
                int number = (com.HResult == DispatchException) ? LastStatusCode() ?? com.HResult : com.HResult;
                throw new HostWmiException(number, Descriptions.TryGetValue(number, out string? description) ? description : com.Message);
            }
        }
    }
}
