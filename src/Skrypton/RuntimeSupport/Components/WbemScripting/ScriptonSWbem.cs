using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// A connection of the WbemScripting objects: the WMI of the host (IHostWmiHostService, or the built-in emulation) and the scope
    /// </summary>
    internal sealed class WmiConnection
    {
        public WmiConnection(IRuntimeHost runtimeHost, HostWmiScope scope)
        {
            RuntimeHost = runtimeHost;
            Scope = scope;
            Service = runtimeHost.TryGetRuntimeHostService<IHostWmiHostService>() ?? new DefaultHostWmiHostService(runtimeHost);
        }

        public IRuntimeHost RuntimeHost { get; }

        public HostWmiScope Scope { get; }

        public IHostWmiHostService Service { get; }

        /// <summary>
        /// Runs a call of the WMI of the host; its error is the one of WMI (HRESULT, description) with the source of the calling object
        /// </summary>
        public T Call<T>(string source, Func<IHostWmiHostService, T> call)
        {
            try
            {
                return call(Service);
            }
            catch (HostWmiException e)
            {
                throw CustomException.AsGiven(e.HResult, source, e.Message);
            }
        }

        public void Call(string source, Action<IHostWmiHostService> call) => Call(source, s =>
        {
            call(s);
            return 0;
        });

        public ScriptonSWbemObjectSet Set(string source, Func<IHostWmiHostService, IReadOnlyList<HostWmiObject>> query) =>
            new ScriptonSWbemObjectSet(this, () => Call("SWbemObjectSet", query), source);

        public ScriptonSWbemObject Object(HostWmiObject data) => new ScriptonSWbemObject(this, data);
    }

    /// <summary>
    /// The built-in WbemScripting.SWbemLocator, also reached through GetObject("winmgmts:"): ConnectServer connects to the WMI of the host
    /// (IHostWmiHostService; Skrypton.Windows: the WMI of Windows) - without one to the built-in emulation of the local root\cimv2 (Win32_Process
    /// from the host's IHostProcessControlHostService, Win32_TimeZone of the process)
    /// </summary>
    [SourceClassName("SWbemLocator")] // TypeName(CreateObject("WbemScripting.SWbemLocator"))
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemLocator : ScriptonIReflectOnClrType, IMyMoniker
    {
        public const string ProgId = "WbemScripting.SWbemLocator";

        private const int RpcServerUnavailable = unchecked((int)0x800706BA); // HRESULT_FROM_WIN32(RPC_S_SERVER_UNAVAILABLE)
        private static readonly char[] PathSeparators = { (char)92, (char)47 }; // backslash and slash

        private readonly IRuntimeHost _runtimeHost;

        public ScriptonSWbemLocator(IRuntimeHost runtimeHost) : base(typeof(ScriptonSWbemLocator))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        /// <summary>
        /// The security settings of the connections (impersonation level 3 impersonate, authentication level 6 packet privacy, privileges)
        /// </summary>
        [DispId(2)]
        public ScriptonSWbemSecurity Security_ { get; } = ScriptonSWbemSecurity.ForLocator();

        /// <summary>
        /// ConnectServer([strServer], [strNamespace], [strUser], [strPassword], [strLocale], [strAuthority], [iSecurityFlags], [objWbemNamedValueSet]) -
        /// the services of the namespace (root\cimv2 by default); the errors of WMI (an unknown server 0x800706BA, an unknown namespace 0x8004100E)
        /// </summary>
        [DispId(1)]
        public object ConnectServer(
            [Optional, DefaultParameterValue("")] string? strServer,
            [Optional, DefaultParameterValue("")] string? strNamespace,
            [Optional, DefaultParameterValue("")] string? strUser,
            [Optional, DefaultParameterValue("")] string? strPassword,
            [Optional, DefaultParameterValue("")] string? strLocale,
            [Optional, DefaultParameterValue("")] string? strAuthority,
            [Optional, DefaultParameterValue(0)] int iSecurityFlags,
            [Optional, DefaultParameterValue(null)] object? objWbemNamedValueSet)
        {
            var scope = new HostWmiScope(ServerOf(strServer), NamespaceOf(strNamespace))
            {
                User = Empty(strUser),
                Password = Empty(strPassword),
                Locale = Empty(strLocale),
                Authority = Empty(strAuthority),
            };
            var connection = new WmiConnection(_runtimeHost, scope);
            try
            {
                connection.Service.Connect(scope);
            }
            catch (HostWmiException e) when (e.HResult == RpcServerUnavailable)
            {
                throw CustomException.AsGiven(RpcServerUnavailable, "SWbemLocator", "The RPC server is unavailable. ");
            }
            catch (HostWmiException e)
            {
                throw CustomException.AsGiven(e.HResult, "SWbemLocator", e.Message);
            }
            return new ScriptonSWbemServices(connection, Security_);
        }

        /// <summary>
        /// GetObject("winmgmts:[{security}!][\\server\][namespace][:path]") - the services of the namespace, or the class / instance of the path.
        /// GetObject reports the errors of WMI differently than ConnectServer (verified with cscript): an unknown server is 462, an unknown
        /// namespace 0x8004100E without a source and a description.
        /// </summary>
        internal object BindToPath(string path)
        {
            string rest = path ?? "";
            if (rest.StartsWith("{", StringComparison.Ordinal))
            {
                int end = rest.IndexOf('}');
                rest = (end < 0) ? "" : rest.Substring(end + 1);
            }
            rest = rest.TrimStart('!');
            string objectPath = "";
            int classPart = rest.IndexOf(':');
            if (classPart >= 0)
            {
                objectPath = rest.Substring(classPart + 1);
                rest = rest.Substring(0, classPart);
            }
            else if ((rest.Length != 0) && !rest.StartsWith(@"\\", StringComparison.Ordinal) && !rest.StartsWith("//", StringComparison.Ordinal)
                && (rest.IndexOfAny(PathSeparators) < 0) && !rest.StartsWith("root", StringComparison.OrdinalIgnoreCase))
            {
                objectPath = rest; // winmgmts:Win32_Process
                rest = "";
            }
            string server = "";
            if (rest.StartsWith(@"\\", StringComparison.Ordinal) || rest.StartsWith("//", StringComparison.Ordinal))
            {
                rest = rest.Substring(2);
                int separator = rest.IndexOfAny(PathSeparators);
                server = (separator < 0) ? rest : rest.Substring(0, separator);
                rest = (separator < 0) ? "" : rest.Substring(separator + 1);
            }
            var scope = new HostWmiScope(ServerOf(server), NamespaceOf(rest));
            var connection = new WmiConnection(_runtimeHost, scope);
            try
            {
                connection.Service.Connect(scope);
            }
            catch (HostWmiException e) when (e.HResult == RpcServerUnavailable)
            {
                throw new CustomException(462, "", "");
            }
            catch (HostWmiException e)
            {
                throw CustomException.AsGiven(e.HResult, "", "");
            }
            var services = new ScriptonSWbemServices(connection, Security_);
            return (objectPath.Length == 0) ? services : services.Get(objectPath);
        }

        object IMyMoniker.BindToObject(object? pbc, object? pmkToLeft, ref Guid riid) => BindToPath("");

        private static string ServerOf(string? server)
        {
            string name = (server ?? "").Trim();
            bool local = (name.Length == 0) || (name == ".") || name.Equals("localhost", StringComparison.OrdinalIgnoreCase)
                || name.Equals(Environment.MachineName, StringComparison.OrdinalIgnoreCase);
            return local ? "." : name;
        }

        private static string NamespaceOf(string? wmiNamespace)
        {
            string name = (wmiNamespace ?? "").Trim().Trim(PathSeparators).Replace((char)47, (char)92);
            return (name.Length == 0) ? @"root\cimv2" : name;
        }

        private static string? Empty(string? value) => string.IsNullOrEmpty(value) ? null : value;
    }

    /// <summary>
    /// The services of a namespace (SWbemServicesEx): Get, ExecQuery, InstancesOf, SubclassesOf, AssociatorsOf, ReferencesTo, ExecMethod, Delete,
    /// ExecNotificationQuery and the asynchronous variants (they run at once and call the SWbemSink: OnObjectReady, OnCompleted)
    /// </summary>
    [SourceClassName("SWbemServicesEx")] // TypeName(GetObject("winmgmts:")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemServices : ScriptonIReflectOnClrType
    {
        private const string Source = "SWbemServicesEx";

        private readonly WmiConnection _connection;

        public ScriptonSWbemServices(WmiConnection connection, ScriptonSWbemSecurity security) : base(typeof(ScriptonSWbemServices))
        {
            _connection = connection;
            Security_ = security.Copy();
        }

        [DispId(0x60020013)]
        public ScriptonSWbemSecurity Security_ { get; }

        /// <summary>
        /// Get([strObjectPath]) - the class or the instance of the path (no path: an empty class); 0x80041002 if there is none
        /// </summary>
        [DispId(0x60020000)]
        public ScriptonSWbemObject Get([Optional, DefaultParameterValue("")] string? strObjectPath, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string path = strObjectPath ?? "";
            if (path.Length == 0)
                return _connection.Object(new HostWmiObject("", isClass: true) { Server = _connection.Scope.Server, Namespace = _connection.Scope.Namespace });
            return _connection.Object(_connection.Call(Source, s => s.GetObject(_connection.Scope, path)));
        }

        /// <summary>
        /// ExecQuery(strQuery, [strQueryLanguage "WQL"], ..) - the objects of the query (the query runs when the set is used: its errors have the
        /// source SWbemObjectSet, 0x80041010 invalid class, 0x80041017 invalid query, as WMI)
        /// </summary>
        [DispId(0x60020004)]
        public ScriptonSWbemObjectSet ExecQuery(string strQuery, [Optional, DefaultParameterValue("WQL")] string? strQueryLanguage, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            if (!string.IsNullOrEmpty(strQueryLanguage) && !strQueryLanguage!.Equals("WQL", StringComparison.OrdinalIgnoreCase))
                throw CustomException.AsGiven(unchecked((int)0x80041011), Source, "Invalid query language ");
            string query = strQuery ?? "";
            return _connection.Set(Source, s => s.ExecQuery(_connection.Scope, query));
        }

        [DispId(0x60020008)]
        public ScriptonSWbemObjectSet InstancesOf(string strClass, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string className = strClass ?? "";
            return _connection.Set(Source, s => s.InstancesOf(_connection.Scope, className));
        }

        [DispId(0x6002000A)]
        public ScriptonSWbemObjectSet SubclassesOf([Optional, DefaultParameterValue("")] string? strSuperclass, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string superclass = strSuperclass ?? "";
            return _connection.Set(Source, s => s.SubclassesOf(_connection.Scope, superclass));
        }

        [DispId(0x6002000C)]
        public ScriptonSWbemObjectSet AssociatorsOf(string strObjectPath, [Optional] object? strAssocClass, [Optional] object? strResultClass, [Optional] object? strResultRole,
            [Optional] object? strRole, [Optional] object? bClassesOnly, [Optional] object? bSchemaOnly, [Optional] object? strRequiredAssocQualifier,
            [Optional] object? strRequiredQualifier, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string path = strObjectPath ?? "";
            string? query = AssociationQuery("ASSOCIATORS", path, strAssocClass, strResultClass, strResultRole, strRole, bClassesOnly, bSchemaOnly, strRequiredAssocQualifier, strRequiredQualifier);
            if (query != null)
                return _connection.Set(Source, s => s.ExecQuery(_connection.Scope, query));
            return _connection.Set(Source, s => s.AssociatorsOf(_connection.Scope, path));
        }

        /// <summary>
        /// AssociatorsOf / ReferencesTo with a filter (AssocClass, ResultClass, Role, ...) is the query ASSOCIATORS OF / REFERENCES OF {path} WHERE ...,
        /// as WMI defines them - the filter was ignored: all the associations were read (seconds for a process) and returned (issue #395). Null
        /// without a filter.
        /// </summary>
        internal static string? AssociationQuery(string kind, string path, object? assocClass, object? resultClass, object? resultRole, object? role,
            object? classesOnly, object? schemaOnly, object? requiredAssocQualifier, object? requiredQualifier)
        {
            var where = new System.Collections.Generic.List<string>();
            void Add(string keyword, object? value)
            {
                string? text = ((value == null) || (value is System.Reflection.Missing) || (value is DBNull)) ? null : Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture);
                if (!string.IsNullOrEmpty(text))
                    where.Add(keyword + " = " + text);
            }
            void AddFlag(string keyword, object? value)
            {
                if ((value is bool flag) && flag)
                    where.Add(keyword);
                else if ((value != null) && !(value is System.Reflection.Missing) && !(value is bool) && !(value is DBNull) && (Convert.ToDouble(value, System.Globalization.CultureInfo.InvariantCulture) != 0))
                    where.Add(keyword);
            }
            Add("AssocClass", assocClass);
            AddFlag("ClassDefsOnly", classesOnly);
            Add("RequiredAssocQualifier", requiredAssocQualifier);
            Add("RequiredQualifier", requiredQualifier);
            Add("ResultClass", resultClass);
            Add("ResultRole", resultRole);
            Add("Role", role);
            AddFlag("SchemaOnly", schemaOnly);
            return (where.Count == 0) ? null : kind + " OF {" + path + "} WHERE " + string.Join(" ", where);
        }

        [DispId(0x6002000E)]
        public ScriptonSWbemObjectSet ReferencesTo(string strObjectPath, [Optional] object? strResultClass, [Optional] object? strRole, [Optional] object? bClassesOnly,
            [Optional] object? bSchemaOnly, [Optional] object? strRequiredQualifier, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string path = strObjectPath ?? "";
            string? query = AssociationQuery("REFERENCES", path, null, strResultClass, null, strRole, bClassesOnly, bSchemaOnly, null, strRequiredQualifier);
            if (query != null)
                return _connection.Set(Source, s => s.ExecQuery(_connection.Scope, query));
            return _connection.Set(Source, s => s.ReferencesTo(_connection.Scope, path));
        }

        /// <summary>
        /// ExecMethod(strObjectPath, strMethodName, [objWbemInParams]) - the out-parameters of the method (ReturnValue and the others)
        /// </summary>
        [DispId(0x60020011)]
        public ScriptonSWbemObject ExecMethod(string strObjectPath, string strMethodName, [Optional] object? objWbemInParams, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            IReadOnlyList<HostWmiProperty> inParameters = (Unwrap(objWbemInParams) as ScriptonSWbemObject)?.Data.Properties.ToList() ?? new List<HostWmiProperty>();
            return _connection.Object(_connection.Call(Source, s => s.ExecMethod(_connection.Scope, strObjectPath ?? "", strMethodName ?? "", inParameters)));
        }

        [DispId(0x60020002)]
        public void Delete(string strObjectPath, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet) =>
            _connection.Call(Source, s => s.Delete(_connection.Scope, strObjectPath ?? ""));

        /// <summary>
        /// ExecNotificationQuery(strQuery, ..) - an SWbemEventSource; NextEvent waits for the events of the query (the WMI of the host has none: the
        /// timeout error 0x80043001)
        /// </summary>
        [DispId(0x60020006)]
        public ScriptonSWbemEventSource ExecNotificationQuery(string strQuery, [Optional] object? strQueryLanguage, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet) =>
            new ScriptonSWbemEventSource(strQuery ?? "", _connection.Scope);

        // the asynchronous variants: the call runs at once, the objects go to the sink (OnObjectReady), then OnCompleted

        [DispId(0x60020001)]
        public void GetAsync(object objWbemSink, [Optional, DefaultParameterValue("")] string? strObjectPath, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => new[] { Get(strObjectPath) });

        [DispId(0x60020005)]
        public void ExecQueryAsync(object objWbemSink, string strQuery, [Optional] object? strQueryLanguage, [Optional] object? lFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => ExecQuery(strQuery).Objects);

        [DispId(0x60020009)]
        public void InstancesOfAsync(object objWbemSink, string strClass, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => InstancesOf(strClass).Objects);

        [DispId(0x6002000B)]
        public void SubclassesOfAsync(object objWbemSink, [Optional, DefaultParameterValue("")] string? strSuperclass, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => SubclassesOf(strSuperclass).Objects);

        [DispId(0x6002000D)]
        public void AssociatorsOfAsync(object objWbemSink, string strObjectPath, [Optional] object? strAssocClass, [Optional] object? strResultClass, [Optional] object? strResultRole,
            [Optional] object? strRole, [Optional] object? bClassesOnly, [Optional] object? bSchemaOnly, [Optional] object? strRequiredAssocQualifier,
            [Optional] object? strRequiredQualifier, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => AssociatorsOf(strObjectPath, strAssocClass, strResultClass, strResultRole, strRole, bClassesOnly, bSchemaOnly, strRequiredAssocQualifier, strRequiredQualifier).Objects);

        [DispId(0x6002000F)]
        public void ReferencesToAsync(object objWbemSink, string strObjectPath, [Optional] object? strResultClass, [Optional] object? strRole, [Optional] object? bClassesOnly,
            [Optional] object? bSchemaOnly, [Optional] object? strRequiredQualifier, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => ReferencesTo(strObjectPath, strResultClass, strRole, bClassesOnly, bSchemaOnly, strRequiredQualifier).Objects);

        [DispId(0x60020012)]
        public void ExecMethodAsync(object objWbemSink, string strObjectPath, string strMethodName, [Optional] object? objWbemInParams, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () => new[] { ExecMethod(strObjectPath, strMethodName, objWbemInParams) });

        [DispId(0x60020003)]
        public void DeleteAsync([Optional] object? objWbemSink, [Optional] object? strObjectPath, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () =>
            {
                Delete(Convert.ToString(Unwrap(strObjectPath), CultureInfo.InvariantCulture) ?? "");
                return Array.Empty<ScriptonSWbemObject>();
            });

        [DispId(0x60020007)]
        public void ExecNotificationQueryAsync(object objWbemSink, string strQuery, [Optional] object? strQueryLanguage, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            Deliver(objWbemSink, objWbemAsyncContext, () =>
            {
                _ = ExecNotificationQuery(strQuery);
                return Array.Empty<ScriptonSWbemObject>();
            }, completed: false);

        internal static void Deliver(object? sink, object? context, Func<IEnumerable<ScriptonSWbemObject>> objects, bool completed = true)
        {
            var target = Unwrap(sink) as ScriptonSWbemSink;
            object? asyncContext = Unwrap(context);
            try
            {
                foreach (ScriptonSWbemObject wmiObject in objects())
                    target?.Raise("OnObjectReady", wmiObject, asyncContext);
                if (completed)
                    target?.Raise("OnCompleted", 0, null, asyncContext);
            }
            catch (CustomException e)
            {
                target?.Raise("OnCompleted", e.ErrorNumber, null, asyncContext);
            }
        }

        internal static object? Unwrap(object? value) => (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;
    }

    /// <summary>
    /// The objects of a query or an enumeration (SWbemObjectSet): Count, Item(path), ItemIndex(i), For Each, Security_; the query runs when the set
    /// is first used (its errors then, with the source SWbemObjectSet, as WMI)
    /// </summary>
    [SourceClassName("SWbemObjectSet")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemObjectSet : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly WmiConnection _connection;
        private readonly Func<IReadOnlyList<HostWmiObject>> _query;
        private List<ScriptonSWbemObject>? _objects;

        public ScriptonSWbemObjectSet(WmiConnection connection, Func<IReadOnlyList<HostWmiObject>> query, string source) : base(typeof(ScriptonSWbemObjectSet))
        {
            _connection = connection;
            _query = query;
            _ = source;
        }

        internal IReadOnlyList<ScriptonSWbemObject> Objects => _objects ??= _query().Select(_connection.Object).ToList();

        [DispId(1)]
        public int Count => Objects.Count;

        [DispId(4)]
        public ScriptonSWbemSecurity Security_ { get; } = new ScriptonSWbemSecurity();

        /// <summary>
        /// Item(strObjectPath) - the object of the relative path (Win32_Process.Handle="4"); 0x80041002 if there is none
        /// </summary>
        [DispId(0)]
        public ScriptonSWbemObject Item(string strObjectPath)
        {
            string path = WmiPath.Normalize(strObjectPath ?? "");
            return Objects.FirstOrDefault(o => string.Equals(WmiPath.Normalize(o.Data.RelPath), path, StringComparison.OrdinalIgnoreCase))
                ?? throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemObjectSet", "Not found ");
        }

        /// <summary>
        /// ItemIndex(lIndex) - the object at the position (from 0)
        /// </summary>
        [DispId(5)]
        public ScriptonSWbemObject ItemIndex(int lIndex) => ((lIndex >= 0) && (lIndex < Objects.Count))
            ? Objects[lIndex]
            : throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemObjectSet", "Not found ");

        [DispId(-4)]
        public IEnumerator GetEnumerator() => Objects.ToList().GetEnumerator();
    }

    /// <summary>
    /// The relative paths of WMI: the class and the keys ("Win32_Process.Handle=\"4\"", "Win32_OperatingSystem=@")
    /// </summary>
    internal static class WmiPath
    {
        private static readonly char[] ClassEnd = { '.', '=' };

        /// <summary>
        /// A relative path without the server and the namespace, the keys without quotes around numbers ("Handle=4" is "Handle=\"4\"")
        /// </summary>
        public static string Normalize(string path)
        {
            string relative = Relative(path);
            int dot = relative.IndexOf('.');
            if (dot < 0)
                return relative;
            IEnumerable<string> keys = Keys(relative).Select(k => k.Name + "=" + k.Value);
            return relative.Substring(0, dot) + "." + string.Join(",", keys);
        }

        public static string Relative(string path)
        {
            string text = path ?? "";
            int colon = text.IndexOf(':');
            if (colon < 0)
                return text;
            // the server and namespace before the colon - not the colon of an object path in a key of an association
            // (Win32_SystemProcesses.GroupComponent="\\HOST\root\cimv2:Win32_ComputerSystem.Name=..." - issue #395)
            string prefix = text.Substring(0, colon);
            bool isNamespace = (text.StartsWith(@"\\", StringComparison.Ordinal) || prefix.Contains("\\")) && !prefix.Contains("=") && !prefix.Contains("\"");
            return isNamespace ? text.Substring(colon + 1) : text;
        }

        public static string ClassOf(string path)
        {
            string relative = Relative(path);
            int end = relative.IndexOfAny(ClassEnd);
            return (end < 0) ? relative : relative.Substring(0, end);
        }

        /// <summary>
        /// The keys of a relative path (the values without quotes)
        /// </summary>
        public static List<(string Name, string Value)> Keys(string path)
        {
            var keys = new List<(string Name, string Value)>();
            string relative = Relative(path);
            int dot = relative.IndexOf('.');
            if (dot < 0)
                return keys;
            foreach (System.Text.RegularExpressions.Match key in System.Text.RegularExpressions.Regex.Matches(relative.Substring(dot + 1), @"(?<name>\w+)\s*=\s*(?:""(?<value>(?:[^""\\]|\\.)*)""|(?<value>[^,]*))", System.Text.RegularExpressions.RegexOptions.CultureInvariant))
                keys.Add((key.Groups["name"].Value, key.Groups["value"].Value.Replace("\\\\", "\\").Replace("\\\"", "\"")));
            return keys;
        }
    }

    /// <summary>
    /// A WMI class or instance (SWbemObjectEx): its properties and methods by name (o.Name, o.Terminate(), o.GetOwner(user, domain) - the
    /// out-parameters are written back), Path_, Properties_, Methods_, Qualifiers_, Derivation_, Security_ and the members with "_"
    /// </summary>
    [SourceClassName("SWbemObjectEx")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemObject : IReflect
    {
        private const string Source = "SWbemObjectEx";

        private static readonly ScriptonIReflectOnClrType Members = ScriptonIReflectOnClrType.ForType(typeof(ScriptonSWbemObject));

        private readonly WmiConnection _connection;

        public ScriptonSWbemObject(WmiConnection connection, HostWmiObject data)
        {
            _connection = connection;
            Data = data;
        }

        internal HostWmiObject Data { get; private set; }

        [DispId(0x60020013)]
        public ScriptonSWbemObjectPath Path_ => new ScriptonSWbemObjectPath(Data);

        [DispId(0x60020011)]
        public ScriptonSWbemPropertySet Properties_ => new ScriptonSWbemPropertySet(Data, this);

        [DispId(0x60020012)]
        public ScriptonSWbemMethodSet Methods_ => new ScriptonSWbemMethodSet(_connection, Data);

        [DispId(0x60020010)]
        public ScriptonSWbemQualifierSet Qualifiers_ => new ScriptonSWbemQualifierSet(Data.Qualifiers);

        /// <summary>
        /// The classes the class derives from (Variant(), the nearest first)
        /// </summary>
        [DispId(0x60020014)]
        public object[] Derivation_ => Data.Derivation.Cast<object>().ToArray();

        [DispId(0x60020015)]
        public ScriptonSWbemSecurity Security_ { get; } = new ScriptonSWbemSecurity();

        /// <summary>
        /// Put_ - writes the instance (a new one, or the changed properties); returns its path
        /// </summary>
        [DispId(0x60020000)]
        public ScriptonSWbemObjectPath Put_([Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string path = _connection.Call(Source, s => s.Put(_connection.Scope, Data));
            if (Data.RelPath.Length == 0)
                Data.RelPath = WmiPath.Relative(path);
            return new ScriptonSWbemObjectPath(Data);
        }

        [DispId(0x60020002)]
        public void Delete_([Optional] object? iFlags, [Optional] object? objWbemNamedValueSet) => _connection.Call(Source, s => s.Delete(_connection.Scope, Data.RelPath));

        /// <summary>
        /// Instances_ - the instances of the class
        /// </summary>
        [DispId(0x60020004)]
        public ScriptonSWbemObjectSet Instances_([Optional] object? iFlags, [Optional] object? objWbemNamedValueSet) =>
            _connection.Set(Source, s => s.InstancesOf(_connection.Scope, Data.ClassName));

        [DispId(0x60020006)]
        public ScriptonSWbemObjectSet Subclasses_([Optional] object? iFlags, [Optional] object? objWbemNamedValueSet) =>
            _connection.Set(Source, s => s.SubclassesOf(_connection.Scope, Data.ClassName));

        [DispId(0x60020008)]
        public ScriptonSWbemObjectSet Associators_([Optional] object? strAssocClass, [Optional] object? strResultClass, [Optional] object? strResultRole, [Optional] object? strRole,
            [Optional] object? bClassesOnly, [Optional] object? bSchemaOnly, [Optional] object? strRequiredAssocQualifier, [Optional] object? strRequiredQualifier,
            [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string? query = ScriptonSWbemServices.AssociationQuery("ASSOCIATORS", Data.RelPath, strAssocClass, strResultClass, strResultRole, strRole, bClassesOnly, bSchemaOnly, strRequiredAssocQualifier, strRequiredQualifier);
            if (query != null)
                return _connection.Set(Source, s => s.ExecQuery(_connection.Scope, query));
            return _connection.Set(Source, s => s.AssociatorsOf(_connection.Scope, Data.RelPath));
        }

        [DispId(0x6002000A)]
        public ScriptonSWbemObjectSet References_([Optional] object? strResultClass, [Optional] object? strRole, [Optional] object? bClassesOnly, [Optional] object? bSchemaOnly,
            [Optional] object? strRequiredQualifier, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            string? query = ScriptonSWbemServices.AssociationQuery("REFERENCES", Data.RelPath, null, strResultClass, null, strRole, bClassesOnly, bSchemaOnly, null, strRequiredQualifier);
            if (query != null)
                return _connection.Set(Source, s => s.ExecQuery(_connection.Scope, query));
            return _connection.Set(Source, s => s.ReferencesTo(_connection.Scope, Data.RelPath));
        }

        /// <summary>
        /// ExecMethod_(strMethodName, [objWbemInParams]) - the out-parameters of the method of the object
        /// </summary>
        [DispId(0x6002000C)]
        public ScriptonSWbemObject ExecMethod_(string strMethodName, [Optional] object? objWbemInParams, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet)
        {
            IReadOnlyList<HostWmiProperty> inParameters = (ScriptonSWbemServices.Unwrap(objWbemInParams) as ScriptonSWbemObject)?.Data.Properties.ToList() ?? new List<HostWmiProperty>();
            return _connection.Object(_connection.Call(Source, s => s.ExecMethod(_connection.Scope, Data.RelPath, strMethodName ?? "", inParameters)));
        }

        /// <summary>
        /// Clone_ - a copy of the object
        /// </summary>
        [DispId(0x6002000E)]
        public ScriptonSWbemObject Clone_() => _connection.Object(Copy(Data, Data.ClassName, Data.IsClass, Data.RelPath));

        /// <summary>
        /// GetObjectText_ - the MOF text of the object ("instance of Win32_Process\n{..};")
        /// </summary>
        [DispId(0x6002000F)]
        public string GetObjectText_([Optional] object? iFlags) => (Data.ObjectText.Length != 0) ? Data.ObjectText : MofText(Data);

        /// <summary>
        /// SpawnInstance_ - a new instance of the class (its properties Null, no path until Put_)
        /// </summary>
        [DispId(0x60020016)]
        public ScriptonSWbemObject SpawnInstance_([Optional] object? iFlags)
        {
            HostWmiObject instance = Copy(Data, Data.ClassName, isClass: false, relPath: "");
            foreach (HostWmiProperty property in instance.Properties)
                property.Value = null;
            return _connection.Object(instance);
        }

        /// <summary>
        /// SpawnDerivedClass_ - a new class that derives from this one
        /// </summary>
        [DispId(0x60020017)]
        public ScriptonSWbemObject SpawnDerivedClass_([Optional] object? iFlags)
        {
            HostWmiObject derived = Copy(Data, "", isClass: true, relPath: "");
            derived.Derivation = new[] { Data.ClassName }.Concat(Data.Derivation).ToList();
            return _connection.Object(derived);
        }

        /// <summary>
        /// CompareTo_(objWbemObject) - True if the other object is the same class / instance with the same property values
        /// </summary>
        [DispId(0x60020018)]
        public bool CompareTo_(object objWbemObject, [Optional] object? iFlags)
        {
            if (!(ScriptonSWbemServices.Unwrap(objWbemObject) is ScriptonSWbemObject other))
                return false;
            return string.Equals(other.Data.ClassName, Data.ClassName, StringComparison.OrdinalIgnoreCase) && (other.Data.IsClass == Data.IsClass)
                && Data.Properties.All(p => Equals(p.Value, other.Data.Properties.FirstOrDefault(o => string.Equals(o.Name, p.Name, StringComparison.OrdinalIgnoreCase))?.Value));
        }

        // the asynchronous variants: the call runs at once, the result goes to the sink

        [DispId(0x60020001)]
        public void PutAsync_(object objWbemSink, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () =>
            {
                Put_();
                return Array.Empty<ScriptonSWbemObject>();
            });

        [DispId(0x60020003)]
        public void DeleteAsync_([Optional] object? objWbemSink, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () =>
            {
                Delete_();
                return Array.Empty<ScriptonSWbemObject>();
            });

        [DispId(0x60020005)]
        public void InstancesAsync_(object objWbemSink, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () => Instances_().Objects);

        [DispId(0x60020007)]
        public void SubclassesAsync_(object objWbemSink, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () => Subclasses_().Objects);

        [DispId(0x60020009)]
        public void AssociatorsAsync_(object objWbemSink, [Optional] object? strAssocClass, [Optional] object? strResultClass, [Optional] object? strResultRole, [Optional] object? strRole,
            [Optional] object? bClassesOnly, [Optional] object? bSchemaOnly, [Optional] object? strRequiredAssocQualifier, [Optional] object? strRequiredQualifier,
            [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () => Associators_(strAssocClass, strResultClass, strResultRole, strRole, bClassesOnly, bSchemaOnly, strRequiredAssocQualifier, strRequiredQualifier).Objects);

        [DispId(0x6002000B)]
        public void ReferencesAsync_(object objWbemSink, [Optional] object? strResultClass, [Optional] object? strRole, [Optional] object? bClassesOnly, [Optional] object? bSchemaOnly,
            [Optional] object? strRequiredQualifier, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () => References_(strResultClass, strRole, bClassesOnly, bSchemaOnly, strRequiredQualifier).Objects);

        [DispId(0x6002000D)]
        public void ExecMethodAsync_(object objWbemSink, string strMethodName, [Optional] object? objWbemInParams, [Optional] object? iFlags, [Optional] object? objWbemNamedValueSet, [Optional] object? objWbemAsyncContext) =>
            ScriptonSWbemServices.Deliver(objWbemSink, objWbemAsyncContext, () => new[] { ExecMethod_(strMethodName, objWbemInParams) });

        internal static HostWmiObject Copy(HostWmiObject data, string className, bool isClass, string relPath)
        {
            var copy = new HostWmiObject(className, isClass) { RelPath = relPath, Server = data.Server, Namespace = data.Namespace, Derivation = data.Derivation };
            foreach (HostWmiProperty property in data.Properties)
            {
                var propertyCopy = new HostWmiProperty(property.Name, property.Value, property.CimType) { IsArray = property.IsArray, IsLocal = property.IsLocal, Origin = property.Origin, IsKey = property.IsKey };
                foreach (HostWmiQualifier qualifier in property.Qualifiers)
                    propertyCopy.Qualifiers.Add(qualifier);
                copy.Properties.Add(propertyCopy);
            }
            foreach (HostWmiMethod method in data.Methods)
                copy.Methods.Add(method);
            foreach (HostWmiQualifier qualifier in data.Qualifiers)
                copy.Qualifiers.Add(qualifier);
            return copy;
        }

        private static string MofText(HostWmiObject data)
        {
            var text = new System.Text.StringBuilder();
            text.Append(data.IsClass ? "class " : "\ninstance of ").Append(data.ClassName).Append("\n{\n");
            foreach (HostWmiProperty property in data.Properties.Where(p => p.Value != null))
                text.Append('\t').Append(property.Name).Append(" = ").Append(MofValue(property.Value)).Append(";\n");
            return text.Append("};\n").ToString();
        }

        private static string MofValue(object? value) => value switch
        {
            string text => "\"" + text.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"",
            bool b => b ? "TRUE" : "FALSE",
            Array array => "{" + string.Join(", ", array.Cast<object?>().Select(MofValue)) + "}",
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "",
        };

        // the properties and methods of the WMI object by name

        internal HostWmiProperty? Property(string name) => Data.Properties.FirstOrDefault(p => string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));

        /// <summary>
        /// Calls a method of the WMI object with the arguments in the order of its in-parameters; the out-parameters (other than ReturnValue) are
        /// written back into the arguments after them (ByRef), ReturnValue is the result
        /// </summary>
        private object? CallMethod(HostWmiMethod method, object?[] args)
        {
            var inParameters = new List<HostWmiProperty>();
            List<HostWmiProperty> declared = method.InParameters?.Properties.ToList() ?? new List<HostWmiProperty>();
            for (int index = 0; (index < declared.Count) && (index < args.Length); index++)
            {
                object? value = ScriptonSWbemServices.Unwrap(args[index]);
                if (!(value is System.Reflection.Missing))
                    inParameters.Add(new HostWmiProperty(declared[index].Name, value, declared[index].CimType));
            }
            HostWmiObject result = _connection.Call(Source, s => s.ExecMethod(_connection.Scope, Data.IsClass ? Data.ClassName : Data.RelPath, method.Name, inParameters));
            List<HostWmiProperty> outParameters = (method.OutParameters?.Properties ?? result.Properties).Where(p => !string.Equals(p.Name, "ReturnValue", StringComparison.OrdinalIgnoreCase)).ToList();
            for (int index = 0; index < outParameters.Count; index++)
            {
                int position = declared.Count + index;
                if (position < args.Length)
                    args[position] = result.Properties.FirstOrDefault(p => string.Equals(p.Name, outParameters[index].Name, StringComparison.OrdinalIgnoreCase))?.Value ?? DBNull.Value;
            }
            return result.Properties.FirstOrDefault(p => string.Equals(p.Name, "ReturnValue", StringComparison.OrdinalIgnoreCase))?.Value;
        }

        internal static object ToScript(object? value) => value switch
        {
            null => DBNull.Value,
            Array array when !(array is object[]) => array.Cast<object?>().Select(v => v ?? DBNull.Value).ToArray(),
            _ => value,
        };

        // IReflect: the members with "_" (and the others of this class) by their DispId, the properties and methods of the WMI object by name

        public Type UnderlyingSystemType => typeof(ScriptonSWbemObject);

        public FieldInfo? GetField(string name, BindingFlags bindingAttr) => null;

        public FieldInfo[] GetFields(BindingFlags bindingAttr) => Array.Empty<FieldInfo>();

        public MemberInfo[] GetMember(string name, BindingFlags bindingAttr) => Members.GetMember(name, bindingAttr);

        public MemberInfo[] GetMembers(BindingFlags bindingAttr) => Members.GetMembers(bindingAttr);

        public MethodInfo? GetMethod(string name, BindingFlags bindingAttr) => Members.GetMethod(name, bindingAttr);

        public MethodInfo? GetMethod(string name, BindingFlags bindingAttr, Binder? binder, Type[] types, ParameterModifier[]? modifiers) => Members.GetMethod(name, bindingAttr, binder!, types, modifiers!);

        public MethodInfo[] GetMethods(BindingFlags bindingAttr) => Members.GetMethods(bindingAttr);

        public PropertyInfo[] GetProperties(BindingFlags bindingAttr) => Members.GetProperties(bindingAttr);

        public PropertyInfo? GetProperty(string name, BindingFlags bindingAttr) => Members.GetProperty(name, bindingAttr);

        public PropertyInfo? GetProperty(string name, BindingFlags bindingAttr, Binder? binder, Type? returnType, Type[] types, ParameterModifier[]? modifiers) =>
            Members.GetProperty(name, bindingAttr, binder!, returnType!, types, modifiers!);

        public object? InvokeMember(string name, BindingFlags invokeAttr, Binder? binder, object? target, object?[]? args, ParameterModifier[]? modifiers, CultureInfo? culture, string[]? namedParameters)
        {
            object?[] arguments = args ?? Array.Empty<object?>();
            if (Members.GetMember(name, invokeAttr | BindingFlags.IgnoreCase).Length != 0)
                return Members.InvokeMember(name, invokeAttr, binder!, this, arguments!, modifiers!, culture!, namedParameters!);
            HostWmiProperty? property = Property(name);
            if (property != null)
            {
                if ((invokeAttr & (BindingFlags.SetProperty | BindingFlags.PutDispProperty)) != 0)
                {
                    property.Value = ScriptonSWbemServices.Unwrap(arguments[arguments.Length - 1]) is object value && !(value is DBNull) ? value : null;
                    return null;
                }
                return ToScript(property.Value);
            }
            HostWmiMethod? method = Data.Methods.FirstOrDefault(m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase));
            if (method != null)
            {
                object? result = CallMethod(method, arguments);
                if (args != null)
                    Array.Copy(arguments, args, args.Length);
                return ToScript(result);
            }
            throw new MissingMemberException("SWbemObjectEx", name); // 438, as WMI for a property that the object does not have
        }
    }

    /// <summary>
    /// The path of a WMI object (SWbemObjectPath; also WbemScripting.SWbemObjectPath): Path, RelPath, Class, Server, Namespace, IsClass,
    /// IsSingleton, Keys, DisplayName, ParentNamespace, Security_
    /// </summary>
    [SourceClassName("SWbemObjectPath")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemObjectPath : ScriptonIReflectOnClrType
    {
        public const string ProgId = "WbemScripting.SWbemObjectPath";

        private string _server = "";
        private string _namespace = "";
        private string _relPath = "";
        private bool _isClass;

        public ScriptonSWbemObjectPath() : base(typeof(ScriptonSWbemObjectPath))
        {
        }

        internal ScriptonSWbemObjectPath(HostWmiObject data) : this()
        {
            _server = data.Server;
            _namespace = data.Namespace;
            _relPath = data.RelPath;
            _isClass = data.IsClass;
        }

        /// <summary>
        /// The full path "\\SERVER\ROOT\cimv2:Win32_Process.Handle=\"4\"" ("" for an instance that was not written)
        /// </summary>
        [DispId(0)]
        public string Path
        {
            get => ((_relPath.Length == 0) || (_server.Length == 0)) ? _relPath : @"\\" + _server + @"\" + _namespace + ":" + _relPath;
            set
            {
                string text = value ?? "";
                _server = "";
                _namespace = "";
                if (text.StartsWith(@"\\", StringComparison.Ordinal))
                {
                    int colon = text.IndexOf(':');
                    string location = (colon < 0) ? text.Substring(2) : text.Substring(2, colon - 2);
                    int separator = location.IndexOf('\\');
                    _server = (separator < 0) ? location : location.Substring(0, separator);
                    _namespace = (separator < 0) ? "" : location.Substring(separator + 1);
                    text = (colon < 0) ? "" : text.Substring(colon + 1);
                }
                _relPath = text;
                _isClass = !text.Contains("=");
            }
        }

        [DispId(1)]
        public string RelPath
        {
            get => _relPath;
            set => _relPath = value ?? "";
        }

        [DispId(2)]
        public string Server
        {
            get => _server;
            set => _server = value ?? "";
        }

        [DispId(3)]
        public string Namespace
        {
            get => _namespace;
            set => _namespace = value ?? "";
        }

        [DispId(4)]
        public string ParentNamespace
        {
            get
            {
                int separator = _namespace.LastIndexOf('\\');
                return (separator < 0) ? "" : _namespace.Substring(0, separator);
            }
        }

        [DispId(5)]
        public string DisplayName
        {
            get => "WINMGMTS:{authenticationLevel=pktPrivacy,impersonationLevel=impersonate}!" + Path;
            set => Path = (value ?? "").Contains("!") ? value!.Substring(value.IndexOf('!') + 1) : value ?? "";
        }

        [DispId(6)]
        public string Class
        {
            get => WmiPath.ClassOf(_relPath);
            set => _relPath = value ?? "";
        }

        [DispId(7)]
        public bool IsClass => _isClass;

        [DispId(8)]
        public void SetAsClass() => _isClass = true;

        [DispId(9)]
        public bool IsSingleton => _relPath.EndsWith("=@", StringComparison.Ordinal);

        [DispId(10)]
        public void SetAsSingleton() => _relPath = Class + "=@";

        /// <summary>
        /// The keys of the path (SWbemNamedValueSet: Count, Item(name), For Each)
        /// </summary>
        [DispId(11)]
        public ScriptonSWbemNamedValueSet Keys => new ScriptonSWbemNamedValueSet(WmiPath.Keys(_relPath).Select(k => (k.Name, (object?)k.Value)));

        [DispId(12)]
        public ScriptonSWbemSecurity Security_ { get; } = new ScriptonSWbemSecurity();

        [DispId(13)]
        public string Locale { get; set; } = "";

        [DispId(14)]
        public string Authority { get; set; } = "";
    }

    /// <summary>
    /// The properties of a WMI object (SWbemPropertySet): Count, Item(name) (the default member), For Each, Add, Remove
    /// </summary>
    [SourceClassName("SWbemPropertySet")]
    [System.Reflection.DefaultMember("Item")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemPropertySet : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly HostWmiObject _data;

        public ScriptonSWbemPropertySet(HostWmiObject data, ScriptonSWbemObject owner) : base(typeof(ScriptonSWbemPropertySet))
        {
            _data = data;
            _ = owner;
        }

        [DispId(1)]
        public int Count => _data.Properties.Count;

        [DispId(0)]
        [IsDefault]
        public ScriptonSWbemProperty Item(string strName) =>
            new ScriptonSWbemProperty(_data.Properties.FirstOrDefault(p => string.Equals(p.Name, strName, StringComparison.OrdinalIgnoreCase))
                ?? throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemPropertySet", "Not found "));

        /// <summary>
        /// Add(strName, iCIMType, [bIsArray]) - a new property of the object
        /// </summary>
        [DispId(2)]
        public ScriptonSWbemProperty Add(string strName, int iCIMType, [Optional, DefaultParameterValue(false)] bool bIsArray, [Optional] object? iFlags)
        {
            var property = new HostWmiProperty(strName ?? "", null, iCIMType) { IsArray = bIsArray, Origin = _data.ClassName };
            _data.Properties.Add(property);
            return new ScriptonSWbemProperty(property);
        }

        [DispId(3)]
        public void Remove(string strName, [Optional] object? iFlags)
        {
            HostWmiProperty? property = _data.Properties.FirstOrDefault(p => string.Equals(p.Name, strName, StringComparison.OrdinalIgnoreCase));
            if (property == null)
                throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemPropertySet", "Not found ");
            _data.Properties.Remove(property);
        }

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _data.Properties.Select(p => new ScriptonSWbemProperty(p)).ToList().GetEnumerator();
    }

    /// <summary>
    /// A property of a WMI object (SWbemProperty): Name, Value (the default member), CIMType, IsArray, IsLocal, Origin, Qualifiers_
    /// </summary>
    [SourceClassName("SWbemProperty")]
    [System.Reflection.DefaultMember("Value")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemProperty : ScriptonIReflectOnClrType
    {
        private readonly HostWmiProperty _property;

        public ScriptonSWbemProperty(HostWmiProperty property) : base(typeof(ScriptonSWbemProperty))
        {
            _property = property;
        }

        [DispId(0)]
        [IsDefault]
        public object? Value
        {
            get => ScriptonSWbemObject.ToScript(_property.Value);
            set => _property.Value = (ScriptonSWbemServices.Unwrap(value) is object v) && !(v is DBNull) ? v : null;
        }

        [DispId(1)]
        public string Name => _property.Name;

        [DispId(2)]
        public bool IsLocal => _property.IsLocal;

        [DispId(3)]
        public string Origin => _property.Origin;

        [DispId(4)]
        public int CIMType => _property.CimType;

        [DispId(5)]
        public ScriptonSWbemQualifierSet Qualifiers_ => new ScriptonSWbemQualifierSet(_property.Qualifiers);

        [DispId(6)]
        public bool IsArray => _property.IsArray;
    }

    /// <summary>
    /// The methods of a WMI object (SWbemMethodSet): Count, Item(name), For Each
    /// </summary>
    [SourceClassName("SWbemMethodSet")]
    [System.Reflection.DefaultMember("Item")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemMethodSet : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly WmiConnection _connection;
        private readonly HostWmiObject _data;

        public ScriptonSWbemMethodSet(WmiConnection connection, HostWmiObject data) : base(typeof(ScriptonSWbemMethodSet))
        {
            _connection = connection;
            _data = data;
        }

        [DispId(1)]
        public int Count => _data.Methods.Count;

        [DispId(0)]
        [IsDefault]
        public ScriptonSWbemMethod Item(string strName) =>
            new ScriptonSWbemMethod(_connection, _data.Methods.FirstOrDefault(m => string.Equals(m.Name, strName, StringComparison.OrdinalIgnoreCase))
                ?? throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemMethodSet", "Not found "));

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _data.Methods.Select(m => new ScriptonSWbemMethod(_connection, m)).ToList().GetEnumerator();
    }

    /// <summary>
    /// A method of a WMI class (SWbemMethod): Name, Origin, InParameters / OutParameters (the __PARAMETERS objects; Nothing if there are none),
    /// Qualifiers_
    /// </summary>
    [SourceClassName("SWbemMethod")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemMethod : ScriptonIReflectOnClrType
    {
        private readonly WmiConnection _connection;
        private readonly HostWmiMethod _method;

        public ScriptonSWbemMethod(WmiConnection connection, HostWmiMethod method) : base(typeof(ScriptonSWbemMethod))
        {
            _connection = connection;
            _method = method;
        }

        [DispId(1)]
        public string Name => _method.Name;

        [DispId(2)]
        public string Origin => _method.Origin;

        [DispId(3)]
        public object? InParameters
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => (_method.InParameters == null) ? null : _connection.Object(_method.InParameters);
        }

        [DispId(4)]
        public object? OutParameters
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => (_method.OutParameters == null) ? null : _connection.Object(_method.OutParameters);
        }

        [DispId(5)]
        public ScriptonSWbemQualifierSet Qualifiers_ => new ScriptonSWbemQualifierSet(_method.Qualifiers);
    }

    /// <summary>
    /// The qualifiers of a class, property or method (SWbemQualifierSet): Count, Item(name), For Each, Add, Remove
    /// </summary>
    [SourceClassName("SWbemQualifierSet")]
    [System.Reflection.DefaultMember("Item")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemQualifierSet : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly IList<HostWmiQualifier> _qualifiers;

        public ScriptonSWbemQualifierSet(IList<HostWmiQualifier> qualifiers) : base(typeof(ScriptonSWbemQualifierSet))
        {
            _qualifiers = qualifiers;
        }

        [DispId(1)]
        public int Count => _qualifiers.Count;

        [DispId(0)]
        [IsDefault]
        public ScriptonSWbemQualifier Item(string name) =>
            new ScriptonSWbemQualifier(_qualifiers.FirstOrDefault(q => string.Equals(q.Name, name, StringComparison.OrdinalIgnoreCase))
                ?? throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemQualifierSet", "Not found "));

        [DispId(2)]
        public ScriptonSWbemQualifier Add(string strName, object varVal, [Optional] object? bPropagatesToSubclass, [Optional] object? bPropagatesToInstance, [Optional] object? bOverridable, [Optional] object? iFlags)
        {
            var qualifier = new HostWmiQualifier(strName ?? "", ScriptonSWbemServices.Unwrap(varVal));
            _qualifiers.Add(qualifier);
            return new ScriptonSWbemQualifier(qualifier);
        }

        [DispId(3)]
        public void Remove(string strName, [Optional] object? iFlags)
        {
            HostWmiQualifier? qualifier = _qualifiers.FirstOrDefault(q => string.Equals(q.Name, strName, StringComparison.OrdinalIgnoreCase));
            if (qualifier != null)
                _qualifiers.Remove(qualifier);
        }

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _qualifiers.Select(q => new ScriptonSWbemQualifier(q)).ToList().GetEnumerator();
    }

    [SourceClassName("SWbemQualifier")]
    [System.Reflection.DefaultMember("Value")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemQualifier : ScriptonIReflectOnClrType
    {
        private readonly HostWmiQualifier _qualifier;

        public ScriptonSWbemQualifier(HostWmiQualifier qualifier) : base(typeof(ScriptonSWbemQualifier))
        {
            _qualifier = qualifier;
        }

        [DispId(0)]
        [IsDefault]
        public object Value => ScriptonSWbemObject.ToScript(_qualifier.Value);

        [DispId(1)]
        public string Name => _qualifier.Name;

        [DispId(2)]
        public bool IsLocal => _qualifier.IsLocal;

        [DispId(3)]
        public bool PropagatesToSubclass => _qualifier.PropagatesToSubclass;

        [DispId(4)]
        public bool PropagatesToInstance => _qualifier.PropagatesToInstance;

        [DispId(5)]
        public bool IsOverridable => _qualifier.IsOverridable;

        [DispId(6)]
        public bool IsAmended => _qualifier.IsAmended;
    }

    /// <summary>
    /// The security settings of a WMI object (SWbemSecurity): ImpersonationLevel (3 impersonate), AuthenticationLevel (6 packet privacy), Privileges
    /// </summary>
    [SourceClassName("SWbemSecurity")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemSecurity : ScriptonIReflectOnClrType
    {
        public ScriptonSWbemSecurity() : base(typeof(ScriptonSWbemSecurity))
        {
        }

        [DispId(1)]
        public int ImpersonationLevel { get; set; } = 3; // wbemImpersonationLevelImpersonate

        private int? _authenticationLevel = 6; // wbemAuthenticationLevelPktPrivacy

        /// <summary>
        /// The authentication level - of a locator not set until the script sets it: reading it then is 0x80041001, as WMI
        /// </summary>
        [DispId(2)]
        public int AuthenticationLevel
        {
            get => _authenticationLevel ?? throw CustomException.AsGiven(unchecked((int)0x80041001), "SWbemSecurity", "Generic failure ");
            set => _authenticationLevel = value;
        }

        /// <summary>
        /// The security of a locator: no authentication level until the script sets one (a connection then has 6)
        /// </summary>
        internal static ScriptonSWbemSecurity ForLocator() => new ScriptonSWbemSecurity { _authenticationLevel = null };

        [DispId(3)]
        public ScriptonSWbemPrivilegeSet Privileges { get; private set; } = new ScriptonSWbemPrivilegeSet();

        internal ScriptonSWbemSecurity Copy() => new ScriptonSWbemSecurity { ImpersonationLevel = ImpersonationLevel, _authenticationLevel = _authenticationLevel ?? 6, Privileges = Privileges.Copy() };
    }

    /// <summary>
    /// The privileges of a connection (SWbemPrivilegeSet): Count, Item(id), Add(id), AddAsString("SeShutdownPrivilege"), Remove, DeleteAll -
    /// kept (the WMI of the host decides what it needs)
    /// </summary>
    [SourceClassName("SWbemPrivilegeSet")]
    [System.Reflection.DefaultMember("Item")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemPrivilegeSet : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly List<(int Id, string Name, bool Enabled)> _privileges = new List<(int Id, string Name, bool Enabled)>();

        public ScriptonSWbemPrivilegeSet() : base(typeof(ScriptonSWbemPrivilegeSet))
        {
        }

        [DispId(1)]
        public int Count => _privileges.Count;

        [DispId(0)]
        [IsDefault]
        public object Item(int iPrivilege) => _privileges.FirstOrDefault(p => p.Id == iPrivilege).Name ?? throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemPrivilegeSet", "Not found ");

        [DispId(2)]
        public object Add(int iPrivilege, [Optional, DefaultParameterValue(true)] bool bIsEnabled)
        {
            _privileges.Add((iPrivilege, iPrivilege.ToString(CultureInfo.InvariantCulture), bIsEnabled));
            return iPrivilege;
        }

        [DispId(3)]
        public void Remove(int iPrivilege) => _privileges.RemoveAll(p => p.Id == iPrivilege);

        [DispId(4)]
        public void DeleteAll() => _privileges.Clear();

        [DispId(5)]
        public object AddAsString(string strPrivilege, [Optional, DefaultParameterValue(true)] bool bIsEnabled)
        {
            _privileges.Add((_privileges.Count + 1000, strPrivilege ?? "", bIsEnabled));
            return strPrivilege ?? "";
        }

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _privileges.Select(p => (object)p.Name).ToList().GetEnumerator();

        internal ScriptonSWbemPrivilegeSet Copy()
        {
            var copy = new ScriptonSWbemPrivilegeSet();
            copy._privileges.AddRange(_privileges);
            return copy;
        }
    }

    /// <summary>
    /// Named values (SWbemNamedValueSet; also WbemScripting.SWbemNamedValueSet, and the keys of a path): Count, Item(name), Add, Remove,
    /// DeleteAll, Clone, For Each
    /// </summary>
    [SourceClassName("SWbemNamedValueSet")]
    [System.Reflection.DefaultMember("Item")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemNamedValueSet : ScriptonIReflectOnClrType, IEnumerable
    {
        public const string ProgId = "WbemScripting.SWbemNamedValueSet";

        private readonly List<ScriptonSWbemNamedValue> _values = new List<ScriptonSWbemNamedValue>();

        public ScriptonSWbemNamedValueSet() : base(typeof(ScriptonSWbemNamedValueSet))
        {
        }

        internal ScriptonSWbemNamedValueSet(IEnumerable<(string Name, object? Value)> values) : this()
        {
            _values.AddRange(values.Select(v => new ScriptonSWbemNamedValue(v.Name, v.Value)));
        }

        [DispId(1)]
        public int Count => _values.Count;

        /// <summary>
        /// Item(name or index from 0) - 0x80041002 if there is none
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public ScriptonSWbemNamedValue Item(object strName)
        {
            object? key = ScriptonSWbemServices.Unwrap(strName);
            if ((key is int) || (key is short) || (key is double))
            {
                int index = Convert.ToInt32(key, CultureInfo.InvariantCulture);
                if ((index >= 0) && (index < _values.Count))
                    return _values[index];
            }
            string name = Convert.ToString(key, CultureInfo.InvariantCulture) ?? "";
            return _values.FirstOrDefault(v => string.Equals(v.Name, name, StringComparison.OrdinalIgnoreCase))
                ?? throw CustomException.AsGiven(unchecked((int)0x80041002), "SWbemNamedValueSet", "Not found ");
        }

        [DispId(2)]
        public ScriptonSWbemNamedValue Add(string strName, object varValue, [Optional] object? iFlags)
        {
            _values.RemoveAll(v => string.Equals(v.Name, strName, StringComparison.OrdinalIgnoreCase));
            var value = new ScriptonSWbemNamedValue(strName ?? "", ScriptonSWbemServices.Unwrap(varValue));
            _values.Add(value);
            return value;
        }

        [DispId(3)]
        public void Remove(string strName, [Optional] object? iFlags) => _values.RemoveAll(v => string.Equals(v.Name, strName, StringComparison.OrdinalIgnoreCase));

        [DispId(4)]
        public ScriptonSWbemNamedValueSet Clone() => new ScriptonSWbemNamedValueSet(_values.Select(v => (v.Name, v.Value)));

        [DispId(5)]
        public void DeleteAll() => _values.Clear();

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _values.ToList().GetEnumerator();
    }

    [SourceClassName("SWbemNamedValue")]
    [System.Reflection.DefaultMember("Value")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemNamedValue : ScriptonIReflectOnClrType
    {
        public ScriptonSWbemNamedValue(string name, object? value) : base(typeof(ScriptonSWbemNamedValue))
        {
            Name = name;
            Value = value;
        }

        [DispId(0)]
        [IsDefault]
        public object? Value { get; set; }

        [DispId(2)]
        public string Name { get; }
    }

    /// <summary>
    /// WbemScripting.SWbemSink: the asynchronous calls deliver their objects to it - WScript.CreateObject("WbemScripting.SWbemSink", "SINK_")
    /// calls the procedures SINK_OnObjectReady(objWbemObject, objWbemAsyncContext) and SINK_OnCompleted(iHResult, objWbemErrorObject,
    /// objWbemAsyncContext); Cancel
    /// </summary>
    [SourceClassName("SWbemSink")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemSink : ScriptonIReflectOnClrType, IScriptEventSource
    {
        public const string ProgId = "WbemScripting.SWbemSink";

        private Action<string, object?[]>? _events;
        private bool _cancelled;

        public ScriptonSWbemSink() : base(typeof(ScriptonSWbemSink))
        {
        }

        void IScriptEventSource.ConnectEvents(Action<string, object?[]> raise) => _events = raise;

        bool IScriptEventSource.ProvidesClassInfo => true;

        /// <summary>
        /// Cancel - the sink gets no more objects
        /// </summary>
        [DispId(1)]
        public void Cancel() => _cancelled = true;

        internal void Raise(string name, params object?[] arguments)
        {
            if (!_cancelled)
                _events?.Invoke(name, arguments);
        }
    }

    /// <summary>
    /// The events of ExecNotificationQuery (SWbemEventSource): NextEvent([iTimeoutMs]) - the WMI of the host delivers no events: after the timeout
    /// the error of WMI 0x80043001 (wbemErrTimedout)
    /// </summary>
    [SourceClassName("SWbemEventSource")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonSWbemEventSource : ScriptonIReflectOnClrType
    {
        private readonly HostWmiScope _scope;

        public ScriptonSWbemEventSource(string query, HostWmiScope scope) : base(typeof(ScriptonSWbemEventSource))
        {
            Query = query;
            _scope = scope;
        }

        internal string Query { get; }

        [DispId(1)]
        public ScriptonSWbemObject NextEvent([Optional, DefaultParameterValue(-1)] int iTimeoutMs)
        {
            if ((iTimeoutMs > 0) && (_scope.Server.Length != 0))
                System.Threading.Thread.Sleep(Math.Min(iTimeoutMs, 60000)); // no event arrives in the time
            throw CustomException.AsGiven(unchecked((int)0x80043001), "SWbemEventSource", "Timed out ");
        }

        [DispId(2)]
        public ScriptonSWbemSecurity Security_ { get; } = new ScriptonSWbemSecurity();
    }
}
