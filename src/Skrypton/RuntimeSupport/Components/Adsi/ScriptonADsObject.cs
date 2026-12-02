using System;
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
    /// An object of the directory, GetObject("LDAP://RootDSE") / GetObject("LDAP://CN=..") (ADSI, IADs): Name, Class, ADsPath, Parent, GUID,
    /// Schema, Get / GetEx / Put / PutEx / GetInfo / GetInfoEx / SetInfo and the attributes by name (rd.defaultNamingContext), through the host's
    /// IHostDirectoryHostService. As ADSI: the values are read into a cache (Get of an attribute that the object does not have: 0x8000500D "The
    /// directory property cannot be found in the cache."), Put changes the cache, SetInfo writes it (verified with cscript).
    /// </summary>
    [SourceClassName("Object")] // TypeName of an object of ADSI
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonADsObject : IReflect
    {
        private const string Source = "Active Directory";

        // ADS_PROPERTY_OPERATION_ENUM
        private const int PropertyClear = 1;
        private const int PropertyUpdate = 2;
        private const int PropertyAppend = 3;
        private const int PropertyDelete = 4;

        private static readonly ScriptonIReflectOnClrType Members = ScriptonIReflectOnClrType.ForType(typeof(ScriptonADsObject));

        private readonly IHostDirectoryHostService _directory;
        private readonly HostDirectoryObject _object;
        private readonly Dictionary<string, List<object?>?> _cache = new Dictionary<string, List<object?>?>(StringComparer.OrdinalIgnoreCase);
        private readonly List<HostDirectoryChange> _changes = new List<HostDirectoryChange>();

        private ScriptonADsObject(IHostDirectoryHostService directory, HostDirectoryObject directoryObject)
        {
            _directory = directory;
            _object = directoryObject;
        }

        /// <summary>
        /// GetObject of an ADsPath ("LDAP://..."): the object of the host's directory; without IHostDirectoryHostService the server is not
        /// operational (0x8007203A, as ADSI on a machine without a directory)
        /// </summary>
        internal static ScriptonADsObject Bind(IRuntimeHost runtimeHost, string adsPath)
        {
            IHostDirectoryHostService? directory = runtimeHost.TryGetRuntimeHostService<IHostDirectoryHostService>();
            if (directory == null)
                throw CustomException.AsGiven(unchecked((int)0x8007203A), "", "");
            return new ScriptonADsObject(directory, Call(() => directory.Bind(adsPath)));
        }

        [DispId(2)] public string Name => _object.Name;

        [DispId(3)] public string Class => _object.Class;

        [DispId(4)] public string GUID => _object.ObjectGuid;

        [DispId(5)] public string ADsPath => _object.AdsPath;

        [DispId(6)] public string Parent => _object.Parent;

        /// <summary>
        /// The ADsPath of the schema class; an object without one (RootDSE) is 0x80005006 "The specified directory property is not supported"
        /// </summary>
        [DispId(7)]
        public string Schema => _object.Schema ?? throw CustomException.AsGiven(unchecked((int)0x80005006), Source, "The specified directory property is not supported\r\n");

        /// <summary>
        /// GetInfo - the attributes are read from the directory again (Put that was not written with SetInfo is lost)
        /// </summary>
        [DispId(8)]
        public void GetInfo()
        {
            Call(() => _directory.Refresh(_object));
            _cache.Clear();
            _changes.Clear();
        }

        /// <summary>
        /// SetInfo - the attributes changed with Put / PutEx are written to the directory
        /// </summary>
        [DispId(9)]
        public void SetInfo()
        {
            HostDirectoryChange[] changes = _changes.ToArray();
            Call(() => _directory.SetInfo(_object, changes));
            _changes.Clear();
        }

        /// <summary>
        /// Get(bstrName) - the value of the attribute; an attribute with several values is a Variant()
        /// </summary>
        [DispId(10)]
        public object? Get([In, MarshalAs(UnmanagedType.BStr)] string bstrName)
        {
            List<object?> values = Values(bstrName);
            return (values.Count == 1) ? ToScript(values[0]) : values.Select(ToScript).ToArray();
        }

        /// <summary>
        /// Put(bstrName, vProp) - the value (a Variant() for several) in the cache, written by SetInfo
        /// </summary>
        [DispId(11)]
        public void Put([In, MarshalAs(UnmanagedType.BStr)] string bstrName, [In, MarshalAs(UnmanagedType.Struct)] object? vProp)
        {
            List<object?> values = ToList(vProp);
            _cache[bstrName ?? ""] = values;
            _changes.Add(new HostDirectoryChange(PropertyUpdate, bstrName ?? "", values));
        }

        /// <summary>
        /// GetEx(bstrName) - the values of the attribute, always a Variant()
        /// </summary>
        [DispId(12)]
        public object?[] GetEx([In, MarshalAs(UnmanagedType.BStr)] string bstrName) => Values(bstrName).Select(ToScript).ToArray();

        /// <summary>
        /// PutEx(lnControlCode, bstrName, vProp) - ADS_PROPERTY_CLEAR (1), UPDATE (2), APPEND (3), DELETE (4) in the cache, written by SetInfo
        /// </summary>
        [DispId(13)]
        public void PutEx(int lnControlCode, [In, MarshalAs(UnmanagedType.BStr)] string bstrName, [In, MarshalAs(UnmanagedType.Struct)] object? vProp)
        {
            string name = bstrName ?? "";
            List<object?> values = (lnControlCode == PropertyClear) ? new List<object?>() : ToList(vProp);
            List<object?>? cached = _cache.TryGetValue(name, out List<object?>? known) ? known : null;
            switch (lnControlCode)
            {
                case PropertyClear:
                    _cache[name] = null;
                    break;
                case PropertyUpdate:
                    _cache[name] = values;
                    break;
                case PropertyAppend:
                    _cache[name] = (cached ?? new List<object?>()).Concat(values).ToList();
                    break;
                case PropertyDelete:
                    if (cached != null)
                        _cache[name] = cached.Where(v => !values.Any(d => Equals(d, v))).ToList();
                    break;
                default:
                    throw CustomException.AsGiven(unchecked((int)0x80070057), Source, "The parameter is incorrect.\r\n");
            }
            _changes.Add(new HostDirectoryChange(lnControlCode, name, values));
        }

        /// <summary>
        /// OpenDSObject(lpszDNName, lpszUserName, lpszPassword, lnReserved) of the namespace object GetObject("LDAP:") (IADsOpenDSObject): the
        /// object bound with the credentials - the errors of the directory with their HRESULT (0x8007052E the user name or password is
        /// incorrect, 0x80070005 access denied), as ADSI; a script validates a user with it
        /// </summary>
        [DispId(1)]
        public object OpenDSObject(
            [In, MarshalAs(UnmanagedType.BStr)] string lpszDNName,
            [In, MarshalAs(UnmanagedType.BStr)] string? lpszUserName,
            [In, MarshalAs(UnmanagedType.BStr)] string? lpszPassword,
            int lnReserved)
        {
            HostDirectoryObject opened = Call(() => _directory.OpenDSObject(_object, lpszDNName ?? "", lpszUserName, lpszPassword, lnReserved));
            return new ScriptonADsObject(_directory, opened);
        }

        /// <summary>
        /// GetInfoEx(vProperties, lnReserved) - the attributes are read again (all of them, not only those named)
        /// </summary>
        [DispId(14)]
        public void GetInfoEx([In, MarshalAs(UnmanagedType.Struct)] object? vProperties, int lnReserved) => GetInfo();

        private List<object?> Values(string? name) => Values(name, throwIfMissing: true)!;

        private List<object?>? Values(string? name, bool throwIfMissing)
        {
            string key = name ?? "";
            if (!_cache.TryGetValue(key, out List<object?>? values))
            {
                values = Call(() => _directory.GetValues(_object, key))?.ToList();
                _cache[key] = values;
            }
            if ((values == null) && throwIfMissing)
                throw CustomException.AsGiven(unchecked((int)0x8000500D), Source, "The directory property cannot be found in the cache.\r\n");
            return values;
        }

        private static List<object?> ToList(object? value)
        {
            object? unwrapped = (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;
            return (unwrapped is object?[] array) ? array.Select(v => (v is ScriptDispatchWrapper w) ? w.WrappedObject : v).ToList() : new List<object?> { unwrapped };
        }

        private static object ToScript(object? value) => value ?? DBNull.Value;

        // the errors of the directory with their HRESULT, description and source
        private static T Call<T>(Func<T> call)
        {
            try
            {
                return call();
            }
            catch (HostDirectoryException e)
            {
                throw CustomException.AsGiven(e.HResult, e.ErrorSource, e.Description);
            }
        }

        private static void Call(Action call) => Call(() =>
        {
            call();
            return true;
        });

        // IReflect: the members of IADs, the attributes of the object by name (Get / Put)

        public Type UnderlyingSystemType => typeof(ScriptonADsObject);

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
            if ((invokeAttr & (BindingFlags.SetProperty | BindingFlags.PutDispProperty)) != 0)
            {
                Put(name, arguments.LastOrDefault());
                return null;
            }
            // an attribute that the object does not have: 438 by name (Get: 0x8000500D), as ADSI
            if (Values(name, throwIfMissing: false) == null)
                throw new MissingMemberException("Object", name);
            return Get(name);
        }
    }
}
