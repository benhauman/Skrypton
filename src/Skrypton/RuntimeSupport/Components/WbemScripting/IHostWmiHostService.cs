using System;
using System.Collections.Generic;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The WMI of the host for the built-in WbemScripting objects (SWbemLocator, GetObject("winmgmts:..")): the classes, instances, queries and
    /// methods of a namespace. Skrypton.Windows: WindowsHostWmiHostService, on the WMI of Windows (the system's WbemScripting, late bound).
    /// Without one the built-in emulation answers (Win32_Process from the host's IHostProcessControlHostService, Win32_TimeZone of the process).
    /// The errors are HostWmiException with the HRESULT of WMI (0x80041002 not found, 0x80041010 invalid class, ..).
    /// </summary>
    public interface IHostWmiHostService
    {
        /// <summary>
        /// Checks that the server and the namespace can be used (ConnectServer, the moniker)
        /// </summary>
        void Connect(HostWmiScope scope);

        /// <summary>
        /// A class ("Win32_Process") or an instance ("Win32_Process.Handle=\"4\"")
        /// </summary>
        HostWmiObject GetObject(HostWmiScope scope, string path);

        /// <summary>
        /// The objects of a WQL query (only the selected properties of an instance, as WMI)
        /// </summary>
        IReadOnlyList<HostWmiObject> ExecQuery(HostWmiScope scope, string query);

        IReadOnlyList<HostWmiObject> InstancesOf(HostWmiScope scope, string className);

        /// <summary>
        /// The subclasses of a class ("" for all the classes of the namespace)
        /// </summary>
        IReadOnlyList<HostWmiObject> SubclassesOf(HostWmiScope scope, string superclass);

        IReadOnlyList<HostWmiObject> AssociatorsOf(HostWmiScope scope, string path);

        IReadOnlyList<HostWmiObject> ReferencesTo(HostWmiScope scope, string path);

        /// <summary>
        /// Calls a method of a class or an instance with the in-parameters (by name); returns the out-parameters (ReturnValue and the others)
        /// </summary>
        HostWmiObject ExecMethod(HostWmiScope scope, string path, string method, IReadOnlyList<HostWmiProperty> inParameters);

        /// <summary>
        /// Writes an instance (a new one, or the changed properties of an existing one); returns its path
        /// </summary>
        string Put(HostWmiScope scope, HostWmiObject instance);

        void Delete(HostWmiScope scope, string path);
    }

    /// <summary>
    /// The server and the namespace of a connection (and its credentials)
    /// </summary>
    public sealed class HostWmiScope
    {
        public HostWmiScope(string server, string namespacePath)
        {
            Server = server ?? "";
            Namespace = namespacePath ?? "";
        }

        /// <summary>
        /// "." for the local computer
        /// </summary>
        public string Server { get; }

        /// <summary>
        /// "root\cimv2" by default
        /// </summary>
        public string Namespace { get; }

        public string? User { get; set; }

        public string? Password { get; set; }

        public string? Locale { get; set; }

        public string? Authority { get; set; }
    }

    /// <summary>
    /// A class or an instance of WMI as data: its path, its properties, methods and qualifiers
    /// </summary>
    public sealed class HostWmiObject
    {
        public HostWmiObject(string className, bool isClass)
        {
            ClassName = className ?? throw new ArgumentNullException(nameof(className));
            IsClass = isClass;
        }

        public string ClassName { get; }

        public bool IsClass { get; }

        /// <summary>
        /// The relative path ("Win32_Process.Handle=\"4\"", the class name of a class); "" for an instance that was not written
        /// </summary>
        public string RelPath { get; set; } = "";

        public string Server { get; set; } = "";

        public string Namespace { get; set; } = "";

        private IReadOnlyList<string> _derivation = Array.Empty<string>();
        private readonly List<HostWmiProperty> _properties = new List<HostWmiProperty>();
        private readonly List<HostWmiMethod> _methods = new List<HostWmiMethod>();
        private readonly List<HostWmiQualifier> _qualifiers = new List<HostWmiQualifier>();
        private string _objectText = "";
        private Action<HostWmiObject>? _load;

        /// <summary>
        /// The rest of the object (derivation, properties, methods, qualifiers, MOF text) is read when it is used first - a host that reads
        /// many objects (InstancesOf of all processes only to count them) reads only their paths (as WMI does)
        /// </summary>
        public void LoadLater(Action<HostWmiObject> load) => _load = load;

        private void EnsureLoaded()
        {
            Action<HostWmiObject>? load = _load;
            if (load == null)
                return;
            _load = null;
            load(this);
        }

        /// <summary>
        /// The classes the class derives from, the nearest first
        /// </summary>
        public IReadOnlyList<string> Derivation
        {
            get
            {
                EnsureLoaded();
                return _derivation;
            }
            set => _derivation = value ?? Array.Empty<string>();
        }

        public IList<HostWmiProperty> Properties
        {
            get
            {
                EnsureLoaded();
                return _properties;
            }
        }

        public IList<HostWmiMethod> Methods
        {
            get
            {
                EnsureLoaded();
                return _methods;
            }
        }

        public IList<HostWmiQualifier> Qualifiers
        {
            get
            {
                EnsureLoaded();
                return _qualifiers;
            }
        }

        /// <summary>
        /// The MOF text of the object (GetObjectText_)
        /// </summary>
        public string ObjectText
        {
            get
            {
                EnsureLoaded();
                return _objectText;
            }
            set => _objectText = value ?? "";
        }

        public string Path => (Server.Length == 0) ? RelPath : @"\\" + Server + @"\" + Namespace + ":" + RelPath;
    }

    /// <summary>
    /// A property (or a parameter) of a WMI object: its CIM type (8 string, 19 uint32, 11 boolean, 101 datetime, ..), whether it is an array, the
    /// class that defines it
    /// </summary>
    public sealed class HostWmiProperty
    {
        public HostWmiProperty(string name, object? value, int cimType)
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Value = value;
            CimType = cimType;
        }

        public string Name { get; }

        /// <summary>
        /// The value (null for Null; an array for an array property)
        /// </summary>
        public object? Value { get; set; }

        public int CimType { get; }

        public bool IsArray { get; set; }

        public bool IsLocal { get; set; } = true;

        public string Origin { get; set; } = "";

        /// <summary>
        /// A key of the class (in the path of an instance)
        /// </summary>
        public bool IsKey { get; set; }

        public IList<HostWmiQualifier> Qualifiers { get; } = new List<HostWmiQualifier>();
    }

    public sealed class HostWmiMethod
    {
        public HostWmiMethod(string name, string origin)
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Origin = origin ?? "";
        }

        public string Name { get; }

        public string Origin { get; }

        /// <summary>
        /// The in-parameters (a __PARAMETERS object), null if the method has none
        /// </summary>
        public HostWmiObject? InParameters { get; set; }

        public HostWmiObject? OutParameters { get; set; }

        public IList<HostWmiQualifier> Qualifiers { get; } = new List<HostWmiQualifier>();
    }

    public sealed class HostWmiQualifier
    {
        public HostWmiQualifier(string name, object? value)
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Value = value;
        }

        public string Name { get; }

        public object? Value { get; }

        public bool IsLocal { get; set; } = true;

        public bool IsAmended { get; set; }

        public bool PropagatesToInstance { get; set; }

        public bool PropagatesToSubclass { get; set; } = true;

        public bool IsOverridable { get; set; } = true;
    }

    /// <summary>
    /// An error of WMI: its HRESULT (WBEM_E_*) and its description ("Not found ", as WMI ends them with a space)
    /// </summary>
    [Serializable]
    public sealed class HostWmiException : Exception
    {
        /// <summary>
        /// A copy (eg. from a script domain - issue #459): the HRESULT is kept by Exception
        /// </summary>
        private HostWmiException(System.Runtime.Serialization.SerializationInfo info, System.Runtime.Serialization.StreamingContext context) : base(info, context)
        {
        }

        public HostWmiException(int number, string description) : base(description)
        {
            HResult = number;
        }

        public HostWmiException() : this(unchecked((int)0x80041001), "Generic failure ")
        {
        }

        public HostWmiException(string message) : this(unchecked((int)0x80041001), message)
        {
        }

        public HostWmiException(string message, Exception innerException) : base(message, innerException)
        {
            HResult = unchecked((int)0x80041001);
        }
    }
}
