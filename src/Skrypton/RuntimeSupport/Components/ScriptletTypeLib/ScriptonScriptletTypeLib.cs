using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in Scriptlet.TypeLib: the properties of the type library (as Windows, verified with cscript: Doc "Scriptlet Type Library", Name
    /// "ScriptletTypeLib", Path "scriptlet.tlb", version 1.0, a GUID of its own); Write generates the type library from the script components
    /// of AddURL through the host's IHostScriptletTypeLibHostService (raises an error if the host has not registered one)
    /// </summary>
    [SourceClassName("IGenScriptletTLib")] // TypeName(CreateObject("Scriptlet.TypeLib")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonScriptletTypeLib : ScriptonIReflectOnClrType
    {
        private static readonly Regex GuidFormat = new Regex(@"^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$", RegexOptions.CultureInvariant);

        private readonly IRuntimeHost _runtimeHost;
        private readonly List<string> _urls = new List<string>();
        private string _guid = "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}";
        private int _majorVersion = 1;
        private int _minorVersion;

        public ScriptonScriptletTypeLib(IRuntimeHost runtimeHost) : base(typeof(ScriptonScriptletTypeLib))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        /// <summary>
        /// Adds a script component (.wsc) to the type library (read when Write runs)
        /// </summary>
        [DispId(1)]
        public void AddURL([In, MarshalAs(UnmanagedType.BStr)] string url) => _urls.Add(url ?? "");

        [DispId(2)]
        public string Path { get; set; } = "scriptlet.tlb";

        /// <summary>
        /// Generates the type library at Path from the script components of AddURL (the host's IHostScriptletTypeLibHostService); its error is
        /// the HRESULT of Windows, eg. 0x800C0005 for a script component that cannot be read
        /// </summary>
        [DispId(3)]
        public void Write()
        {
            IHostScriptletTypeLibHostService host = _runtimeHost.TryGetRuntimeHostService<IHostScriptletTypeLibHostService>() ?? throw new InvalidOperationException(
                $"Scriptlet.TypeLib.Write: generating a type library requires the host to register an {nameof(IHostScriptletTypeLibHostService)}"
            );
            int result = host.Write(new HostScriptletTypeLib(Path, Name, Doc, _guid, _majorVersion, _minorVersion, _urls.ToArray()));
            if (result != 0)
                throw CustomException.AsGiven(result, "", "");
        }

        [DispId(4)]
        public string Doc { get; set; } = "Scriptlet Type Library";

        [DispId(5)]
        public string Name { get; set; } = "ScriptletTypeLib";

        /// <summary>
        /// The major version (0 - 65535; an Integer is taken as its bits, -1 is 65535; another number is error 6, a value that is not a number error 13)
        /// </summary>
        [DispId(6)]
        public object MajorVersion
        {
            get => _majorVersion;
            set => _majorVersion = ToVersion(value);
        }

        [DispId(7)]
        public object MinorVersion
        {
            get => _minorVersion;
            set => _minorVersion = ToVersion(value);
        }

        /// <summary>
        /// Forgets the script components of AddURL (the properties stay, as Windows)
        /// </summary>
        [DispId(8)]
        public void Reset() => _urls.Clear();

        /// <summary>
        /// The GUID of the type library in registry format, eg. "{3F2504E0-4F89-11D3-9A0C-0305E82C3301}" - a new one for each object, the same for
        /// each read. As with Windows, the value is 40 characters long: the 38 characters of the GUID followed by two NUL characters (scripts use
        /// Left(.., 38) or Mid(.., 2, 36)). Setting it takes a GUID with braces (upper-cased); another value is error 0x80004005.
        /// </summary>
        [DispId(9)] // not the default member: VarType(CreateObject("Scriptlet.TypeLib")) is 9 (verified with cscript)
        public string GUID
        {
            get => _guid + "\0\0";
            set
            {
                string guid = value ?? "";
                if (!GuidFormat.IsMatch(guid))
                    throw CustomException.AsGiven(unchecked((int)0x80004005), "", "");
                _guid = guid.ToUpperInvariant();
            }
        }

        // an unsigned 16-bit number: an Integer is taken as its bits (-1 is 65535, as Windows), other numbers must be 0 - 65535
        private static int ToVersion(object value)
        {
            if (value is short bits)
                return unchecked((ushort)bits);
            object number = (value is string text)
                ? (double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out double parsed) ? parsed : throw new InvalidCastException("Scriptlet.TypeLib: the version is not a number"))
                : value;
            double version = Math.Round(Convert.ToDouble(number, CultureInfo.InvariantCulture), MidpointRounding.ToEven);
            return ((version < 0) || (version > ushort.MaxValue)) ? throw new OverflowException("Scriptlet.TypeLib: the version is 0 - 65535") : (int)version;
        }
    }
}
