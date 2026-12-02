using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The errors of ADO as a script sees them (Err.Number 3704 .. for 0x800A0E78 .., the source "ADODB.Recordset" ..), verified with cscript
    /// </summary>
    internal static class AdoErrors
    {
        // the texts of OLE DB for an error that its provider reports without a description (.NET: "'X' failed with no error message available,
        // result code: DB_E_ERRORSINCOMMAND(0x80040E14).") - ADO reports them with the source "Provider"
        private static readonly System.Collections.Generic.Dictionary<string, string> OleDbTexts = new System.Collections.Generic.Dictionary<string, string>(StringComparer.Ordinal)
        {
            { "DB_E_ERRORSINCOMMAND", "One or more errors occurred during processing of command." },
            { "DB_E_NOTABLE", "Table does not exist." },
            { "DB_E_BADCOLUMNID", "Invalid column ID." },
            { "DB_E_CANTCONVERTVALUE", "A literal value in the command could not be converted to the correct type due to a reason other than data overflow." },
            { "E_FAIL", "Unspecified error" },
        };

        /// <summary>
        /// The error of ADO for an OLE DB error without a description (HRESULT, "Provider", the text of OLE DB); null for another error
        /// </summary>
        internal static ScriptonADODBError? ProviderErrorWithoutDescription(Exception exception)
        {
            System.Text.RegularExpressions.Match match = System.Text.RegularExpressions.Regex.Match(exception?.Message ?? "", @"failed with no error message available, result code: (?<name>\w+)\(0x(?<code>[0-9A-Fa-f]{8})\)");
            if (!match.Success)
                return null;
            int code = int.Parse(match.Groups["code"].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture);
            string text = OleDbTexts.TryGetValue(match.Groups["name"].Value, out string? known) ? known : match.Groups["name"].Value;
            return new ScriptonADODBError(code, text, "Provider", code);
        }

        internal static CustomException Closed(string source) => new CustomException(3704, source, "Operation is not allowed when the object is closed.");

        internal static CustomException IsOpen(string source) => new CustomException(3705, source, "Operation is not allowed when the object is open.");

        internal static CustomException NoCurrentRecord(string source) => new CustomException(3021, source, "Either BOF or EOF is True, or the current record has been deleted. Requested operation requires a current record.");

        internal static CustomException WrongArguments(string source) => new CustomException(3001, source, "Arguments are of the wrong type, are out of acceptable range, or are in conflict with one another.");

        internal static CustomException ItemNotFound(string source) => new CustomException(3265, source, "Item cannot be found in the collection corresponding to the requested name or ordinal.");

        internal static CustomException NotAllowed(string source) => new CustomException(3219, source, "Operation is not allowed in this context.");

        internal static CustomException NotSupported(string source, string description) => new CustomException(3251, source, description);

        internal static CustomException ConnectionInvalid(string source) => new CustomException(3709, source, "The connection cannot be used to perform this operation. It is either closed or invalid in this context.");

        internal static CustomException ProviderNotFound(string source) => new CustomException(3706, source, "Provider cannot be found. It may not be properly installed.");

        internal static CustomException DeletedRow() => CustomException.AsGiven(unchecked((int)0x80040E23), "Microsoft Cursor Engine", "Row handle referred to a deleted row or a row marked for deletion.");

        internal static CustomException MultipleStepErrors() => CustomException.AsGiven(unchecked((int)0x80040E21), "Microsoft Cursor Engine", "Multiple-step operation generated errors. Check each status value.");

        internal static CustomException ReadOnly() => NotSupported("ADODB.Recordset", "Current Recordset does not support updating. This may be a limitation of the provider, or of the selected locktype.");

        internal static object? Unwrap(object? value) => (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;

        internal static bool IsMissing(object? value) => value is Missing;
    }

    /// <summary>
    /// The Properties collection of an ADO object (Count, Item(name or index), For Each, Refresh) - the dynamic properties that the object has
    /// </summary>
    [SourceClassName("Properties")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Item")]
    internal sealed class ScriptonADODBProperties : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly List<ScriptonADODBProperty> _properties;

        public ScriptonADODBProperties(IEnumerable<ScriptonADODBProperty> properties) : base(typeof(ScriptonADODBProperties))
        {
            _properties = (properties ?? throw new ArgumentNullException(nameof(properties))).ToList();
        }

        [DispId(1)]
        public int Count => _properties.Count;

        [DispId(0)]
        [IsDefault]
        public object Item(object Index)
        {
            object? index = AdoErrors.Unwrap(Index);
            ScriptonADODBProperty? property = (index is string name)
                ? _properties.FirstOrDefault(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                : _properties.ElementAtOrDefault(Convert.ToInt32(index, CultureInfo.InvariantCulture));
            return property ?? throw AdoErrors.ItemNotFound("ADODB.Properties");
        }

        [DispId(2)]
        public void Refresh() => _properties.TrimExcess(); // the properties are those of the object

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _properties.ToList().GetEnumerator();
    }

    /// <summary>
    /// A dynamic property of an ADO object: Name, Type (DataTypeEnum), Value, Attributes
    /// </summary>
    [SourceClassName("Property")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Value")]
    internal sealed class ScriptonADODBProperty : ScriptonIReflectOnClrType
    {
        public ScriptonADODBProperty(string name, int type, object? value, int attributes = 0x200) : base(typeof(ScriptonADODBProperty))
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Type = type;
            Value = value;
            Attributes = attributes;
        }

        [DispId(0)]
        [IsDefault]
        public object? Value { get; set; }

        [DispId(1)]
        public string Name { get; }

        [DispId(2)]
        public int Type { get; }

        /// <summary>
        /// PropertyAttributesEnum: 1 required, 2 optional, 0x200 read, 0x400 write
        /// </summary>
        [DispId(3)]
        public int Attributes { get; set; }
    }

    /// <summary>
    /// Connection.Errors - the errors of the provider for the last operation that failed (Count, Item, Clear, Refresh, For Each)
    /// </summary>
    [SourceClassName("Errors")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Item")]
    internal sealed class ScriptonADODBErrors : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly List<ScriptonADODBError> _errors = new List<ScriptonADODBError>();

        public ScriptonADODBErrors() : base(typeof(ScriptonADODBErrors))
        {
        }

        [DispId(1)]
        public int Count => _errors.Count;

        [DispId(0)]
        [IsDefault]
        public object Item(object Index)
        {
            int index = Convert.ToInt32(AdoErrors.Unwrap(Index), CultureInfo.InvariantCulture);
            return ((index >= 0) && (index < _errors.Count)) ? _errors[index] : throw AdoErrors.ItemNotFound("ADODB.Errors");
        }

        [DispId(3)]
        public void Clear() => _errors.Clear();

        [DispId(2)]
        public void Refresh() => _errors.TrimExcess(); // the errors are those of the last operation

        internal void Add(Exception exception)
        {
            _errors.Clear();
            _errors.Add(new ScriptonADODBError(exception));
        }

        internal void Add(ScriptonADODBError error)
        {
            _errors.Clear();
            _errors.Add(error);
        }

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _errors.ToList().GetEnumerator();
    }

    /// <summary>
    /// An Error of Connection.Errors: Number, Description, Source, SQLState, NativeError, HelpFile, HelpContext
    /// </summary>
    [SourceClassName("Error")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Description")]
    internal sealed class ScriptonADODBError : ScriptonIReflectOnClrType
    {
        public ScriptonADODBError(Exception exception) : base(typeof(ScriptonADODBError))
        {
            Exception error = exception ?? throw new ArgumentNullException(nameof(exception));
            Number = error.HResult;
            Description = error.Message;
            Source = error.Source ?? "";
            if (error is System.Data.Common.DbException dbException)
                NativeError = dbException.ErrorCode;
        }

        /// <summary>
        /// An error of a message of the database (Connection.InfoMessage)
        /// </summary>
        public ScriptonADODBError(int number, string description, string source, int nativeError) : base(typeof(ScriptonADODBError))
        {
            Number = number;
            Description = description ?? "";
            Source = source ?? "";
            NativeError = nativeError;
        }

        [DispId(1)]
        public int Number { get; }

        [DispId(2)]
        public string Source { get; }

        [DispId(0)]
        [IsDefault]
        public string Description { get; }

        [DispId(3)]
        public string HelpFile { get; } = "";

        [DispId(4)]
        public int HelpContext { get; }

        [DispId(5)]
        public string SQLState { get; } = "";

        [DispId(6)]
        public int NativeError { get; }
    }
}
