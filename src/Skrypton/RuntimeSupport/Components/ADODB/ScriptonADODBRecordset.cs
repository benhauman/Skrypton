using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.Common;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// A field of a Recordset as ADO describes it
    /// </summary>
    internal sealed class AdoFieldInfo
    {
        public AdoFieldInfo(string name, int type, int definedSize, int attributes)
        {
            Name = name;
            Type = type;
            DefinedSize = (definedSize > 0) ? definedSize : AdoTypes.FixedSize(type);
            // adFldUpdatable (4) and adFldFixed (0x10) for the types of a fixed length, as ADO reports them
            Attributes = attributes | 4 | (AdoTypes.IsFixedLength(type) ? 0x10 : 0);
        }

        public string Name { get; }

        public int Type { get; }

        public int DefinedSize { get; }

        public int Attributes { get; }

        public int Precision { get; set; }

        public int NumericScale { get; set; }

        /// <summary>
        /// The column of the base table (the write-back of a recordset of a database); IsKey: a column of the primary key
        /// </summary>
        public string BaseColumnName { get; set; } = "";

        public bool IsKey { get; set; }
    }

    /// <summary>
    /// A row of a Recordset: its values, the values that the database has (OriginalValue), a bookmark and the RecordStatusEnum of the row
    /// </summary>
    internal sealed class AdoRow
    {
        public AdoRow(int bookmark, object?[] values)
        {
            Bookmark = bookmark;
            Values = values;
            Original = (object?[])values.Clone();
        }

        public int Bookmark { get; }

        public object?[] Values { get; set; }

        public object?[] Original { get; set; }

        /// <summary>
        /// 0 adRecOK, 1 adRecNew, 2 adRecModified, 4 adRecDeleted (pending in a batch)
        /// </summary>
        public int Status { get; set; }

        public bool Deleted { get; set; }

        /// <summary>
        /// A row that AddNew added (its changes raise no adRsnFirstChange / adRsnUpdate events, as ADO)
        /// </summary>
        public bool Added { get; set; }
    }

    /// <summary>
    /// The rows of a Recordset - shared by its clones
    /// </summary>
    internal sealed class AdoRowStore
    {
        public List<AdoFieldInfo> Fields { get; } = new List<AdoFieldInfo>();

        public List<AdoRow> Rows { get; } = new List<AdoRow>();

        public int NextBookmark { get; set; } = 1;

        /// <summary>
        /// Counts the changes of the rows (added, removed, deleted): a recordset (a clone) whose view is of an older version filters it again
        /// </summary>
        public int Version { get; private set; }

        public void Changed() => Version++;

        public AdoRow AddRow(object?[] values)
        {
            var row = new AdoRow(NextBookmark++, values);
            Rows.Add(row);
            Changed();
            return row;
        }

        public void RemoveRow(AdoRow row)
        {
            Rows.Remove(row);
            Changed();
        }
    }

    /// <summary>
    /// The ADO data types (DataTypeEnum) - the sizes, and the conversion of a value to the type of a field
    /// </summary>
    internal static class AdoTypes
    {
        internal static bool IsFixedLength(int type) => FixedSize(type) > 0;

        internal static int FixedSize(int type) => type switch
        {
            16 or 17 => 1,
            2 or 18 or 11 => 2,
            3 or 19 or 4 => 4,
            5 or 6 or 7 or 20 or 21 => 8,
            64 => 8,
            133 => 6,
            134 => 6,
            135 => 16,
            72 => 16,
            14 => 16,
            131 or 139 => 19,
            _ => 0,
        };

        internal static bool IsText(int type) => type is 8 or 129 or 130 or 200 or 201 or 202 or 203;

        internal static bool IsBinary(int type) => type is 128 or 204 or 205;

        /// <summary>
        /// The ADO type of a .NET column type (a recordset of a database)
        /// </summary>
        internal static int FromClrType(Type type)
        {
            if (type == typeof(int)) return 3;
            if (type == typeof(short)) return 2;
            if (type == typeof(byte)) return 17;
            if (type == typeof(sbyte)) return 16;
            if (type == typeof(long)) return 20;
            if (type == typeof(float)) return 4;
            if (type == typeof(double)) return 5;
            if (type == typeof(decimal)) return 131;
            if (type == typeof(bool)) return 11;
            if (type == typeof(DateTime)) return 135;
            if (type == typeof(Guid)) return 72;
            if (type == typeof(byte[])) return 205;
            return 202;
        }

        /// <summary>
        /// The value of a database as VBScript sees it (a long is a Decimal, a Guid its text)
        /// </summary>
        internal static object? FromDatabase(object? value) => value switch
        {
            long l => (decimal)l,
            Guid g => g.ToString("B").ToUpperInvariant(),
            sbyte s => (short)s,
            ushort u => (int)u,
            uint u => (decimal)u,
            ulong u => (decimal)u,
            _ => value,
        };

        /// <summary>
        /// The value converted to the type of the field: Empty stays Empty, Null Null; a value that cannot be converted (or a text longer than the
        /// field) is the error of ADO (Multiple-step operation generated errors)
        /// </summary>
        internal static object? Coerce(AdoFieldInfo field, object? value)
        {
            value = AdoErrors.Unwrap(value);
            if ((value == null) || (value is DBNull))
                return value;
            try
            {
                CultureInfo culture = CultureInfo.CurrentCulture;
                switch (field.Type)
                {
                    case 2: return Convert.ToInt16(Number(value), culture);
                    case 3: return Convert.ToInt32(Number(value), culture);
                    case 16: case 17: return Convert.ToByte(Number(value), culture);
                    case 18: return Convert.ToInt32(Number(value), culture);
                    case 19: case 20: case 21: return Convert.ToDecimal(Number(value), culture);
                    case 4: return Convert.ToSingle(Number(value), culture);
                    case 5: return Convert.ToDouble(Number(value), culture);
                    case 6: return Math.Round(Convert.ToDecimal(Number(value), culture), 4, MidpointRounding.ToEven);
                    case 14: case 131: case 139: return Convert.ToDecimal(Number(value), culture);
                    case 11: return (value is string text) ? bool.Parse(text) : (Convert.ToDouble(value, culture) != 0);
                    case 7: case 133: case 134: case 135: case 64: return (value is DateTime date) ? date : Convert.ToDateTime(value, culture);
                    case 72: return Convert.ToString(value, culture);
                    case 128: case 204: case 205:
                        return (value is byte[] bytes) ? bytes : (value is object[] items) ? items.Select(i => Convert.ToByte(i, culture)).ToArray() : throw new InvalidCastException();
                    default:
                        string s = (value is bool b) ? (b ? "True" : "False") : (Convert.ToString(value, culture) ?? "");
                        if ((field.DefinedSize > 0) && ((field.Attributes & 0x80) == 0) && (s.Length > field.DefinedSize))
                            throw new InvalidCastException();
                        return s;
                }
            }
            catch (Exception e) when ((e is FormatException) || (e is InvalidCastException) || (e is OverflowException))
            {
                throw AdoErrors.MultipleStepErrors();
            }
        }

        private static object Number(object value) => (value is bool b) ? (b ? -1 : 0) : value;

        /// <summary>
        /// A value as text (GetString, a filter): as VBScript converts it (True is "-1" in a recordset, as ADO's conversion of a VARIANT)
        /// </summary>
        internal static string Text(object? value)
        {
            switch (value)
            {
                case null:
                case DBNull _:
                    return "";
                case bool b:
                    return b ? "-1" : "0";
                case DateTime date:
                    string dateText = date.ToString("d", CultureInfo.CurrentCulture);
                    return (date.TimeOfDay == TimeSpan.Zero) ? dateText : (dateText + " " + date.ToString("T", CultureInfo.CurrentCulture));
                case byte[] bytes:
                    return string.Concat(bytes.Select(x => x.ToString("X2", CultureInfo.InvariantCulture)));
                default:
                    return Convert.ToString(value, CultureInfo.CurrentCulture) ?? "";
            }
        }
    }

    /// <summary>
    /// The built-in ADODB.Recordset - all rows in memory (a client cursor): a disconnected recordset (Fields.Append, Open without a source), the
    /// rows of a query (Open, Connection.Execute, Command.Execute) or of a file that Save wrote. AddNew / Update / Delete change the rows; for
    /// a recordset of a database that is not read-only they are written to its base table (at Update, or at UpdateBatch with
    /// adLockBatchOptimistic) with INSERT / UPDATE / DELETE statements, as ADO's cursor engine does. As ADO (verified with cscript): the errors
    /// (3704 closed, 3021 no current record ..), Filter / Sort / Find, GetRows / GetString, bookmarks, pages, Clone.
    /// </summary>
    [SourceClassName("Recordset")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Fields")] // rs("name") is rs.Fields("name")
    [PropertyCallStatementError(450)] // a property as a call statement ("rs.EOF") is 450 in ADO, not 438 (verified with cscript - issue #422 T5)
    internal sealed class ScriptonADODBRecordset : ScriptonIReflectOnClrType, IScriptEventSource
    {
        public const string ProgId = "ADODB.Recordset";

        private const string ErrorSource = "ADODB.Recordset";
        private const int AdEditNone = 0;
        private const int AdEditInProgress = 1;
        private const int AdEditAdd = 2;
        private const int AdEditDelete = 4;
        private const int AdLockReadOnly = 1;
        private const int AdLockBatchOptimistic = 4;

        private readonly IRuntimeHost _runtimeHost;
        private AdoRowStore _store = new AdoRowStore();
        private List<AdoRow> _view = new List<AdoRow>();
        private int _index;
        private bool _currentDeleted;
        private bool _open;
        private object?[]? _editBuffer;
        private int _editMode;
        private AdoRow? _editRow;
        private object _filter = 0;
        private string _sort = "";
        private int _cursorLocation = 2;
        private int _cursorType;
        private int _lockType = AdLockReadOnly;
        private ScriptonADODBConnection? _connection;
        private string _baseTable = "";
        private readonly Queue<DbResult> _nextResults = new Queue<DbResult>();
        private DbCommandSource? _commandSource;
        private readonly string _indexName = "";
        private int _viewVersion = -1;
        private int _indexBeforeAdd;

        public ScriptonADODBRecordset(IRuntimeHost runtimeHost) : base(typeof(ScriptonADODBRecordset))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        /// <summary>
        /// The command that a recordset of a database was read with (Requery runs it again)
        /// </summary>
        private sealed class DbCommandSource
        {
            public DbCommandSource(ScriptonADODBConnection connection, string commandText, CommandType commandType, IReadOnlyList<KeyValuePair<string, object?>> parameters)
            {
                Connection = connection;
                CommandText = commandText;
                CommandType = commandType;
                Parameters = parameters;
            }

            public ScriptonADODBConnection Connection { get; }

            public string CommandText { get; }

            public CommandType CommandType { get; }

            public IReadOnlyList<KeyValuePair<string, object?>> Parameters { get; }
        }

        /// <summary>
        /// A result of a query: its fields, its rows and its base table
        /// </summary>
        private sealed class DbResult
        {
            public List<AdoFieldInfo> Fields { get; } = new List<AdoFieldInfo>();

            public List<object?[]> Rows { get; } = new List<object?[]>();

            public string BaseTable { get; set; } = "";
        }

        // --- Opening ---

        internal static ScriptonADODBRecordset FromCommand(IRuntimeHost runtimeHost, ScriptonADODBConnection connection, DbCommand command, out int recordsAffected)
        {
            var recordset = new ScriptonADODBRecordset(runtimeHost);
            recordset.Load(connection, command, maxRecords: 0, out recordsAffected);
            recordset.Source = command.CommandText;
            return recordset;
        }

        private void Load(ScriptonADODBConnection connection, DbCommand command, int maxRecords, out int recordsAffected)
        {
            _connection = connection;
            if (connection.IsAdsDsoObject)
                _cursorType = 3; // ADsDSOObject: a static cursor (adOpenStatic), as ADO reports it
            _commandSource = new DbCommandSource(connection, command.CommandText, command.CommandType,
                command.Parameters.Cast<DbParameter>().Select(p => new KeyValuePair<string, object?>(p.ParameterName, p.Value)).ToList());
            _nextResults.Clear();
            var results = new List<DbResult>();
            try
            {
                using (DbDataReader reader = command.ExecuteReader())
                {
                    do
                    {
                        if (reader.FieldCount > 0)
                            results.Add(ReadResult(reader, command.CommandText, maxRecords));
                    }
                    while (reader.NextResult());
                    recordsAffected = reader.RecordsAffected;
                }
            }
            catch (DbException e) when (AdoErrors.ProviderErrorWithoutDescription(e) is ScriptonADODBError error)
            {
                // an error that the provider reports without a description (ADsDSOObject: a filter that is not valid): the text of OLE DB with
                // the source "Provider", also in Connection.Errors, as ADO
                connection.ReportError(error);
                throw CustomException.AsGiven(error.Number, error.Source, error.Description);
            }
            if (results.Count == 0)
            {
                _open = false; // a statement that returns no rows gives a closed Recordset (as with ADO)
                return;
            }
            Show(results[0]);
            foreach (DbResult result in results.Skip(1))
                _nextResults.Enqueue(result);
        }

        private static DbResult ReadResult(DbDataReader reader, string commandText, int maxRecords)
        {
            var result = new DbResult();
            DataTable? schema = null;
            try
            {
                schema = reader.GetSchemaTable();
            }
            catch (NotSupportedException)
            {
                // a provider without schema information: the base table comes from the SQL
            }
            for (int i = 0; i < reader.FieldCount; i++)
            {
                DataRow? column = ((schema != null) && (i < schema.Rows.Count)) ? schema.Rows[i] : null;
                int size = (column != null) && schema!.Columns.Contains("ColumnSize") && (column["ColumnSize"] is int columnSize) && (columnSize < int.MaxValue) ? columnSize : 0;
                bool allowNull = (column == null) || !schema!.Columns.Contains("AllowDBNull") || !(column["AllowDBNull"] is bool allow) || allow;
                // an OLE DB VARIANT of the size of a VARIANT (24): an attribute of ADSI with several values - adVariant (12), as ADO
                bool variant = (column != null) && schema!.Columns.Contains("ProviderType") && (column["ProviderType"] is int providerType) && (providerType == 12) && (size == 24);
                var field = new AdoFieldInfo(reader.GetName(i), variant ? 12 : AdoTypes.FromClrType(reader.GetFieldType(i)), size, allowNull ? 0x20 : 0)
                {
                    BaseColumnName = SchemaText(schema, column, "BaseColumnName") is string baseColumn && (baseColumn.Length != 0) ? baseColumn : reader.GetName(i),
                    IsKey = (column != null) && schema!.Columns.Contains("IsKey") && (column["IsKey"] is bool isKey) && isKey,
                };
                result.Fields.Add(field);
                if ((result.BaseTable.Length == 0) && (SchemaText(schema, column, "BaseTableName") is string baseTable))
                    result.BaseTable = baseTable;
            }
            if (result.BaseTable.Length == 0)
            {
                System.Text.RegularExpressions.Match from = System.Text.RegularExpressions.Regex.Match(commandText ?? "", @"\bFROM\s+(?<table>\[[^\]]+\]|""[^""]+""|[\w\.]+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                if (from.Success)
                    result.BaseTable = from.Groups["table"].Value;
            }
            while (reader.Read() && ((maxRecords <= 0) || (result.Rows.Count < maxRecords)))
            {
                var values = new object?[reader.FieldCount];
                reader.GetValues(values!);
                result.Rows.Add(values.Select(AdoTypes.FromDatabase).ToArray());
            }
            return result;
        }

        private static string? SchemaText(DataTable? schema, DataRow? column, string name)
        {
            return ((schema != null) && (column != null) && schema.Columns.Contains(name) && (column[name] is string text) && (text.Length != 0)) ? text : null;
        }

        private void Show(DbResult result)
        {
            _store = new AdoRowStore();
            _store.Fields.AddRange(result.Fields);
            foreach (object?[] values in result.Rows)
                _store.AddRow(values);
            _baseTable = result.BaseTable;
            _filter = 0;
            _sort = "";
            _open = true;
            ResetEdit();
            RefreshView();
            _index = 0;
            _currentDeleted = false;
        }

        /// <summary>
        /// Open([Source], [ActiveConnection], [CursorType], [LockType], [Options]) - Source is SQL (with a Connection or a connection string), a
        /// Command, a file that Save wrote (adCmdFile, or no connection) or a Stream with such a text; without a Source the fields that
        /// Fields.Append added (a disconnected recordset)
        /// </summary>
        private void OpenCore(
            [Optional] object? Source,
            [Optional] object? ActiveConnection,
            [Optional, DefaultParameterValue(-1)] int CursorType,
            [Optional, DefaultParameterValue(-1)] int LockType,
            [Optional, DefaultParameterValue(-1)] int Options)
        {
            if (_open)
                throw AdoErrors.IsOpen(ErrorSource);
            if (CursorType >= 0)
                _cursorType = CursorType;
            if (LockType >= 0)
                _lockType = LockType;
            object? source = AdoErrors.IsMissing(Source) ? null : AdoErrors.Unwrap(Source);
            object? connection = AdoErrors.IsMissing(ActiveConnection) ? this.ActiveConnection : AdoErrors.Unwrap(ActiveConnection);
            if ((source == null) || ((source is string emptySource) && (emptySource.Length == 0) && (connection == null)))
            {
                OpenDisconnected();
                return;
            }
            switch (source)
            {
                case ScriptonADODBCommand command:
                    ScriptonADODBRecordset result = (ScriptonADODBRecordset)command.Execute(out _, Missing.Value, -1);
                    TakeOver(result);
                    ActiveCommand = command;
                    return;
                case ScriptonADODBStream stream:
                    LoadXml(stream.ReadAllText());
                    return;
            }
            string sourceText = Convert.ToString(source, CultureInfo.InvariantCulture) ?? "";
            bool isFile = ((Options != -1) && ((Options & 256) == 256)) || ((connection == null) && FileSystem.FileExists(sourceText));
            if (isFile)
            {
                if (!FileSystem.FileExists(sourceText))
                    throw CustomException.AsGiven(unchecked((int)0x80030002), ErrorSource, "File " + sourceText + " cannot be found."); // STG_E_FILENOTFOUND
                using System.IO.StreamReader reader = FileSystem.OpenTextFileRead(sourceText);
                LoadXml(reader.ReadToEnd());
                this.Source = sourceText;
                return;
            }
            ScriptonADODBConnection adoConnection = connection switch
            {
                ScriptonADODBConnection existing => existing,
                string connectionString when connectionString.Length != 0 => OpenConnection(connectionString),
                _ => throw AdoErrors.ConnectionInvalid(ErrorSource),
            };
            this.ActiveConnection = adoConnection;
            using DbCommand dbCommand = adoConnection.CreateCommand(sourceText, ScriptonADODBConnection.IsStoredProcedure(Options) ? System.Data.CommandType.StoredProcedure : System.Data.CommandType.Text, adoConnection.CommandTimeout);
            adoConnection.RaiseWillExecute(sourceText, _cursorType, _lockType, Options, null, this);
            Load(adoConnection, dbCommand, MaxRecords, out int recordsAffected);
            adoConnection.RaiseExecuteComplete(recordsAffected, null, this);
            this.Source = sourceText; // a statement without rows leaves the recordset closed (as ADO): the next access is 3704
        }

        private ScriptonADODBConnection OpenConnection(string connectionString)
        {
            var connection = new ScriptonADODBConnection(_runtimeHost);
            connection.Open(connectionString, "", "", -1);
            return connection;
        }

        private void OpenDisconnected()
        {
            _store.Rows.Clear();
            _baseTable = "";
            _connection = null;
            _commandSource = null;
            _open = true;
            _cursorLocation = 3; // a disconnected recordset is a client cursor
            ResetEdit();
            RefreshView();
            _index = 0;
            _currentDeleted = false;
        }

        private void TakeOver(ScriptonADODBRecordset other)
        {
            _store = other._store;
            _connection = other._connection;
            _commandSource = other._commandSource;
            _baseTable = other._baseTable;
            _open = other._open;
            this.Source = other.Source;
            _nextResults.Clear();
            foreach (DbResult result in other._nextResults)
                _nextResults.Enqueue(result);
            ResetEdit();
            RefreshView();
            _index = 0;
            _currentDeleted = false;
        }

        private void CloseCore()
        {
            OpenStore("Close");
            _open = false;
            _store = new AdoRowStore { };
            _view = new List<AdoRow>();
            _nextResults.Clear();
            ResetEdit();
        }

        /// <summary>
        /// Cancel - the rows are read at Open: nothing runs that could be cancelled
        /// </summary>
        [DispId(1055)]
        public void Cancel() => OpenStore("Cancel");


        // --- Events (WScript.CreateObject("ADODB.Recordset", "Prefix_")): as Windows ADO raises them (verified with cscript) ---

        private Action<string, object?[]>? _events;

        void IScriptEventSource.ConnectEvents(Action<string, object?[]> raise) => _events = raise;

        // as Windows: WScript.ConnectObject cannot connect ADO objects (0x80020009), only WScript.CreateObject(ProgID, Prefix)
        bool IScriptEventSource.ProvidesClassInfo => false;

        private void Raise(string name, params object?[] arguments) => _events?.Invoke(name, arguments);

        private static object Nothing => VBScriptConstants.Nothing;

        /// <summary>
        /// WillMove (adStatusOK), the move, EndOfRecordset when it reaches the end (MoveNext, Move, a filter or a sort that reads all rows),
        /// MoveComplete - adReason: 10 adRsnMove, 12 adRsnMoveFirst, 13 adRsnMoveNext, 14 adRsnMovePrevious, 15 adRsnMoveLast, 7 adRsnRequery
        /// </summary>
        private void Moving(int reason, Action move, bool readsAll = false)
        {
            Raise("WillMove", reason, 1, this);
            move();
            if (readsAll || ((reason is 10 or 13) && _open && (_index >= _view.Count)))
                Raise("EndOfRecordset", false, 1, this);
            Raise("MoveComplete", reason, Nothing, 1, this);
        }

        [DispId(1022)]
        public void Open(
            [Optional] object? Source,
            [Optional] object? ActiveConnection,
            [Optional, DefaultParameterValue(-1)] int CursorType,
            [Optional, DefaultParameterValue(-1)] int LockType,
            [Optional, DefaultParameterValue(-1)] int Options)
        {
            OpenCore(Source, ActiveConnection, CursorType, LockType, Options);
            if (!_open)
                return;
            if ((Options != -1) && ((Options & 0x60) != 0)) // adAsyncFetch / adAsyncFetchNonBlocking: the rows are read at once
            {
                Raise("FetchProgress", _store.Rows.Count, _store.Rows.Count, 1, this);
                Raise("FetchComplete", Nothing, 1, this);
            }
            Raise("WillMove", 10, 3, this); // adStatusCantDeny
            Raise("MoveComplete", 10, Nothing, 1, this);
        }

        [DispId(1014)]
        public void Close()
        {
            CloseCore();
            Raise("RecordsetChangeComplete", 9, Nothing, 1, this); // adRsnClose
        }

        [DispId(1018)]
        public void MoveNext() => Moving(13, MoveNextCore);

        [DispId(1019)]
        public void MovePrevious() => Moving(14, MovePreviousCore);

        [DispId(1020)]
        public void MoveFirst() => Moving(12, MoveFirstCore);

        [DispId(1021)]
        public void MoveLast() => Moving(15, MoveLastCore);

        [DispId(1017)]
        public void Move(int NumRecords, [Optional] object? Start) => Moving(10, () => MoveCore(NumRecords, Start));

        [DispId(1058)]
        public void Find(string Criteria, [Optional, DefaultParameterValue(0)] int SkipRows, [Optional, DefaultParameterValue(1)] int SearchDirection, [Optional] object? Start)
        {
            Moving(10, () => FindCore(Criteria, SkipRows, SearchDirection, Start));
        }

        /// <summary>
        /// AddNew: at the end of the recordset EndOfRecordset and a move first, then WillMove, WillChangeRecord (adRsnAddNew), the new record,
        /// RecordChangeComplete, MoveComplete (as ADO)
        /// </summary>
        [DispId(1012)]
        public void AddNew([Optional] object? FieldList, [Optional] object? Values)
        {
            if ((_events != null) && _open && (_editBuffer == null) && (_index >= _view.Count))
            {
                Raise("EndOfRecordset", false, 1, this);
                Raise("WillMove", 10, 1, this);
                Raise("MoveComplete", 10, Nothing, 1, this);
            }
            Raise("WillMove", 10, 1, this);
            Raise("WillChangeRecord", 1, 1, 1, this); // adRsnAddNew
            AddNewCore(FieldList, Values);
            Raise("RecordChangeComplete", 1, 1, Nothing, 1, this);
            Raise("MoveComplete", 10, Nothing, 1, this);
        }

        /// <summary>
        /// Update: the record that was changed (not a new one, which AddNew added) - WillChangeRecord / RecordChangeComplete (adRsnUpdate)
        /// </summary>
        [DispId(1025)]
        public void Update([Optional] object? Fields, [Optional] object? Values)
        {
            bool changesRecord = _open && (_editBuffer != null) && (_editRow != null) && (_editRow.Status != 1) && !_editRow.Added;
            if (changesRecord)
                Raise("WillChangeRecord", 3, 1, 1, this);
            UpdateCore(Fields, Values);
            if (changesRecord)
                Raise("RecordChangeComplete", 3, 1, Nothing, 1, this);
        }

        [DispId(1013)]
        public void CancelUpdate()
        {
            int reason = (_editMode == AdEditAdd) ? 5 : 4; // adRsnUndoAddNew / adRsnUndoUpdate
            bool undoes = _open && (_editBuffer != null);
            if (undoes)
                Raise("WillChangeRecord", reason, 1, 1, this);
            CancelUpdateCore();
            if (undoes)
                Raise("RecordChangeComplete", reason, 1, Nothing, 1, this);
        }

        [DispId(1015)]
        public void Delete([Optional, DefaultParameterValue(1)] int AffectRecords)
        {
            Raise("WillChangeRecord", 2, 1, 1, this); // adRsnDelete
            DeleteCore(AffectRecords);
            Raise("RecordChangeComplete", 2, 1, Nothing, 1, this);
        }

        [DispId(1035)]
        public void UpdateBatch([Optional, DefaultParameterValue(3)] int AffectRecords)
        {
            int pending = _open ? _store.Rows.Count(r => r.Status != 0) : 0;
            if (pending > 0)
                Raise("WillChangeRecord", 3, pending, 1, this);
            UpdateBatchCore(AffectRecords);
            if (pending > 0)
                Raise("RecordChangeComplete", 3, pending, Nothing, 1, this);
        }

        [DispId(1023)]
        public void Requery([Optional, DefaultParameterValue(-1)] int Options)
        {
            Raise("WillChangeRecordset", 7, 1, this); // adRsnRequery
            RequeryCore(Options);
            Raise("RecordsetChangeComplete", 7, Nothing, 1, this);
        }

        [DispId(1024)]
        public void Resync([Optional, DefaultParameterValue(3)] int AffectRecords, [Optional, DefaultParameterValue(2)] int ResyncValues)
        {
            Raise("WillChangeRecordset", 8, 1, this); // adRsnResynch
            ResyncCore(AffectRecords, ResyncValues);
            Raise("RecordsetChangeComplete", 8, Nothing, 1, this);
        }

        /// <summary>
        /// A value of a field: WillChangeField / FieldChangeComplete (the first change of a record that was not changed: WillChangeRecord /
        /// RecordChangeComplete with adRsnFirstChange around them)
        /// </summary>
        internal void SetValue(int fieldIndex, object? value)
        {
            bool firstChange = (_events != null) && (_editBuffer == null) && _open && !_currentDeleted && (_index >= 0) && (_index < _view.Count) && (_view[_index].Status == 0) && !_view[_index].Added;
            if (firstChange)
                Raise("WillChangeRecord", 11, 1, 1, this); // adRsnFirstChange
            ScriptonADODBField[] fields = { new ScriptonADODBField(this, fieldIndex) }; // an array of Field objects: Object()
            Raise("WillChangeField", 1, fields, 1, this);
            SetValueCore(fieldIndex, value);
            Raise("FieldChangeComplete", 1, fields, Nothing, 1, this);
            if (firstChange)
                Raise("RecordChangeComplete", 11, 1, Nothing, 1, this);
        }

        // --- State and settings ---

        /// <summary>
        /// 0 (adStateClosed) or 1 (adStateOpen)
        /// </summary>
        [DispId(1054)]
        public int State => _open ? 1 : 0;

        [DispId(1051)]
        public int CursorLocation
        {
            get => _cursorLocation;
            set => _cursorLocation = _open ? throw AdoErrors.IsOpen(ErrorSource) : value;
        }

        [DispId(1005)]
        public int CursorType
        {
            get => _cursorType;
            set => _cursorType = _open ? throw AdoErrors.IsOpen(ErrorSource) : value;
        }

        [DispId(1008)]
        public int LockType
        {
            get => _lockType;
            set => _lockType = _open ? throw AdoErrors.IsOpen(ErrorSource) : value;
        }

        [DispId(1009)]
        public int MaxRecords { get; set; }

        [DispId(1004)]
        public int CacheSize { get; set; } = 1;

        [DispId(1053)]
        public int MarshalOptions { get; set; }

        [DispId(1063)]
        public bool StayInSync { get; set; } = true;

        [DispId(1064)]
        public string DataMember { get; set; } = "";

        [DispId(1056)]
        public object DataSource { get; set; } = VBScriptConstants.Nothing;

        /// <summary>
        /// The SQL, the table or the file that the rows come from
        /// </summary>
        [DispId(1011)]
        public string Source { get; set; } = "";

        [DispId(1001)]
        public object? ActiveConnection
        {
            get => (object?)_connection ?? VBScriptConstants.Nothing;
            set
            {
                object? connection = AdoErrors.Unwrap(value);
                _connection = connection switch
                {
                    ScriptonADODBConnection existing => existing,
                    string connectionString when connectionString.Length != 0 => OpenConnection(connectionString),
                    _ => null,
                };
            }
        }

        [DispId(1061)]
        public object ActiveCommand { get; private set; } = VBScriptConstants.Nothing;

        [DispId(500)]
        public object Properties => new ScriptonADODBProperties(OpenProperties());

        // the dynamic properties of an open recordset (a closed one has none, as ADO)
        private ScriptonADODBProperty[] OpenProperties()
        {
            if (!_open)
                return Array.Empty<ScriptonADODBProperty>();
            return new[]
            {
                new ScriptonADODBProperty("Unique Table", 8, _baseTable),
                new ScriptonADODBProperty("Update Criteria", 3, 2),
                new ScriptonADODBProperty("Batch Size", 3, 15),
                new ScriptonADODBProperty("Bookmarkable", 11, true),
            };
        }

        /// <summary>
        /// The Index of a provider that has indexes: ADO's cursor engine has none (3251, as ADO)
        /// </summary>
        [DispId(1067)]
        public string Index
        {
            get => _indexName;
            set => throw AdoErrors.NotSupported(ErrorSource, "Current provider does not support the necessary interface for Index functionality.");
        }

        [DispId(1066)]
        public void Seek([Optional] object? KeyValues, [Optional, DefaultParameterValue(1)] int SeekOption)
        {
            OpenStore("Seek");
            throw AdoErrors.NotSupported(ErrorSource, "Current provider does not support the necessary interface for Index functionality.");
        }

        /// <summary>
        /// Supports(CursorOptions) - the cursor of the rows in memory supports all the options but an index (adIndex, adSeek); updating needs a
        /// lock type other than adLockReadOnly
        /// </summary>
        [DispId(1036)]
        public bool Supports(int CursorOptions)
        {
            const int AdIndex = 0x100000;
            const int AdSeek = 0x400000;
            const int Updating = 0x1000400 | 0x1008000 | 0x1000800 | 0x10000; // adAddNew, adUpdate, adDelete, adUpdateBatch
            OpenStore("Supports");
            if ((CursorOptions & (AdIndex | AdSeek)) != 0)
                return false;
            return ((CursorOptions & Updating) == 0) || (_lockType != AdLockReadOnly) || (_connection == null);
        }

        // --- Position ---

        [DispId(1006)]
        public bool EOF => OpenStore("EOF") && (_index >= _view.Count);

        [DispId(1002)]
        public bool BOF => OpenStore("BOF") && ((_index < 0) || (_view.Count == 0));

        [DispId(1010)]
        public int RecordCount => OpenStore("RecordCount") ? _view.Count : 0;

        /// <summary>
        /// The 1-based position of the current record; -2 (adPosBOF) / -3 (adPosEOF) without one
        /// </summary>
        [DispId(1000)]
        public int AbsolutePosition
        {
            get
            {
                OpenStore("AbsolutePosition");
                if (_view.Count == 0)
                    return -1;
                if (_index < 0)
                    return -2;
                return (_index >= _view.Count) ? -3 : (_index + 1);
            }
            set
            {
                OpenStore("AbsolutePosition");
                CompleteEdit();
                if (value < 1)
                    throw AdoErrors.WrongArguments(ErrorSource);
                Moving(10, () => SetIndex(Math.Min(value - 1, _view.Count))); // after the last record: EOF (as ADO)
            }
        }

        [DispId(1048)]
        public int PageSize { get; set; } = 10;

        [DispId(1050)]
        public int PageCount => OpenStore("PageCount") ? ((_view.Count + PageSize - 1) / Math.Max(1, PageSize)) : 0;

        [DispId(1047)]
        public int AbsolutePage
        {
            get
            {
                int position = AbsolutePosition;
                return (position < 0) ? position : ((position - 1) / Math.Max(1, PageSize)) + 1;
            }
            set
            {
                CompleteEdit();
                int index = (value - 1) * Math.Max(1, PageSize);
                if ((value < 1) || (index >= _view.Count))
                    throw AdoErrors.WrongArguments(ErrorSource);
                Moving(10, () => SetIndex(index));
            }
        }

        /// <summary>
        /// The bookmark of the current record (a Double, as ADO's cursor engine); setting it moves to that record
        /// </summary>
        [DispId(1003)]
        public object Bookmark
        {
            get => (double)Current(ErrorSource).Bookmark;
            set
            {
                CompleteEdit();
                int index = IndexOfBookmark(value);
                if (index < 0)
                    throw AdoErrors.WrongArguments(ErrorSource);
                Moving(10, () => SetIndex(index));
            }
        }

        /// <summary>
        /// CompareBookmarks(Bookmark1, Bookmark2) - 0 adCompareLessThan, 1 adCompareEqual, 2 adCompareGreaterThan (by the order of the rows)
        /// </summary>
        [DispId(1065)]
        public int CompareBookmarks(object Bookmark1, object Bookmark2)
        {
            OpenStore("CompareBookmarks");
            int first = BookmarkValue(Bookmark1);
            int second = BookmarkValue(Bookmark2);
            int firstIndex = _view.FindIndex(r => r.Bookmark == first);
            int secondIndex = _view.FindIndex(r => r.Bookmark == second);
            if ((firstIndex < 0) || (secondIndex < 0))
                return (first == second) ? 1 : 4; // adCompareNotComparable
            return (firstIndex < secondIndex) ? 0 : (firstIndex == secondIndex) ? 1 : 2;
        }

        private static int BookmarkValue(object bookmark)
        {
            object? value = AdoErrors.Unwrap(bookmark);
            if ((value == null) || (value is DBNull) || (value is string))
                throw new CustomException(3421, ErrorSource, "Application uses a value of the wrong type for the current operation.");
            return Convert.ToInt32(value, CultureInfo.InvariantCulture);
        }

        private int IndexOfBookmark(object bookmark)
        {
            OpenStore("Bookmark");
            object? value = AdoErrors.Unwrap(bookmark);
            if ((value == null) || (value is DBNull) || (value is string))
                return -1;
            int number = Convert.ToInt32(value, CultureInfo.InvariantCulture);
            return _view.FindIndex(r => r.Bookmark == number);
        }

        private void MoveNextCore()
        {
            CompleteEdit();
            if (_currentDeleted)
            {
                _currentDeleted = false; // the row after the deleted one is at its place now
                return;
            }
            if (EOF)
                throw AdoErrors.NoCurrentRecord(ErrorSource);
            _index++;
        }

        private void MovePreviousCore()
        {
            CompleteEdit();
            if (BOF)
                throw AdoErrors.NoCurrentRecord(ErrorSource);
            _currentDeleted = false;
            _index--;
        }

        private void MoveFirstCore()
        {
            OpenStore("MoveFirst");
            CompleteEdit();
            SetIndex(0);
        }

        private void MoveLastCore()
        {
            OpenStore("MoveLast");
            CompleteEdit();
            SetIndex(_view.Count - 1);
        }

        /// <summary>
        /// Move(NumRecords, [Start]) - from the current record (or the bookmark Start; 1 adBookmarkFirst, 2 adBookmarkLast); before the first
        /// record is BOF, after the last EOF; moving from EOF forward or from BOF backward is error 3021
        /// </summary>
        private void MoveCore(int NumRecords, [Optional] object? Start)
        {
            OpenStore("Move");
            CompleteEdit();
            int from = StartIndex(Start);
            if (((from >= _view.Count) && (NumRecords > 0)) || ((from < 0) && (NumRecords < 0)))
                throw AdoErrors.NoCurrentRecord(ErrorSource);
            int target = from + NumRecords;
            SetIndex(Math.Max(-1, Math.Min(_view.Count, target)));
        }

        private int StartIndex(object? start)
        {
            object? value = AdoErrors.IsMissing(start) ? null : AdoErrors.Unwrap(start);
            if (value == null)
                return _currentDeleted ? _index - 1 : _index;
            double bookmark = Convert.ToDouble(value, CultureInfo.InvariantCulture);
            if ((bookmark == 0) && !(value is double))
                return _index; // adBookmarkCurrent
            if ((bookmark == 1) && !(value is double))
                return 0; // adBookmarkFirst
            if ((bookmark == 2) && !(value is double))
                return _view.Count - 1; // adBookmarkLast
            int index = IndexOfBookmark(value);
            return (index >= 0) ? index : throw AdoErrors.WrongArguments(ErrorSource);
        }

        private void SetIndex(int index)
        {
            _index = index;
            _currentDeleted = false;
        }

        // --- Fields and values ---

        /// <summary>
        /// rs.Fields - the Fields collection (also before Open: Fields.Append defines the fields of a disconnected recordset)
        /// </summary>
        [DispId(0)]
        public object Fields() => new ScriptonADODBFields(this);

        /// <summary>
        /// rs("name") / rs(index) / rs.Fields("name") - the Field
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public object Fields(object Index) => GetField(Index, "ADODB.Fields");

        internal int FieldCount => _store.Fields.Count;

        internal bool IsOpen => _open;

        internal AdoFieldInfo FieldInfo(int index) => _store.Fields[index];

        internal ScriptonADODBField GetField(object index, string source)
        {
            int fieldIndex = FieldIndex(index, source);
            return new ScriptonADODBField(this, fieldIndex);
        }

        internal int FieldIndex(object index, string source)
        {
            object? value = AdoErrors.Unwrap(index);
            int fieldIndex = (value is string name)
                ? _store.Fields.FindIndex(f => f.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                : Convert.ToInt32(value, CultureInfo.InvariantCulture);
            return ((fieldIndex >= 0) && (fieldIndex < _store.Fields.Count)) ? fieldIndex : throw AdoErrors.ItemNotFound(source);
        }

        internal void AppendField(string name, int type, int definedSize, int attributes, object? value)
        {
            if (_open)
                throw AdoErrors.NotAllowed("ADODB.Fields");
            if (!IsKnownType(type) || string.IsNullOrEmpty(name) || _store.Fields.Any(f => f.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw AdoErrors.WrongArguments("ADODB.Fields");
            _store.Fields.Add(new AdoFieldInfo(name, type, definedSize, attributes));
            _ = value;
        }

        private static bool IsKnownType(int type) => type is 0 or 2 or 3 or 4 or 5 or 6 or 7 or 8 or 10 or 11 or 12 or 13 or 14 or 16 or 17 or 18 or 19 or 20 or 21 or 64 or 72 or 128 or 129 or 130 or 131 or 132 or 133 or 134 or 135 or 136 or 138 or 139 or 200 or 201 or 202 or 203 or 204 or 205;

        internal void DeleteField(object index)
        {
            if (_open)
                throw AdoErrors.NotAllowed("ADODB.Fields");
            _store.Fields.RemoveAt(FieldIndex(index, "ADODB.Fields"));
        }

        /// <summary>
        /// The value of the field in the current record (the edit buffer while a record is edited or added); Empty for a field of a new record
        /// that has none yet
        /// </summary>
        internal object? GetValue(int fieldIndex)
        {
            if (_editBuffer != null)
                return _editBuffer[fieldIndex];
            return Current("ADODB.Field").Values[fieldIndex];
        }

        internal int FieldStatus(int fieldIndex)
        {
            if (_editBuffer == null)
                return 0;
            if (_editMode == AdEditAdd)
                return 0x10000;
            return Equals(_editBuffer[fieldIndex], _editRow!.Values[fieldIndex]) ? 0 : 0x40000;
        }

        internal object? GetOriginalValue(int fieldIndex) => (_editMode == AdEditAdd) ? null : Current("ADODB.Field").Original[fieldIndex];

        private void SetValueCore(int fieldIndex, object? value)
        {
            if ((_lockType == AdLockReadOnly) && (_connection != null))
                throw AdoErrors.ReadOnly();
            if (_editBuffer == null)
            {
                AdoRow row = Current(ErrorSource); // no current record: the error of the Recordset (as ADO)
                _editRow = row;
                _editBuffer = (object?[])row.Values.Clone();
                _editMode = ((row.Status == 1) && (_lockType == AdLockBatchOptimistic)) ? AdEditAdd : AdEditInProgress; // a new row not yet sent
            }
            _editBuffer[fieldIndex] = AdoTypes.Coerce(_store.Fields[fieldIndex], value);
        }

        private AdoRow Current(string source)
        {
            OpenStore(source);
            if (_currentDeleted)
                throw AdoErrors.DeletedRow();
            if ((_index < 0) || (_index >= _view.Count))
                throw AdoErrors.NoCurrentRecord(source);
            return _view[_index];
        }

        // --- Editing ---

        /// <summary>
        /// 0 adEditNone, 1 adEditInProgress, 2 adEditAdd, 4 adEditDelete; with adLockBatchOptimistic a row that is changed, added or deleted and
        /// not yet sent with UpdateBatch keeps its edit mode (as ADO)
        /// </summary>
        [DispId(1026)]
        public int EditMode
        {
            get
            {
                OpenStore("EditMode");
                if (_editBuffer != null)
                    return _editMode;
                if (!_currentDeleted && ((_index < 0) || (_index >= _view.Count)))
                    throw AdoErrors.NoCurrentRecord(ErrorSource);
                if ((_lockType == AdLockBatchOptimistic) && !_currentDeleted && (_index >= 0) && (_index < _view.Count))
                {
                    int status = _view[_index].Status;
                    return (status == 1) ? AdEditAdd : (status == 2) ? AdEditInProgress : AdEditNone;
                }
                if ((_lockType == AdLockBatchOptimistic) && _currentDeleted)
                    return AdEditDelete; // a deleted record that is not yet sent
                return AdEditNone;
            }
        }

        /// <summary>
        /// The RecordStatusEnum of the current record: 0 adRecOK, 1 adRecNew, 2 adRecModified, 0x40000 adRecDBDeleted (a deleted record)
        /// </summary>
        [DispId(1029)]
        public int Status
        {
            get
            {
                OpenStore("Status");
                if (_currentDeleted)
                    return 0x40000;
                return ((_index >= 0) && (_index < _view.Count)) ? _view[_index].Status : throw AdoErrors.NoCurrentRecord(ErrorSource);
            }
        }

        /// <summary>
        /// AddNew([FieldList], [Values]) - a new record (its fields Empty) that Update adds; with FieldList and Values (a name and a value or arrays
        /// of them) it is added at once
        /// </summary>
        private void AddNewCore([Optional] object? FieldList, [Optional] object? Values)
        {
            OpenStore("AddNew");
            CheckUpdatable();
            CompleteEdit();
            // the new record is in the recordset at once (RecordCount, AbsolutePosition), its fields Empty until Update (as ADO)
            _indexBeforeAdd = _index;
            AdoRow added = _store.AddRow(new object?[_store.Fields.Count]);
            added.Original = new object?[_store.Fields.Count];
            added.Status = 1;
            added.Added = true;
            RefreshView();
            int addedIndex = _view.IndexOf(added);
            SetIndex((addedIndex >= 0) ? addedIndex : _view.Count);
            _editBuffer = new object?[_store.Fields.Count];
            _editMode = AdEditAdd;
            _editRow = added;
            if (!AdoErrors.IsMissing(FieldList) && (FieldList != null))
            {
                AssignFields(FieldList, Values);
                Update(Missing.Value, Missing.Value);
            }
        }

        private void AssignFields(object? fieldList, object? values)
        {
            object? fields = AdoErrors.Unwrap(fieldList);
            object? fieldValues = AdoErrors.Unwrap(values);
            if (fields is object[] names)
            {
                object?[] items = fieldValues as object?[] ?? throw AdoErrors.WrongArguments(ErrorSource);
                if (items.Length != names.Length)
                    throw AdoErrors.WrongArguments(ErrorSource);
                for (int i = 0; i < names.Length; i++)
                    SetValueCore(FieldIndex(names[i], "ADODB.Fields"), items[i]); // the values of AddNew / Update raise no field events (as ADO)
            }
            else if (fields != null)
            {
                SetValueCore(FieldIndex(fields, "ADODB.Fields"), fieldValues);
            }
        }

        /// <summary>
        /// Update([Fields], [Values]) - saves the record that is edited or added (a field of a new record that has no value is Null); for a
        /// recordset of a database it is written to the table at once, or at UpdateBatch with adLockBatchOptimistic
        /// </summary>
        private void UpdateCore([Optional] object? Fields, [Optional] object? Values)
        {
            OpenStore("Update");
            if (!AdoErrors.IsMissing(Fields) && (Fields != null))
            {
                if (_editBuffer == null)
                    CheckUpdatable();
                AssignFields(Fields, Values);
            }
            if (_editBuffer == null)
                return;
            // a field without a value is Null if it may be Null (adFldIsNullable, adFldMayBeNull), otherwise it stays Empty (as ADO)
            object?[] buffer = _editBuffer.Select((v, i) => v ?? (((_store.Fields[i].Attributes & 0x60) != 0) ? DBNull.Value : null)).ToArray();
            if ((_editMode == AdEditAdd) && (_editRow != null) && (_editRow.Status == 1))
            {
                AdoRow row = _editRow;
                row.Values = buffer;
                ResetEdit();
                _store.Changed();
                RefreshView();
                int index = _view.IndexOf(row);
                SetIndex((index >= 0) ? index : _view.Count);
                Write(row);
            }
            else
            {
                AdoRow row = _editRow!;
                row.Values = buffer;
                if (row.Status == 0)
                    row.Status = 2;
                ResetEdit();
                Write(row);
            }
        }

        private void CancelUpdateCore()
        {
            OpenStore("CancelUpdate");
            if ((_editBuffer == null) && !_currentDeleted && ((_index < 0) || (_index >= _view.Count)))
                throw AdoErrors.NoCurrentRecord(ErrorSource); // nothing to cancel without a current record (as ADO)
            // a record that is added (also one that a batch has not sent yet) is removed; the changes of a record are undone (as ADO)
            AdoRow? row = _editRow ?? (((_index >= 0) && (_index < _view.Count)) ? _view[_index] : null);
            bool addingNow = (_editMode == AdEditAdd) && (_editBuffer != null) && (row != null) && (row.Values.All(v => v == null));
            bool adding = (_editMode == AdEditAdd) || ((row != null) && (row.Status == 1) && (_lockType == AdLockBatchOptimistic));
            ResetEdit();
            if (adding && (row != null) && (row.Status == 1))
            {
                _store.RemoveRow(row);
                RefreshView();
                // AddNew that is cancelled: the record that was current before; a new record of a batch: no current record (as ADO)
                SetIndex(addingNow ? Math.Min(_indexBeforeAdd, _view.Count) : _view.Count);
            }
        }

        /// <summary>
        /// Delete([AffectRecords]) - deletes the current record: it is no longer counted, its values are an error until the next move (as ADO)
        /// </summary>
        private void DeleteCore([Optional, DefaultParameterValue(1)] int AffectRecords)
        {
            CheckUpdatable();
            if (_editMode == AdEditAdd)
            {
                ResetEdit();
                return;
            }
            ResetEdit();
            AdoRow row = Current(ErrorSource);
            row.Deleted = true;
            if (row.Status == 1)
            {
                _store.RemoveRow(row); // a new row that was not written is simply gone
            }
            else
            {
                row.Status = 4;
                _store.Changed();
                Write(row);
            }
            _view.RemoveAt(_index);
            _viewVersion = _store.Version;
            _currentDeleted = true;
        }

        /// <summary>
        /// UpdateBatch([AffectRecords]) - writes the pending changes (adLockBatchOptimistic) to the table of a recordset of a database
        /// </summary>
        private void UpdateBatchCore([Optional, DefaultParameterValue(3)] int AffectRecords)
        {
            OpenStore("UpdateBatch");
            CompleteEdit();
            foreach (AdoRow row in _store.Rows.ToList())
                WriteNow(row);
        }

        /// <summary>
        /// CancelBatch([AffectRecords]) - the pending changes are undone (new rows removed, changed and deleted rows as they were)
        /// </summary>
        [DispId(1049)]
        public void CancelBatch([Optional, DefaultParameterValue(3)] int AffectRecords)
        {
            OpenStore("CancelBatch");
            ResetEdit();
            if (_lockType != AdLockBatchOptimistic)
                return;
            foreach (AdoRow row in _store.Rows.ToList())
            {
                switch (row.Status)
                {
                    case 1:
                        _store.Rows.Remove(row);
                        break;
                    case 2:
                    case 4:
                        row.Values = (object?[])row.Original.Clone();
                        row.Deleted = false;
                        row.Status = 0;
                        break;
                }
            }
            RefreshView();
            SetIndex(Math.Min(_index, _view.Count));
        }

        private void CheckUpdatable()
        {
            OpenStore("Update");
            if ((_lockType == AdLockReadOnly) && (_connection != null))
                throw AdoErrors.ReadOnly();
        }

        private void CompleteEdit()
        {
            if (_editBuffer != null)
                Update(Missing.Value, Missing.Value); // moving away saves the record that is edited (as ADO)
        }

        private void ResetEdit()
        {
            _editBuffer = null;
            _editRow = null;
            _editMode = AdEditNone;
        }

        // --- Write-back to the database ---

        private void Write(AdoRow row)
        {
            if (_lockType != AdLockBatchOptimistic)
                WriteNow(row);
        }

        /// <summary>
        /// Writes a changed, new or deleted row to the base table (as ADO's cursor engine: the changed columns, the row found by its key columns,
        /// or by all its original values if the table has no key)
        /// </summary>
        private void WriteNow(AdoRow row)
        {
            if (row.Status == 0)
                return;
            if ((_connection != null) && (_baseTable.Length != 0))
            {
                var parameters = new List<object?>();
                string sql;
                switch (row.Status)
                {
                    case 1:
                        List<int> columns = Enumerable.Range(0, _store.Fields.Count).Where(i => !(row.Values[i] is DBNull)).ToList();
                        sql = "INSERT INTO " + _baseTable + " (" + string.Join(", ", columns.Select(i => QuoteName(_store.Fields[i].BaseColumnName))) + ") VALUES ("
                            + string.Join(", ", columns.Select(i => Parameter(parameters, row.Values[i]))) + ")";
                        break;
                    case 2:
                        List<int> changed = Enumerable.Range(0, _store.Fields.Count).Where(i => !Equals(row.Values[i], row.Original[i])).ToList();
                        if (changed.Count == 0)
                        {
                            row.Status = 0;
                            return;
                        }
                        sql = "UPDATE " + _baseTable + " SET " + string.Join(", ", changed.Select(i => QuoteName(_store.Fields[i].BaseColumnName) + " = " + Parameter(parameters, row.Values[i])))
                            + " WHERE " + KeyCondition(row, parameters);
                        break;
                    default:
                        sql = "DELETE FROM " + _baseTable + " WHERE " + KeyCondition(row, parameters);
                        break;
                }
                using DbCommand command = _connection.CreateCommand(sql, System.Data.CommandType.Text, _connection.CommandTimeout);
                foreach (object? value in parameters)
                {
                    DbParameter parameter = command.CreateParameter();
                    parameter.Value = value ?? DBNull.Value;
                    command.Parameters.Add(parameter);
                }
                command.ExecuteNonQuery();
            }
            if (row.Status == 4)
                _store.Rows.Remove(row);
            row.Original = (object?[])row.Values.Clone();
            row.Status = 0;
        }

        private string KeyCondition(AdoRow row, List<object?> parameters)
        {
            List<int> keys = Enumerable.Range(0, _store.Fields.Count).Where(i => _store.Fields[i].IsKey).ToList();
            if (keys.Count == 0)
                keys = Enumerable.Range(0, _store.Fields.Count).Where(i => !AdoTypes.IsBinary(_store.Fields[i].Type)).ToList();
            return string.Join(" AND ", keys.Select(i => (row.Original[i] is DBNull) || (row.Original[i] == null)
                ? QuoteName(_store.Fields[i].BaseColumnName) + " IS NULL"
                : QuoteName(_store.Fields[i].BaseColumnName) + " = " + Parameter(parameters, row.Original[i])));
        }

        private string Parameter(List<object?> parameters, object? value)
        {
            parameters.Add(value);
            string connectionType = _connection?.ProviderTypeName ?? "";
            bool positional = (connectionType.IndexOf("OleDb", StringComparison.OrdinalIgnoreCase) >= 0) || (connectionType.IndexOf("Odbc", StringComparison.OrdinalIgnoreCase) >= 0);
            return positional ? "?" : ("@p" + (parameters.Count - 1).ToString(CultureInfo.InvariantCulture));
        }

        private static string QuoteName(string name) => System.Text.RegularExpressions.Regex.IsMatch(name, @"^[A-Za-z_][\w]*$") ? name : ("[" + name.Replace("]", "]]") + "]");

        // --- Filter, Sort, Find ---

        /// <summary>
        /// Filter - criteria ("Name = 'x' AND Amount > 10", LIKE with * or %, # dates #) or 0 (adFilterNone) / 1 (adFilterPendingRecords) / 3
        /// (adFilterFetchedRecords); the records that match are the recordset then (RecordCount ..), the first is the current one
        /// </summary>
        [DispId(1030)]
        public object Filter
        {
            get => _filter;
            set
            {
                OpenStore("Filter");
                CompleteEdit();
                object? filter = AdoErrors.Unwrap(value);
                if ((filter is string text) && (text.Trim().Length == 0))
                    filter = 0;
                if (filter is string criteria)
                {
                    _ = AdoCriteria.Parse(criteria, this, "ADODB.Recordset"); // a criteria that cannot be read is error 3001
                    _filter = criteria;
                }
                else
                {
                    _filter = Convert.ToInt32(filter, CultureInfo.InvariantCulture);
                }
                Moving(7, () => // adRsnRequery: the filter reads all rows (EndOfRecordset)
                {
                    RefreshView();
                    SetIndex(0);
                }, readsAll: true);
            }
        }

        /// <summary>
        /// Sort - "Field [ASC|DESC], .." (ascending by default; Null first); "" is the order of the rows
        /// </summary>
        [DispId(1031)]
        public string Sort
        {
            get => _sort;
            set
            {
                OpenStore("Sort");
                CompleteEdit();
                _ = SortKeys(value ?? "");
                _sort = value ?? "";
                Moving(7, () => // adRsnRequery: the sort reads all rows (EndOfRecordset)
                {
                    RefreshView();
                    SetIndex(0);
                }, readsAll: true);
            }
        }

        private List<KeyValuePair<int, bool>> SortKeys(string sort)
        {
            var keys = new List<KeyValuePair<int, bool>>();
            foreach (string part in sort.Split(',').Select(p => p.Trim()).Where(p => p.Length != 0))
            {
                string[] words = part.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
                bool descending = (words.Length > 1) && words[words.Length - 1].Equals("DESC", StringComparison.OrdinalIgnoreCase);
                bool hasOrder = (words.Length > 1) && (descending || words[words.Length - 1].Equals("ASC", StringComparison.OrdinalIgnoreCase));
                string name = string.Join(" ", hasOrder ? words.Take(words.Length - 1) : words).Trim('[', ']');
                keys.Add(new KeyValuePair<int, bool>(FieldIndex(name, "ADODB.Recordset"), descending));
            }
            return keys;
        }

        private void RefreshView()
        {
            IEnumerable<AdoRow> rows = _store.Rows.Where(r => !r.Deleted);
            switch (_filter)
            {
                case string criteria:
                    AdoCriteria condition = AdoCriteria.Parse(criteria, this, "ADODB.Recordset");
                    rows = rows.Where(r => condition.Matches(r.Values));
                    break;
                case 1: // adFilterPendingRecords
                    rows = rows.Where(r => r.Status != 0);
                    break;
            }
            List<KeyValuePair<int, bool>> keys = SortKeys(_sort);
            if (keys.Count != 0)
            {
                IOrderedEnumerable<AdoRow>? ordered = null;
                foreach (KeyValuePair<int, bool> key in keys)
                {
                    int field = key.Key;
                    Func<AdoRow, object?> value = r => r.Values[field];
                    ordered = (ordered == null)
                        ? (key.Value ? rows.OrderByDescending(value, AdoCriteria.ValueComparer) : rows.OrderBy(value, AdoCriteria.ValueComparer))
                        : (key.Value ? ordered.ThenByDescending(value, AdoCriteria.ValueComparer) : ordered.ThenBy(value, AdoCriteria.ValueComparer));
                }
                rows = ordered!;
            }
            _view = rows.ToList();
            _viewVersion = _store.Version;
        }

        /// <summary>
        /// Find(Criteria, [SkipRows], [SearchDirection], [Start]) - the next record (1 adSearchForward) or the previous one (-1 adSearchBackward)
        /// that matches one criterion; none: EOF (forward) or BOF (backward), without an error
        /// </summary>
        private void FindCore(string Criteria, [Optional, DefaultParameterValue(0)] int SkipRows, [Optional, DefaultParameterValue(1)] int SearchDirection, [Optional] object? Start)
        {
            OpenStore("Find");
            CompleteEdit();
            AdoCriteria condition = AdoCriteria.Parse(Criteria ?? "", this, "ADODB.Recordset");
            int step = (SearchDirection < 0) ? -1 : 1;
            int from = AdoErrors.IsMissing(Start) || (Start == null) ? _index : StartIndex(Start);
            if ((from >= _view.Count) && (step > 0))
                throw AdoErrors.NoCurrentRecord(ErrorSource);
            for (int i = from + (SkipRows * step); (i >= 0) && (i < _view.Count); i += step)
            {
                if (condition.Matches(_view[i].Values))
                {
                    SetIndex(i);
                    return;
                }
            }
            SetIndex((step > 0) ? _view.Count : -1);
        }

        // --- Reading many records ---

        /// <summary>
        /// GetRows([Rows], [Start], [Fields]) - the values as a two-dimensional array (field, record) from the current record; the current record
        /// is the one after the last that was read then
        /// </summary>
        [DispId(1016)]
        public object GetRows([Optional, DefaultParameterValue(-1)] int Rows, [Optional] object? Start, [Optional] object? Fields)
        {
            OpenStore("GetRows");
            CompleteEdit();
            int from = AdoErrors.IsMissing(Start) || (Start == null) ? _index : StartIndex(Start);
            if ((from < 0) || (from >= _view.Count))
                throw AdoErrors.NoCurrentRecord(ErrorSource);
            List<int> fields = FieldList(Fields);
            int count = ((Rows < 0) || (from + Rows > _view.Count)) ? (_view.Count - from) : Rows;
            Array values = Array.CreateInstance(typeof(object), fields.Count, count); // a two-dimensional array, as VBScript has it
            for (int row = 0; row < count; row++)
            {
                for (int field = 0; field < fields.Count; field++)
                    values.SetValue(_view[from + row].Values[fields[field]], field, row);
            }
            SetIndex(from + count);
            return values;
        }

        private List<int> FieldList(object? fields)
        {
            object? list = AdoErrors.IsMissing(fields) ? null : AdoErrors.Unwrap(fields);
            return list switch
            {
                null => Enumerable.Range(0, _store.Fields.Count).ToList(),
                object[] names => names.Select(n => FieldIndex(n, "ADODB.Recordset")).ToList(),
                _ => new List<int> { FieldIndex(list, "ADODB.Recordset") },
            };
        }

        /// <summary>
        /// GetString([StringFormat = 2 adClipString], [NumRows], [ColumnDelimeter = TAB], [RowDelimeter = CR], [NullExpr]) - the records from the
        /// current one as text (each row ends with the row delimiter); the current record is the one after the last then
        /// </summary>
        [DispId(1062)]
        public string GetString(
            [Optional, DefaultParameterValue(2)] int StringFormat,
            [Optional, DefaultParameterValue(-1)] int NumRows,
            [Optional] object? ColumnDelimeter,
            [Optional] object? RowDelimeter,
            [Optional] object? NullExpr)
        {
            OpenStore("GetString");
            CompleteEdit();
            if ((_index < 0) || (_index >= _view.Count))
                throw AdoErrors.NoCurrentRecord(ErrorSource);
            string column = TextOr(ColumnDelimeter, "\t");
            string row = TextOr(RowDelimeter, "\r");
            string nullText = TextOr(NullExpr, "");
            int count = ((NumRows < 0) || (_index + NumRows > _view.Count)) ? (_view.Count - _index) : NumRows;
            var text = new StringBuilder();
            for (int i = 0; i < count; i++)
            {
                object?[] values = _view[_index + i].Values;
                text.Append(string.Join(column, values.Select(v => ((v == null) || (v is DBNull)) ? nullText : AdoTypes.Text(v))));
                text.Append(row);
            }
            SetIndex(_index + count);
            return text.ToString();
        }

        private static string TextOr(object? value, string defaultText)
        {
            object? text = AdoErrors.IsMissing(value) ? null : AdoErrors.Unwrap(value);
            return (text == null) ? defaultText : (Convert.ToString(text, CultureInfo.CurrentCulture) ?? "");
        }

        // --- Other recordsets ---

        /// <summary>
        /// Clone([LockType]) - a recordset on the same rows with a position of its own (changes are seen by both)
        /// </summary>
        [DispId(1034)]
        public object Clone([Optional, DefaultParameterValue(-1)] int LockType)
        {
            OpenStore("Clone");
            var clone = new ScriptonADODBRecordset(_runtimeHost)
            {
                _store = _store,
                _connection = _connection,
                _commandSource = _commandSource,
                _baseTable = _baseTable,
                _open = true,
                _cursorLocation = _cursorLocation,
                _cursorType = _cursorType,
                _lockType = (LockType >= 0) ? LockType : _lockType,
                Source = Source,
            };
            clone.RefreshView();
            return clone;
        }

        /// <summary>
        /// NextRecordset() - the recordset of the next result of the query; none: 3251 (as ADO without multiple results) / Nothing after the last
        /// </summary>
        [DispId(1052)]
        public object NextRecordset([Optional] out object RecordsAffected)
        {
            OpenStore("NextRecordset");
            RecordsAffected = 0;
            if (_commandSource == null)
                throw AdoErrors.NotSupported(ErrorSource, "Current provider does not support returning multiple recordsets from a single execution.");
            if (_nextResults.Count == 0)
                return VBScriptConstants.Nothing;
            var next = new ScriptonADODBRecordset(_runtimeHost) { _connection = _connection, _commandSource = _commandSource, Source = Source };
            next.Show(_nextResults.Dequeue());
            foreach (DbResult result in _nextResults)
                next._nextResults.Enqueue(result);
            _nextResults.Clear();
            return next;
        }

        /// <summary>
        /// Requery([Options]) - reads the rows of the query again; a recordset without a query is error 3219 (as ADO)
        /// </summary>
        private void RequeryCore([Optional, DefaultParameterValue(-1)] int Options)
        {
            OpenStore("Requery");
            if (_commandSource == null)
                throw AdoErrors.NotAllowed(ErrorSource);
            using DbCommand command = _commandSource.Connection.CreateCommand(_commandSource.CommandText, _commandSource.CommandType, _commandSource.Connection.CommandTimeout);
            foreach (KeyValuePair<string, object?> value in _commandSource.Parameters)
            {
                DbParameter parameter = command.CreateParameter();
                parameter.ParameterName = value.Key;
                parameter.Value = value.Value ?? DBNull.Value;
                command.Parameters.Add(parameter);
            }
            Load(_commandSource.Connection, command, MaxRecords, out _);
        }

        /// <summary>
        /// Resync - the values of the rows again from the database: the rows have no base table information for that (as ADO's cursor engine
        /// without a key: 0x80004005)
        /// </summary>
        private void ResyncCore([Optional, DefaultParameterValue(3)] int AffectRecords, [Optional, DefaultParameterValue(2)] int ResyncValues)
        {
            OpenStore("Resync");
            if ((_commandSource != null) && _store.Fields.Any(f => f.IsKey))
            {
                Requery(-1);
                return;
            }
            throw CustomException.AsGiven(unchecked((int)0x80004005), "Microsoft Cursor Engine", "Insufficient base table information for updating or refreshing.");
        }

        // --- Save and load ---

        /// <summary>
        /// Save([Destination], [PersistFormat]) - the fields and rows as the XML of ADO (adPersistXML; adPersistADTG is written as XML too) to a
        /// file (through the host's IHostFileSystemHostService) or to a Stream; Open reads it again
        /// </summary>
        [DispId(1057)]
        public void Save([Optional] object? Destination, [Optional, DefaultParameterValue(0)] int PersistFormat)
        {
            OpenStore("Save");
            CompleteEdit();
            string xml = AdoXml.Write(_store.Fields, _store.Rows.Where(r => !r.Deleted).Select(r => r.Values));
            object? destination = AdoErrors.IsMissing(Destination) ? null : AdoErrors.Unwrap(Destination);
            switch (destination)
            {
                case ScriptonADODBStream stream:
                    stream.WriteAllText(xml);
                    break;
                case string path when path.Length != 0:
                    if (FileSystem.FileExists(path))
                        throw new CustomException(58, ErrorSource, "File already exists");
                    using (System.IO.Stream file = FileSystem.OpenTextFileWrite(path, createIfNotExists: true, overwriteIfExists: true, append: false))
                    {
                        byte[] bytes = Encoding.UTF8.GetBytes(xml);
                        file.Write(bytes, 0, bytes.Length);
                    }
                    Source = path;
                    break;
                default:
                    throw AdoErrors.WrongArguments(ErrorSource);
            }
        }

        private void LoadXml(string xml)
        {
            AdoRowStore store = AdoXml.Read(xml);
            _store = store;
            _connection = null;
            _commandSource = null;
            _baseTable = "";
            _open = true;
            _cursorLocation = 3;
            _filter = 0;
            _sort = "";
            ResetEdit();
            RefreshView();
            SetIndex(0);
        }

        private IHostFileSystemHostService FileSystem => _runtimeHost.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;

        private bool OpenStore(string member)
        {
            _ = member;
            if (!_open)
                throw AdoErrors.Closed(ErrorSource);
            if (_viewVersion != _store.Version)
            {
                // the rows were changed through a clone: the view again, at the current row
                AdoRow? current = ((_index >= 0) && (_index < _view.Count)) ? _view[_index] : null;
                RefreshView();
                int index = (current != null) ? _view.IndexOf(current) : -1;
                if (current != null)
                {
                    _currentDeleted = index < 0;
                    _index = (index >= 0) ? index : Math.Min(_index, _view.Count);
                }
            }
            return true;
        }

        internal string FieldName(int index) => _store.Fields[index].Name;
    }

    /// <summary>
    /// The Fields collection of a Recordset: Count, Item, For Each, and Append / Delete (a disconnected recordset, before Open), Update /
    /// CancelUpdate / Resync / Refresh (as the Recordset's)
    /// </summary>
    [SourceClassName("Fields")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Item")]
    internal sealed class ScriptonADODBFields : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly ScriptonADODBRecordset _recordset;

        public ScriptonADODBFields(ScriptonADODBRecordset recordset) : base(typeof(ScriptonADODBFields))
        {
            _recordset = recordset ?? throw new ArgumentNullException(nameof(recordset));
        }

        [DispId(1)]
        public int Count => _recordset.FieldCount;

        [DispId(0)]
        [IsDefault]
        public object Item(object Index) => _recordset.GetField(Index, "ADODB.Fields");

        /// <summary>
        /// Append(Name, Type, [DefinedSize], [Attrib], [FieldValue]) - a field of a disconnected recordset (before Open: 3219 when it is open;
        /// an unknown type or a name that is there already: 3001)
        /// </summary>
        [DispId(3)]
        public void Append(string Name, int Type, [Optional, DefaultParameterValue(0)] int DefinedSize, [Optional, DefaultParameterValue(-1)] int Attrib, [Optional] object? FieldValue)
        {
            _recordset.AppendField(Name ?? "", Type, DefinedSize, (Attrib < 0) ? 0 : Attrib, FieldValue);
        }

        [DispId(4)]
        public void Delete(object Index) => _recordset.DeleteField(Index);

        [DispId(2)]
        public void Refresh() => _ = _recordset.FieldCount; // the fields are those of the recordset

        [DispId(5)]
        public void Update() => _recordset.Update(Missing.Value, Missing.Value);

        [DispId(7)]
        public void CancelUpdate() => _recordset.CancelUpdate();

        [DispId(6)]
        public void Resync([Optional, DefaultParameterValue(2)] int ResyncValues) => _recordset.Resync(1, ResyncValues);

        [DispId(-4)]
        public IEnumerator GetEnumerator() => Enumerable.Range(0, Count).Select(i => (object)_recordset.GetField(i, "ADODB.Fields")).ToList().GetEnumerator();
    }

    /// <summary>
    /// A Field of a Recordset: the value of the current record (read and write), its type and size (ADO's DataTypeEnum, as Fields.Append or the
    /// database gave it), OriginalValue / UnderlyingValue (the value before the changes), GetChunk / AppendChunk for long values
    /// </summary>
    [SourceClassName("Field")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Value")]
    internal sealed class ScriptonADODBField : ScriptonIReflectOnClrType
    {
        private readonly ScriptonADODBRecordset _recordset;
        private readonly int _index;
        private int _chunkOffset;

        public ScriptonADODBField(ScriptonADODBRecordset recordset, int index) : base(typeof(ScriptonADODBField))
        {
            _recordset = recordset ?? throw new ArgumentNullException(nameof(recordset));
            _index = index;
        }

        private AdoFieldInfo Info => _recordset.FieldInfo(_index);

        [DispId(1100)]
        public string Name => Info.Name;

        [DispId(1102)]
        public int Type => Info.Type;

        [DispId(1103)]
        public int DefinedSize => Info.DefinedSize;

        [DispId(1114)]
        public int Attributes => Info.Attributes;

        [DispId(1112)]
        public int Precision => Info.Precision;

        [DispId(1113)]
        public int NumericScale => Info.NumericScale;

        /// <summary>
        /// FieldStatusEnum: 0 adFieldOK, 0x40000 adFieldPendingChange (a changed value of the record that is edited), 0x10000
        /// adFieldPendingInsert (a new record)
        /// </summary>
        [DispId(1116)]
        public int Status => _recordset.FieldStatus(_index);

        [DispId(1115)]
        public object DataFormat { get; set; } = VBScriptConstants.Nothing;

        [DispId(500)]
        public object Properties => new ScriptonADODBProperties(new[]
        {
            new ScriptonADODBProperty("BASECOLUMNNAME", 8, Info.BaseColumnName.Length != 0 ? Info.BaseColumnName : Info.Name),
            new ScriptonADODBProperty("KEYCOLUMN", 11, Info.IsKey),
            new ScriptonADODBProperty("ISAUTOINCREMENT", 11, false),
        });

        /// <summary>
        /// The size of the value: the length of a text or of binary data, the size of the type; 0 for Null
        /// </summary>
        [DispId(1109)]
        public int ActualSize
        {
            get
            {
                object? value = _recordset.GetValue(_index);
                return value switch
                {
                    null or DBNull => 0,
                    string text => text.Length,
                    byte[] bytes => bytes.Length,
                    _ => Info.DefinedSize,
                };
            }
        }

        /// <summary>
        /// The value of the field in the current record (a database NULL is VBScript Null; a field of a new record without a value is Empty)
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public object? Value
        {
            get => _recordset.GetValue(_index);
            set => _recordset.SetValue(_index, value);
        }

        [DispId(1104)]
        public object? OriginalValue => _recordset.GetOriginalValue(_index);

        [DispId(1105)]
        public object? UnderlyingValue => _recordset.GetOriginalValue(_index);

        /// <summary>
        /// GetChunk(Length) - the next part of a long text or binary value (Null at the end); a field that is not long is error 3219
        /// </summary>
        [DispId(1108)]
        public object? GetChunk(int Length)
        {
            if ((Info.Attributes & 0x80) == 0)
                throw AdoErrors.NotAllowed("ADODB.Field");
            object? value = _recordset.GetValue(_index);
            switch (value)
            {
                case string text:
                    if (_chunkOffset >= text.Length)
                        return DBNull.Value;
                    string part = text.Substring(_chunkOffset, Math.Min(Length, text.Length - _chunkOffset));
                    _chunkOffset += part.Length;
                    return part;
                case byte[] bytes:
                    if (_chunkOffset >= bytes.Length)
                        return DBNull.Value;
                    byte[] chunk = bytes.Skip(_chunkOffset).Take(Length).ToArray();
                    _chunkOffset += chunk.Length;
                    return chunk;
                default:
                    return DBNull.Value;
            }
        }

        /// <summary>
        /// AppendChunk(Data) - adds to a long text or binary value; a field that is not long is error 3219
        /// </summary>
        [DispId(1107)]
        public void AppendChunk(object Data)
        {
            if ((Info.Attributes & 0x80) == 0)
                throw AdoErrors.NotAllowed("ADODB.Field");
            object? value = _recordset.GetValue(_index);
            object? data = AdoErrors.Unwrap(Data);
            if ((data is byte[] bytes) || AdoTypes.IsBinary(Info.Type))
                _recordset.SetValue(_index, ((value as byte[]) ?? Array.Empty<byte>()).Concat((data as byte[]) ?? Array.Empty<byte>()).ToArray());
            else
                _recordset.SetValue(_index, (((value is string text) ? text : "") + Convert.ToString(data, CultureInfo.CurrentCulture)));
        }
    }

    /// <summary>
    /// The criteria of Filter and Find: "Field op value" with = &lt;&gt; &lt; &gt; &lt;= &gt;= LIKE, values 'text', #date#, numbers or NULL,
    /// joined with AND / OR (AND first) and grouped with parentheses; text compares without case
    /// </summary>
    internal abstract class AdoCriteria
    {
        public abstract bool Matches(object?[] values);

        internal static readonly IComparer<object?> ValueComparer = Comparer<object?>.Create(Compare);

        internal static AdoCriteria Parse(string criteria, ScriptonADODBRecordset recordset, string source)
        {
            var parser = new Parser(criteria, recordset, source);
            AdoCriteria result = parser.ParseOr();
            parser.SkipSpaces();
            return parser.AtEnd ? result : throw AdoErrors.WrongArguments(source);
        }

        internal static int Compare(object? a, object? b)
        {
            bool aNull = (a == null) || (a is DBNull);
            bool bNull = (b == null) || (b is DBNull);
            if (aNull || bNull)
                return aNull.CompareTo(bNull) * -1;
            if ((a is string sa) || (b is string))
                return CultureInfo.CurrentCulture.CompareInfo.Compare(Convert.ToString(a, CultureInfo.CurrentCulture), Convert.ToString(b, CultureInfo.CurrentCulture), CompareOptions.IgnoreCase);
            if ((a is DateTime da) && (b is DateTime db))
                return da.CompareTo(db);
            try
            {
                return Convert.ToDouble(a is DateTime ad ? ad.ToOADate() : a, CultureInfo.InvariantCulture).CompareTo(Convert.ToDouble(b is DateTime bd ? bd.ToOADate() : b, CultureInfo.InvariantCulture));
            }
            catch (Exception e) when ((e is FormatException) || (e is InvalidCastException))
            {
                return CultureInfo.CurrentCulture.CompareInfo.Compare(AdoTypes.Text(a), AdoTypes.Text(b), CompareOptions.IgnoreCase);
            }
        }

        private sealed class And : AdoCriteria
        {
            private readonly AdoCriteria _left;
            private readonly AdoCriteria _right;

            public And(AdoCriteria left, AdoCriteria right)
            {
                _left = left;
                _right = right;
            }

            public override bool Matches(object?[] values) => _left.Matches(values) && _right.Matches(values);
        }

        private sealed class Or : AdoCriteria
        {
            private readonly AdoCriteria _left;
            private readonly AdoCriteria _right;

            public Or(AdoCriteria left, AdoCriteria right)
            {
                _left = left;
                _right = right;
            }

            public override bool Matches(object?[] values) => _left.Matches(values) || _right.Matches(values);
        }

        private sealed class Comparison : AdoCriteria
        {
            private readonly int _field;
            private readonly string _operator;
            private readonly object? _value;

            public Comparison(int field, string op, object? value)
            {
                _field = field;
                _operator = op;
                _value = value;
            }

            public override bool Matches(object?[] values)
            {
                object? value = values[_field];
                bool isNull = (value == null) || (value is DBNull);
                if (_value is DBNull)
                    return (_operator == "=") ? isNull : (_operator == "<>") && !isNull;
                if (isNull)
                    return false;
                if (_operator == "LIKE")
                    return Like(AdoTypes.Text(value), Convert.ToString(_value, CultureInfo.CurrentCulture) ?? "");
                int comparison = Compare(value, _value);
                return _operator switch
                {
                    "=" => comparison == 0,
                    "<>" => comparison != 0,
                    "<" => comparison < 0,
                    ">" => comparison > 0,
                    "<=" => comparison <= 0,
                    _ => comparison >= 0,
                };
            }

            private static bool Like(string text, string pattern)
            {
                string regex = "^" + System.Text.RegularExpressions.Regex.Escape(pattern).Replace(@"\*", ".*").Replace("%", ".*").Replace("_", ".") + "$";
                return System.Text.RegularExpressions.Regex.IsMatch(text, regex, System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.Singleline);
            }
        }

        private sealed class Parser
        {
            private readonly string _text;
            private readonly ScriptonADODBRecordset _recordset;
            private readonly string _source;
            private int _position;

            public Parser(string text, ScriptonADODBRecordset recordset, string source)
            {
                _text = text ?? "";
                _recordset = recordset;
                _source = source;
            }

            public bool AtEnd => _position >= _text.Length;

            public void SkipSpaces()
            {
                while (!AtEnd && char.IsWhiteSpace(_text[_position]))
                    _position++;
            }

            private bool Keyword(string word)
            {
                SkipSpaces();
                if ((_position + word.Length <= _text.Length) && string.Compare(_text, _position, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) == 0
                    && ((_position + word.Length == _text.Length) || !char.IsLetterOrDigit(_text[_position + word.Length])))
                {
                    _position += word.Length;
                    return true;
                }
                return false;
            }

            public AdoCriteria ParseOr()
            {
                AdoCriteria left = ParseAnd();
                while (Keyword("OR"))
                    left = new Or(left, ParseAnd());
                return left;
            }

            private AdoCriteria ParseAnd()
            {
                AdoCriteria left = ParseClause();
                while (Keyword("AND"))
                    left = new And(left, ParseClause());
                return left;
            }

            private AdoCriteria ParseClause()
            {
                SkipSpaces();
                if (!AtEnd && (_text[_position] == '('))
                {
                    _position++;
                    AdoCriteria inner = ParseOr();
                    SkipSpaces();
                    if (AtEnd || (_text[_position] != ')'))
                        throw AdoErrors.WrongArguments(_source);
                    _position++;
                    return inner;
                }
                string name = ParseName();
                int field;
                try
                {
                    field = _recordset.FieldIndex(name, _source);
                }
                catch (CustomException)
                {
                    throw AdoErrors.WrongArguments(_source);
                }
                string op = ParseOperator();
                return new Comparison(field, op, ParseValue());
            }

            private string ParseName()
            {
                SkipSpaces();
                if (!AtEnd && (_text[_position] == '['))
                {
                    int end = _text.IndexOf(']', _position);
                    if (end < 0)
                        throw AdoErrors.WrongArguments(_source);
                    string bracketed = _text.Substring(_position + 1, end - _position - 1);
                    _position = end + 1;
                    return bracketed;
                }
                int start = _position;
                while (!AtEnd && (char.IsLetterOrDigit(_text[_position]) || (_text[_position] == '_')))
                    _position++;
                return (_position > start) ? _text.Substring(start, _position - start) : throw AdoErrors.WrongArguments(_source);
            }

            private string ParseOperator()
            {
                SkipSpaces();
                foreach (string op in new[] { "<=", ">=", "<>", "=", "<", ">" })
                {
                    if (string.CompareOrdinal(_text, _position, op, 0, op.Length) == 0)
                    {
                        _position += op.Length;
                        return op;
                    }
                }
                return Keyword("LIKE") ? "LIKE" : throw AdoErrors.WrongArguments(_source);
            }

            private object? ParseValue()
            {
                SkipSpaces();
                if (AtEnd)
                    throw AdoErrors.WrongArguments(_source);
                char first = _text[_position];
                if ((first == '\'') || (first == '#'))
                {
                    var value = new StringBuilder();
                    _position++;
                    while (true)
                    {
                        if (AtEnd)
                            throw AdoErrors.WrongArguments(_source);
                        char c = _text[_position++];
                        if (c == first)
                        {
                            if (!AtEnd && (_text[_position] == first) && (first == '\''))
                            {
                                value.Append(c);
                                _position++;
                                continue;
                            }
                            break;
                        }
                        value.Append(c);
                    }
                    if (first == '#')
                        return DateTime.Parse(value.ToString(), CultureInfo.CurrentCulture);
                    return value.ToString();
                }
                if (Keyword("NULL"))
                    return DBNull.Value;
                int start = _position;
                while (!AtEnd && (char.IsDigit(_text[_position]) || (_text[_position] == '.') || (_text[_position] == '-') || (_text[_position] == '+') || (_text[_position] == 'E') || (_text[_position] == 'e')))
                    _position++;
                string number = _text.Substring(start, _position - start);
                return double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) ? parsed : throw AdoErrors.WrongArguments(_source);
            }
        }
    }

    /// <summary>
    /// The XML of ADO's persistence (adPersistXML): the schema of the rows (s:Schema) and the rows (rs:data / z:row) - written by Recordset.Save,
    /// read by Recordset.Open (also files that Windows ADO saved as XML)
    /// </summary>
    internal static class AdoXml
    {
        private const string SchemaNamespace = "uuid:BDC6E3F0-6DA3-11d1-A2A3-00AA00C14882";
        private const string DataTypeNamespace = "uuid:C2F41010-65B3-11d1-A29F-00AA00C14882";
        private const string RowsetNamespace = "urn:schemas-microsoft-com:rowset";
        private const string RowNamespace = "#RowsetSchema";

        internal static string Write(IReadOnlyList<AdoFieldInfo> fields, IEnumerable<object?[]> rows)
        {
            var xml = new StringBuilder();
            xml.Append("<xml xmlns:s='").Append(SchemaNamespace).Append("'\r\n\txmlns:dt='").Append(DataTypeNamespace).Append("'\r\n\txmlns:rs='").Append(RowsetNamespace)
                .Append("'\r\n\txmlns:z='").Append(RowNamespace).Append("'>\r\n<s:Schema id='RowsetSchema'>\r\n\t<s:ElementType name='row' content='eltOnly' rs:updatable='true'>\r\n");
            for (int i = 0; i < fields.Count; i++)
            {
                AdoFieldInfo field = fields[i];
                xml.Append("\t\t<s:AttributeType name='").Append(Attribute(XmlName(field.Name))).Append("' rs:number='").Append(i + 1)
                    .Append(field.Name != XmlName(field.Name) ? "' rs:name='" + Attribute(field.Name) : "").Append("' rs:write='true'>\r\n");
                xml.Append("\t\t\t<s:datatype dt:type='").Append(XmlType(field.Type)).Append('\'');
                string? dbType = DbType(field.Type);
                if (dbType != null)
                    xml.Append(" rs:dbtype='").Append(dbType).Append('\'');
                xml.Append(" dt:maxLength='").Append(field.DefinedSize).Append("' rs:precision='").Append(field.Precision).Append('\'');
                if (AdoTypes.IsFixedLength(field.Type))
                    xml.Append(" rs:fixedlength='true'");
                xml.Append(" rs:maybenull='").Append(((field.Attributes & 0x60) != 0) ? "true" : "false").Append("'/>\r\n\t\t</s:AttributeType>\r\n");
            }
            xml.Append("\t\t<s:extends type='rs:rowbase'/>\r\n\t</s:ElementType>\r\n</s:Schema>\r\n<rs:data>\r\n");
            foreach (object?[] row in rows)
            {
                xml.Append("\t<z:row");
                for (int i = 0; i < fields.Count; i++)
                {
                    object? value = row[i];
                    if ((value == null) || (value is DBNull))
                        continue;
                    xml.Append(' ').Append(XmlName(fields[i].Name)).Append("='").Append(Attribute(ValueText(value))).Append('\'');
                }
                xml.Append("/>\r\n");
            }
            xml.Append("</rs:data>\r\n</xml>");
            return xml.ToString();
        }

        internal static AdoRowStore Read(string xml)
        {
            var document = new System.Xml.XmlDocument { XmlResolver = null };
            try
            {
                using var reader = System.Xml.XmlReader.Create(new System.IO.StringReader(xml ?? ""), new System.Xml.XmlReaderSettings { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null });
                document.Load(reader);
            }
            catch (System.Xml.XmlException)
            {
                throw CustomException.AsGiven(unchecked((int)0x80004005), "Microsoft Persistence Provider", "Recordset cannot be created. Source XML is incomplete or invalid.");
            }
            var names = new System.Xml.XmlNamespaceManager(document.NameTable);
            names.AddNamespace("s", SchemaNamespace);
            names.AddNamespace("dt", DataTypeNamespace);
            names.AddNamespace("rs", RowsetNamespace);
            names.AddNamespace("z", RowNamespace);
            var store = new AdoRowStore();
            var xmlNames = new List<string>();
            foreach (System.Xml.XmlElement attribute in document.SelectNodes("//s:ElementType[@name='row']/s:AttributeType", names)!.OfType<System.Xml.XmlElement>())
            {
                var datatype = attribute.SelectSingleNode("s:datatype", names) as System.Xml.XmlElement;
                string xmlName = attribute.GetAttribute("name");
                string name = attribute.HasAttribute("name", RowsetNamespace) ? attribute.GetAttribute("name", RowsetNamespace) : xmlName;
                string type = datatype?.GetAttribute("type", DataTypeNamespace) ?? "string";
                string dbType = datatype?.GetAttribute("dbtype", RowsetNamespace) ?? "";
                int size = int.TryParse(datatype?.GetAttribute("maxLength", DataTypeNamespace), NumberStyles.Integer, CultureInfo.InvariantCulture, out int maxLength) ? maxLength : 0;
                bool mayBeNull = (datatype?.GetAttribute("maybenull", RowsetNamespace) ?? "") != "false";
                int adoType = FromXmlType(type, dbType);
                store.Fields.Add(new AdoFieldInfo(name, adoType, AdoTypes.IsFixedLength(adoType) ? 0 : size, mayBeNull ? 0x20 : 0));
                xmlNames.Add(xmlName);
            }
            foreach (System.Xml.XmlElement row in document.SelectNodes("//rs:data/z:row | //rs:data/rs:insert/z:row", names)!.OfType<System.Xml.XmlElement>())
            {
                var values = new object?[store.Fields.Count];
                for (int i = 0; i < values.Length; i++)
                    values[i] = row.HasAttribute(xmlNames[i]) ? FromText(store.Fields[i].Type, row.GetAttribute(xmlNames[i])) : DBNull.Value;
                store.AddRow(values);
            }
            return store;
        }

        private static string XmlName(string name) => System.Xml.XmlConvert.EncodeLocalName(name);

        private static string Attribute(string text) => text.Replace("&", "&amp;").Replace("'", "&apos;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\r", "&#xd;").Replace("\n", "&#xa;");

        private static string XmlType(int type) => type switch
        {
            2 => "i2",
            3 => "int",
            16 => "i1",
            17 => "ui1",
            18 => "ui2",
            19 => "ui4",
            20 => "i8",
            21 => "ui8",
            4 => "r4",
            5 => "float",
            6 => "i8",
            14 or 131 or 139 => "number",
            11 => "boolean",
            7 or 133 or 134 or 135 or 64 => "dateTime",
            72 => "uuid",
            128 or 204 or 205 => "bin.hex",
            _ => "string",
        };

        private static string? DbType(int type) => type switch
        {
            6 => "currency",
            131 or 139 => "numeric",
            14 => "decimal",
            7 => "variantdate",
            129 or 200 or 201 => "str",
            _ => null,
        };

        private static int FromXmlType(string type, string dbType) => type switch
        {
            "i2" => 2,
            "int" or "i4" => 3,
            "i1" => 16,
            "ui1" => 17,
            "ui2" => 18,
            "ui4" => 19,
            "i8" => (dbType == "currency") ? 6 : 20,
            "ui8" => 21,
            "r4" => 4,
            "float" or "r8" => 5,
            "number" => (dbType == "decimal") ? 14 : 131,
            "boolean" => 11,
            "dateTime" or "date" or "time" or "dateTime.tz" => (dbType == "variantdate") ? 7 : 135,
            "uuid" => 72,
            "bin.hex" or "bin.base64" => 205,
            _ => (dbType == "str") ? 200 : 202,
        };

        private static string ValueText(object value) => value switch
        {
            bool b => b ? "True" : "False",
            DateTime date => date.ToString("yyyy-MM-dd'T'HH:mm:ss", CultureInfo.InvariantCulture),
            byte[] bytes => string.Concat(bytes.Select(x => x.ToString("x2", CultureInfo.InvariantCulture))),
            IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture),
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? "",
        };

        private static object? FromText(int type, string text)
        {
            CultureInfo culture = CultureInfo.InvariantCulture;
            switch (type)
            {
                case 2: return short.Parse(text, culture);
                case 3: return int.Parse(text, culture);
                case 16: case 17: return byte.Parse(text, culture);
                case 18: return int.Parse(text, culture);
                case 19: case 20: case 21: case 14: case 131: case 139: return decimal.Parse(text, NumberStyles.Float, culture);
                case 6: return Math.Round(decimal.Parse(text, NumberStyles.Float, culture), 4);
                case 4: return float.Parse(text, NumberStyles.Float, culture);
                case 5: return double.Parse(text, NumberStyles.Float, culture);
                case 11: return text.Equals("true", StringComparison.OrdinalIgnoreCase) || (text == "1");
                case 7: case 133: case 134: case 135: case 64: return DateTime.Parse(text, culture, DateTimeStyles.RoundtripKind);
                case 128: case 204: case 205:
                    return Enumerable.Range(0, text.Length / 2).Select(i => Convert.ToByte(text.Substring(i * 2, 2), 16)).ToArray();
                default: return text;
            }
        }
    }
}
