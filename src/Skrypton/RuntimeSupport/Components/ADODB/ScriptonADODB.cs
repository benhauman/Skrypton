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
using System.Transactions;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in ADODB.Connection. Connections are created by the host's IHostDatabaseConnectionFactoryHostService (there is no default).
    /// As ADO (verified with cscript): the errors of a closed connection (3704) and of a provider that cannot be found (3706), the settings that
    /// can only be changed while it is closed (3705), Errors with the error of the provider.
    /// </summary>
    [SourceClassName("Connection")] // TypeName(CreateObject("ADODB.Connection"))
    [DefaultMember("ConnectionString")] // "cmd.ActiveConnection = cn" (without Set) is the connection string, as with ADO (issue #177)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [PropertyCallStatementError(450)] // a property as a call statement ("rs.EOF") is 450 in ADO, not 438 (verified with cscript - issue #422 T5)
    internal sealed class ScriptonADODBConnection : ScriptonIReflectOnClrType, IScriptEventSource
    {
        public const string ProgId = "ADODB.Connection";

        private const string Source = "ADODB.Connection";

        private readonly IRuntimeHost _runtimeHost;
        private readonly ScriptonADODBErrors _errors = new ScriptonADODBErrors();
        private DbConnection? _connection;
        private DbTransaction? _transaction;
        private int _cursorLocation = 2;
        private int _mode;
        private int _isolationLevel = 0x1000;
        private string _provider = "MSDASQL";

        public ScriptonADODBConnection(IRuntimeHost runtimeHost) : base(typeof(ScriptonADODBConnection))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
        }

        [DispId(0)]
        [IsDefault]
        public string ConnectionString { get; set; } = "";

        [DispId(2)]
        public int CommandTimeout { get; set; } = 30;

        [DispId(3)]
        public int ConnectionTimeout { get; set; } = 15;

        /// <summary>
        /// 0 (adStateClosed) or 1 (adStateOpen)
        /// </summary>
        [DispId(18)]
        public int State => ((_connection != null) && (_connection.State != ConnectionState.Closed)) ? 1 : 0;

        /// <summary>
        /// The version of ADO (as Windows 10 / 11 report it)
        /// </summary>
        [DispId(4)]
        public string Version { get; } = "10.0";

        [DispId(14)]
        public int Attributes { get; set; }

        [DispId(15)]
        public int CursorLocation
        {
            get => _cursorLocation;
            set => _cursorLocation = value;
        }

        /// <summary>
        /// The database of the open connection (3704 while it is closed, as ADO)
        /// </summary>
        [DispId(12)]
        public string DefaultDatabase
        {
            get => OpenConnection("DefaultDatabase").Database ?? "";
            set
            {
                OpenConnection("DefaultDatabase").ChangeDatabase(value ?? "");
            }
        }

        /// <summary>
        /// IsolationLevelEnum (0x1000 adXactReadCommitted by default); BeginTrans uses it
        /// </summary>
        [DispId(13)]
        public int IsolationLevel
        {
            get => _isolationLevel;
            set => _isolationLevel = value;
        }

        /// <summary>
        /// ConnectModeEnum; it can only be set while the connection is closed (3705)
        /// </summary>
        [DispId(16)]
        public int Mode
        {
            get => _mode;
            set => _mode = (State == 1) ? throw AdoErrors.IsOpen(Source) : value;
        }

        /// <summary>
        /// The provider (of the connection string, MSDASQL by default); it can only be set while the connection is closed (3705)
        /// </summary>
        [DispId(17)]
        public string Provider
        {
            get => _provider;
            set => _provider = (State == 1) ? throw AdoErrors.IsOpen(Source) : (value ?? "");
        }

        [DispId(11)]
        public object Errors => _errors;

        [DispId(500)]
        public object Properties => new ScriptonADODBProperties(new[]
        {
            new ScriptonADODBProperty("Data Source", 8, _connection?.DataSource ?? ""),
            new ScriptonADODBProperty("Initial Catalog", 8, _connection?.Database ?? ""),
            new ScriptonADODBProperty("Connect Timeout", 3, ConnectionTimeout),
            new ScriptonADODBProperty("Provider Name", 8, _provider),
            new ScriptonADODBProperty("DBMS Version", 8, (State == 1) ? (_connection!.ServerVersion ?? "") : ""),
        }.Concat(IsAdsDsoObject ? AdsiProperties : Enumerable.Empty<ScriptonADODBProperty>()));

        // ADsDSOObject: the properties of the provider (User ID, Password, Encrypt Password, ADSI Flag), kept until the connection is opened
        private List<ScriptonADODBProperty>? _adsiProperties;

        private List<ScriptonADODBProperty> AdsiProperties => _adsiProperties ??= AdsDsoObjectProvider.ConnectionProperties();

        /// <summary>
        /// The connection is one of the provider of ADSI (ADsDSOObject): the queries of the directory
        /// </summary>
        internal bool IsAdsDsoObject => AdsDsoObjectProvider.Is(_provider);

        /// <summary>
        /// An error of the provider of a statement, in Errors (as ADO)
        /// </summary>
        internal void ReportError(ScriptonADODBError error) => _errors.Add(error);

        // --- Events (WScript.CreateObject("ADODB.Connection", "Prefix_")), as Windows ADO raises them ---

        private Action<string, object?[]>? _events;

        void IScriptEventSource.ConnectEvents(Action<string, object?[]> raise) => _events = raise;

        // as Windows: WScript.ConnectObject cannot connect ADO objects (0x80020009), only WScript.CreateObject(ProgID, Prefix)
        bool IScriptEventSource.ProvidesClassInfo => false;

        private void Raise(string name, params object?[] arguments) => _events?.Invoke(name, arguments);

        /// <summary>
        /// WillExecute before a statement of Execute, Command.Execute or Recordset.Open (adStatusOK)
        /// </summary>
        internal void RaiseWillExecute(string source, int cursorType, int lockType, int options, object? command, object? recordset)
        {
            Raise("WillExecute", source, cursorType, lockType, options, 1, command ?? VBScriptConstants.Nothing, recordset ?? VBScriptConstants.Nothing, this);
        }

        /// <summary>
        /// ExecuteComplete after it (the number of the records that it changed, the Recordset)
        /// </summary>
        internal void RaiseExecuteComplete(int recordsAffected, object? command, object? recordset)
        {
            Raise("ExecuteComplete", recordsAffected, VBScriptConstants.Nothing, 1, command ?? VBScriptConstants.Nothing, recordset ?? VBScriptConstants.Nothing, this);
        }

        /// <summary>
        /// The type of the connection that the host created (the write-back of a Recordset chooses the parameters of its statements by it)
        /// </summary>
        internal string ProviderTypeName => _connection?.GetType().Name ?? "";

        [DispId(10)]
        public void Open(
            [Optional, DefaultParameterValue("")] string? ConnectionString,
            [Optional, DefaultParameterValue("")] string? UserID,
            [Optional, DefaultParameterValue("")] string? Password,
            [Optional, DefaultParameterValue(-1)] int Options)
        {
            if (State == 1)
                throw AdoErrors.IsOpen(Source);
            if (!string.IsNullOrEmpty(ConnectionString))
                this.ConnectionString = ConnectionString!;
            if (string.IsNullOrWhiteSpace(this.ConnectionString) && !IsAdsDsoObject)
                throw AdoErrors.ProviderNotFound(Source);
            System.Text.RegularExpressions.Match provider = System.Text.RegularExpressions.Regex.Match(this.ConnectionString, @"(?:^|;)\s*Provider\s*=\s*(?<name>[^;]+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (provider.Success)
                _provider = provider.Groups["name"].Value.Trim();
            // ADsDSOObject: "Active Directory Provider" (the usual argument of Open) is no connection string but the Data Source; the host's
            // OLE DB gets the provider and the credentials, ADO reports the connection string of the provider after Open
            string hostConnectionString = this.ConnectionString;
            string? adsiDataSource = null;
            if (IsAdsDsoObject)
            {
                adsiDataSource = this.ConnectionString.Contains('=') ? null : this.ConnectionString.Trim();
                hostConnectionString = AdsDsoObjectProvider.HostConnectionString(AdsiProperties, UserID, Password);
            }

            Raise("WillConnect", this.ConnectionString, UserID ?? "", Password ?? "", Options, 1, this);
            IHostDatabaseConnectionFactoryHostService factory = _runtimeHost.TryGetRuntimeHostService<IHostDatabaseConnectionFactoryHostService>()
                ?? throw new InvalidOperationException($"ADODB.Connection.Open: opening database connections requires the host to register an {nameof(IHostDatabaseConnectionFactoryHostService)}");
            // Windows ADO knows nothing of System.Transactions: the connection is opened outside of the host's ambient transaction (a
            // TransactionScope), so that it does not enlist in it - BeginTrans / CommitTrans / RollbackTrans are local transactions of the
            // connection (issue #99)
            DbConnection connection;
            try
            {
                using (new TransactionScope(TransactionScopeOption.Suppress))
                {
                    connection = factory.CreateAndOpenDatabaseConnectionString(hostConnectionString, IsAdsDsoObject ? "" : (UserID ?? ""), IsAdsDsoObject ? "" : (Password ?? ""))
                        ?? throw new InvalidOperationException($"ADODB.Connection.Open: the {nameof(IHostDatabaseConnectionFactoryHostService)} did not return a connection");
                    if (connection.State == ConnectionState.Closed)
                        connection.Open();
                }
            }
            catch (InvalidOperationException)
            {
                // the host could not create a connection of the provider (eg. OLE DB: "the provider is not registered"): 3706, as ADO
                // (ADO does not add it to Errors)
                throw AdoErrors.ProviderNotFound(Source);
            }
            catch (Exception e) when ((e is DbException) || (e is ArgumentException))
            {
                _errors.Add(e);
                Raise("ConnectComplete", _errors.Item(0), 2, this); // adStatusErrorsOccurred
                throw;
            }
            _errors.Clear();
            _connection = connection;
            if (IsAdsDsoObject)
                this.ConnectionString = AdsDsoObjectProvider.ReportedConnectionString(AdsiProperties, adsiDataSource, UserID);
            if (factory is IHostDatabaseInfoMessages infoMessages)
            {
                // the informational messages of the database (PRINT ..): the InfoMessage event, with an Error of the message
                infoMessages.ObserveInfoMessages(connection, (text, nativeError) => Raise("InfoMessage", new ScriptonADODBError(0, text ?? "", "", nativeError), 1, this));
            }
            Raise("ConnectComplete", VBScriptConstants.Nothing, 1, this);
        }

        [DispId(5)]
        public void Close()
        {
            if (State == 0)
                throw AdoErrors.Closed(Source);
            _transaction?.Dispose();
            _transaction = null;
            _connection!.Dispose();
            _connection = null;
            Raise("Disconnect", 1, this);
        }

        /// <summary>
        /// Cancel - cancels the statement that runs (Execute on another thread of the host); none: nothing happens
        /// </summary>
        [DispId(21)]
        public void Cancel() => _running?.Cancel();

        private DbCommand? _running;

        /// <summary>
        /// Execute(CommandText, [RecordsAffected], [Options]) - returns a Recordset (closed if the statement returns no rows)
        /// </summary>
        [DispId(6)]
        public object Execute(
            [In, MarshalAs(UnmanagedType.BStr)] string CommandText,
            [Optional] out object RecordsAffected,
            [In, Optional, DefaultParameterValue(-1)] int Options)
        {
            using DbCommand command = CreateCommand(CommandText, IsStoredProcedure(Options) ? System.Data.CommandType.StoredProcedure : System.Data.CommandType.Text, CommandTimeout);
            _running = command;
            try
            {
                RaiseWillExecute(CommandText, -1, -1, Options, null, null);
                ScriptonADODBRecordset recordset = ScriptonADODBRecordset.FromCommand(_runtimeHost, this, command, out int recordsAffected);
                RaiseExecuteComplete(recordsAffected, null, recordset);
                RecordsAffected = recordsAffected;
                return recordset;
            }
            finally
            {
                _running = null;
            }
        }

        /// <summary>
        /// BeginTrans - a transaction of the connection (with IsolationLevel); returns the level of nesting (1)
        /// </summary>
        [DispId(7)]
        public int BeginTrans()
        {
            DbConnection connection = OpenConnection("BeginTrans");
            if (_transaction != null)
                throw new InvalidOperationException("ADODB.Connection.BeginTrans: nested transactions are not supported");
            _transaction = connection.BeginTransaction(ToIsolationLevel(_isolationLevel));
            Raise("BeginTransComplete", 1, VBScriptConstants.Nothing, 1, this);
            return 1;
        }

        private static System.Data.IsolationLevel ToIsolationLevel(int level) => level switch
        {
            0x10 => System.Data.IsolationLevel.Chaos,
            0x100 => System.Data.IsolationLevel.ReadUncommitted,
            0x10000 => System.Data.IsolationLevel.RepeatableRead,
            0x100000 => System.Data.IsolationLevel.Serializable,
            _ => System.Data.IsolationLevel.ReadCommitted,
        };

        [DispId(8)]
        public void CommitTrans()
        {
            OpenConnection("CommitTrans");
            (_transaction ?? throw new InvalidOperationException("ADODB.Connection.CommitTrans: there is no transaction")).Commit();
            _transaction.Dispose();
            _transaction = null;
            Raise("CommitTransComplete", VBScriptConstants.Nothing, 1, this);
        }

        [DispId(9)]
        public void RollbackTrans()
        {
            OpenConnection("RollbackTrans");
            (_transaction ?? throw new InvalidOperationException("ADODB.Connection.RollbackTrans: there is no transaction")).Rollback();
            _transaction.Dispose();
            _transaction = null;
            Raise("RollbackTransComplete", VBScriptConstants.Nothing, 1, this);
        }

        /// <summary>
        /// OpenSchema(QueryType, [Criteria]) - information of the database as a Recordset: 20 adSchemaTables, 4 adSchemaColumns, 1 adSchemaCatalogs
        /// .. through DbConnection.GetSchema (the columns that the provider has)
        /// </summary>
        [DispId(19)]
        public object OpenSchema(int Schema, [Optional] object? Restrictions, [Optional] object? SchemaID)
        {
            DbConnection connection = OpenConnection("OpenSchema");
            string collection = Schema switch
            {
                1 => "Catalogs",
                4 => "Columns",
                12 => "Indexes",
                16 => "Procedures",
                20 => "Tables",
                23 => "Views",
                _ => throw AdoErrors.NotSupported(Source, "Object or provider is not capable of performing requested operation."),
            };
            string?[]? restrictions = (AdoErrors.Unwrap(Restrictions) is object[] values) ? values.Select(v => (v == null) || (v is DBNull) || AdoErrors.IsMissing(v) ? null : Convert.ToString(v, CultureInfo.InvariantCulture)).ToArray() : null;
            DataTable table = (restrictions == null) ? connection.GetSchema(collection) : connection.GetSchema(collection, restrictions);
            var recordset = new ScriptonADODBRecordset(_runtimeHost);
            foreach (DataColumn column in table.Columns)
                recordset.AppendField(column.ColumnName, AdoTypes.FromClrType(column.DataType), 0, 0x20, null);
            recordset.Open(Missing.Value, Missing.Value, -1, 3, -1);
            foreach (DataRow row in table.Rows)
            {
                recordset.AddNew(Missing.Value, Missing.Value);
                for (int i = 0; i < table.Columns.Count; i++)
                    recordset.SetValue(i, AdoTypes.FromDatabase(row[i]));
                recordset.Update(Missing.Value, Missing.Value);
            }
            if (recordset.RecordCount > 0)
                recordset.MoveFirst();
            return recordset;
        }

        /// <summary>
        /// Do the Options of Execute / Open say adCmdStoredProc (4) - not with -1 (adOptionUnspecified, the default), which has all bits set
        /// </summary>
        internal static bool IsStoredProcedure(int options) => (options != -1) && ((options & 4) == 4);

        internal DbCommand CreateCommand(string commandText, System.Data.CommandType commandType, int commandTimeout)
        {
            DbConnection connection = OpenConnection("Execute");
            if (string.IsNullOrWhiteSpace(commandText))
                throw new ArgumentException("ADODB: a command text is required", nameof(commandText));
            DbCommand command = connection.CreateCommand();
#pragma warning disable CA2100 // The SQL is the script's own command text (as with ADO); the host controls which database it reaches
            command.CommandText = commandText;
#pragma warning restore CA2100
            command.CommandType = commandType;
            if (commandTimeout > 0)
                command.CommandTimeout = commandTimeout;
            command.Transaction = _transaction;
            return command;
        }

        private DbConnection OpenConnection(string member)
        {
            _ = member;
            return (State == 1) ? _connection! : throw AdoErrors.Closed(Source);
        }
    }

    /// <summary>
    /// The built-in ADODB.Command
    /// </summary>
    [SourceClassName("Command")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Parameters")]
    [PropertyCallStatementError(450)] // a property as a call statement ("rs.EOF") is 450 in ADO, not 438 (verified with cscript - issue #422 T5)
    internal sealed class ScriptonADODBCommand : ScriptonIReflectOnClrType
    {
        public const string ProgId = "ADODB.Command";

        private const string Source = "ADODB.Command";

        private readonly IRuntimeHost _runtimeHost;
        private readonly ScriptonADODBParameters _parameters;
        private int _commandType = 8; // adCmdUnknown, as ADO

        public ScriptonADODBCommand(IRuntimeHost runtimeHost) : base(typeof(ScriptonADODBCommand))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
            _parameters = new ScriptonADODBParameters();
        }

        private object? _activeConnection;

        /// <summary>
        /// The ADODB.Connection of the command: Set cmd.ActiveConnection = conn shares the connection, a connection string (also "cmd.ActiveConnection
        /// = conn" without Set, the default member of the connection) opens a new connection from it, as ADO does (issue #177)
        /// </summary>
        [DispId(1)]
        public object? ActiveConnection
        {
            get => _activeConnection ?? VBScriptConstants.Nothing;
            set
            {
                object? connection = AdoErrors.Unwrap(value);
                if (connection is string connectionString)
                {
                    var opened = new ScriptonADODBConnection(_runtimeHost);
                    opened.Open(connectionString, "", "", -1);
                    connection = opened;
                }
                _activeConnection = connection;
            }
        }

        [DispId(2)]
        public string CommandText { get; set; } = "";

        [DispId(3)]
        public int CommandTimeout { get; set; } = 30;

        /// <summary>
        /// 1 adCmdText, 2 adCmdTable, 4 adCmdStoredProc, 8 adCmdUnknown (the default) ..; other values are error 3001 (as ADO)
        /// </summary>
        [DispId(7)]
        public int CommandType
        {
            get => _commandType;
            set => _commandType = (value is 1 or 2 or 4 or 8 or 256 or 512) ? value : throw AdoErrors.WrongArguments(Source);
        }

        [DispId(8)]
        public string Name { get; set; } = "";

        [DispId(4)]
        public bool Prepared { get; set; }

        [DispId(13)]
        public bool NamedParameters { get; set; }

        /// <summary>
        /// The dialect of a CommandStream (DBGUID_DEFAULT)
        /// </summary>
        [DispId(12)]
        public string Dialect { get; set; } = "{C8B521FB-5CF3-11CE-ADE5-00AA0044773D}";

        /// <summary>
        /// A Stream with the command text (used instead of CommandText when it is set)
        /// </summary>
        [DispId(11)]
        public object CommandStream { get; set; } = VBScriptConstants.Nothing;

        /// <summary>
        /// 0 (adStateClosed), 4 (adStateExecuting) while Execute runs
        /// </summary>
        [DispId(9)]
        public int State => (_running != null) ? 4 : 0;

        private DbCommand? _running;

        // the search properties of a command of ADsDSOObject (Page Size, SearchScope ..), kept for the command
        private List<ScriptonADODBProperty>? _adsiProperties;

        /// <summary>
        /// Command Time Out, Preserve on Abort; with a connection of ADsDSOObject also the search properties of ADSI (Page Size, SearchScope,
        /// Timeout, Sort On ..; without such a connection Properties("Page Size") is 3265, as ADO)
        /// </summary>
        [DispId(500)]
        public object Properties => new ScriptonADODBProperties(new[]
        {
            new ScriptonADODBProperty("Command Time Out", 3, CommandTimeout),
            new ScriptonADODBProperty("Preserve on Abort", 11, false),
        }.Concat(((_activeConnection is ScriptonADODBConnection connection) && connection.IsAdsDsoObject)
            ? (_adsiProperties ??= AdsDsoObjectProvider.CommandProperties())
            : Enumerable.Empty<ScriptonADODBProperty>()));

        [DispId(0)]
        public object Parameters() => _parameters;

        [DispId(0)]
        [IsDefault]
        public object Parameters(object Index) => _parameters.Item(Index);

        /// <summary>
        /// Cancel - cancels the command that runs (Execute on another thread of the host); none: nothing happens
        /// </summary>
        [DispId(10)]
        public void Cancel() => _running?.Cancel();

        [DispId(6)]
#pragma warning disable CA1822 // Bound by name from scripts, so it must be an instance member
        public object CreateParameter(
            [Optional, DefaultParameterValue("")] string? Name,
            [Optional, DefaultParameterValue(0)] int Type,
            [Optional, DefaultParameterValue(1)] int Direction,
            [Optional, DefaultParameterValue(0)] int Size,
            [Optional, DefaultParameterValue(null)] object? Value)
        {
            return new ScriptonADODBParameter { Name = Name ?? "", Type = Type, Direction = Direction, Size = Size, Value = Value };
        }
#pragma warning restore CA1822

        /// <summary>
        /// Execute([RecordsAffected], [Parameters], [Options]) - Parameters may be an array of values for the input parameters, in order
        /// </summary>
        [DispId(5)]
        public object Execute([Optional] out object RecordsAffected, [Optional] object? Parameters, [Optional, DefaultParameterValue(-1)] int Options)
        {
            ScriptonADODBConnection connection = AdoErrors.Unwrap(_activeConnection) switch
            {
                ScriptonADODBConnection existing when existing.State == 1 => existing,
                _ => throw AdoErrors.ConnectionInvalid(Source),
            };

            if (AdoErrors.Unwrap(Parameters) is object[] values)
            {
                for (int i = 0; (i < values.Length) && (i < _parameters.Count); i++)
                    _parameters.GetParameter(i).Value = values[i];
            }

            string commandText = (AdoErrors.Unwrap(CommandStream) is ScriptonADODBStream stream) ? stream.ReadAllText() : CommandText;
            System.Data.CommandType commandType = System.Data.CommandType.Text;
            if ((CommandType == 4) || ScriptonADODBConnection.IsStoredProcedure(Options))
                commandType = System.Data.CommandType.StoredProcedure;
            else if (CommandType == 2)
                commandText = "SELECT * FROM " + commandText; // adCmdTable: the rows of the table
            using DbCommand command = connection.CreateCommand(commandText, commandType, CommandTimeout);
            var dbParameters = new List<KeyValuePair<ScriptonADODBParameter, DbParameter>>();
            foreach (ScriptonADODBParameter parameter in _parameters)
            {
                DbParameter dbParameter = command.CreateParameter();
                parameter.ApplyTo(dbParameter);
                command.Parameters.Add(dbParameter);
                dbParameters.Add(new KeyValuePair<ScriptonADODBParameter, DbParameter>(parameter, dbParameter));
            }

            ScriptonADODBRecordset recordset;
            int recordsAffected;
            _running = command;
            try
            {
                connection.RaiseWillExecute(commandText, -1, -1, Options, this, null);
                recordset = ScriptonADODBRecordset.FromCommand(_runtimeHost, connection, command, out recordsAffected);
                connection.RaiseExecuteComplete(recordsAffected, this, recordset);
            }
            finally
            {
                _running = null;
            }
            foreach (KeyValuePair<ScriptonADODBParameter, DbParameter> parameter in dbParameters.Where(p => p.Key.Direction != 1))
                parameter.Key.Value = parameter.Value.Value; // output / return values
            RecordsAffected = recordsAffected;
            return recordset;
        }
    }

    [SourceClassName("Parameters")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Item")]
    internal sealed class ScriptonADODBParameters : ScriptonIReflectOnClrType, IEnumerable
    {
        private readonly List<ScriptonADODBParameter> _parameters = new List<ScriptonADODBParameter>();

        public ScriptonADODBParameters() : base(typeof(ScriptonADODBParameters))
        {
        }

        [DispId(1)]
        public int Count => _parameters.Count;

        [DispId(3)]
        public void Append(object Object)
        {
            _parameters.Add(AdoErrors.Unwrap(Object) as ScriptonADODBParameter ?? throw AdoErrors.WrongArguments("ADODB.Parameters"));
        }

        [DispId(4)]
        public void Delete(object Index) => _parameters.Remove((ScriptonADODBParameter)Item(Index));

        /// <summary>
        /// Refresh - the parameters that the script appended (the provider is not asked for those of a stored procedure)
        /// </summary>
        [DispId(2)]
        public void Refresh() => _parameters.TrimExcess();

        /// <summary>
        /// By 0-based index or by name; an unknown one is error 3265 (as ADO)
        /// </summary>
        [DispId(0)]
        [IsDefault]
        public object Item(object Index)
        {
            object? index = AdoErrors.Unwrap(Index);
            if (index is string name)
                return _parameters.FirstOrDefault(p => p.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ?? throw AdoErrors.ItemNotFound("ADODB.Parameters");
            return GetParameter(Convert.ToInt32(index, CultureInfo.InvariantCulture));
        }

        internal ScriptonADODBParameter GetParameter(int index)
        {
            return ((index >= 0) && (index < _parameters.Count)) ? _parameters[index] : throw AdoErrors.ItemNotFound("ADODB.Parameters");
        }

        [DispId(-4)]
        public IEnumerator GetEnumerator() => _parameters.ToList().GetEnumerator();
    }

    [SourceClassName("Parameter")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("Value")]
    internal sealed class ScriptonADODBParameter : ScriptonIReflectOnClrType
    {
        public ScriptonADODBParameter() : base(typeof(ScriptonADODBParameter))
        {
        }

        [DispId(1)]
        public string Name { get; set; } = "";

        [DispId(0)]
        [IsDefault]
        public object? Value { get; set; }

        /// <summary>
        /// The ADO DataTypeEnum value (eg. 3 adInteger, 200 adVarChar, 202 adVarWChar, 7 adDate, 11 adBoolean)
        /// </summary>
        [DispId(2)]
        public int Type { get; set; }

        /// <summary>
        /// 1 adParamInput, 2 adParamOutput, 3 adParamInputOutput, 4 adParamReturnValue
        /// </summary>
        [DispId(3)]
        public int Direction { get; set; } = 1;

        [DispId(6)]
        public int Size { get; set; }

        [DispId(4)]
        public byte Precision { get; set; }

        [DispId(5)]
        public byte NumericScale { get; set; }

        /// <summary>
        /// ParameterAttributesEnum: 0x10 adParamSigned, 0x40 adParamNullable, 0x80 adParamLong (AppendChunk)
        /// </summary>
        [DispId(8)]
        public int Attributes { get; set; }

        [DispId(500)]
        public object Properties => _properties;

        private readonly ScriptonADODBProperties _properties = new ScriptonADODBProperties(Array.Empty<ScriptonADODBProperty>());

        /// <summary>
        /// AppendChunk(Val) - adds to the value of a long parameter (adParamLong); another one is error 3219 (as ADO)
        /// </summary>
        [DispId(7)]
        public void AppendChunk(object Val)
        {
            if ((Attributes & 0x80) == 0)
                throw AdoErrors.NotAllowed("ADODB.Parameter");
            object? data = AdoErrors.Unwrap(Val);
            object? value = AdoErrors.Unwrap(Value);
            if ((data is byte[] bytes) || (value is byte[]))
                Value = ((value as byte[]) ?? Array.Empty<byte>()).Concat((data as byte[]) ?? Encoding.Unicode.GetBytes(Convert.ToString(data, CultureInfo.CurrentCulture) ?? "")).ToArray();
            else
                Value = ((value is string text) ? text : "") + Convert.ToString(data, CultureInfo.CurrentCulture);
        }

        internal void ApplyTo(DbParameter parameter)
        {
            if (!string.IsNullOrEmpty(Name))
                parameter.ParameterName = Name;
            parameter.Direction = Direction switch
            {
                2 => ParameterDirection.Output,
                3 => ParameterDirection.InputOutput,
                4 => ParameterDirection.ReturnValue,
                _ => ParameterDirection.Input
            };
            DbType? dbType = ToDbType(Type);
            if (dbType != null)
                parameter.DbType = dbType.Value;
            if (Size > 0)
                parameter.Size = Size;
            if (Precision > 0)
                parameter.Precision = Precision;
            if (NumericScale > 0)
                parameter.Scale = NumericScale;
            parameter.Value = AdoErrors.Unwrap(Value) ?? DBNull.Value;
        }

        private static DbType? ToDbType(int adoType) => adoType switch
        {
            16 => DbType.SByte,
            17 => DbType.Byte,
            2 => DbType.Int16,
            3 => DbType.Int32,
            20 => DbType.Int64,
            4 => DbType.Single,
            5 => DbType.Double,
            6 => DbType.Currency,
            14 or 131 or 139 => DbType.Decimal,
            11 => DbType.Boolean,
            72 => DbType.Guid,
            7 or 135 => DbType.DateTime,
            133 => DbType.Date,
            134 => DbType.Time,
            129 or 200 or 201 => DbType.AnsiString,
            8 or 130 or 202 or 203 => DbType.String,
            128 or 204 or 205 => DbType.Binary,
            _ => null
        };
    }

    /// <summary>
    /// The built-in ADODB.Stream (in memory). LoadFromFile / SaveToFile go through the host's IHostFileSystemHostService (or the process file
    /// system if the host has not registered one, as with Scripting.FileSystemObject). As ADO (verified with cscript): the errors of a closed
    /// stream (3704), Type and Charset only at position 0 (3219), Mode only while closed (3705), lines (ReadText adReadLine, SkipLine,
    /// LineSeparator).
    /// </summary>
    [SourceClassName("Stream")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [PropertyCallStatementError(450)] // a property as a call statement ("rs.EOF") is 450 in ADO, not 438 (verified with cscript - issue #422 T5)
    internal sealed class ScriptonADODBStream : ScriptonIReflectOnClrType, IDisposable
    {
        public const string ProgId = "ADODB.Stream";

        private const string Source = "ADODB.Stream";

        private readonly IHostFileSystemHostService _fileSystem;
        private System.IO.MemoryStream? _buffer;
        private int _type = 2;
        private string _charset = "Unicode";
        private int _mode;
        private int _lineSeparator = -1;

        public ScriptonADODBStream(IRuntimeHost runtimeHost) : base(typeof(ScriptonADODBStream))
        {
            if (runtimeHost == null)
                throw new ArgumentNullException(nameof(runtimeHost));
            _fileSystem = runtimeHost.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;
        }

        /// <summary>
        /// 1 (adTypeBinary) or 2 (adTypeText, default) - while the stream is open only at position 0 (3219)
        /// </summary>
        [DispId(4)]
        public int Type
        {
            get => _type;
            set
            {
                if ((_buffer != null) && (_buffer.Position != 0))
                    throw AdoErrors.NotAllowed(Source);
                _type = value;
            }
        }

        /// <summary>
        /// The text encoding (default "Unicode", as with ADO) - while the stream is open only at position 0; a name that is not known is 3219
        /// </summary>
        [DispId(8)]
        public string Charset
        {
            get => _charset;
            set
            {
                if ((_buffer != null) && (_buffer.Position != 0))
                    throw AdoErrors.NotAllowed(Source);
                try
                {
                    _ = EncodingOf(value ?? "");
                }
                catch (ArgumentException)
                {
                    throw AdoErrors.NotAllowed(Source);
                }
                _charset = value ?? "";
            }
        }

        /// <summary>
        /// ConnectModeEnum (0 adModeUnknown) - only while the stream is closed (3705)
        /// </summary>
        [DispId(7)]
        public int Mode
        {
            get => _mode;
            set => _mode = (_buffer != null) ? throw AdoErrors.IsOpen(Source) : value;
        }

        /// <summary>
        /// -1 adCRLF (default), 10 adLF, 13 adCR - the end of a line for ReadText(adReadLine), SkipLine and WriteText(adWriteLine)
        /// </summary>
        [DispId(5)]
        public int LineSeparator
        {
            get => _lineSeparator;
            set => _lineSeparator = (value is -1 or 10 or 13) ? value : throw AdoErrors.WrongArguments(Source);
        }

        /// <summary>
        /// 0 (adStateClosed) or 1 (adStateOpen)
        /// </summary>
        [DispId(6)]
        public int State => (_buffer != null) ? 1 : 0;

        [DispId(1)]
        public int Size => (int)Buffer().Length;

        [DispId(3)]
        public int Position
        {
            get => (int)Buffer().Position;
            set => Buffer().Position = value;
        }

        [DispId(2)]
        public bool EOS => Buffer().Position >= Buffer().Length;

        [DispId(10)]
        public void Open([Optional] object? Source, [Optional, DefaultParameterValue(0)] int Mode, [Optional, DefaultParameterValue(-1)] int Options, [Optional, DefaultParameterValue("")] string? UserName, [Optional, DefaultParameterValue("")] string? Password)
        {
            if (_buffer != null)
                throw AdoErrors.IsOpen(ScriptonADODBStream.Source);
            if (Mode != 0)
                _mode = Mode;
            _buffer = new System.IO.MemoryStream();
        }

        [DispId(11)]
        public void Close()
        {
            Buffer().Dispose();
            _buffer = null;
        }

        /// <summary>
        /// Cancel - the stream is in memory: nothing runs that could be cancelled (a closed stream is error 3704)
        /// </summary>
        [DispId(21)]
        public void Cancel() => Buffer().Flush();

        [DispId(16)]
        public void Flush()
        {
            Buffer().Flush();
        }

        /// <summary>
        /// SetEOS - the end of the stream is the current position (what is after it is gone)
        /// </summary>
        [DispId(14)]
        public void SetEOS()
        {
            System.IO.MemoryStream buffer = Buffer();
            buffer.SetLength(buffer.Position);
        }

        /// <summary>
        /// CopyTo(DestStream, [CharNumber]) - the bytes (or characters of a text stream) from the position to another open Stream
        /// </summary>
        [DispId(15)]
        public void CopyTo(object DestStream, [Optional, DefaultParameterValue(-1)] int CharNumber)
        {
            ScriptonADODBStream destination = AdoErrors.Unwrap(DestStream) as ScriptonADODBStream ?? throw AdoErrors.WrongArguments(Source);
            byte[] bytes;
            if ((_type == 2) && (CharNumber >= 0))
            {
                Encoding encoding = GetEncoding();
                string text = ReadTextCore(CharNumber, atLine: false);
                bytes = encoding.GetBytes(text);
            }
            else
            {
                bytes = ReadBytes(CharNumber);
            }
            System.IO.MemoryStream target = destination.Buffer();
            target.Write(bytes, 0, bytes.Length);
        }

        [DispId(13)]
        public void Write(object Buffer)
        {
            byte[] bytes = AdoErrors.Unwrap(Buffer) as byte[] ?? throw AdoErrors.WrongArguments(Source);
            this.Buffer().Write(bytes, 0, bytes.Length);
        }

        [DispId(20)]
        public void WriteText(string Data, [Optional, DefaultParameterValue(0)] int Options)
        {
            string text = (Options == 1) ? (Data ?? "") + LineEnd() : (Data ?? ""); // 1: adWriteLine
            Encoding encoding = GetEncoding();
            System.IO.MemoryStream buffer = Buffer();
            // As with ADO: the text of an empty stream starts with the byte order mark of UTF-8 and of "Unicode" (UTF-16)
            if ((buffer.Length == 0) && HasByteOrderMark(encoding))
            {
                byte[] preamble = encoding.GetPreamble();
                buffer.Write(preamble, 0, preamble.Length);
            }
            byte[] bytes = encoding.GetBytes(text);
            buffer.Write(bytes, 0, bytes.Length);
        }

        private string LineEnd() => _lineSeparator switch
        {
            10 => "\n",
            13 => "\r",
            _ => "\r\n",
        };

        private static bool HasByteOrderMark(Encoding encoding) => (encoding.CodePage == Encoding.UTF8.CodePage) || (encoding.CodePage == Encoding.Unicode.CodePage);

        [DispId(9)]
        public object Read([Optional, DefaultParameterValue(-1)] int NumBytes) => ReadBytes(NumBytes);

        /// <summary>
        /// ReadText([NumChars]) - -1 (adReadAll) the rest, -2 (adReadLine) the next line (without its end), or a number of characters
        /// </summary>
        [DispId(19)]
        public string ReadText([Optional, DefaultParameterValue(-1)] int NumChars) => ReadTextCore(NumChars, atLine: NumChars == -2);

        /// <summary>
        /// SkipLine - to the start of the next line
        /// </summary>
        [DispId(12)]
        public void SkipLine() => ReadTextCore(-2, atLine: true);

        private string ReadTextCore(int count, bool atLine)
        {
            Encoding encoding = GetEncoding();
            System.IO.MemoryStream buffer = Buffer();
            long start = buffer.Position;
            byte[] rest = ReadBytes(-1);
            byte[] preamble = encoding.GetPreamble();
            int skip = ((start == 0) && (preamble.Length > 0) && (rest.Length >= preamble.Length) && rest.Take(preamble.Length).SequenceEqual(preamble)) ? preamble.Length : 0;
            string text = encoding.GetString(rest, skip, rest.Length - skip);
            string result;
            int consumedChars;
            if (atLine)
            {
                string separator = LineEnd();
                int end = text.IndexOf(separator, StringComparison.Ordinal);
                result = (end < 0) ? text : text.Substring(0, end);
                consumedChars = (end < 0) ? text.Length : (end + separator.Length);
            }
            else
            {
                result = ((count >= 0) && (count < text.Length)) ? text.Substring(0, count) : text;
                consumedChars = result.Length;
            }
            buffer.Position = start + skip + encoding.GetByteCount(text.Substring(0, consumedChars));
            return result;
        }

        /// <summary>
        /// The text of the whole stream (Recordset.Open of a Stream, Command.CommandStream)
        /// </summary>
        internal string ReadAllText()
        {
            System.IO.MemoryStream buffer = Buffer();
            buffer.Position = 0;
            return ReadTextCore(-1, atLine: false);
        }

        /// <summary>
        /// Writes a text to the stream (Recordset.Save to a Stream)
        /// </summary>
        internal void WriteAllText(string text) => WriteText(text, 0);

        [DispId(17)]
        public void SaveToFile(string FileName, [Optional, DefaultParameterValue(1)] int Options)
        {
            bool overwrite = Options == 2; // 1: adSaveCreateNotExist, 2: adSaveCreateOverWrite
            using System.IO.Stream target = _fileSystem.OpenTextFileWrite(FileName, createIfNotExists: true, overwriteIfExists: overwrite, append: false);
            Buffer().WriteTo(target);
        }

        [DispId(18)]
        public void LoadFromFile(string FileName)
        {
            using System.IO.StreamReader reader = _fileSystem.OpenTextFileRead(FileName);
            System.IO.MemoryStream buffer = Buffer();
            buffer.SetLength(0);
            reader.BaseStream.CopyTo(buffer);
            buffer.Position = 0;
        }

        private byte[] ReadBytes(int count)
        {
            System.IO.MemoryStream buffer = Buffer();
            int available = (int)(buffer.Length - buffer.Position);
            int toRead = ((count < 0) || (count > available)) ? available : count;
            byte[] bytes = new byte[toRead];
            int read = buffer.Read(bytes, 0, toRead);
            return (read == toRead) ? bytes : bytes.Take(read).ToArray();
        }

        private Encoding GetEncoding() => EncodingOf(_charset);

        private static Encoding EncodingOf(string charset)
        {
            if (string.IsNullOrEmpty(charset) || charset.Equals("Unicode", StringComparison.OrdinalIgnoreCase))
                return Encoding.Unicode;
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            return Encoding.GetEncoding(charset);
        }

        public void Dispose()
        {
            _buffer?.Dispose();
            _buffer = null;
        }

        private System.IO.MemoryStream Buffer() => _buffer ?? throw AdoErrors.Closed(Source);
    }
}
