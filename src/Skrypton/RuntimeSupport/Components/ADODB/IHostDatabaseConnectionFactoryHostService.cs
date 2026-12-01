using System.Data.Common;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The host service that the built-in ADODB.Connection / ADODB.Recordset / ADODB.Command open their database connections through. The host
    /// decides which provider (SqlClient, OleDb, ..) a connection string maps to and may restrict which databases scripts can reach - there is
    /// no default, so opening a connection raises an error if the host has not registered one.
    /// </summary>
    public interface IHostDatabaseConnectionFactoryHostService
    {
        /// <summary>
        /// Create a connection for the ADO connection string (eg. "Provider=SQLOLEDB;Data Source=..;Initial Catalog=..") - it may be returned open or
        /// closed (it is opened if it is closed)
        /// </summary>
        DbConnection CreateAndOpenDatabaseConnectionString(string connectionString, string userName, string password);
    }
}

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Optional, for a database connection factory (IHostDatabaseConnectionFactoryHostService) whose connections report informational messages
    /// of the database (eg. PRINT of SQL Server): ADODB.Connection raises its InfoMessage event with them (Skrypton.Windows: OleDbConnection.InfoMessage)
    /// </summary>
    public interface IHostDatabaseInfoMessages
    {
        /// <summary>
        /// Calls message(text, native error) for each informational message of the connection (one that the factory created)
        /// </summary>
        void ObserveInfoMessages(System.Data.Common.DbConnection connection, System.Action<string, int> message);
    }
}
