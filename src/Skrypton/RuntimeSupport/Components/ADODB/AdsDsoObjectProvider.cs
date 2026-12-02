using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// ADO with the provider of ADSI, ADsDSOObject ("Active Directory Provider"): the queries of the directory - the LDAP dialect
    /// ("&lt;LDAP://dc/DC=x&gt;;(filter);attributes;subtree") and the SQL dialect ("SELECT .. FROM 'LDAP://..' WHERE .."). The OLE DB provider
    /// of the host runs them (Windows: ADsDSOObject itself). This class has what ADO adds for the provider (verified with cscript): the
    /// properties of the connection (User ID, Password, Encrypt Password, ADSI Flag) and of a command (Page Size, SearchScope, Timeout ..),
    /// the connection string that ADO reports after Open.
    /// </summary>
    internal static class AdsDsoObjectProvider
    {
        internal const string Name = "ADsDSOObject";

        private const int DefaultAdsiFlag = int.MinValue; // ADS_AUTHENTICATION_ENUM: -2147483648, as ADO reports it

        internal static bool Is(string? provider) => string.Equals(provider?.Trim(), Name, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// The properties of a connection of the provider (they can be set before Open: Properties("User ID") = ..)
        /// </summary>
        internal static List<ScriptonADODBProperty> ConnectionProperties() => new List<ScriptonADODBProperty>
        {
            new ScriptonADODBProperty("User ID", 8, "", 0x600),
            new ScriptonADODBProperty("Password", 8, "", 0x600),
            new ScriptonADODBProperty("Encrypt Password", 11, false, 0x600),
            new ScriptonADODBProperty("ADSI Flag", 3, DefaultAdsiFlag, 0x600),
        };

        /// <summary>
        /// The search properties of a command of the provider, with the defaults of ADSI (Page Size 0, SearchScope 2 subtree, ..)
        /// </summary>
        internal static List<ScriptonADODBProperty> CommandProperties() => new List<ScriptonADODBProperty>
        {
            new ScriptonADODBProperty("Asynchronous", 11, false, 0x600),
            new ScriptonADODBProperty("Deref Aliases", 3, 0, 0x600),
            new ScriptonADODBProperty("Size Limit", 3, 0, 0x600),
            new ScriptonADODBProperty("Server Time Limit", 3, 0, 0x600),
            new ScriptonADODBProperty("Column Names only", 11, false, 0x600),
            new ScriptonADODBProperty("SearchScope", 3, 2, 0x600),
            new ScriptonADODBProperty("Timeout", 3, 0, 0x600),
            new ScriptonADODBProperty("Page size", 3, 0, 0x600),
            new ScriptonADODBProperty("Time limit", 3, 0, 0x600),
            new ScriptonADODBProperty("Chase referrals", 3, 0, 0x600),
            new ScriptonADODBProperty("Sort On", 8, "", 0x600),
            new ScriptonADODBProperty("Cache Results", 11, true, 0x600),
        };

        /// <summary>
        /// The connection string for the OLE DB provider of the host: the provider and the credentials ("Active Directory Provider", the usual
        /// argument of Open, is no connection string - ADO keeps it as the Data Source)
        /// </summary>
        internal static string HostConnectionString(IReadOnlyList<ScriptonADODBProperty> properties, string? userId, string? password)
        {
            string user = !string.IsNullOrEmpty(userId) ? userId! : Text(properties, "User ID");
            string secret = !string.IsNullOrEmpty(password) ? password! : Text(properties, "Password");
            var parts = new List<string> { "Provider=" + Name };
            if (user.Length != 0)
                parts.Add("User ID=" + Quote(user));
            if (secret.Length != 0)
                parts.Add("Password=" + Quote(secret));
            parts.Add("Encrypt Password=" + (Flag(properties, "Encrypt Password") ? "True" : "False"));
            parts.Add("ADSI Flag=" + Convert.ToString(Value(properties, "ADSI Flag") ?? DefaultAdsiFlag, CultureInfo.InvariantCulture));
            return string.Join(";", parts);
        }

        /// <summary>
        /// The connection string as ADO reports it after Open (without the password)
        /// </summary>
        internal static string ReportedConnectionString(IReadOnlyList<ScriptonADODBProperty> properties, string? dataSource, string? userId)
        {
            string user = !string.IsNullOrEmpty(userId) ? userId! : Text(properties, "User ID");
            string text = "Provider=" + Name + ";";
            if (user.Length != 0)
                text += "User ID=" + user + ";";
            text += "Encrypt Password=" + (Flag(properties, "Encrypt Password") ? "True" : "False") + ";";
            if (!string.IsNullOrEmpty(dataSource))
                text += "Data Source=" + dataSource + ";";
            return text + "Mode=Read;Bind Flags=0;ADSI Flag=" + Convert.ToString(Value(properties, "ADSI Flag") ?? DefaultAdsiFlag, CultureInfo.InvariantCulture) + ";";
        }

        private static object? Value(IEnumerable<ScriptonADODBProperty> properties, string name) =>
            properties.FirstOrDefault(p => string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase))?.Value;

        private static string Text(IEnumerable<ScriptonADODBProperty> properties, string name) => Convert.ToString(Value(properties, name), CultureInfo.InvariantCulture) ?? "";

        private static bool Flag(IEnumerable<ScriptonADODBProperty> properties, string name) =>
            (Value(properties, name) is object value) && Convert.ToBoolean(value, CultureInfo.InvariantCulture);

        private static readonly char[] QuoteCharacters = { ';', '"', '\'' };

        private static string Quote(string value) => (value.IndexOfAny(QuoteCharacters) < 0) ? value : "\"" + value.Replace("\"", "\"\"") + "\"";
    }
}
