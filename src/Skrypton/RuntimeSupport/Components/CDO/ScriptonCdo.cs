using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in CDO.Configuration (CDOSYS - issue #149): its Fields are the settings of the messages that use it
    /// (http://schemas.microsoft.com/cdo/configuration/sendusing, smtpserver, smtpserverport, smtpauthenticate, sendusername, sendpassword,
    /// smtpusessl, smtpconnectiontimeout, sendemailaddress, smtpserverpickupdirectory, postusing); the names are not case-sensitive
    /// </summary>
    [SourceClassName("IConfiguration")] // TypeName(CreateObject("CDO.Configuration")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonCdoConfiguration : ScriptonIReflectOnClrType
    {
        public const string ProgId = "CDO.Configuration";

        internal const string FieldNamespace = "http://schemas.microsoft.com/cdo/configuration/";

        private readonly CdoFieldStore _store = new CdoFieldStore(fieldType: 12); // adVariant, as CDOSYS

        public ScriptonCdoConfiguration() : base(typeof(ScriptonCdoConfiguration))
        {
            // The fields that a new CDO.Configuration has (as with Windows CDOSYS; its urn:schemas:calendar:timezoneid depends on the machine)
            _store.Set(FieldNamespace + "languagecode", "en-us");
            _store.Set(FieldNamespace + "postusing", 0);
            _store.Set(FieldNamespace + "sendusing", 0);
            _store.Set(FieldNamespace + "usemessageresponsetext", true);
            Fields = new ScriptonCdoFields(_store);
        }

        [DispId(0x00000001)]
        public ScriptonCdoFields Fields { get; }

        /// <summary>
        /// Load(LoadFrom, [URL]) - the defaults of IIS (1), Outlook Express (2) or both (3, -1 cdoDefaults): Skrypton has no such sources, the
        /// fields stay as they are; another value is 0x80070057, as Windows
        /// </summary>
        [DispId(0x00000002)]
        public void Load(int LoadFrom, [Optional] object? URL)
        {
            if ((LoadFrom != -1) && ((LoadFrom < 1) || (LoadFrom > 3)))
                throw CustomException.AsGiven(unchecked((int)0x80070057), "", "The parameter is incorrect.\r\n");
            _ = _store.Names.Count; // nothing to load: the fields stay
        }

        /// <summary>
        /// GetInterface(Interface) - "IConfiguration" is the object itself; another interface is 0x80004002, as Windows
        /// </summary>
        [DispId(0x00000003)]
        public object GetInterface(string Interface) => string.Equals(Interface, "IConfiguration", StringComparison.OrdinalIgnoreCase)
            ? this
            : throw CustomException.AsGiven(unchecked((int)0x80004002), "", "No such interface supported\r\n");

        internal void Used() => _store.UseNumbersAsLong();

        internal string? GetText(string name)
        {
            object? value = _store.Get(FieldNamespace + name);
            return ((value == null) || (value is DBNull)) ? null : Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        internal int GetNumber(string name, int defaultValue)
        {
            string? text = GetText(name);
            return ((text != null) && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) ? (int)Math.Round(number) : defaultValue;
        }

        internal bool GetBoolean(string name)
        {
            object? value = _store.Get(FieldNamespace + name);
            return (value is bool b) ? b : ((value is string text) ? (text.Trim().Equals("True", StringComparison.OrdinalIgnoreCase) || (GetNumber(name, 0) != 0)) : (GetNumber(name, 0) != 0));
        }
    }

    /// <summary>
    /// Where the fields of a Fields collection are kept: the settings of a configuration, the headers of a message or a body part
    /// </summary>
    internal interface ICdoFieldSource
    {
        IReadOnlyList<string> Names { get; }

        object? Get(string name);

        void Set(string name, object? value);

        void Remove(string name);

        /// <summary>
        /// The ADO type of the field (0 for Empty)
        /// </summary>
        int TypeOf(string name);

        /// <summary>
        /// Fields.Update
        /// </summary>
        void Update();
    }

    /// <summary>
    /// The fields of a configuration (and the fields that a script adds to a message or a part): kept in the order they were added
    /// </summary>
    internal sealed class CdoFieldStore : ICdoFieldSource
    {
        private readonly List<string> _names = new List<string>();
        private readonly Dictionary<string, object?> _values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        private readonly int _fieldType;

        public CdoFieldStore(int fieldType)
        {
            _fieldType = fieldType;
        }

        public IReadOnlyList<string> Names => _names;

        public object? Get(string name) => _values.TryGetValue(name, out object? value) ? value : null;

        public void Set(string name, object? value)
        {
            if (!_values.ContainsKey(name))
                _names.Add(name);
            _values[name] = value;
        }

        public void Update() => _ = _names.Count; // the values are used as they are set

        /// <summary>
        /// A message that sends with the configuration keeps its numbers as Long from then on (sendusing = 2 is an Integer until Send, as
        /// CDOSYS)
        /// </summary>
        public void UseNumbersAsLong()
        {
            if (_fieldType != 12)
                return;
            foreach (string name in _names)
            {
                if ((_values[name] is short) || (_values[name] is byte))
                    _values[name] = Convert.ToInt32(_values[name], CultureInfo.InvariantCulture);
            }
        }

        public void Remove(string name)
        {
            if (_values.Remove(name))
                _names.RemoveAll(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase));
        }

        public int TypeOf(string name) => (Get(name) == null) ? 0 : _fieldType;
    }

    /// <summary>
    /// The Fields of a CDO object (ADO Fields): Fields(name) is the Field of the name (one with the value Empty if it is not there), Fields(name)
    /// = value sets its value (issue #147); Count, For Each, Append, Delete, Update (the values are used at once), Resync, Refresh, CancelUpdate
    /// </summary>
    [SourceClassName("Fields")]
    [System.Reflection.DefaultMember("Item")] // Fields(name) is Fields.Item(name)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
#pragma warning disable CA1010 // Generic IEnumerable<T> - For Each of a script enumerates the fields as variants
    internal sealed class ScriptonCdoFields : ScriptonIReflectOnClrType, System.Collections.IEnumerable
#pragma warning restore CA1010
    {
        private readonly ICdoFieldSource _source;

        public ScriptonCdoFields(ICdoFieldSource source) : base(typeof(ScriptonCdoFields))
        {
            _source = source ?? throw new ArgumentNullException(nameof(source));
        }

        [DispId(1)]
        public int Count => _source.Names.Count;

        [DispId(0)]
        [IsDefault]
        public ScriptonCdoField Item(object Index)
        {
            object? index = (Index is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : Index;
            if ((index is int) || (index is short) || (index is double) || (index is byte))
            {
                int position = Convert.ToInt32(index, CultureInfo.InvariantCulture);
                if ((position < 0) || (position >= _source.Names.Count))
                    throw CustomException.AsGiven(3265, "ADODB.Fields", "Item cannot be found in the collection corresponding to the requested name or ordinal.");
                return new ScriptonCdoField(_source, _source.Names[position]);
            }
            return new ScriptonCdoField(_source, Convert.ToString(index, CultureInfo.InvariantCulture) ?? "");
        }

        /// <summary>
        /// Append(Name, Type, [DefinedSize], [Attrib], [FieldValue]) - a new field
        /// </summary>
        [DispId(3)]
        public void Append(string Name, int Type, [Optional] object? DefinedSize, [Optional] object? Attrib, [Optional] object? FieldValue)
        {
            object? value = (FieldValue is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : FieldValue;
            _source.Set(Name ?? "", (value is System.Reflection.Missing) ? null : value);
        }

        [DispId(4)]
        public void Delete(object Index) => _source.Remove(Item(Index).Name);

        /// <summary>
        /// The values are used as they are set - Update is accepted (CDO writes the values to the object with it)
        /// </summary>
        [DispId(5)]
        public void Update() => _source.Update();

        [DispId(6)]
        public void Resync([Optional] object? ResyncValues) => _ = _source.Names.Count;

        [DispId(2)]
        public void Refresh() => _ = _source.Names.Count;

        [DispId(7)]
        public void CancelUpdate() => _ = _source.Names.Count;

        [DispId(-4)] // DISPID_NEWENUM
#pragma warning disable CA1707 // The name is the COM member name
        public System.Collections.IEnumerator _NewEnum() => GetEnumerator();
#pragma warning restore CA1707

        public System.Collections.IEnumerator GetEnumerator() => _source.Names.ToList().Select(n => new ScriptonCdoField(_source, n)).ToList().GetEnumerator();
    }

    /// <summary>
    /// A field of a CDO object (ADO Field): Name, Value (the default property), Type (12 adVariant for a configuration, 8 adBSTR for a header,
    /// 0 for Empty), ActualSize, DefinedSize, Attributes, Precision, NumericScale, Status, OriginalValue, UnderlyingValue, Properties,
    /// AppendChunk, GetChunk
    /// </summary>
    [SourceClassName("Field")]
    [System.Reflection.DefaultMember("Value")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonCdoField : ScriptonIReflectOnClrType
    {
        private readonly ICdoFieldSource _source;

        public ScriptonCdoField(ICdoFieldSource source, string name) : base(typeof(ScriptonCdoField))
        {
            _source = source;
            Name = name;
        }

        [DispId(0x0000044C)]
        public string Name { get; }

        [DispId(0)]
        [IsDefault]
        public object? Value
        {
            get => _source.Get(Name);
            set => _source.Set(Name, (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value);
        }

        [DispId(0x0000044E)]
        public int Type => _source.TypeOf(Name);

        /// <summary>
        /// The size of the value: 4 for a Long, 2 for a Boolean / Integer, 8 for a Double / Date, the length of a text
        /// </summary>
        [DispId(0x00000455)]
        public int ActualSize => Value switch
        {
            null => 0,
            int _ => 4,
            short _ or bool _ => 2,
            double _ or DateTime _ => 8,
            string text => text.Length,
            _ => 0,
        };

        /// <summary>
        /// The size of a VARIANT: 16 in a 32-bit process, 24 in a 64-bit one (as CDOSYS)
        /// </summary>
        [DispId(0x0000044F)]
        public int DefinedSize => (Type == 0) ? 0 : 8 + (2 * IntPtr.Size);

        [DispId(0x0000045A)]
        public int Attributes => (Type == 0) ? 0 : 4; // adFldUpdatable

        /// <summary>
        /// 0, as CDOSYS for its fields (a Decimal: its 28 digits)
        /// </summary>
        [DispId(0x00000452)]
        public int Precision => (Value is decimal) ? 28 : 0;

        [DispId(0x00000453)]
        public int NumericScale => (Value is decimal number) ? (decimal.GetBits(number)[3] >> 16) & 0xFF : 0;

        /// <summary>
        /// adFieldOK (0); adFieldDoesNotExist (16) for a field without a name
        /// </summary>
        [DispId(0x0000045C)]
        public int Status => (Name.Length == 0) ? 16 : 0;

        [DispId(0x00000450)]
        public object? OriginalValue => Value;

        [DispId(0x00000451)]
        public object? UnderlyingValue => Value;

        [DispId(0x000001F4)]
        public ScriptonCdoProperties Properties { get; } = new ScriptonCdoProperties();

        /// <summary>
        /// AppendChunk(Data) - appends the text to the value
        /// </summary>
        [DispId(0x0000044D)]
        public void AppendChunk(object Data) => Value = (Convert.ToString(Value, CultureInfo.InvariantCulture) ?? "") + Convert.ToString((Data is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : Data, CultureInfo.InvariantCulture);

        /// <summary>
        /// GetChunk(Length) - the first Length characters of the value
        /// </summary>
        [DispId(0x0000044B)]
        public string GetChunk(int Length)
        {
            string text = Convert.ToString(Value, CultureInfo.InvariantCulture) ?? "";
            return text.Substring(0, Math.Max(0, Math.Min(Length, text.Length)));
        }
    }

    /// <summary>
    /// Field.Properties: a CDO field has no ADO properties (Count 0)
    /// </summary>
    [SourceClassName("Properties")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonCdoProperties : ScriptonIReflectOnClrType
    {
        private readonly List<object> _properties = new List<object>();

        public ScriptonCdoProperties() : base(typeof(ScriptonCdoProperties))
        {
        }

        [DispId(1)]
        public int Count => _properties.Count;

        [DispId(0)]
        [IsDefault]
        public object Item(object Index)
        {
            int index = Convert.ToInt32((Index is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : Index, CultureInfo.InvariantCulture);
            return ((index >= 0) && (index < _properties.Count))
                ? _properties[index]
                : throw CustomException.AsGiven(3265, "ADODB.Properties", "Item cannot be found in the collection corresponding to the requested name or ordinal.");
        }
    }

    /// <summary>
    /// The built-in CDO.Message (CDOSYS - issue #149): the properties of the message, its Fields (the headers: urn:schemas:mailheader:* and
    /// urn:schemas:httpmail:*), its body parts (text, HTML, related parts, attachments in multipart/alternative, related and mixed as CDOSYS
    /// builds them), GetStream / DataSource (the MIME text as CDOSYS writes it), Reply / ReplyAll / Forward and Send - sendusing 2 hands the message
    /// to the host's IHostMailHostService (or sends it with SmtpClient), sendusing 1 writes it to the pickup directory. The errors are the ones of
    /// CDOSYS (number, description and source "CDO.Message.1").
    /// </summary>
    [SourceClassName("IMessage")] // TypeName(CreateObject("CDO.Message")) (as with Windows VBScript)
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonCdoMessage : ScriptonIReflectOnClrType
    {
        public const string ProgId = "CDO.Message";

        internal const string ErrorSource = "CDO.Message.1";
        private const int SendUsingPickup = 1; // cdoSendUsingPickup
        private const int SendUsingPort = 2; // cdoSendUsingPort
        private const int DefaultTimeoutSeconds = 30; // smtpconnectiontimeout

        private readonly IRuntimeHost _runtimeHost;
        private readonly IHostMailHostService _mail;
        private readonly IHostFileSystemHostService _fileSystem;
        private readonly CdoFieldStore _customFields = new CdoFieldStore(fieldType: 8);
        private readonly List<ScriptonCdoBodyPart> _related = new List<ScriptonCdoBodyPart>();
        private readonly List<ScriptonCdoBodyPart> _extraParts = new List<ScriptonCdoBodyPart>();
        private ScriptonCdoConfiguration _configuration = new ScriptonCdoConfiguration();
        private string _htmlBody = "";
        private string _textBody = "";
        private string _threadIndex = CdoMime.NewThreadIndex();

        public ScriptonCdoMessage(IRuntimeHost runtimeHost) : base(typeof(ScriptonCdoMessage))
        {
            _runtimeHost = runtimeHost ?? throw new ArgumentNullException(nameof(runtimeHost));
            _mail = runtimeHost.TryGetRuntimeHostService<IHostMailHostService>() ?? DefaultHostMailHostService.Instance;
            _fileSystem = runtimeHost.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;
            Fields = new ScriptonCdoFields(new MessageFields(this));
            DataSource = new ScriptonCdoDataSource(this, null);
        }

        internal DateTime Created { get; } = DateTime.Now;

        internal IRuntimeHost RuntimeHost => _runtimeHost;

        // a reply writes its Content-Type before the other headers (as CDOSYS)
        internal bool ContentTypeFirst { get; set; }

        /// <summary>
        /// The topic of the conversation: the subject of the first message (a reply keeps the one of the original)
        /// </summary>
        internal string? ThreadTopic { get; set; }

        /// <summary>
        /// The charset of the text and HTML parts that Reply / ReplyAll / Forward write ("iso-8859-1")
        /// </summary>
        internal string? BodyCharset { get; set; }

        /// <summary>
        /// Set Message.Configuration = configuration - a message has a configuration of its own until then
        /// </summary>
        [DispId(0x00000067)]
        public object Configuration
        {
            get => _configuration;
            set => _configuration = (((value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value) as ScriptonCdoConfiguration)
                ?? throw new CustomException(13, ErrorSource, "Type mismatch");
        }

        [DispId(0x00000068)]
        public string From { get; set; } = "";

        [DispId(0x00000069)]
        public string To { get; set; } = "";

        [DispId(0x0000006A)]
        public string CC { get; set; } = "";

        [DispId(0x0000006B)]
        public string BCC { get; set; } = "";

        [DispId(0x0000006C)]
        public string Subject { get; set; } = "";

        [DispId(0x00000072)]
        public string ReplyTo { get; set; } = "";

        [DispId(0x00000073)]
        public string Sender { get; set; } = "";

        [DispId(0x00000074)]
        public string Organization { get; set; } = "";

        [DispId(0x00000075)]
        public string Keywords { get; set; } = "";

        [DispId(0x00000076)]
        public string FollowUpTo { get; set; } = "";

        [DispId(0x00000077)]
        public string Newsgroups { get; set; } = "";

        /// <summary>
        /// The time the message was sent / received (a read message: its Date header) - 12:00:00 AM (0) for a new message, as CDOSYS
        /// </summary>
        [DispId(0x00000078)]
        public DateTime SentOn { get; private set; } = new DateTime(1899, 12, 30);

        [DispId(0x00000079)]
        public DateTime ReceivedTime { get; private set; } = new DateTime(1899, 12, 30);

        /// <summary>
        /// Ask for a disposition notification (Disposition-Notification-To: the sender)
        /// </summary>
        [DispId(0x0000007A)]
        public bool MDNRequested { get; set; }

        /// <summary>
        /// The delivery status notifications (cdoDSNDefault 0, cdoDSNNever 1, cdoDSNFailure 2, cdoDSNSuccess 4, cdoDSNDelay 8) - for the SMTP server
        /// </summary>
        [DispId(0x0000007B)]
        public int DSNOptions { get; set; }

        /// <summary>
        /// True: setting HTMLBody makes TextBody the text of the HTML; False (the default): TextBody stays - unless it is empty
        /// </summary>
        [DispId(0x0000007C)]
        public bool AutoGenerateTextBody { get; set; }

        /// <summary>
        /// True (the default): the message is MIME; False: UUENCODE - kept (Skrypton writes MIME)
        /// </summary>
        [DispId(0x0000007D)]
        public bool MIMEFormatted { get; set; } = true;

        /// <summary>
        /// The plain text body
        /// </summary>
        [DispId(0x0000006D)]
        public string TextBody
        {
            get => _textBody;
            set => _textBody = value ?? "";
        }

        /// <summary>
        /// The HTML body - TextBody becomes its text when AutoGenerateTextBody is True or TextBody is empty (as CDOSYS)
        /// </summary>
        [DispId(0x0000006E)]
        public string HTMLBody
        {
            get => _htmlBody;
            set
            {
                _htmlBody = value ?? "";
                if (AutoGenerateTextBody || (_textBody.Length == 0))
                    _textBody = CdoHtmlText.ToText(_htmlBody);
            }
        }

        /// <summary>
        /// The headers of the message (urn:schemas:mailheader:*, urn:schemas:httpmail:*, DAV:contentclass)
        /// </summary>
        [DispId(0x00000080)]
        public ScriptonCdoFields Fields { get; }

        /// <summary>
        /// The IDataSource of the message: OpenObject / SaveToObject with an ADODB.Stream ("_Stream") or another message ("IMessage")
        /// </summary>
        [DispId(0x00000081)]
        public ScriptonCdoDataSource DataSource { get; }

        /// <summary>
        /// The root body part (text/plain, multipart/alternative, related or mixed)
        /// </summary>
        [DispId(0x00000082)]
        public ScriptonCdoBodyPart BodyPart => Build();

        /// <summary>
        /// The text/plain part (the root for a message with only a text body)
        /// </summary>
        [DispId(0x00000083)]
        public ScriptonCdoBodyPart TextBodyPart => Find(Build(), p => p.Kind == CdoPartKind.Text) ?? throw NotFound();

        /// <summary>
        /// The text/html part; a message without HTML body is 0x800CCE05
        /// </summary>
        [DispId(0x00000084)]
        public ScriptonCdoBodyPart HTMLBodyPart => Find(Build(), p => p.Kind == CdoPartKind.Html) ?? throw NotFound();

        /// <summary>
        /// The attachments of the message (issue #175)
        /// </summary>
        [DispId(0x00000070)]
        public ScriptonCdoBodyParts Attachments { get; } = new ScriptonCdoBodyParts();

        internal static CustomException NotFound() => CdoError(unchecked((int)0x800CCE05), "The requested body part was not found in this message.");

        /// <summary>
        /// The MIME text of the message as an ADODB.Stream (text, iso-8859-1)
        /// </summary>
        [DispId(0x00000085)]
        public ScriptonADODBStream GetStream() => CdoStreams.Text(_runtimeHost, ToMime(pickup: false));

        /// <summary>
        /// GetInterface(Interface) - "IDataSource" the data source, "IMessage" the message, "IBodyPart" the root body part; another is 0x80004002
        /// </summary>
        [DispId(0x00000086)]
        public object GetInterface(string Interface) => (Interface ?? "").ToUpperInvariant() switch
        {
            "IDATASOURCE" => DataSource,
            "IMESSAGE" => this,
            "IBODYPART" => Build(),
            _ => throw CustomException.AsGiven(unchecked((int)0x80004002), "", "No such interface supported\r\n"),
        };

        /// <summary>
        /// AddAttachment(URL, [UserName], [Password]) - attaches the file (a path or a file: URL) and returns its body part (issue #175); a missing
        /// file is error 80070002, as with CDOSYS
        /// </summary>
        [DispId(0x00000071)]
        public ScriptonCdoBodyPart AddAttachment(string URL, [Optional, DefaultParameterValue(null)] object? UserName, [Optional, DefaultParameterValue(null)] object? Password)
        {
            (string path, byte[] content) = ReadFile(URL);
            var part = new ScriptonCdoBodyPart(System.IO.Path.GetFileName(path), content) { Message = this };
            Attachments.Add(part);
            return part;
        }

        /// <summary>
        /// AddRelatedBodyPart(URL, Reference, ReferenceType, [UserName], [Password]) - a resource of the HTML body (an image): multipart/related
        /// with Content-ID: &lt;Reference&gt; (cdoRefTypeId 0) or Content-Location: Reference (cdoRefTypeLocation 1)
        /// </summary>
        [DispId(0x00000087)]
        public ScriptonCdoBodyPart AddRelatedBodyPart(string URL, string Reference, int ReferenceType, [Optional] object? UserName, [Optional] object? Password)
        {
            (string path, byte[] content) = ReadFile(URL);
            var part = new ScriptonCdoBodyPart(System.IO.Path.GetFileName(path), content, CdoPartKind.Related) { Message = this };
            part.SetHeader((ReferenceType == 1) ? "Content-Location" : "Content-ID", (ReferenceType == 1) ? Reference : "<" + Reference + ">");
            _related.Add(part);
            return part;
        }

        /// <summary>
        /// CreateMHTMLBody(URL, [Flags], [UserName], [Password]) - the HTML of a file (a path or a file: URL) becomes the HTML body; a resource that
        /// is not HTML is 0x80040216, as CDOSYS (the resources of the page are not embedded)
        /// </summary>
        [DispId(0x00000088)]
        public void CreateMHTMLBody(string URL, [Optional] object? Flags, [Optional] object? UserName, [Optional] object? Password)
        {
            (string path, byte[] content) = ReadFile(URL);
            string text = Encoding.UTF8.GetString(content);
            string extension = System.IO.Path.GetExtension(path);
            bool html = string.Equals(extension, ".htm", StringComparison.OrdinalIgnoreCase) || string.Equals(extension, ".html", StringComparison.OrdinalIgnoreCase)
                || text.TrimStart().StartsWith("<", StringComparison.Ordinal);
            if (!html)
                throw CdoError(unchecked((int)0x80040216), "The content type was not valid in this context. For example, the root of an MHTML message must be an HTML document.");
            HTMLBody = text;
        }

        /// <summary>
        /// A reply to the sender: To is the sender, Subject "RE: ..", the text and HTML bodies quote the message (as CDOSYS)
        /// </summary>
        [DispId(0x00000089)]
        public ScriptonCdoMessage Reply() => Respond("RE: ", CdoMime.FieldAddresses(From), "", contentTypeFirst: true, attachments: false);

        /// <summary>
        /// A reply to the sender and the recipients: To is the recipients and the sender, CC the copies
        /// </summary>
        [DispId(0x0000008A)]
        public ScriptonCdoMessage ReplyAll()
        {
            string to = string.Join(", ", new[] { CdoMime.FieldAddresses(To), CdoMime.FieldAddresses(From) }.Where(a => a.Length != 0));
            return Respond("RE: ", to, CdoMime.FieldAddresses(CC), contentTypeFirst: true, attachments: false);
        }

        /// <summary>
        /// A forward: Subject "FW: ..", no recipients, the quoted bodies and the attachments
        /// </summary>
        [DispId(0x0000008B)]
        public ScriptonCdoMessage Forward() => Respond("FW: ", "", "", contentTypeFirst: false, attachments: true);

        /// <summary>
        /// Post - NNTP (postusing): Skrypton posts to no news server; without a postusing of 1 / 2 it is 0x80040221, as CDOSYS
        /// </summary>
        [DispId(0x0000008C)]
        public void Post()
        {
            int postUsing = _configuration.GetNumber("postusing", 0);
            if ((postUsing != 1) && (postUsing != 2))
                throw CdoError(unchecked((int)0x80040221), "The \"PostUsing\" configuration value is invalid.");
            throw CdoError(unchecked((int)0x80040211), "The message could not be posted because the news server could not be reached.");
        }

        private ScriptonCdoMessage Respond(string prefix, string to, string cc, bool contentTypeFirst, bool attachments)
        {
            (string text, string html) = CdoMime.Quote(this);
            var response = new ScriptonCdoMessage(_runtimeHost)
            {
                To = to,
                CC = cc,
                Subject = prefix + Subject,
                ContentTypeFirst = contentTypeFirst,
                BodyCharset = "iso-8859-1",
                ThreadTopic = ThreadTopic ?? Subject,
                _configuration = _configuration,
                _threadIndex = _threadIndex,
            };
            response._textBody = text;
            response._htmlBody = html;
            if (attachments)
            {
                foreach (ScriptonCdoBodyPart part in Attachments.Parts)
                    response.Attachments.Add(part.Copy());
            }
            return response;
        }

        [DispId(0x0000006F)]
        public void Send()
        {
            _configuration.Used();
            int sendUsing = _configuration.GetNumber("sendusing", 0);
            if ((sendUsing != SendUsingPort) && (sendUsing != SendUsingPickup))
                throw CdoError(unchecked((int)0x80040220), "The \"SendUsing\" configuration value is invalid.");
            string server = _configuration.GetText("smtpserver") ?? "";
            if ((sendUsing == SendUsingPort) && (server.Trim().Length == 0))
                throw CdoError(unchecked((int)0x8004020A), "The SMTP server name is required, and was not found in the configuration source.");
            if (From.Trim().Length == 0)
            {
                string sendEmailAddress = _configuration.GetText("sendemailaddress") ?? "";
                if (sendEmailAddress.Trim().Length == 0)
                    throw CdoError(unchecked((int)0x8004020D), "At least one of the From or Sender fields is required, and neither was found.");
                From = "\"" + sendEmailAddress.Trim() + "\" <" + sendEmailAddress.Trim() + ">"; // as CDO sets it
            }
            IReadOnlyList<string> to = Addresses(To), cc = Addresses(CC), bcc = Addresses(BCC);
            if ((to.Count + cc.Count + bcc.Count) == 0)
                throw CdoError(unchecked((int)0x8004020C), "At least one recipient is required, but none were found.");
            if (sendUsing == SendUsingPickup)
            {
                SendToPickupDirectory(to.Concat(cc).Concat(bcc));
                return;
            }

            bool authenticate = _configuration.GetNumber("smtpauthenticate", 0) != 0;
            var smtp = new HostSmtpSettings(
                server.Trim(),
                _configuration.GetNumber("smtpserverport", 25),
                authenticate ? (_configuration.GetText("sendusername") ?? "") : null,
                authenticate ? (_configuration.GetText("sendpassword") ?? "") : null,
                _configuration.GetBoolean("smtpusessl"),
                TimeSpan.FromSeconds(_configuration.GetNumber("smtpconnectiontimeout", DefaultTimeoutSeconds)));
            var message = new HostMailMessage(From, to, cc, bcc, Subject, TextBody, (_htmlBody.Length == 0) ? null : _htmlBody, Attachments.Files());
            try
            {
                _mail.Send(message, smtp);
            }
            catch (System.Net.Mail.SmtpException e) when ((e.StatusCode == System.Net.Mail.SmtpStatusCode.GeneralFailure) || (e.InnerException is System.Net.Sockets.SocketException) || (e.InnerException is System.IO.IOException))
            {
                throw CdoError(unchecked((int)0x80040213), "The transport failed to connect to the server.");
            }
        }

        /// <summary>
        /// sendusing 1: the message as a .eml file in the pickup directory (smtpserverpickupdirectory), with X-Receiver / X-Sender and X-Mailer
        /// as CDOSYS writes them - the SMTP service of the machine sends it
        /// </summary>
        private void SendToPickupDirectory(IEnumerable<string> recipients)
        {
            string directory = _configuration.GetText("smtpserverpickupdirectory") ?? "";
            if (directory.Trim().Length == 0)
                throw CdoError(unchecked((int)0x8004020B), "The pickup directory path is required and was not specified.");
            var text = new StringBuilder();
            foreach (string recipient in recipients)
                text.Append("X-Receiver: ").Append(CdoMime.Email(recipient)).Append("\r\n");
            text.Append("X-Sender: ").Append(CdoMime.Email(From)).Append("\r\n");
            text.Append(ToMime(pickup: true));
            string path = System.IO.Path.Combine(directory, Guid.NewGuid().ToString("N").ToUpperInvariant() + ".eml");
            byte[] bytes = CdoMime.Latin1.GetBytes(text.ToString());
            using System.IO.Stream file = _fileSystem.OpenTextFileWrite(path, createIfNotExists: true, overwriteIfExists: true, append: false);
            file.Write(bytes, 0, bytes.Length);
        }

        internal static CustomException CdoError(int number, string description) => new CustomException(number, ErrorSource, description + "\r\n"); // CDO's descriptions end with a line break

        /// <summary>
        /// The tree of body parts as CDOSYS builds it: text; text and HTML in multipart/alternative (HTML with its related parts in
        /// multipart/related); with attachments in multipart/mixed
        /// </summary>
        internal ScriptonCdoBodyPart Build()
        {
            var text = new ScriptonCdoBodyPart(CdoPartKind.Text, "text/plain") { Content = CdoMime.Latin1.GetBytes(EncodeText(_textBody)), ExplicitCharset = BodyCharset };
            ScriptonCdoBodyPart body = text;
            if (_htmlBody.Length != 0)
            {
                var html = new ScriptonCdoBodyPart(CdoPartKind.Html, "text/html") { Content = CdoMime.Latin1.GetBytes(EncodeText(_htmlBody)), ExplicitCharset = BodyCharset };
                ScriptonCdoBodyPart htmlBody = (_related.Count == 0) ? html : new ScriptonCdoBodyPart(CdoPartKind.Container, "multipart/related", new[] { html }.Concat(_related));
                body = new ScriptonCdoBodyPart(CdoPartKind.Container, "multipart/alternative", new[] { text, htmlBody });
            }
            List<ScriptonCdoBodyPart> others = Attachments.Parts.Concat(_extraParts).ToList();
            ScriptonCdoBodyPart root = (others.Count == 0) ? body : new ScriptonCdoBodyPart(CdoPartKind.Container, "multipart/mixed", new[] { body }.Concat(others));
            root.Root = this;
            return root;
        }

        // the bytes of a text body (UTF-8 for text that is not ASCII, as CDOSYS writes it)
        private static string EncodeText(string text) => text.All(c => c < 128) ? text : CdoMime.Latin1.GetString(Encoding.UTF8.GetBytes(text));

        internal void AddExtraPart(ScriptonCdoBodyPart part) => _extraParts.Add(part);

        private static ScriptonCdoBodyPart? Find(ScriptonCdoBodyPart part, Func<ScriptonCdoBodyPart, bool> match) =>
            match(part) ? part : part.Children.Select(c => Find(c, match)).FirstOrDefault(p => p != null);

        /// <summary>
        /// The MIME text of the message as CDOSYS writes it (the header order of a new message, of a reply, of the pickup directory)
        /// </summary>
        internal string ToMime(bool pickup)
        {
            ScriptonCdoBodyPart root = Build();
            var headers = new List<string>();
            List<string> content = root.ContentHeaders(topLevel: true);
            if (ContentTypeFirst)
                headers.Add(content[0]);
            // the order of CDOSYS: a text message (GetStream) Thread-Topic, thread-index; a multipart message or the pickup directory the other
            // way round; a reply thread-index, its recipients, Thread-Topic, Subject
            string topic = ThreadTopic ?? Subject;
            string? threadTopic = (topic.Length != 0) ? "Thread-Topic: " + CdoMime.EncodeWords(topic) : null;
            bool topicFirst = !ContentTypeFirst && !pickup && !root.IsMultipart;
            if (topicFirst && (threadTopic != null))
                headers.Add(threadTopic);
            headers.Add("thread-index: " + _threadIndex);
            if (!topicFirst && !ContentTypeFirst && (threadTopic != null))
                headers.Add(threadTopic);
            foreach (string name in _customFields.Names.Where(n => n.StartsWith(MessageFields.MailHeader, StringComparison.OrdinalIgnoreCase)))
                headers.Add(name.Substring(MessageFields.MailHeader.Length) + ": " + Convert.ToString(_customFields.Get(name), CultureInfo.InvariantCulture));
            AddAddressHeader(headers, "From", From);
            AddAddressHeader(headers, "Reply-To", ReplyTo);
            AddAddressHeader(headers, "Sender", Sender);
            AddAddressHeader(headers, "To", To);
            AddAddressHeader(headers, "Cc", CC);
            if (ContentTypeFirst && (threadTopic != null))
                headers.Add(threadTopic);
            if (Subject.Length != 0)
                headers.Add("Subject: " + CdoMime.EncodeWords(Subject));
            if (Organization.Length != 0)
                headers.Add("Organization: " + Organization);
            if (Keywords.Length != 0)
                headers.Add("Keywords: " + Keywords);
            if (Newsgroups.Length != 0)
                headers.Add("Newsgroups: " + Newsgroups);
            if (FollowUpTo.Length != 0)
                headers.Add("Followup-To: " + FollowUpTo);
            if (MDNRequested)
                headers.Add("Disposition-Notification-To: " + CdoMime.HeaderAddresses(From));
            headers.Add("MIME-Version: 1.0");
            headers.AddRange(ContentTypeFirst ? content.Skip(1) : content);
            if (pickup)
                headers.Add("X-Mailer: Microsoft CDO for Windows 2000");
            headers.Add("Content-Class: urn:content-classes:message");
            headers.Add("Importance: " + ImportanceText);
            headers.Add("Priority: normal");
            headers.Add("X-MimeOLE: Produced By Microsoft MimeOLE");
            return string.Concat(headers.Select(h => h + "\r\n")) + "\r\n" + root.EncodedBody(topLevel: true);
        }

        private static void AddAddressHeader(List<string> headers, string name, string value)
        {
            if (value.Trim().Length != 0)
                headers.Add(name + ": " + CdoMime.HeaderAddresses(value));
        }

        /// <summary>
        /// low, normal (the default) or high - urn:schemas:httpmail:importance 0, 1, 2
        /// </summary>
        internal string ImportanceText { get; set; } = "normal";

        /// <summary>
        /// Reads the MIME text into the message (DataSource.OpenObject): the headers become the properties and the fields, the parts the bodies
        /// and the attachments
        /// </summary>
        internal void LoadMime(string mime)
        {
            (List<(string Name, string Value)> headers, string body) = CdoMime.ParseEntity(mime);
            From = To = CC = BCC = Subject = ReplyTo = Sender = Organization = Keywords = Newsgroups = FollowUpTo = "";
            _textBody = _htmlBody = "";
            Attachments.DeleteAll();
            _related.Clear();
            _extraParts.Clear();
            foreach (string name in _customFields.Names.ToList())
                _customFields.Remove(name);
            foreach ((string name, string value) in headers)
            {
                string decoded = CdoMime.DecodeWords(value);
                switch (name.ToUpperInvariant())
                {
                    case "FROM": From = CdoMime.FieldAddresses(decoded); break;
                    case "TO": To = CdoMime.FieldAddresses(decoded); break;
                    case "CC": CC = CdoMime.FieldAddresses(decoded); break;
                    case "BCC": BCC = CdoMime.FieldAddresses(decoded); break;
                    case "REPLY-TO": ReplyTo = CdoMime.FieldAddresses(decoded); break;
                    case "SENDER": Sender = CdoMime.FieldAddresses(decoded); break;
                    case "SUBJECT": Subject = decoded; break;
                    case "ORGANIZATION": Organization = decoded; break;
                    case "KEYWORDS": Keywords = decoded; break;
                    case "NEWSGROUPS": Newsgroups = decoded; break;
                    case "FOLLOWUP-TO": FollowUpTo = decoded; break;
                    case "IMPORTANCE": ImportanceText = CdoMime.Lower(decoded); break;
                    case "THREAD-INDEX": _threadIndex = decoded; break;
                    case "DATE":
                        if (DateTime.TryParse(decoded, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime sent))
                            SentOn = ReceivedTime = sent;
                        break;
                    case "DISPOSITION-NOTIFICATION-TO": MDNRequested = true; break;
                    case "THREAD-TOPIC":
                    case "MIME-VERSION":
                    case "CONTENT-TYPE":
                    case "CONTENT-TRANSFER-ENCODING":
                    case "CONTENT-CLASS":
                    case "PRIORITY":
                    case "X-MIMEOLE":
                    case "X-MAILER":
                    case "MESSAGE-ID":
                    case "X-RECEIVER":
                    case "X-SENDER":
                        break;
                    default:
                        _customFields.Set(MessageFields.MailHeader + CdoMime.Lower(name), decoded);
                        break;
                }
            }
            LoadParts(headers, body);
        }

        private void LoadParts(List<(string Name, string Value)> headers, string body)
        {
            string contentType = CdoMime.Header(headers, "Content-Type") ?? "text/plain";
            string mediaType = CdoMime.Lower(CdoMime.MainValue(contentType));
            string encoding = CdoMime.Header(headers, "Content-Transfer-Encoding") ?? "7bit";
            string? disposition = CdoMime.Header(headers, "Content-Disposition");
            if (mediaType.StartsWith("multipart/", StringComparison.Ordinal))
            {
                string boundary = CdoMime.Parameter(contentType, "boundary") ?? "";
                foreach (string part in CdoMime.Parts(body, boundary))
                {
                    (List<(string Name, string Value)> partHeaders, string partBody) = CdoMime.ParseEntity(part);
                    LoadParts(partHeaders, partBody);
                }
                return;
            }
            byte[] content = CdoMime.Decode(body, encoding);
            bool attachment = (disposition != null) || (CdoMime.Parameter(contentType, "name") != null);
            if (!attachment && (mediaType == "text/plain") && (_textBody.Length == 0))
            {
                _textBody = Encoding.UTF8.GetString(content);
                return;
            }
            if (!attachment && (mediaType == "text/html") && (_htmlBody.Length == 0))
            {
                _htmlBody = Encoding.UTF8.GetString(content);
                return;
            }
            string fileName = CdoMime.Parameter(disposition, "filename") ?? CdoMime.Parameter(contentType, "name") ?? "";
            var loaded = new ScriptonCdoBodyPart(fileName, content) { ContentMediaType = mediaType };
            if (CdoMime.Header(headers, "Content-ID") is string id)
            {
                loaded.SetHeader("Content-ID", id);
                _related.Add(loaded);
                return;
            }
            Attachments.Add(loaded);
        }

        /// <summary>
        /// The path and the bytes of a file: a path or a file: URL; a missing file is error 80070002, as with CDOSYS
        /// </summary>
        private (string Path, byte[] Content) ReadFile(string url)
        {
            string path = url ?? "";
            if (path.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
                path = LocalPathOf(path);
            if (!_fileSystem.FileExists(path))
                throw CdoError(unchecked((int)0x80070002), "The system cannot find the file specified.");
            using System.IO.StreamReader reader = _fileSystem.OpenTextFileRead(path);
            using var buffer = new System.IO.MemoryStream();
            reader.BaseStream.CopyTo(buffer);
            return (path, buffer.ToArray());
        }

        /// <summary>
        /// The path of a file: URL - the one of Uri.LocalPath, or the text after "file:" as an absolute path (file:////tmp/x.txt on Linux, which
        /// Uri reads as a UNC path), whichever exists
        /// </summary>
        private string LocalPathOf(string url)
        {
            string rest = Uri.UnescapeDataString(url.Substring("file:".Length)).TrimStart('/', '\\');
            var candidates = new List<string>();
            if (Uri.TryCreate(url, UriKind.Absolute, out Uri? uri))
                candidates.Add(uri.LocalPath);
            candidates.Add(rest); // C:/folder/file.txt
            candidates.Add("/" + rest); // /tmp/file.txt
            return candidates.FirstOrDefault(_fileSystem.FileExists) ?? candidates[0];
        }

        /// <summary>
        /// The addresses of To, CC or BCC - separated by "," or ";" (not within quotes or angle brackets)
        /// </summary>
        internal static IReadOnlyList<string> Addresses(string value)
        {
            var addresses = new List<string>();
            var current = new StringBuilder();
            bool quoted = false, bracketed = false;
            foreach (char c in value ?? "")
            {
                if ((c == '"') && !bracketed)
                    quoted = !quoted;
                else if ((c == '<') && !quoted)
                    bracketed = true;
                else if ((c == '>') && !quoted)
                    bracketed = false;
                if (((c == ',') || (c == ';')) && !quoted && !bracketed)
                {
                    Add(addresses, current);
                    continue;
                }
                current.Append(c);
            }
            Add(addresses, current);
            return addresses;
        }

        private static void Add(List<string> addresses, StringBuilder current)
        {
            string address = current.ToString().Trim();
            if (address.Length > 0)
                addresses.Add(address);
            current.Clear();
        }

        /// <summary>
        /// The fields of the message: the headers that its properties make (as CDOSYS lists them, sorted by name) and the ones that the script
        /// set; setting a field of a property sets the property
        /// </summary>
        private sealed class MessageFields : ICdoFieldSource
        {
            internal const string MailHeader = "urn:schemas:mailheader:";
            private const string HttpMail = "urn:schemas:httpmail:";

            private readonly ScriptonCdoMessage _message;

            public MessageFields(ScriptonCdoMessage message)
            {
                _message = message;
            }

            private Dictionary<string, object?> Values()
            {
                ScriptonCdoMessage m = _message;
                ScriptonCdoBodyPart root = m.Build();
                var values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    { "DAV:contentclass", "urn:content-classes:message" },
                    { HttpMail + "content-media-type", root.ContentMediaType },
                    { HttpMail + "hasattachment", m.Attachments.Count != 0 },
                    { HttpMail + "htmldescription", (m._htmlBody.Length == 0) ? null : m._htmlBody },
                    { HttpMail + "textdescription", m._textBody },
                    { MailHeader + "content-class", "urn:content-classes:message" },
                    { MailHeader + "content-transfer-encoding", root.IsMultipart ? null : root.TransferEncoding },
                    { MailHeader + "content-type", root.IsMultipart ? root.ContentMediaType : root.ContentMediaType },
                    { MailHeader + "importance", m.ImportanceText },
                    { MailHeader + "priority", "normal" },
                    { MailHeader + "thread-index", m._threadIndex },
                };
                if (m.From.Length != 0)
                {
                    values[HttpMail + "from"] = CdoMime.FieldAddresses(m.From);
                    values[HttpMail + "fromemail"] = "<" + CdoMime.Email(m.From) + ">";
                    values[HttpMail + "fromname"] = CdoMime.DisplayName(m.From);
                    values[MailHeader + "from"] = CdoMime.FieldAddresses(m.From);
                }
                AddAddresses(values, "to", m.To);
                AddAddresses(values, "cc", m.CC);
                AddAddresses(values, "bcc", m.BCC);
                AddAddresses(values, "reply-to", m.ReplyTo);
                AddAddresses(values, "sender", m.Sender);
                if (m.To.Length != 0)
                    values[HttpMail + "displayto"] = string.Join("; ", Addresses(m.To).Select(CdoMime.DisplayName));
                if (m.Subject.Length != 0)
                {
                    values[HttpMail + "subject"] = m.Subject;
                    values[HttpMail + "normalizedsubject"] = Regex.Replace(m.Subject, @"^((RE|FW|FWD):\s*)+", "", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                    values[HttpMail + "thread-topic"] = m.Subject;
                    values[MailHeader + "subject"] = m.Subject;
                    values[MailHeader + "thread-topic"] = m.Subject;
                }
                AddText(values, MailHeader + "organization", m.Organization);
                AddText(values, MailHeader + "keywords", m.Keywords);
                AddText(values, MailHeader + "newsgroups", m.Newsgroups);
                AddText(values, MailHeader + "followup-to", m.FollowUpTo);
                foreach (string name in m._customFields.Names)
                    values[name] = m._customFields.Get(name);
                return values;
            }

            private static void AddAddresses(Dictionary<string, object?> values, string name, string addresses)
            {
                if (addresses.Trim().Length == 0)
                    return;
                values[HttpMail + name] = CdoMime.FieldAddresses(addresses);
                values[MailHeader + name] = CdoMime.FieldAddresses(addresses);
            }

            private static void AddText(Dictionary<string, object?> values, string name, string text)
            {
                if (text.Length != 0)
                    values[name] = text;
            }

            public IReadOnlyList<string> Names => Values().Keys.OrderBy(n => n, StringComparer.Ordinal).ToList();

            public object? Get(string name) => Values().TryGetValue(name, out object? value) ? value : null;

            public void Set(string name, object? value)
            {
                string text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
                string local = "";
                if (name.StartsWith(MailHeader, StringComparison.OrdinalIgnoreCase))
                    local = name.Substring(MailHeader.Length);
                else if (name.StartsWith(HttpMail, StringComparison.OrdinalIgnoreCase))
                    local = name.Substring(HttpMail.Length);
                ScriptonCdoMessage m = _message;
                switch (CdoMime.Lower(local))
                {
                    case "from": m.From = text; return;
                    case "to": m.To = text; return;
                    case "cc": m.CC = text; return;
                    case "bcc": m.BCC = text; return;
                    case "reply-to": m.ReplyTo = text; return;
                    case "sender": m.Sender = text; return;
                    case "subject": m.Subject = text; return;
                    case "organization": m.Organization = text; return;
                    case "keywords": m.Keywords = text; return;
                    case "newsgroups": m.Newsgroups = text; return;
                    case "followup-to": m.FollowUpTo = text; return;
                    case "textdescription": m.TextBody = text; return;
                    case "htmldescription": m.HTMLBody = text; return;
                    case "importance":
                        m.ImportanceText = (value is string) ? CdoMime.Lower(text) : (Convert.ToInt32(value, CultureInfo.InvariantCulture) switch { 0 => "low", 2 => "high", _ => "normal" });
                        return;
                    default:
                        m._customFields.Set(name, value);
                        return;
                }
            }

            public void Remove(string name) => _message._customFields.Remove(name);

            public int TypeOf(string name) => (Get(name) == null) ? 0 : 8; // adBSTR

            public void Update() => _ = Names.Count; // the values are used as they are set
        }
    }

    /// <summary>
    /// Message.DataSource / BodyPart.DataSource (IDataSource): OpenObject reads the MIME text of an ADODB.Stream ("_Stream") or the content of
    /// another message ("IMessage"); SaveToObject writes it into a stream; Save / SaveTo / Open of a URL need the Exchange store (not supported)
    /// </summary>
    [SourceClassName("IDataSource")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonCdoDataSource : ScriptonIReflectOnClrType
    {
        private readonly ScriptonCdoMessage? _message;
        private readonly ScriptonCdoBodyPart? _part;

        public ScriptonCdoDataSource(ScriptonCdoMessage? message, ScriptonCdoBodyPart? part) : base(typeof(ScriptonCdoDataSource))
        {
            _message = message;
            _part = part;
        }

        [DispId(0x00000001)]
        public object? Source { get; private set; }

        [DispId(0x00000002)]
        public string SourceClass { get; private set; } = "";

        [DispId(0x00000003)]
        public string SourceURL { get; } = "";

        [DispId(0x00000004)]
        public bool IsDirty { get; private set; } = true;

        [DispId(0x00000005)]
        public object? ActiveConnection { get; }

        [DispId(0x00000006)]
        public void OpenObject(object Source, string InterfaceName)
        {
            object? source = (Source is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : Source;
            string mime = source switch
            {
                ScriptonADODBStream stream when string.Equals(InterfaceName, "_Stream", StringComparison.OrdinalIgnoreCase) => CdoStreams.ReadAll(stream),
                ScriptonCdoMessage message => message.ToMime(pickup: false),
                ScriptonCdoBodyPart part => part.ToMime(),
                _ => throw CustomException.AsGiven(unchecked((int)0x80004002), "", "No such interface supported\r\n"),
            };
            if (_message != null)
                _message.LoadMime(mime);
            else
                _part!.LoadMime(mime);
            this.Source = source;
            SourceClass = InterfaceName ?? "";
            IsDirty = false;
        }

        [DispId(0x00000007)]
        public void SaveToObject(object Target, string InterfaceName)
        {
            object? target = (Target is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : Target;
            string mime = (_message != null) ? _message.ToMime(pickup: false) : _part!.ToMime();
            switch (target)
            {
                case ScriptonADODBStream stream:
                    CdoStreams.Write(stream, mime);
                    break;
                case ScriptonCdoMessage message:
                    message.LoadMime(mime);
                    break;
                default:
                    throw CustomException.AsGiven(unchecked((int)0x80004002), "", "No such interface supported\r\n");
            }
            IsDirty = false;
        }

        [DispId(0x00000008)]
        public void Open(string SourceURL, [Optional] object? ActiveConnection, [Optional] object? Mode, [Optional] object? CreateOptions, [Optional] object? Options, [Optional] object? UserName, [Optional] object? Password) => throw NoStore();

        [DispId(0x00000009)]
        public void Save() => throw NoStore();

        [DispId(0x0000000A)]
        public void SaveTo(string SourceURL, [Optional] object? ActiveConnection, [Optional] object? Mode, [Optional] object? CreateOptions, [Optional] object? Options, [Optional] object? UserName, [Optional] object? Password) => throw NoStore();

        [DispId(0x0000000B)]
        public void SaveToContainer(string ContainerURL, [Optional] object? ActiveConnection, [Optional] object? Mode, [Optional] object? CreateOptions, [Optional] object? Options, [Optional] object? UserName, [Optional] object? Password) => throw NoStore();

        // the URLs of a data source are items of the Exchange store
        private CustomException NoStore() => CustomException.AsGiven(unchecked((int)0x80004001), (_message != null) ? ScriptonCdoMessage.ErrorSource : "", "Not implemented\r\n");
    }

    /// <summary>
    /// The ADODB.Stream objects of CDO: the MIME text (GetStream), the content of a part
    /// </summary>
    internal static class CdoStreams
    {
        public static ScriptonADODBStream Text(IRuntimeHost runtimeHost, string text)
        {
            var stream = new ScriptonADODBStream(runtimeHost);
            stream.Open();
            stream.Charset = "iso-8859-1";
            stream.WriteAllText(text);
            stream.Position = 0;
            return stream;
        }

        public static ScriptonADODBStream Binary(IRuntimeHost runtimeHost, byte[] content)
        {
            var stream = new ScriptonADODBStream(runtimeHost) { Type = 1 };
            stream.Open();
            stream.Write(content);
            stream.Position = 0;
            return stream;
        }

        public static string ReadAll(ScriptonADODBStream stream)
        {
            int position = stream.Position;
            stream.Position = 0;
            string text = (stream.Type == 1) ? CdoMime.Latin1.GetString((byte[])stream.Read()) : stream.ReadAllText();
            stream.Position = position;
            return text;
        }

        public static void Write(ScriptonADODBStream stream, string text)
        {
            if (stream.State == 0)
                stream.Open();
            if (stream.Type == 1)
                stream.Write(CdoMime.Latin1.GetBytes(text));
            else
                stream.WriteAllText(text);
        }
    }

    internal enum CdoPartKind
    {
        Container,
        Text,
        Html,
        Attachment,
        Related,
        Other,
    }

    /// <summary>
    /// The body parts of a CDO.Message (Attachments) or of a body part (IBodyParts - issue #175): Count, Item(index) from 1, For Each,
    /// Delete(index or part), DeleteAll, Add; an index out of range is error 8002000B (Invalid index.), as with CDOSYS
    /// </summary>
    [SourceClassName("IBodyParts")]
    [System.Reflection.DefaultMember("Item")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
#pragma warning disable CA1010 // Generic IEnumerable<T> - For Each of a script enumerates the parts as variants
    internal sealed class ScriptonCdoBodyParts : ScriptonIReflectOnClrType, System.Collections.IEnumerable
#pragma warning restore CA1010
    {
        private readonly List<ScriptonCdoBodyPart> _parts;
        private readonly ScriptonCdoBodyPart? _owner;

        public ScriptonCdoBodyParts() : this(new List<ScriptonCdoBodyPart>(), null)
        {
        }

        internal ScriptonCdoBodyParts(List<ScriptonCdoBodyPart> parts, ScriptonCdoBodyPart? owner) : base(typeof(ScriptonCdoBodyParts))
        {
            _parts = parts;
            _owner = owner;
        }

        [DispId(1)]
        public int Count => _parts.Count;

        [DispId(0)]
        [IsDefault]
        public ScriptonCdoBodyPart Item(object Index) => _parts[IndexOf(Index)];

        [DispId(2)]
        public void Delete(object Varbodypart)
        {
            object? value = (Varbodypart is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : Varbodypart;
            _parts.RemoveAt((value is ScriptonCdoBodyPart part) ? _parts.IndexOf(part) is int index && (index >= 0) ? index : throw InvalidIndex() : IndexOf(value));
        }

        [DispId(3)]
        public void DeleteAll() => _parts.Clear();

        /// <summary>
        /// Add([Index]) - a new body part (as BodyPart.AddBodyPart)
        /// </summary>
        [DispId(4)]
        public ScriptonCdoBodyPart Add([Optional] object? Index) => (_owner != null) ? _owner.AddBodyPart(Index) : AddNew();

        private ScriptonCdoBodyPart AddNew()
        {
            var part = new ScriptonCdoBodyPart(CdoPartKind.Other, "");
            _parts.Add(part);
            return part;
        }

        [DispId(-4)] // DISPID_NEWENUM
#pragma warning disable CA1707 // The name is the COM member name
        public System.Collections.IEnumerator _NewEnum() => GetEnumerator();
#pragma warning restore CA1707

        public System.Collections.IEnumerator GetEnumerator() => _parts.ToArray().GetEnumerator();

        internal IReadOnlyList<ScriptonCdoBodyPart> Parts => _parts;

        internal void Add(ScriptonCdoBodyPart part) => _parts.Add(part);

        internal IReadOnlyList<HostMailAttachment> Files() => _parts.Select(p => new HostMailAttachment(p.FileName, p.ContentMediaType, p.Content)).ToList();

        private int IndexOf(object? index)
        {
            double number;
            try
            {
                number = Convert.ToDouble((index is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : index, CultureInfo.InvariantCulture);
            }
            catch (Exception e) when ((e is FormatException) || (e is InvalidCastException))
            {
                throw InvalidIndex();
            }
            int position = (int)Math.Round(number);
            if ((position < 1) || (position > _parts.Count))
                throw InvalidIndex();
            return position - 1;
        }

        private static CustomException InvalidIndex() => new CustomException(unchecked((int)0x8002000B), "CDO.Message.1", "Invalid index.\r\n");
    }

    /// <summary>
    /// A body part of a CDO.Message (IBodyPart - issue #175): an attachment, the text or HTML body, a multipart container; its headers as Fields,
    /// its parts, the decoded / encoded content as streams, SaveToFile
    /// </summary>
    [SourceClassName("IBodyPart")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonCdoBodyPart : ScriptonIReflectOnClrType
    {
        // the media types that Windows (the registry) gives the common extensions - others are application/octet-stream
        private static readonly Dictionary<string, string> MediaTypes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            { ".txt", "text/plain" }, { ".log", "text/plain" }, { ".xml", "text/xml" }, { ".htm", "text/html" }, { ".html", "text/html" },
            { ".csv", "application/vnd.ms-excel" }, { ".pdf", "application/pdf" }, { ".zip", "application/x-zip-compressed" },
            { ".png", "image/png" }, { ".jpg", "image/jpeg" }, { ".jpeg", "image/jpeg" }, { ".gif", "image/gif" }, { ".bmp", "image/bmp" },
            { ".doc", "application/msword" }, { ".xls", "application/vnd.ms-excel" },
            { ".docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
            { ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
        };

        private readonly List<ScriptonCdoBodyPart> _children = new List<ScriptonCdoBodyPart>();
        private readonly List<(string Name, string Value)> _headers = new List<(string Name, string Value)>();
        private string? _transferEncoding;
        private string _boundary = "";

        /// <summary>
        /// An attachment of a file
        /// </summary>
        public ScriptonCdoBodyPart(string fileName, byte[] content) : this(fileName, content, CdoPartKind.Attachment)
        {
        }

        internal ScriptonCdoBodyPart(string fileName, byte[] content, CdoPartKind kind) : base(typeof(ScriptonCdoBodyPart))
        {
            Kind = kind;
            FileName = fileName;
            Content = content;
            ContentMediaType = MediaTypes.TryGetValue(System.IO.Path.GetExtension(fileName), out string? mediaType) ? mediaType : "application/octet-stream";
            Fields = new ScriptonCdoFields(new PartFields(this));
            DataSource = new ScriptonCdoDataSource(null, this);
        }

        internal ScriptonCdoBodyPart(CdoPartKind kind, string mediaType, IEnumerable<ScriptonCdoBodyPart>? children = null) : this("", Array.Empty<byte>(), kind)
        {
            ContentMediaType = mediaType;
            foreach (ScriptonCdoBodyPart child in children ?? Array.Empty<ScriptonCdoBodyPart>())
            {
                child.ParentPart = this;
                _children.Add(child);
            }
        }

        internal CdoPartKind Kind { get; }

        internal IReadOnlyList<ScriptonCdoBodyPart> Children => _children;

        internal ScriptonCdoBodyPart? ParentPart { get; private set; }

        /// <summary>
        /// The message of a root part (AddBodyPart on it adds a part to the message)
        /// </summary>
        internal ScriptonCdoMessage? Root { get; set; }

        internal string? ExplicitCharset { get; set; }

        internal bool IsMultipart => ContentMediaType.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase);

#pragma warning disable CA1819 // The content is handed over as is
        internal byte[] Content { get; set; }
#pragma warning restore CA1819

        [DispId(0x00000068)]
        public string FileName { get; private set; }

        [DispId(0x00000066)]
        public string ContentMediaType { get; set; }

        /// <summary>
        /// 7bit for ASCII content without line breaks (attachments: base64 otherwise), as CDOSYS chooses it before it sends the message
        /// </summary>
        [DispId(0x00000067)]
        public string ContentTransferEncoding
        {
            get => _transferEncoding ?? (IsMultipart ? "7bit" : TransferEncoding);
            set => _transferEncoding = value;
        }

        /// <summary>
        /// The charset the script set ("" if none, also for the text and HTML parts that CDOSYS writes as iso-8859-1)
        /// </summary>
        [DispId(0x00000069)]
        public string Charset
        {
            get => ExplicitCharset ?? "";
            set => ExplicitCharset = value;
        }

        [DispId(0x0000006A)]
        public string ContentClass { get; set; } = "";

        [DispId(0x0000006B)]
        public string ContentClassName { get; set; } = "";

        [DispId(0x0000006C)]
        public ScriptonCdoFields Fields { get; }

        [DispId(0x0000006D)]
        public ScriptonCdoDataSource DataSource { get; }

        /// <summary>
        /// The parts of a multipart part
        /// </summary>
        [DispId(0x0000006E)]
        public ScriptonCdoBodyParts BodyParts => new ScriptonCdoBodyParts(_children, this);

        /// <summary>
        /// The part that contains this one; the root part has none (0x800CCE05, as CDOSYS)
        /// </summary>
        [DispId(0x0000006F)]
        public ScriptonCdoBodyPart Parent
        {
            get
            {
                if ((ParentPart == null) && (Message != null))
                    Message.Build(); // an attachment is in the tree of its message
                return ParentPart ?? throw ScriptonCdoMessage.NotFound();
            }
        }

        /// <summary>
        /// The message of an attachment or a related part
        /// </summary>
        internal ScriptonCdoMessage? Message { get; set; }

        /// <summary>
        /// AddBodyPart([Index]) - a new empty part in this one (of the root part: a part of the message)
        /// </summary>
        [DispId(0x00000070)]
        public ScriptonCdoBodyPart AddBodyPart([Optional] object? Index)
        {
            var part = new ScriptonCdoBodyPart(CdoPartKind.Other, "") { ParentPart = this };
            _children.Add(part);
            Root?.AddExtraPart(part);
            return part;
        }

        [DispId(0x00000071)]
        public ScriptonADODBStream GetDecodedContentStream() =>
            ContentMediaType.StartsWith("text/", StringComparison.OrdinalIgnoreCase)
                ? CdoStreams.Text(RuntimeHostOf(), CdoMime.Latin1.GetString(Content))
                : CdoStreams.Binary(RuntimeHostOf(), Content);

        [DispId(0x00000072)]
        public ScriptonADODBStream GetEncodedContentStream() => CdoStreams.Text(RuntimeHostOf(), EncodedBody(topLevel: false) + "\r\n");

        /// <summary>
        /// GetFieldParameter(FieldName, Parameter) - a parameter of a header ("name" of content-type)
        /// </summary>
        [DispId(0x00000073)]
        public string GetFieldParameter(string FieldName, string Parameter) => CdoMime.Parameter(Convert.ToString(Fields.Item(FieldName).Value, CultureInfo.InvariantCulture), Parameter ?? "") ?? "";

        [DispId(0x00000074)]
        public object GetInterface(string Interface) => (Interface ?? "").ToUpperInvariant() switch
        {
            "IDATASOURCE" => DataSource,
            "IBODYPART" => this,
            _ => throw CustomException.AsGiven(unchecked((int)0x80004002), "", "No such interface supported\r\n"),
        };

        /// <summary>
        /// The MIME text of the part (its headers and its encoded content) as an ADODB.Stream
        /// </summary>
        [DispId(0x00000075)]
        public ScriptonADODBStream GetStream() => CdoStreams.Text(RuntimeHostOf(), ToMime());

        /// <summary>
        /// SaveToFile(FileName) - the decoded content
        /// </summary>
        [DispId(0x00000076)]
        public void SaveToFile(string FileName)
        {
            IRuntimeHost host = RuntimeHostOf();
            IHostFileSystemHostService fileSystem = host.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;
            using System.IO.Stream file = fileSystem.OpenTextFileWrite(FileName, createIfNotExists: true, overwriteIfExists: true, append: false);
            file.Write(Content, 0, Content.Length);
        }

        private static IRuntimeHost? _defaultHost;

        // the host of the message (a part made from a file keeps none: the process file system)
        private IRuntimeHost RuntimeHostOf()
        {
            for (ScriptonCdoBodyPart? part = this; part != null; part = part.ParentPart)
            {
                if ((part.Root ?? part.Message) is ScriptonCdoMessage message)
                    return message.RuntimeHost;
            }
            return _defaultHost ??= new NoServicesHost();
        }

        private sealed class NoServicesHost : IRuntimeHost
        {
            public T? TryGetRuntimeHostService<T>() where T : class => null;
        }

        internal void SetHeader(string name, string value) => _headers.Add((name, value));

        internal ScriptonCdoBodyPart Copy() => new ScriptonCdoBodyPart(FileName, Content, Kind) { ContentMediaType = ContentMediaType };

        /// <summary>
        /// The transfer encoding CDOSYS writes for the content
        /// </summary>
        internal string TransferEncoding => _transferEncoding ?? Kind switch
        {
            CdoPartKind.Text => CdoMime.TextEncoding(CdoMime.Latin1.GetString(Content), html: false),
            CdoPartKind.Html => CdoMime.TextEncoding(CdoMime.Latin1.GetString(Content), html: true),
            _ => CdoMime.BinaryEncoding(Content),
        };

        /// <summary>
        /// The Content-* headers of the part (Content-Type with its parameters first)
        /// </summary>
        internal List<string> ContentHeaders(bool topLevel)
        {
            var headers = new List<string>();
            if (IsMultipart)
            {
                if (_boundary.Length == 0)
                    _boundary = CdoMime.NewBoundary(Depth());
                headers.Add("Content-Type: " + CdoMime.ParameterValue(ContentMediaType, new[] { ("boundary", _boundary) }));
                return headers;
            }
            var parameters = new List<(string Name, string Value)>();
            string? charset = ExplicitCharset ?? ((!topLevel && (Kind == CdoPartKind.Text)) ? "iso-8859-1" : null);
            if (charset != null)
                parameters.Add(("charset", charset));
            if (((Kind == CdoPartKind.Attachment) || (Kind == CdoPartKind.Related)) && (FileName.Length != 0))
                parameters.Add(("name", FileName));
            headers.Add("Content-Type: " + CdoMime.ParameterValue(ContentMediaType.Length == 0 ? "text/plain" : ContentMediaType, parameters));
            headers.Add("Content-Transfer-Encoding: " + TransferEncoding);
            headers.AddRange(_headers.Select(h => h.Name + ": " + h.Value));
            if ((Kind == CdoPartKind.Attachment) && (FileName.Length != 0))
                headers.Add("Content-Disposition: " + CdoMime.ParameterValue("attachment", new[] { ("filename", FileName) }));
            return headers;
        }

        private int Depth()
        {
            int depth = 0;
            for (ScriptonCdoBodyPart? part = ParentPart; part != null; part = part.ParentPart)
                depth++;
            return depth;
        }

        /// <summary>
        /// The content as CDOSYS writes it: the encoded bytes; a multipart part its parts between the boundaries (the root with the preamble)
        /// </summary>
        internal string EncodedBody(bool topLevel)
        {
            if (!IsMultipart)
                return CdoMime.Latin1.GetString(CdoMime.Encode(Content, TransferEncoding));
            if (_boundary.Length == 0)
                ContentHeaders(topLevel);
            var text = new StringBuilder(topLevel ? CdoMime.Preamble : "");
            foreach (ScriptonCdoBodyPart child in _children)
                text.Append("\r\n--").Append(_boundary).Append("\r\n").Append(child.ToMime());
            return text.Append("\r\n--").Append(_boundary).Append("--\r\n").ToString();
        }

        internal string ToMime() => string.Concat(ContentHeaders(topLevel: false).Select(h => h + "\r\n")) + "\r\n" + EncodedBody(topLevel: false);

        /// <summary>
        /// Reads the MIME text of a part into this one (its media type, file name and decoded content)
        /// </summary>
        internal void LoadMime(string mime)
        {
            (List<(string Name, string Value)> headers, string body) = CdoMime.ParseEntity(mime);
            string contentType = CdoMime.Header(headers, "Content-Type") ?? "text/plain";
            ContentMediaType = CdoMime.MainValue(contentType);
            FileName = CdoMime.Parameter(CdoMime.Header(headers, "Content-Disposition"), "filename") ?? CdoMime.Parameter(contentType, "name") ?? FileName;
            Content = CdoMime.Decode(body, CdoMime.Header(headers, "Content-Transfer-Encoding") ?? "7bit");
        }

        /// <summary>
        /// The fields of a part: its Content-* headers (urn:schemas:mailheader:*) and urn:schemas:httpmail:content-media-type /
        /// content-disposition-type
        /// </summary>
        private sealed class PartFields : ICdoFieldSource
        {
            private readonly ScriptonCdoBodyPart _part;
            private readonly CdoFieldStore _custom = new CdoFieldStore(fieldType: 8);

            public PartFields(ScriptonCdoBodyPart part)
            {
                _part = part;
            }

            private Dictionary<string, object?> Values()
            {
                var values = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
                {
                    { "urn:schemas:httpmail:content-media-type", _part.ContentMediaType },
                };
                foreach (string header in _part.ContentHeaders(topLevel: false))
                {
                    int colon = header.IndexOf(':');
                    values["urn:schemas:mailheader:" + CdoMime.Lower(header.Substring(0, colon))] = Regex.Replace(header.Substring(colon + 1), "\r\n\t", " ").Trim();
                }
                if ((_part.Kind == CdoPartKind.Attachment) && (_part.FileName.Length != 0))
                    values["urn:schemas:httpmail:content-disposition-type"] = "attachment";
                foreach (string name in _custom.Names)
                    values[name] = _custom.Get(name);
                return values;
            }

            public IReadOnlyList<string> Names => Values().Keys.OrderBy(n => n, StringComparer.Ordinal).ToList();

            public object? Get(string name) => Values().TryGetValue(name, out object? value) ? value : null;

            public void Set(string name, object? value)
            {
                if (string.Equals(name, "urn:schemas:httpmail:content-media-type", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(name, "urn:schemas:mailheader:content-type", StringComparison.OrdinalIgnoreCase))
                {
                    _part.ContentMediaType = CdoMime.MainValue(Convert.ToString(value, CultureInfo.InvariantCulture));
                    return;
                }
                if (string.Equals(name, "urn:schemas:mailheader:content-transfer-encoding", StringComparison.OrdinalIgnoreCase))
                {
                    _part.ContentTransferEncoding = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
                    return;
                }
                _custom.Set(name, value);
            }

            public void Remove(string name) => _custom.Remove(name);

            public int TypeOf(string name) => (Get(name) == null) ? 0 : 8; // adBSTR

            public void Update() => _ = Names.Count; // the values are used as they are set
        }
    }
    /// <summary>
    /// The text of an HTML body, as CDO makes it (MimeOLE): the text of the elements with the white space collapsed, a line break for br, div and
    /// a table row, an empty line after a paragraph, a heading and a list, "*" and a tab before a list item, a tab after a table cell; the content
    /// of head, script and style is left out and the character references are decoded (a non-breaking space is a space)
    /// </summary>
    internal static class CdoHtmlText
    {
        private static readonly Regex Skipped = new Regex(@"<(head|script|style|title)\b[^>]*>.*?</\1\s*>", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant);
        private static readonly Regex Token = new Regex(@"<(/?)([a-zA-Z][a-zA-Z0-9]*)[^>]*>|<!--.*?-->|[^<]+|<", RegexOptions.Singleline | RegexOptions.CultureInvariant);
        private static readonly Regex WhiteSpace = new Regex(@"\s+", RegexOptions.CultureInvariant);

        public static string ToText(string html)
        {
            var text = new StringBuilder();
            foreach (Match token in Token.Matches(Skipped.Replace(html ?? "", "")))
            {
                if (!token.Groups[2].Success)
                {
                    if (token.Value.StartsWith("<!--", StringComparison.Ordinal))
                        continue;
                    string content = WhiteSpace.Replace(WebUtility.HtmlDecode(token.Value).Replace(' ', ' ').Replace("\r", " ").Replace("\n", " "), " ");
                    if (AtLineStart(text))
                        content = content.TrimStart(' ');
                    text.Append(content);
                    continue;
                }
                bool end = token.Groups[1].Value == "/";
                switch (token.Groups[2].Value.ToUpperInvariant())
                {
                    case "BR":
                        text.Append("\r\n");
                        break;
                    case "P":
                        if (end)
                            text.Append("\r\n\r\n");
                        break;
                    case "DIV":
                    case "TR":
                        if (end)
                            text.Append("\r\n");
                        break;
                    case "H1":
                    case "H2":
                    case "H3":
                    case "H4":
                    case "H5":
                    case "H6":
                        text.Append(end ? "\r\n\r\n" : "\r\n");
                        break;
                    case "UL":
                    case "OL":
                        if (end)
                            text.Append("\r\n");
                        else if (!AtLineStart(text))
                            text.Append("\r\n\r\n");
                        break;
                    case "LI":
                        text.Append(end ? "\r\n" : "*\t");
                        break;
                    case "TD":
                    case "TH":
                        if (end)
                            text.Append('\t');
                        break;
                }
            }
            return text.ToString();
        }

        private static bool AtLineStart(StringBuilder text) => (text.Length == 0) || (text[text.Length - 1] == '\n') || (text[text.Length - 1] == '\t');
    }
}
