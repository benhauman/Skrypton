// Moved from the test project as-is; it was written without nullable reference type annotations
#nullable disable
// The members are bound by name from scripts (so they must stay instance members) and the names mirror the COM type library
#pragma warning disable CA1822, CA1008, CA1711, CA1716, CA1309, CA1859
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.RuntimeSupport.Attributes;

//D:\projects.ToDelete\ConsoleApp2\obj\Debug\net10.0\Interop.MSXML2.dll
namespace Skrypton.RuntimeSupport.Components
{
    // test with 'CT125_ClientComputer_Dialog_349_ButtonGeneralInfo_Click'

    [SourceClassName("DOMDocument")] // for TYPENAME(CreateObject("Msxml2.DOMDocument"))
    [ComVisible(true)] // Required because .NET can auto‑implement IDispatch when (1):COM‑visible:true, (2): interface mode:AutoDispatch and (3): DISPID(0) & DISPIDs used
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    // [DefaultMember("Item")]
    internal class ScriptonMsxml2DOMDocument //  see "Msxml2.DOMDocument" from Interop.MSXML2.dll, 'MSXML2.DOMDocument60'
    {
        /// <summary>
        /// The ProgIDs of the MSXML 3 document (TypeName DOMDocument, SelectionLanguage XSLPattern with Windows VBScript - issue #108)
        /// </summary>
        public static readonly IReadOnlyCollection<string> ProgIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Msxml2.DOMDocument", "Msxml2.DOMDocument.3.0", "Msxml2.FreeThreadedDOMDocument", "Msxml2.FreeThreadedDOMDocument.3.0",
            "Microsoft.XMLDOM", "Microsoft.XMLDOM.1.0", "Microsoft.FreeThreadedXMLDOM", "Microsoft.FreeThreadedXMLDOM.1.0", "MSXML.DOMDocument",
        };

        // the DOMDocument object of an XmlDocument (parentNode of the root element, ownerDocument of a node)
        private static readonly ConditionalWeakTable<XmlDocument, ScriptonMsxml2DOMDocument> Documents = new ConditionalWeakTable<XmlDocument, ScriptonMsxml2DOMDocument>();

        private readonly XmlDocument _xmldoc = new XmlDocument();
        private readonly IHostFileSystemHostService _fileSystem;
        private readonly IRuntimeHost _runtimeHost;
        private object _onReadyStateChange;

        internal static ScriptonMsxml2DOMDocument Of(XmlDocument document) => (document != null) && Documents.TryGetValue(document, out ScriptonMsxml2DOMDocument wrapper) ? wrapper : null;

        internal XmlDocument Xml => _xmldoc;

        /// <summary>
        /// An MSXML 6 document (the errors of MSXML 6, importNode, validateNode)
        /// </summary>
        internal virtual bool IsMsxml6 => false;

        /// <summary>
        /// save writes the file through the host's IHostFileSystemHostService (or the process file system if the host has none), like the
        /// FileSystemObject
        /// </summary>
        public ScriptonMsxml2DOMDocument(IRuntimeHost runtimeHost)
        {
            if (runtimeHost == null)
                throw new ArgumentNullException(nameof(runtimeHost));
            _fileSystem = runtimeHost.TryGetRuntimeHostService<IHostFileSystemHostService>() ?? DefaultHostFileSystemHostService.Instance;
            _runtimeHost = runtimeHost;
            Documents.Add(_xmldoc, this);
        }

        // the IXMLDOMNode members of the document

        public string nodeName => "#document";

        public int nodeType => 9;

        public string nodeTypeString => "document";

        /// <summary>
        /// Null; setting it is an error (as MSXML)
        /// </summary>
        public object nodeValue
        {
            get => DBNull.Value;
            set => throw MsxmlNode.WrongNodeType(_xmldoc);
        }

        public object nodeTypedValue
        {
            get => DBNull.Value;
            set => throw MsxmlNode.WrongNodeType(_xmldoc);
        }

        /// <summary>
        /// The text of the document (setting it is an error, as MSXML)
        /// </summary>
        public string text
        {
            get => _xmldoc.InnerText;
            set => throw MsxmlNode.WrongNodeType(_xmldoc);
        }

        public string baseName => "";

        public string prefix => "";

        public string namespaceURI => "";

        public object dataType => DBNull.Value;

        public bool parsed => true;

        public bool specified => true;

        public object attributes
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object definition
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object parentNode
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object ownerDocument
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object previousSibling
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object nextSibling
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object lastChild
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_xmldoc.LastChild);
        }

        public MyXMLDOMNodeList childNodes => new MyXMLDOMNodeList(_xmldoc.ChildNodes);

        public bool hasChildNodes() => _xmldoc.HasChildNodes;

        /// <summary>
        /// A new document of the same kind with the children of this one (deep) or empty
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object cloneNode(bool deep)
        {
            ScriptonMsxml2DOMDocument copy = IsMsxml6 ? new ScriptonMsxml2DOMDocument60(_runtimeHost) : new ScriptonMsxml2DOMDocument(_runtimeHost);
            if (deep)
            {
                foreach (XmlNode child in _xmldoc.ChildNodes)
                    copy._xmldoc.AppendChild(copy._xmldoc.ImportNode(child, deep: true));
            }
            return copy;
        }

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object removeChild(object childNode) => MsxmlNode.RemoveChild(_xmldoc, MyXMLDOMNodeBase.NodeOf(childNode));

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object replaceChild(object newChild, object oldChild) => MsxmlNode.ReplaceChild(_xmldoc, MyXMLDOMNodeBase.NodeOf(newChild), MyXMLDOMNodeBase.NodeOf(oldChild));

        public string transformNode(object stylesheet) => MsxmlNode.Transform(_xmldoc, stylesheet);

        public void transformNodeToObject(object stylesheet, object outputObject) => MsxmlNode.TransformToObject(_xmldoc, stylesheet, outputObject);

        // the members of IXMLDOMDocument / IXMLDOMDocument2 / IXMLDOMDocument3

        /// <summary>
        /// The &lt;!DOCTYPE&gt; of the document (IXMLDOMDocumentType), Nothing if it has none
        /// </summary>
        public object doctype
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_xmldoc.DocumentType);
        }

        public MyXMLDOMImplementation implementation => new MyXMLDOMImplementation();

        /// <summary>
        /// The namespace URIs that the document declares
        /// </summary>
        public object namespaces => IsMsxml6 ? new MyXMLDOMSchemaCollection2(_xmldoc) : new MyXMLDOMSchemaCollection(_xmldoc);

        /// <summary>
        /// The schema collection to validate with (Null until the script sets one; Skrypton does not validate against it)
        /// </summary>
        public object schemas { get; set; } = DBNull.Value;

        /// <summary>
        /// The URL of the last load ("file:///C:/.." for a path; "" after loadXML)
        /// </summary>
        public string url { get; private set; } = "";

        /// <summary>
        /// 4 (completed): documents are loaded synchronously
        /// </summary>
        public int readyState { get; private set; } = 4;

        /// <summary>
        /// Nothing is loading (loads are synchronous)
        /// </summary>
        public void abort() => readyState = 4;

        /// <summary>
        /// The procedure (GetRef) that is called while load / loadXML run: readyState 1, 2, 3, 4 (as MSXML)
        /// </summary>
        public object onreadystatechange
        {
            [param: MarshalAs(UnmanagedType.IDispatch)] // VBScript passes the procedure of GetRef, as to the IDispatch property of MSXML
            set => _onReadyStateChange = (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;
        }

        /// <summary>
        /// Kept (MSXML calls it while data arrive during an asynchronous load - loads are synchronous)
        /// </summary>
        public object ondataavailable
        {
            [param: MarshalAs(UnmanagedType.IDispatch)]
            set => OnDataAvailable = value;
        }

        internal object OnDataAvailable { get; private set; }

        /// <summary>
        /// Kept (MSXML calls it for each node of an XSLT transformation - Skrypton transforms with .NET)
        /// </summary>
        public object ontransformnode
        {
            [param: MarshalAs(UnmanagedType.IDispatch)]
            set => OnTransformNode = value;
        }

        internal object OnTransformNode { get; private set; }

        private void ChangeState(int state)
        {
            readyState = state;
            if (_onReadyStateChange is Delegate handler)
                handler.DynamicInvoke(new object[handler.GetType().GetMethod("Invoke")!.GetParameters().Length]);
        }

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object createComment(string data) => ScriptonXmlNodeFactory.Create(_xmldoc.CreateComment(data ?? ""));

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object createDocumentFragment() => ScriptonXmlNodeFactory.Create(_xmldoc.CreateDocumentFragment());

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object createEntityReference(string name) => ScriptonXmlNodeFactory.Create(_xmldoc.CreateEntityReference(name ?? ""));

        private static readonly string[] NodeTypeNames =
        {
            "", "element", "attribute", "text", "cdatasection", "entityreference", "", "processinginstruction", "comment", "", "", "documentfragment",
        };

        /// <summary>
        /// createNode(type, name, namespaceURI) - the type as a number (1 element, 2 attribute, 3 text, 4 CDATA, 5 entity reference, 7 processing
        /// instruction, 8 comment, 11 document fragment) or its name ("element"); another type is error 5
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object createNode(object type, string name, string namespaceURI)
        {
            object kind = (type is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : type;
            int nodeType = (kind is string typeName)
                ? Array.FindIndex(NodeTypeNames, n => (n.Length > 0) && string.Equals(n, typeName, StringComparison.OrdinalIgnoreCase))
                : Convert.ToInt32(kind, System.Globalization.CultureInfo.InvariantCulture);
            string uri = namespaceURI ?? "";
            XmlNode node = nodeType switch
            {
                1 => _xmldoc.CreateElement(name ?? "", uri),
                2 => _xmldoc.CreateAttribute(name ?? "", uri),
                3 => _xmldoc.CreateTextNode(""),
                4 => _xmldoc.CreateCDataSection(""),
                5 => _xmldoc.CreateEntityReference(name ?? ""),
                7 => _xmldoc.CreateProcessingInstruction(name ?? "", ""),
                8 => _xmldoc.CreateComment(""),
                11 => _xmldoc.CreateDocumentFragment(),
                _ => throw new Skrypton.RuntimeSupport.Exceptions.InvalidProcedureCallOrArgumentException("'DOMDocument.createNode'"),
            };
            return ScriptonXmlNodeFactory.Create(node);
        }

        /// <summary>
        /// The elements of the name ("*" all) in document order (IXMLDOMSelection)
        /// </summary>
        public MyXMLDOMNodeList getElementsByTagName(string tagName) => new MyXMLDOMNodeList(_xmldoc.GetElementsByTagName(tagName ?? ""));

        /// <summary>
        /// A copy of a node of another document for this one (MSXML 6; MSXML 3 returns Nothing)
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object importNode(object node, bool deep) => IsMsxml6 ? ScriptonXmlNodeFactory.Create(_xmldoc.ImportNode(MyXMLDOMNodeBase.NodeOf(node), deep)) : null;

        /// <summary>
        /// The element with the ID (an attribute that the DTD declares as ID); Nothing if there is none - MSXML 3 knows the IDs only when the
        /// document was validated while it was parsed (validateOnParse)
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object nodeFromID(string idString)
        {
            if (!IsMsxml6 && !validateOnParse)
                return null;
            // the attributes that the DTD declares as ID ("<!ATTLIST root id ID #IMPLIED>")
            var ids = Regex.Matches(_xmldoc.DocumentType?.InternalSubset ?? "", @"<!ATTLIST\s+(?<element>\S+)\s+(?<attribute>\S+)\s+ID\b", RegexOptions.CultureInvariant)
                .Cast<Match>()
                .Select(m => (Element: m.Groups["element"].Value, Attribute: m.Groups["attribute"].Value))
                .ToList();
            XmlElement found = _xmldoc.GetElementsByTagName("*").Cast<XmlElement>()
                .FirstOrDefault(e => ids.Any(id => (id.Element == e.Name) && (e.GetAttribute(id.Attribute) == idString)));
            return ScriptonXmlNodeFactory.Create(found);
        }

        /// <summary>
        /// Validates the document against its DTD / the schemas of schemas (MSXML 6): the first error (errorCode and reason of MSXML, no
        /// position), errorCode 0 if it is valid; without a DTD / schema the error of MSXML for a document without one (0xC00CE224)
        /// </summary>
        public ScriptonXmlParseError validate()
        {
            bool dtd = _xmldoc.DocumentType != null;
            if (!dtd && !(IsMsxml6 && (Unwrapped(schemas) is ScriptonXmlSchemaCache cache) && (cache.length != 0)))
                return ScriptonXmlParseError.NoDefinition(IsMsxml6);
            return ScriptonXmlParseError.Validated(IsMsxml6, Validate(_xmldoc.OuterXml, url));
        }

        /// <summary>
        /// A new processing instruction (not in the document yet), like MSXML's createProcessingInstruction - for the target "xml" it is the
        /// XML declaration (issue #91)
        /// </summary>
        [DispId(31)]
        public object createProcessingInstruction([In][MarshalAs(UnmanagedType.BStr)] string target, [In][MarshalAs(UnmanagedType.BStr)] string data)
        {
            if (!"xml".Equals(target, StringComparison.Ordinal))
                return ScriptonXmlNodeFactory.Create(_xmldoc.CreateProcessingInstruction(target, data ?? ""));
            string version = XmlDeclarationPseudoAttribute(data, "version") ?? "1.0";
            return ScriptonXmlNodeFactory.Create(_xmldoc.CreateXmlDeclaration(version, XmlDeclarationPseudoAttribute(data, "encoding"), XmlDeclarationPseudoAttribute(data, "standalone")));
        }

        private static string XmlDeclarationPseudoAttribute(string data, string name)
        {
            Match match = Regex.Match(data ?? "", @"\b" + name + @"\s*=\s*(?:""(?<value>[^""]*)""|'(?<value>[^']*)')", RegexOptions.CultureInvariant);
            return match.Success ? match.Groups["value"].Value : null;
        }

        /// <summary>
        /// A new element (not in the document yet), like MSXML's createElement - a qualified name ("dt:CompanyName") keeps its prefix and the
        /// element is written with it (the namespace is the one that an ancestor declares, as with MSXML)
        /// </summary>
        [DispId(21)]
        public object createElement([In][MarshalAs(UnmanagedType.BStr)] string tagName)
        {
            return ScriptonXmlNodeFactory.Create(_xmldoc.CreateElement(tagName));
        }

        /// <summary>
        /// A new attribute (not on an element yet - element.attributes.setNamedItem adds it), like MSXML's createAttribute (issue #121)
        /// </summary>
        [DispId(24)]
        public object createAttribute([In][MarshalAs(UnmanagedType.BStr)] string name) => ScriptonXmlNodeFactory.Create(_xmldoc.CreateAttribute(name));

        /// <summary>
        /// A new CDATA section (its content is written as it is: &lt;![CDATA[..]]&gt;), like MSXML's createCDATASection (issue #121)
        /// </summary>
        [DispId(25)]
        public object createCDATASection([In][MarshalAs(UnmanagedType.BStr)] string data) => ScriptonXmlNodeFactory.Create(_xmldoc.CreateCDataSection(data ?? ""));

        /// <summary>
        /// A new text node, like MSXML's createTextNode
        /// </summary>
        [DispId(23)]
        public object createTextNode([In][MarshalAs(UnmanagedType.BStr)] string data) => ScriptonXmlNodeFactory.Create(_xmldoc.CreateTextNode(data ?? ""));

        [DispId(6)]
        public object firstChild
        {
            [return: MarshalAs(UnmanagedType.IDispatch)] // Nothing if there is no child
            get => ScriptonXmlNodeFactory.Create(_xmldoc.FirstChild);
        }

        /// <summary>
        /// Insert newChild before refChild (at the end if refChild is Nothing) and return it, like MSXML's insertBefore
        /// </summary>
        [DispId(13)]
        public object insertBefore(object newChild, object refChild) => MyXMLDOMNodeBase.InsertBefore(_xmldoc, newChild, refChild);

        /// <summary>
        /// Append newChild (an element or a processing instruction) and return it, like MSXML's appendChild
        /// </summary>
        [DispId(16)]
        public object appendChild(object newChild) => MyXMLDOMNodeBase.InsertBefore(_xmldoc, newChild, null);

        /// <summary>
        /// Write the document to a file, like MSXML's save: as the xml property, but with the XML declaration as the document has it
        /// (with its encoding), in that encoding (UTF-8 without a byte order mark if there is none)
        /// </summary>
        [DispId(64)]
        public void save(object destination)
        {
            if (destination is ScriptDispatchWrapper wrapper)
                destination = wrapper.WrappedObject;
            switch (destination)
            {
                case ScriptonMsxml2DOMDocument otherDocument:
                    // another DOMDocument: it gets a copy of this one (as its load would)
                    otherDocument.load(this);
                    return;
                case ScriptonADODBStream stream:
                    // an ADODB.Stream (or another IStream): the bytes of the file are written at its position
                    stream.Write(SavedBytes());
                    return;
                case System.IO.Stream stream:
                    byte[] bytes = SavedBytes();
                    stream.Write(bytes, 0, bytes.Length);
                    return;
                case string path when path.Length != 0:
                    byte[] content = SavedBytes();
                    using (System.IO.Stream file = _fileSystem.OpenTextFileWrite(path, createIfNotExists: true, overwriteIfExists: true, append: false))
                    {
                        file.Write(content, 0, content.Length);
                    }
                    return;
                default:
                    throw new ArgumentException($"Unsupported destination of type '{destination?.GetType().FullName ?? "null"}' (a file path, a DOMDocument or a Stream is supported)");
            }
        }

        // the bytes that save writes: the document in the encoding of its XML declaration (UTF-8 without a BOM by default; another encoding
        // with its preamble)
        private byte[] SavedBytes()
        {
            string encodingName = (_xmldoc.FirstChild as XmlDeclaration)?.Encoding;
            Encoding encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
            if (!string.IsNullOrEmpty(encodingName) && !"UTF-8".Equals(encodingName, StringComparison.OrdinalIgnoreCase))
                encoding = Encoding.GetEncoding(encodingName);
            byte[] preamble = (encoding is UTF8Encoding) ? Array.Empty<byte>() : encoding.GetPreamble();
            byte[] content = encoding.GetBytes(MsxmlSerializer.Serialize(_xmldoc, declarationWithEncoding: true));
            return preamble.Concat(content).ToArray();
        }

        /// <summary>
        /// True by default, as with MSXML (issue #108) - documents are loaded synchronously anyway
        /// </summary>
        [DispId(61)]
        public bool async
        {
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            [DispId(61)]
            get;
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            [DispId(61)]
            [param: In]
            set;
        } = true;


        // the other properties of MSXML's DOMDocument - kept, they do not change how Skrypton parses or selects
        private static readonly HashSet<string> OtherProperties = new HashSet<string>(StringComparer.Ordinal)
        {
            "ServerHTTPRequest", "ProhibitDTD", "AllowDocumentFunction", "AllowXsltScript", "NewParser",
            "MaxElementDepth", "MaxXMLSize", "ForcedResync", "UseInlineSchema", "MultipleErrorMessages", "NormalizeAttributeValues",
        };

        private readonly Dictionary<string, object> _otherProperties = new Dictionary<string, object>(StringComparer.Ordinal);

        /// <summary>
        /// Set a property, like MSXML's setProperty: "SelectionLanguage" ("XSLPattern", the default, or "XPath") and "SelectionNamespaces" change
        /// how selectNodes / selectSingleNode evaluate queries (issue #94); the names and values are case-sensitive
        /// </summary>
        [DispId(204)]
        public void setProperty([In][MarshalAs(UnmanagedType.BStr)] string name, [In][MarshalAs(UnmanagedType.Struct)] object value)
        {
            if (value is ScriptDispatchWrapper wrapper)
                value = wrapper.WrappedObject;
            MsxmlSelection selection = MsxmlSelection.For(_xmldoc);
            if (name == "SelectionLanguage")
                selection.SetLanguage(value);
            else if (name == "SelectionNamespaces")
                selection.SetNamespaces(value);
            else if (IsMsxml6 && (name == "ValidateOnParse"))
                validateOnParse = Convert.ToBoolean(value, CultureInfo.InvariantCulture); // MSXML 6: the properties validateOnParse / resolveExternals
            else if (IsMsxml6 && (name == "ResolveExternals"))
                resolveExternals = Convert.ToBoolean(value, CultureInfo.InvariantCulture);
            else if ((name != null) && OtherProperties.Contains(name))
                _otherProperties[name] = value;
            else
                throw MsxmlSelection.Error("Property name is invalid.");
        }

        /// <summary>
        /// The value of a property set with setProperty (the default of the selection properties if it was not set), like MSXML's getProperty
        /// </summary>
        [DispId(203)]
        public object getProperty([In][MarshalAs(UnmanagedType.BStr)] string name)
        {
            MsxmlSelection selection = MsxmlSelection.For(_xmldoc);
            if (name == "SelectionLanguage")
                return selection.Language;
            if (name == "SelectionNamespaces")
                return selection.Namespaces;
            if (IsMsxml6 && (name == "ValidateOnParse"))
                return validateOnParse;
            if (IsMsxml6 && (name == "ResolveExternals"))
                return resolveExternals;
            if (name == "ProhibitDTD")
                return ProhibitsDtd;
            if ((name != null) && OtherProperties.Contains(name))
                return _otherProperties.TryGetValue(name, out object value) ? value : false;
            throw MsxmlSelection.Error("Property name is invalid.");
        }

        /// <summary>
        /// MSXML validates against the DTD while it parses - Skrypton keeps the value (it does not validate); True by default, as with MSXML (issue #164)
        /// </summary>
        [DispId(65)]
        public bool validateOnParse { get; set; } = true;

        /// <summary>
        /// MSXML resolves external definitions (DTD, entities) while it parses - Skrypton keeps the value (it does not resolve them); True by
        /// default for MSXML 3, False for MSXML 6 (issue #164)
        /// </summary>
        [DispId(66)]
        public bool resolveExternals { get; set; } = true;

        [DispId(67)]
        public bool preserveWhiteSpace
        {
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            [DispId(67)]
            get;
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            [DispId(67)]
            [param: In]
            set;
        }

        //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
        [DispId(58)]
        /// <summary>
        /// Loads the document, like MSXML's DOMDocument.load: the source may be a URL or file path (String), the bytes of an XML document
        /// (a Byte array, as returned by eg. ServerXMLHTTP.responseBody), a Stream or another DOMDocument. As in MSXML, a source that can not be
        /// loaded or parsed does not raise an error - load returns False and the reason is available from parseErrorReason.
        /// </summary>
        public bool load([In][MarshalAs(UnmanagedType.Struct)] object xmlSource)
        {
            return TryLoad(() =>
            {
                switch (xmlSource is ScriptDispatchWrapper wrapper ? wrapper.WrappedObject : xmlSource)
                {
                    case string urlOrPath:
                        _xmldoc.Load(urlOrPath); // XmlDocument.Load(string) accepts file paths and URLs (file:, http:, https:)
                        return System.IO.File.Exists(urlOrPath) ? TextOf(System.IO.File.ReadAllBytes(urlOrPath)) : null; // the text of a file for its DTD / schema validation
                    case byte[] bytes:
                        using (var stream = new System.IO.MemoryStream(bytes))
                        {
                            _xmldoc.Load(stream); // the encoding is detected from the BOM / XML declaration (UTF-8 by default)
                        }
                        return TextOf(bytes);
                    case System.IO.Stream stream:
                        using (var copy = new System.IO.MemoryStream())
                        {
                            stream.CopyTo(copy);
                            copy.Position = 0;
                            _xmldoc.Load(copy);
                            return TextOf(copy.ToArray());
                        }
                    case ScriptonMsxml2DOMDocument otherDocument:
                        _xmldoc.LoadXml(otherDocument._xmldoc.OuterXml);
                        return otherDocument._xmldoc.OuterXml;
                    case null:
                        throw new ArgumentException("No XML source was specified (the source is Empty or Nothing)");
                    default:
                        throw new ArgumentException($"Unsupported XML source of type '{xmlSource.GetType().FullName}' (a URL or file path, a Byte array, a Stream or a DOMDocument is supported)");
                }
            }, source: "", url: ((xmlSource is ScriptDispatchWrapper urlWrapper ? urlWrapper.WrappedObject : xmlSource) as string) ?? "");
        }

        /// <summary>
        /// Loads the document from a string of XML, like MSXML's DOMDocument.loadXML - returns False (rather than raising an error) if it can not
        /// be parsed
        /// </summary>
        [DispId(55)]
        public bool loadXML([In][MarshalAs(UnmanagedType.BStr)] string bstrXML)
        {
            return TryLoad(
                () =>
                {
                    _xmldoc.LoadXml(bstrXML ?? "");
                    return bstrXML ?? "";
                },
                source: bstrXML ?? "",
                url: "");
        }

        /// <summary>
        /// The XML of the whole document
        /// </summary>
        [DispId(27)]
        public string xml => MsxmlSerializer.Serialize(_xmldoc, declarationWithEncoding: false); // MSXML ends the document with a line break

        /// <summary>
        /// Why the most recent load / loadXML returned False (empty if it succeeded) - MSXML reports this through parseError.reason
        /// </summary>
        public string parseErrorReason { get; private set; } = "";

        /// <summary>
        /// The error of the most recent load / loadXML (issue #173) - errorCode 0 and an empty reason if it succeeded
        /// </summary>
        [DispId(59)]
        public ScriptonXmlParseError parseError { get; private set; } = ScriptonXmlParseError.None;

        /// <param name="source">the XML text (loadXML), for srcText and filepos - "" for load</param>
        /// <param name="url">the URL or path (load), "" for loadXML</param>
        private bool TryLoad(Func<string> load, string source, string url)
        {
            parseErrorReason = "";
            parseError = ScriptonXmlParseError.None;
            _xmldoc.PreserveWhitespace = preserveWhiteSpace;
            this.url = UrlOf(url);
            ChangeState(1);
            ChangeState(2);
            try
            {
                string text = load();
                ChangeState(3); // the data is there (MSXML: not when the source cannot be read)
                ScriptonXmlParseError failure = (text == null) ? null : CheckLoaded(text, this.url);
                if (failure == null)
                {
                    // ondataavailable: an asynchronous load of a source (not loadXML), as MSXML
                    if (async && (source.Length == 0) && (OnDataAvailable is Delegate handler))
                        handler.DynamicInvoke(new object[handler.GetType().GetMethod("Invoke")!.GetParameters().Length]);
                    return true;
                }
                _xmldoc.RemoveAll(); // the document of a load that failed is empty, as MSXML
                parseErrorReason = failure.reason;
                parseError = failure;
                return false;
            }
            catch (Exception e) when ((e is XmlException) || (e is System.IO.IOException) || (e is UnauthorizedAccessException) || (e is WebException) || (e is ArgumentException) || (e is NotSupportedException) || (e is UriFormatException))
            {
                if (readyState != 3)
                {
                    if (e is XmlException)
                        ChangeState(3); // the text was read, it could not be parsed
                }
                parseErrorReason = e.Message;
                parseError = MissingSource(e, url) ?? ScriptonXmlParseError.From(e, source, url);
                return false;
            }
            finally
            {
                ChangeState(4);
            }
        }

        /// <summary>
        /// A file that is not there, as MSXML reports it: 0x800C0006 "The system cannot locate the object specified." (MSXML 3 loading
        /// asynchronously: 0x800C0005 "The system cannot locate the resource specified."); a folder that is not there is 0x80070003 when the load
        /// is synchronous, otherwise as a missing file (verified with cscript)
        /// </summary>
        private ScriptonXmlParseError MissingSource(Exception error, string url)
        {
            bool missingFile = error is System.IO.FileNotFoundException;
            if (!missingFile && !(async && (error is System.IO.DirectoryNotFoundException)))
                return null;
            return (async && !IsMsxml6)
                ? ScriptonXmlParseError.Missing(unchecked((int)0x800C0005), "The system cannot locate the resource specified.\r\n", url)
                : ScriptonXmlParseError.Missing(unchecked((int)0x800C0006), "The system cannot locate the object specified.\r\n", url);
        }

        /// <summary>
        /// The checks of MSXML after the text was parsed: a DTD where ProhibitDTD forbids it (MSXML 6 by default: 0xC00CE584 "DTD is
        /// prohibited."), then the validation against the DTD / the schemas of schemas (validateOnParse)
        /// </summary>
        private ScriptonXmlParseError CheckLoaded(string text, string url)
        {
            if ((_xmldoc.DocumentType != null) && ProhibitsDtd)
            {
                Match doctype = Regex.Match(text, @"<!DOCTYPE\s+");
                return ScriptonXmlParseError.AtOffset(unchecked((int)0xC00CE584), "DTD is prohibited.\r\n", text, doctype.Success ? doctype.Index + doctype.Length : 0, url); // at the name of the DOCTYPE, as MSXML
            }
            return validateOnParse ? Validate(text, url) : null;
        }

        /// <summary>
        /// The first error of the text against the DTD of the document or the schemas (MSXML 6) - null if it is valid or there is nothing to
        /// validate against
        /// </summary>
        private ScriptonXmlParseError Validate(string text, string url)
        {
            bool dtd = _xmldoc.DocumentType != null;
            System.Xml.Schema.XmlSchemaSet schemaSet = (!dtd && IsMsxml6 && (Unwrapped(schemas) is ScriptonXmlSchemaCache cache)) ? cache.SchemaSet() : null;
            if (!dtd && (schemaSet == null))
                return null;
            MsxmlValidation.Failure failure = MsxmlValidation.Validate(text, IsMsxml6, dtd, schemaSet, resolveExternals, url);
            return (failure == null) ? null : ScriptonXmlParseError.ForValidation(failure, text, url);
        }

        private static object Unwrapped(object value) => (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;

        // ProhibitDTD: True by default for MSXML 6
        private bool ProhibitsDtd => _otherProperties.TryGetValue("ProhibitDTD", out object value) ? Convert.ToBoolean(value, CultureInfo.InvariantCulture) : IsMsxml6;

        // the text of the bytes of a document (the encoding of the BOM, UTF-8 otherwise)
        private static string TextOf(byte[] bytes)
        {
            using var reader = new System.IO.StreamReader(new System.IO.MemoryStream(bytes), System.Text.Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }

        // a path as a file: URL ("file:///C:/x.xml"), as MSXML
        private static string UrlOf(string url)
        {
            if (string.IsNullOrEmpty(url))
                return "";
            if (Uri.TryCreate(url, UriKind.Absolute, out Uri absolute))
                return absolute.AbsoluteUri;
            try
            {
                return new Uri(System.IO.Path.GetFullPath(url)).AbsoluteUri;
            }
            catch (ArgumentException)
            {
                return url;
            }
        }

        //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
        [DispId(29)]
        [return: MarshalAs(UnmanagedType.Interface)]
        public MyXMLDOMNodeList selectNodes([In][MarshalAs(UnmanagedType.BStr)] string queryString)
        {
            if (string.IsNullOrEmpty(queryString))
                return new MyXMLDOMNodeList(null);
            //try
            //{
            XmlNodeList nodes = MsxmlSelection.SelectNodes(_xmldoc, queryString);
            return new MyXMLDOMNodeList(nodes);
            //}
            //catch
            //{
            //    // MSXML-style behavior: return empty list instead of throwing
            //    return new MyXMLDOMNodeList(null);
            //}
        }

        /// <summary>
        /// The first node that matches the XPath query (Nothing if there is none), like MSXML's DOMDocument.selectSingleNode
        /// </summary>
        [DispId(30)]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object selectSingleNode([In][MarshalAs(UnmanagedType.BStr)] string queryString)
        {
            if (string.IsNullOrEmpty(queryString))
                return null;
            XmlNode node = MsxmlSelection.SelectSingleNode(_xmldoc, queryString);
            return ScriptonXmlNodeFactory.Create(node);
        }

        [DispId(40)]
        public MyXMLDOMElement documentElement
        {
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            [DispId(40)]
            [return: MarshalAs(UnmanagedType.Interface)]
            get
            {
                return (MyXMLDOMElement)ScriptonXmlNodeFactory.Create(_xmldoc.DocumentElement);
            }

            // a new root element (it replaces the old one)
            set
            {
                XmlNode root = MyXMLDOMNodeBase.NodeOf(value);
                if (_xmldoc.DocumentElement == null)
                    _xmldoc.AppendChild(root);
                else
                    _xmldoc.ReplaceChild(root, _xmldoc.DocumentElement);
            }

            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            //[DispId(40)]
            //[param: In]
            //[param: MarshalAs(UnmanagedType.Interface)]
            //set;
        }
    }

    [ComVisible(true)] // Required because .NET can auto‑implement IDispatch when (1):COM‑visible:true, (2): interface mode:AutoDispatch and (3): DISPID(0) & DISPIDs used
    [DefaultMember("Item")] // +[DispId(0)] +[IsDefault]
    [SourceClassName("IXMLDOMSelection")] // TypeName(doc.selectNodes(..)) (as MSXML)
    internal sealed class MyXMLDOMNodeList : IEnumerable
    {
        private readonly XmlNodeList _nodes;

        public MyXMLDOMNodeList(XmlNodeList nodes)
        {
            _nodes = nodes;
            _length = nodes?.Count ?? 0;
        }

        private readonly int _length; // For testing purposes, we can set this to a fixed value or make it configurable

        private int _next;

        /// <summary>
        /// The next node of the list (Nothing after the last); reset starts again with the first
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object nextNode() => ((_nodes != null) && (_next < _nodes.Count)) ? ScriptonXmlNodeFactory.Create(_nodes[_next++]) : null;

        public void reset() => _next = 0;

        [DispId(74)]
        public int length
        {
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            [DispId(74)]
            get => _length;
        }

        //[System.Runtime.CompilerServices.IndexerName("item")]
        [DispId(0)]
        //public MyXMLDOMNode this[[In] int index]
        [IsDefault] // needed for enumeration : dict[currentkey]
        [return: MarshalAs(UnmanagedType.IDispatch)] // Nothing for an index out of range, as with MSXML (issue #179)
        public object item(object key)
        {
            //[MethodImpl(MethodImplOptions.InternalCall, MethodCodeType = MethodCodeType.Runtime)]
            //[DispId(0)]
            //[return: MarshalAs(UnmanagedType.Interface)]
            //get
            {
                if (_nodes == null)
                    return null;

                // the index of a script is an Integer (Int16) or Long - any number (an unboxing cast of a short to int failed: Type mismatch)
                int index = Convert.ToInt32((key is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : key, System.Globalization.CultureInfo.InvariantCulture);
                if (index < 0 || index >= _nodes.Count)
                    return null; // MSXML returns null, not exception

                return ScriptonXmlNodeFactory.Create(_nodes[index]);
            }
        }

        IEnumerator IEnumerable.GetEnumerator()
        {
            List<object> resultNodes = new List<object>();
            var xe = _nodes.GetEnumerator();
            if (xe != null)
            {
                while (xe.MoveNext())
                {
                    resultNodes.Add(ScriptonXmlNodeFactory.Create((XmlNode)xe.Current));
                }
            }

            return resultNodes.GetEnumerator();
        }
    }

    internal static class ScriptonXmlNodeFactory
    {
        // one wrapper per node, so that "Is" compares nodes as with MSXML (doc.firstChild Is pi)
        private static readonly ConditionalWeakTable<XmlNode, object> Wrappers = new ConditionalWeakTable<XmlNode, object>();

        /// <summary>
        /// The DOM wrapper for a node - an element is an IXMLDOMElement, a processing instruction (or XML declaration) an
        /// IXMLDOMProcessingInstruction, anything else an IXMLDOMNode (Nothing for null)
        /// </summary>
        public static object Create(XmlNode node)
        {
            if (node == null)
                return null;
            if (node is XmlDocument document)
                return ScriptonMsxml2DOMDocument.Of(document); // the DOMDocument object of the script (parentNode of the root, ownerDocument)
            return Wrappers.GetValue(node, n => n switch
            {
                XmlElement element => new MyXMLDOMElement(element),
                XmlProcessingInstruction or XmlDeclaration => new MyXMLDOMProcessingInstruction(n),
                XmlAttribute attribute => new MyXMLDOMAttribute(attribute),
                XmlCDataSection => new MyXMLDOMCDATASection(n),
                XmlText or XmlWhitespace or XmlSignificantWhitespace => new MyXMLDOMText(n),
                XmlComment => new MyXMLDOMComment(n),
                XmlDocumentFragment => new MyXMLDOMDocumentFragment(n),
                XmlEntityReference => new MyXMLDOMEntityReference(n),
                XmlDocumentType documentType => new MyXMLDOMDocumentType(documentType),
                _ => new MyXMLDOMNode(n),
            });
        }
    }

    [SourceClassName("IXMLDOMProcessingInstruction")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMProcessingInstruction : MyXMLDOMNodeBase
    {
        public MyXMLDOMProcessingInstruction(XmlNode node) : base(node)
        {
        }

        public string target => Node.Name;

        public string data => Node.Value;
    }

    /// <summary>
    /// An attribute (issue #121): createAttribute, attributes.getNamedItem, selectSingleNode("@name")
    /// </summary>
    [SourceClassName("IXMLDOMAttribute")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMAttribute : MyXMLDOMNodeBase
    {
        private readonly XmlAttribute _attribute;

        public MyXMLDOMAttribute(XmlAttribute attribute) : base(attribute)
        {
            _attribute = attribute;
        }

        public string name => _attribute.Name;

        public string value
        {
            get => _attribute.Value;
            set => _attribute.Value = value ?? "";
        }
    }

    [SourceClassName("IXMLDOMCDATASection")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMCDATASection : MyXMLDOMCharacterData
    {
        public MyXMLDOMCDATASection(XmlNode node) : base(node)
        {
        }

        /// <summary>
        /// splitText(offset): the text after offset becomes a new node after this one, which is returned
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object splitText(int offset) => ScriptonXmlNodeFactory.Create(((XmlCharacterData)Node).OwnerDocument.CreateCDataSection(Split(offset)) is XmlNode rest ? Node.ParentNode?.InsertAfter(rest, Node) ?? rest : null);
    }

    [SourceClassName("IXMLDOMText")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMText : MyXMLDOMCharacterData
    {
        public MyXMLDOMText(XmlNode node) : base(node)
        {
        }

        /// <summary>
        /// splitText(offset): the text after offset becomes a new text node after this one, which is returned
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object splitText(int offset) => ScriptonXmlNodeFactory.Create(Node.OwnerDocument.CreateTextNode(Split(offset)) is XmlNode rest ? Node.ParentNode?.InsertAfter(rest, Node) ?? rest : null);
    }

    /// <summary>
    /// element.attributes (issue #121): length, item(i) (the default member), getNamedItem (Nothing if there is none), setNamedItem (adds or
    /// replaces the attribute of the name and returns it), removeNamedItem, For Each - in the order the attributes were set
    /// </summary>
    [SourceClassName("IXMLDOMNamedNodeMap")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [DefaultMember("item")]
    internal sealed class MyXMLDOMNamedNodeMap : IEnumerable
    {
        private readonly XmlElement _element;

        public MyXMLDOMNamedNodeMap(XmlElement element)
        {
            _element = element;
        }

        [DispId(74)]
        public int length => _element.Attributes.Count;

        [DispId(0)]
        [IsDefault]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object item(int index) => ((index >= 0) && (index < _element.Attributes.Count)) ? ScriptonXmlNodeFactory.Create(_element.Attributes[index]) : null;

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object getNamedItem(string name) => ScriptonXmlNodeFactory.Create(_element.Attributes[name]);

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object setNamedItem(object newItem)
        {
            object item = (newItem is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : newItem;
            if (!(item is MyXMLDOMNodeBase node) || !(node.Node is XmlAttribute attribute))
                throw MsxmlSelection.Error("The node is not an attribute.");
            _element.Attributes.SetNamedItem(attribute);
            return ScriptonXmlNodeFactory.Create(attribute);
        }

        /// <summary>
        /// The attribute of the local name and namespace URI ("" for none), Nothing if there is none
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object getQualifiedItem(string baseName, string namespaceURI) => ScriptonXmlNodeFactory.Create(_element.Attributes[baseName ?? "", namespaceURI ?? ""]);

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object removeQualifiedItem(string baseName, string namespaceURI)
        {
            XmlAttribute attribute = _element.Attributes[baseName ?? "", namespaceURI ?? ""];
            if (attribute == null)
                return null;
            _element.Attributes.Remove(attribute);
            return ScriptonXmlNodeFactory.Create(attribute);
        }

        private int _next;

        /// <summary>
        /// The next attribute (Nothing after the last); reset starts again with the first
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object nextNode() => (_next < _element.Attributes.Count) ? ScriptonXmlNodeFactory.Create(_element.Attributes[_next++]) : null;

        public void reset() => _next = 0;

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object removeNamedItem(string name)
        {
            XmlAttribute attribute = _element.Attributes[name];
            if (attribute == null)
                return null;
            _element.Attributes.Remove(attribute);
            return ScriptonXmlNodeFactory.Create(attribute);
        }

        public IEnumerator GetEnumerator()
        {
            var attributes = new List<object>();
            foreach (XmlAttribute attribute in _element.Attributes)
                attributes.Add(ScriptonXmlNodeFactory.Create(attribute));
            return attributes.GetEnumerator();
        }
    }

    /// <summary>
    /// Writes nodes as MSXML does (its xml property and save): names and attributes as they are in the document - no namespace declarations
    /// are added (.NET adds xmlns="" to a child without a namespace under a default namespace) - empty elements as "&lt;x/&gt;", each node
    /// of the document on a line of its own (CRLF) and the XML declaration without its encoding (save keeps it)
    /// </summary>
    internal static class MsxmlSerializer
    {
        public static string Serialize(XmlDocument document, bool declarationWithEncoding)
        {
            var text = new StringBuilder();
            foreach (XmlNode node in document.ChildNodes)
            {
                if ((node is XmlWhitespace) || (node is XmlSignificantWhitespace))
                    continue;
                if ((node is XmlDeclaration declaration) && declarationWithEncoding)
                    text.Append("<?xml ").Append(declaration.Value).Append("?>");
                else
                    Write(text, node);
                text.Append("\r\n");
            }
            return text.ToString();
        }

        public static string Serialize(XmlNode node)
        {
            if (node is XmlDocument document)
                return Serialize(document, declarationWithEncoding: false);
            var text = new StringBuilder();
            Write(text, node);
            return text.ToString();
        }

        private static void Write(StringBuilder text, XmlNode node)
        {
            switch (node)
            {
                case XmlElement element:
                    text.Append('<').Append(element.Name);
                    // a node without the declaration of its namespace (created with one, or copied out of its document) declares it, as MSXML
                    if ((element.NamespaceURI.Length != 0) && !IsDeclared(element, element.Prefix, element.NamespaceURI))
                        text.Append(element.Prefix.Length == 0 ? " xmlns" : " xmlns:" + element.Prefix).Append("=\"").Append(Escape(element.NamespaceURI, attribute: true)).Append('"');
                    foreach (XmlAttribute attribute in element.Attributes.Cast<XmlAttribute>().Where(a => a.Specified)) // not the defaults of the DTD, as MSXML
                        text.Append(' ').Append(attribute.Name).Append("=\"").Append(Escape(attribute.Value, attribute: true)).Append('"');
                    if (!element.HasChildNodes && element.IsEmpty)
                    {
                        text.Append("/>");
                        break;
                    }
                    text.Append('>');
                    foreach (XmlNode child in element.ChildNodes)
                        Write(text, child);
                    text.Append("</").Append(element.Name).Append('>');
                    break;
                case XmlDeclaration declaration:
                    text.Append("<?xml version=\"").Append(declaration.Version).Append('"');
                    if (!string.IsNullOrEmpty(declaration.Standalone))
                        text.Append(" standalone=\"").Append(declaration.Standalone).Append('"');
                    text.Append("?>");
                    break;
                case XmlProcessingInstruction instruction:
                    text.Append("<?").Append(instruction.Target);
                    if (!string.IsNullOrEmpty(instruction.Data))
                        text.Append(' ').Append(instruction.Data);
                    text.Append("?>");
                    break;
                case XmlText or XmlWhitespace or XmlSignificantWhitespace:
                    text.Append(Escape(node.Value, attribute: false));
                    break;
                case XmlAttribute attributeNode:
                    text.Append(attributeNode.Name).Append("=\"").Append(Escape(attributeNode.Value, attribute: true)).Append('"');
                    break;
                case XmlDocumentType documentType:
                    // "<!DOCTYPE r [...]>" with a space before the internal subset, as MSXML (.NET writes "<!DOCTYPE r[...]>")
                    text.Append("<!DOCTYPE ").Append(documentType.Name);
                    if (documentType.PublicId != null)
                        text.Append(" PUBLIC \"").Append(documentType.PublicId).Append("\" \"").Append(documentType.SystemId).Append('"');
                    else if (documentType.SystemId != null)
                        text.Append(" SYSTEM \"").Append(documentType.SystemId).Append('"');
                    if (documentType.InternalSubset != null)
                        text.Append(" [").Append(Regex.Replace(documentType.InternalSubset, @"\r?\n", "\r\n")).Append(']'); // the line breaks as MSXML writes them
                    text.Append('>');
                    break;
                default: // CDATA, comments, entity references, document types
                    text.Append(node.OuterXml);
                    break;
            }
        }

        // is the prefix declared for the URI on the element or an ancestor
        private static bool IsDeclared(XmlElement element, string prefix, string uri)
        {
            string declaration = (prefix.Length == 0) ? "xmlns" : "xmlns:" + prefix;
            for (XmlNode node = element; node is XmlElement current; node = current.ParentNode)
            {
                XmlAttribute attribute = current.Attributes[declaration];
                if (attribute != null)
                    return attribute.Value == uri;
            }
            return false;
        }

        private static string Escape(string value, bool attribute)
        {
            var text = new StringBuilder(value?.Length ?? 0);
            foreach (char c in value ?? "")
            {
                switch (c)
                {
                    case '&': text.Append("&amp;"); break;
                    case '<': text.Append("&lt;"); break;
                    case '>': text.Append("&gt;"); break;
                    case '"' when attribute: text.Append("&quot;"); break;
                    default: text.Append(c); break;
                }
            }
            return text.ToString();
        }
    }

    [SourceClassName("IXMLDOMElement")] // TypeName(doc.documentElement), as MSXML
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMElement : MyXMLDOMNodeBase
    {
        private readonly XmlElement _element;

        public MyXMLDOMElement(XmlElement element) : base(element)
        {
            _element = element;
        }

        public string tagName => _element.Name;

        /// <summary>
        /// The value of the attribute, or Null if the element has no such attribute (as MSXML)
        /// </summary>
        public object getAttribute(string name) => _element.HasAttribute(name) ? _element.GetAttribute(name) : (object)DBNull.Value;

        public void setAttribute(string name, object value) => _element.SetAttribute(name, Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture));

        /// <summary>
        /// The attributes of the element (issue #121)
        /// </summary>
        public override object attributes
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => new MyXMLDOMNamedNodeMap(_element);
        }

        /// <summary>
        /// The attribute node of the name, Nothing if there is none
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object getAttributeNode(string name) => ScriptonXmlNodeFactory.Create(_element.GetAttributeNode(name));

        /// <summary>
        /// The descendant elements of the name ("*" all), in document order (IXMLDOMSelection)
        /// </summary>
        public MyXMLDOMNodeList getElementsByTagName(string tagName) => new MyXMLDOMNodeList(_element.GetElementsByTagName(tagName ?? ""));

        /// <summary>
        /// Joins adjacent text nodes in the subtree
        /// </summary>
        public void normalize() => _element.Normalize();

        /// <summary>
        /// Removes the attribute (nothing if there is none, as MSXML)
        /// </summary>
        public void removeAttribute(string name) => _element.RemoveAttribute(name ?? "");

        /// <summary>
        /// Removes the attribute node and returns it
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object removeAttributeNode(object DOMAttribute) => ScriptonXmlNodeFactory.Create(_element.RemoveAttributeNode((XmlAttribute)NodeOf(DOMAttribute)));

        /// <summary>
        /// Adds the attribute node; returns the attribute of the same name that it replaced (Nothing if there was none)
        /// </summary>
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object setAttributeNode(object DOMAttribute)
        {
            var attribute = (XmlAttribute)NodeOf(DOMAttribute);
            XmlAttribute replaced = _element.GetAttributeNode(attribute.Name);
            _element.SetAttributeNode(attribute);
            return ScriptonXmlNodeFactory.Create(replaced);
        }

        private const string DataTypesNamespace = "urn:schemas-microsoft-com:datatypes";

        /// <summary>
        /// The data type of the element (its dt:dt attribute, as MSXML writes it), Null if it has none (issue #170)
        /// </summary>
        public override object dataType
        {
            get => _element.HasAttribute("dt", DataTypesNamespace) ? _element.GetAttribute("dt", DataTypesNamespace) : (object)DBNull.Value;
            set
            {
                string type = Convert.ToString((value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value, System.Globalization.CultureInfo.InvariantCulture) ?? "";
                if (!_element.HasAttribute("xmlns:dt"))
                    _element.SetAttribute("xmlns:dt", DataTypesNamespace);
                XmlAttribute attribute = _element.GetAttributeNode("dt", DataTypesNamespace) ?? _element.SetAttributeNode(_element.OwnerDocument.CreateAttribute("dt", "dt", DataTypesNamespace));
                attribute.Value = type;
            }
        }

        /// <summary>
        /// The value of the element as its data type (issue #170): bin.hex and bin.base64 are the bytes (Byte()) of the text - setting bytes writes
        /// them as lower-case hex or as Base64 in lines of 72 characters, as MSXML does; other elements are their text
        /// </summary>
        public override object nodeTypedValue
        {
            get
            {
                string text = _element.InnerText;
                switch (dataType as string)
                {
                    case "bin.hex":
                        string hex = new string(text.Where(c => !char.IsWhiteSpace(c)).ToArray());
                        var bytes = new byte[hex.Length / 2];
                        for (int i = 0; i < bytes.Length; i++)
                            bytes[i] = Convert.ToByte(hex.Substring(2 * i, 2), 16);
                        return bytes;
                    case "bin.base64":
                        return Convert.FromBase64String(new string(text.Where(c => !char.IsWhiteSpace(c)).ToArray()));
                    default:
                        return text;
                }
            }
            set
            {
                object content = (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;
                string type = dataType as string;
                if ((content is byte[] bytes) && (type == "bin.hex"))
                    _element.InnerText = string.Concat(bytes.Select(b => b.ToString("x2", System.Globalization.CultureInfo.InvariantCulture)));
                else if ((content is byte[] base64Bytes) && (type == "bin.base64"))
                    _element.InnerText = Base64Lines(Convert.ToBase64String(base64Bytes));
                else
                    _element.InnerText = Convert.ToString(content, System.Globalization.CultureInfo.InvariantCulture) ?? "";
            }
        }

        private static string Base64Lines(string base64)
        {
            var lines = new System.Collections.Generic.List<string>();
            for (int index = 0; index < base64.Length; index += 72)
                lines.Add(base64.Substring(index, Math.Min(72, base64.Length - index)));
            return string.Join("\n", lines);
        }
    }

    [SourceClassName("IXMLDOMNode")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMNode : MyXMLDOMNodeBase
    {
        public MyXMLDOMNode(XmlNode node) : base(node)
        {
        }
    }

    /// <summary>
    /// The IXMLDOMNode members that elements and other nodes share
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal abstract class MyXMLDOMNodeBase
    {
        private readonly XmlNode _node;

        protected MyXMLDOMNodeBase(XmlNode node)
        {
            _node = node ?? throw new ArgumentNullException(nameof(node));
        }

        internal XmlNode Node => _node;

        public object firstChild
        {
            [return: MarshalAs(UnmanagedType.IDispatch)] // Nothing if there is no child
            get => ScriptonXmlNodeFactory.Create(_node.FirstChild);
        }

        /// <summary>
        /// Insert newChild before refChild (at the end if refChild is Nothing) and return it, like MSXML's insertBefore
        /// </summary>
        public object insertBefore(object newChild, object refChild) => InsertBefore(_node, newChild, refChild);

        /// <summary>
        /// Append newChild and return it, like MSXML's appendChild
        /// </summary>
        public object appendChild(object newChild) => InsertBefore(_node, newChild, null);

        internal static object InsertBefore(XmlNode parent, object newChild, object refChild)
        {
            XmlNode child = NodeOf(newChild) ?? throw new ArgumentNullException(nameof(newChild));
            // MSXML 3 does not split a CDATA section with "]]>" - appending it is an error (E_INVALIDARG, issue #121)
            if ((child is XmlCDataSection cdata) && (cdata.Value ?? "").Contains("]]>"))
                throw new Skrypton.RuntimeSupport.Exceptions.CustomException(unchecked((int)0x80070057), MsxmlSelection.ErrorSource, "Invalid data for a node of type 'CDATA'.\r\n");
            XmlNode reference = NodeOf(refChild);
            if (reference == null)
                parent.AppendChild(child);
            else
                parent.InsertBefore(child, reference);
            return ScriptonXmlNodeFactory.Create(child);
        }

        internal static XmlNode NodeOf(object value)
        {
            if (value is ScriptDispatchWrapper wrapper)
                value = wrapper.WrappedObject;
            return value switch
            {
                null => null,
                DBNull => null,
                MyXMLDOMNodeBase node => node._node,
                _ => throw new ArgumentException($"Not a node of the document: '{value.GetType().FullName}'"),
            };
        }

        public string nodeName => _node.Name;

        /// <summary>
        /// The child nodes (length, item(i), For Each)
        /// </summary>
        public MyXMLDOMNodeList childNodes => new MyXMLDOMNodeList(_node.ChildNodes);

        /// <summary>
        /// The value of an attribute, text, comment or processing instruction node, Null for an element (as MSXML); setting it on an element is
        /// an error
        /// </summary>
        public object nodeValue
        {
            get => MsxmlNode.Value(_node);
            set => MsxmlNode.SetValue(_node, value);
        }

        public string text
        {
            get => _node.InnerText;
            set => _node.InnerText = value;
        }

        /// <summary>
        /// The attributes of an element (IXMLDOMNamedNodeMap); Nothing for other nodes
        /// </summary>
        public virtual object attributes
        {
            [return: MarshalAs(UnmanagedType.IDispatch)] // Nothing
            get => null;
        }

        public string baseName => MsxmlNode.BaseName(_node);

        /// <summary>
        /// The data type of an element (its dt:dt attribute); Null for other nodes
        /// </summary>
        public virtual object dataType
        {
            get => DBNull.Value;
            set => throw MsxmlNode.WrongNodeType(_node);
        }

        /// <summary>
        /// The DTD / schema definition of the node - Nothing (Skrypton does not keep them)
        /// </summary>
        public object definition
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => null;
        }

        public object lastChild
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_node.LastChild);
        }

        public object nextSibling
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_node.NextSibling);
        }

        public object previousSibling
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_node.PreviousSibling);
        }

        /// <summary>
        /// The parent (the DOMDocument for the root element; Nothing for an attribute or a node that is not in a tree)
        /// </summary>
        public object parentNode
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_node.ParentNode);
        }

        public object ownerDocument
        {
            [return: MarshalAs(UnmanagedType.IDispatch)]
            get => ScriptonXmlNodeFactory.Create(_node.OwnerDocument);
        }

        public string namespaceURI => _node.NamespaceURI;

        public string prefix => _node.Prefix;

        /// <summary>
        /// The type: 1 element, 2 attribute, 3 text, 4 CDATA section, 5 entity reference, 7 processing instruction (also the XML declaration),
        /// 8 comment, 10 document type, 11 document fragment
        /// </summary>
        public int nodeType => MsxmlNode.Type(_node);

        public string nodeTypeString => MsxmlNode.TypeString(_node);

        public virtual object nodeTypedValue
        {
            get => MsxmlNode.Value(_node);
            set => MsxmlNode.SetValue(_node, value);
        }

        /// <summary>
        /// True - the node is parsed (documents are loaded synchronously)
        /// </summary>
        public bool parsed => _node.OwnerDocument != null;

        /// <summary>
        /// False for an attribute that has the default of the DTD, else True
        /// </summary>
        public bool specified => !(_node is XmlAttribute attribute) || attribute.Specified;

        public bool hasChildNodes() => _node.HasChildNodes;

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object cloneNode(bool deep)
        {
            XmlNode copy = _node.CloneNode(deep);
            if ((copy is XmlElement element) && !element.HasChildNodes)
                element.IsEmpty = true; // written as <x/>, as MSXML
            return ScriptonXmlNodeFactory.Create(copy);
        }

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object removeChild(object childNode) => MsxmlNode.RemoveChild(_node, NodeOf(childNode));

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object replaceChild(object newChild, object oldChild) => MsxmlNode.ReplaceChild(_node, NodeOf(newChild), NodeOf(oldChild));

        /// <summary>
        /// transformNode(stylesheet): the result of the XSLT stylesheet (a DOMDocument) on this node as text
        /// </summary>
        public string transformNode(object stylesheet) => MsxmlNode.Transform(_node, stylesheet);

        /// <summary>
        /// transformNodeToObject(stylesheet, outputObject): the result into a DOMDocument (loaded from it) or an ADODB.Stream (written as text)
        /// </summary>
        public void transformNodeToObject(object stylesheet, object outputObject) => MsxmlNode.TransformToObject(_node, stylesheet, outputObject);

        public string xml => MsxmlSerializer.Serialize(_node);

        [DispId(30)]
        [return: MarshalAs(UnmanagedType.IDispatch)] // Nothing if no node matches, as with MSXML (issue #179)
        public object selectSingleNode([In][MarshalAs(UnmanagedType.BStr)] string queryString)
        {
            if (string.IsNullOrEmpty(queryString))
                return null;
            return ScriptonXmlNodeFactory.Create(MsxmlSelection.SelectSingleNode(_node, queryString));
        }

        public MyXMLDOMNodeList selectNodes([In][MarshalAs(UnmanagedType.BStr)] string queryString)
        {
            return new MyXMLDOMNodeList(MsxmlSelection.SelectNodes(_node, queryString));
        }
    }
}
