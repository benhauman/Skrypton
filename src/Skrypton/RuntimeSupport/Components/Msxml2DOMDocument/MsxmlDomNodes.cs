using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml;
using System.Xml.Xsl;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The IXMLDOMNode members that the DOMDocument and its nodes share, as MSXML (verified with cscript, MSXML 3 and 6): the node types and their
    /// names, nodeValue (Null for an element / the document, setting it there is an error), removeChild / replaceChild (a node that is not a
    /// child: 0x80070057), the XSLT transforms
    /// </summary>
    internal static class MsxmlNode
    {
        private static readonly string[] TypeStrings =
        {
            "", "element", "attribute", "text", "cdatasection", "entityreference", "entity", "processinginstruction", "comment", "document",
            "documenttype", "documentfragment", "notation",
        };

        private static readonly string[] TypeNames =
        {
            "", "ELEMENT", "ATTRIBUTE", "TEXT", "CDATA", "ENTITY_REFERENCE", "ENTITY", "PROCESSING_INSTRUCTION", "COMMENT", "DOCUMENT",
            "DOCUMENT_TYPE", "DOCUMENT_FRAGMENT", "NOTATION",
        };

        /// <summary>
        /// The DOM node type of MSXML: the XML declaration is a processing instruction (7), white space a text (3)
        /// </summary>
        public static int Type(XmlNode node) => node.NodeType switch
        {
            XmlNodeType.XmlDeclaration => 7,
            XmlNodeType.Whitespace or XmlNodeType.SignificantWhitespace => 3,
            _ => (int)node.NodeType,
        };

        public static string TypeString(XmlNode node) => TypeStrings[Type(node)];

        /// <summary>
        /// The local name of an element, attribute, processing instruction, entity reference or document type ("" for other nodes)
        /// </summary>
        public static string BaseName(XmlNode node) => node switch
        {
            XmlElement or XmlAttribute => node.LocalName,
            XmlProcessingInstruction or XmlDeclaration or XmlEntityReference or XmlDocumentType => node.Name,
            _ => "",
        };

        /// <summary>
        /// The value of an attribute, text, CDATA, comment or processing instruction; Null for the other nodes
        /// </summary>
        public static object Value(XmlNode node) => HasValue(node) ? (object)(node.Value ?? "") : DBNull.Value;

        public static void SetValue(XmlNode node, object value)
        {
            if (!HasValue(node))
                throw WrongNodeType(node);
            object? text = (value is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : value;
            node.Value = Convert.ToString(text, CultureInfo.InvariantCulture) ?? "";
        }

        private static bool HasValue(XmlNode node) =>
            (node is XmlAttribute) || (node is XmlCharacterData) || (node is XmlProcessingInstruction) || (node is XmlDeclaration);

        /// <summary>
        /// The error of an operation that the type of node does not allow (eg. nodeValue of an element): MSXML 3 0x80004005 "..Node of type
        /// ELEMENT.", MSXML 6 0x80070057 "..node of type ELEMENT."
        /// </summary>
        public static CustomException WrongNodeType(XmlNode node)
        {
            string type = TypeNames[Type(node)];
            return IsMsxml6(node)
                ? new CustomException(unchecked((int)0x80070057), "msxml6.dll", $"This operation can not be performed with a node of type {type}.\r\n")
                : new CustomException(unchecked((int)0x80004005), MsxmlSelection.ErrorSource, $"This operation can not be performed with a Node of type {type}.\r\n");
        }

        public static object RemoveChild(XmlNode parent, XmlNode? child)
        {
            if ((child == null) || !ReferenceEquals(child.ParentNode, parent))
                throw NotAChild(parent);
            parent.RemoveChild(child);
            return ScriptonXmlNodeFactory.Create(child);
        }

        public static object ReplaceChild(XmlNode parent, XmlNode? newChild, XmlNode? oldChild)
        {
            if ((oldChild == null) || !ReferenceEquals(oldChild.ParentNode, parent))
                throw NotAChild(parent);
            if (newChild == null)
                parent.RemoveChild(oldChild);
            else
                parent.ReplaceChild(newChild, oldChild);
            return ScriptonXmlNodeFactory.Create(oldChild);
        }

        private static CustomException NotAChild(XmlNode parent) => IsMsxml6(parent)
            ? new CustomException(unchecked((int)0x80070057), "msxml6.dll", "The parameter node is not a child of this node.\r\n")
            : new CustomException(unchecked((int)0x80070057), MsxmlSelection.ErrorSource, "The parameter Node is not a child of this Node.\r\n");

        private static bool IsMsxml6(XmlNode node) => ScriptonMsxml2DOMDocument.Of((node as XmlDocument) ?? node.OwnerDocument)?.IsMsxml6 ?? false;

        /// <summary>
        /// The result of the XSLT stylesheet (a DOMDocument or a node of one) on the node, as text
        /// </summary>
        public static string Transform(XmlNode node, object stylesheet)
        {
            var transform = new XslCompiledTransform();
            using (var styleReader = new XmlNodeReader(StylesheetOf(stylesheet)))
            {
                transform.Load(styleReader);
            }
            using var output = new StringWriter(CultureInfo.InvariantCulture);
            transform.Transform(node, null, output);
            return output.ToString();
        }

        /// <summary>
        /// The result of the stylesheet into a DOMDocument (it is loaded from the result; a result that is not XML leaves it empty, as MSXML)
        /// </summary>
        public static void TransformToObject(XmlNode node, object stylesheet, object outputObject)
        {
            object? output = (outputObject is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : outputObject;
            if (!(output is ScriptonMsxml2DOMDocument document))
                throw new ArgumentException($"transformNodeToObject: the output must be a DOMDocument, not '{output?.GetType().FullName ?? "Nothing"}'");
            document.loadXML(Transform(node, stylesheet));
        }

        private static XmlNode StylesheetOf(object stylesheet)
        {
            object? style = (stylesheet is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : stylesheet;
            return style switch
            {
                ScriptonMsxml2DOMDocument document => document.Xml,
                MyXMLDOMNodeBase node => node.Node,
                null => throw new ArgumentNullException(nameof(stylesheet), "transformNode: the stylesheet is Nothing"),
                _ => throw new ArgumentException($"transformNode: the stylesheet must be a DOMDocument or a node, not '{style.GetType().FullName}'"),
            };
        }
    }

    /// <summary>
    /// The IXMLDOMCharacterData members of text, CDATA sections and comments: data, length, substringData, appendData, insertData, deleteData,
    /// replaceData
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal abstract class MyXMLDOMCharacterData : MyXMLDOMNodeBase
    {
        protected MyXMLDOMCharacterData(XmlNode node) : base(node)
        {
        }

        public string data
        {
            get => Node.Value ?? "";
            set => Node.Value = value ?? "";
        }

        public int length => data.Length;

        public string substringData(int offset, int count) => data.Substring(offset, Math.Min(count, data.Length - offset));

        public void appendData(string data) => this.data += data ?? "";

        public void insertData(int offset, string data) => this.data = this.data.Insert(offset, data ?? "");

        public void deleteData(int offset, int count) => data = data.Remove(offset, Math.Min(count, data.Length - offset));

        public void replaceData(int offset, int count, string data)
        {
            string text = this.data;
            this.data = text.Remove(offset, Math.Min(count, text.Length - offset)).Insert(offset, data ?? "");
        }

        /// <summary>
        /// Keeps the data before offset and returns the rest (splitText)
        /// </summary>
        protected string Split(int offset)
        {
            string text = data;
            data = text.Substring(0, offset);
            return text.Substring(offset);
        }
    }

    [SourceClassName("IXMLDOMComment")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMComment : MyXMLDOMCharacterData
    {
        public MyXMLDOMComment(XmlNode node) : base(node)
        {
        }
    }

    [SourceClassName("IXMLDOMDocumentFragment")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMDocumentFragment : MyXMLDOMNodeBase
    {
        public MyXMLDOMDocumentFragment(XmlNode node) : base(node)
        {
        }
    }

    [SourceClassName("IXMLDOMEntityReference")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMEntityReference : MyXMLDOMNodeBase
    {
        public MyXMLDOMEntityReference(XmlNode node) : base(node)
        {
        }
    }

    /// <summary>
    /// The &lt;!DOCTYPE&gt; of the document: name, entities, notations
    /// </summary>
    [SourceClassName("IXMLDOMDocumentType")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMDocumentType : MyXMLDOMNodeBase
    {
        private readonly XmlDocumentType _documentType;

        public MyXMLDOMDocumentType(XmlDocumentType documentType) : base(documentType)
        {
            _documentType = documentType;
        }

        public string name => _documentType.Name;

        public MyXMLDOMNodeMap entities => new MyXMLDOMNodeMap(_documentType.Entities);

        public MyXMLDOMNodeMap notations => new MyXMLDOMNodeMap(_documentType.Notations);
    }

    /// <summary>
    /// The entities / notations of a document type (IXMLDOMNamedNodeMap): length, item(i), getNamedItem, For Each
    /// </summary>
    [SourceClassName("IXMLDOMNamedNodeMap")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    [System.Reflection.DefaultMember("item")]
    internal sealed class MyXMLDOMNodeMap : IEnumerable
    {
        private readonly XmlNamedNodeMap _nodes;

        public MyXMLDOMNodeMap(XmlNamedNodeMap nodes)
        {
            _nodes = nodes;
        }

        public int length => _nodes.Count;

        [DispId(0)]
        [IsDefault]
        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object? item(int index) => ((index >= 0) && (index < _nodes.Count)) ? ScriptonXmlNodeFactory.Create(_nodes.Item(index)) : null;

        [return: MarshalAs(UnmanagedType.IDispatch)]
        public object getNamedItem(string name) => ScriptonXmlNodeFactory.Create(_nodes.GetNamedItem(name ?? ""));

        public IEnumerator GetEnumerator() => _nodes.Cast<XmlNode>().Select(ScriptonXmlNodeFactory.Create).ToList().GetEnumerator();
    }

    /// <summary>
    /// DOMDocument.implementation: hasFeature is True for "XML", "DOM" and "MS-DOM" version "1.0", as MSXML
    /// </summary>
    [SourceClassName("IXMLDOMImplementation")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMImplementation
    {
        private static readonly string[] Features = { "XML", "DOM", "MS-DOM" };

        private readonly string _version = "1.0"; // the version of the DOM of MSXML

        public bool hasFeature(string feature, string version) =>
            Features.Contains(feature ?? "", StringComparer.OrdinalIgnoreCase) && string.Equals(version, _version, StringComparison.Ordinal);
    }

    /// <summary>
    /// DOMDocument.namespaces: the namespace URIs that the document declares (length, namespaceURI(i)) - TypeName IXMLDOMSchemaCollection
    /// (MSXML 3) / IXMLDOMSchemaCollection2 (MSXML 6)
    /// </summary>
    [SourceClassName("IXMLDOMSchemaCollection")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal class MyXMLDOMSchemaCollection
    {
        private readonly List<string> _namespaces;

        public MyXMLDOMSchemaCollection(XmlDocument document)
        {
            _namespaces = document.GetElementsByTagName("*").Cast<XmlElement>()
                .SelectMany(e => e.Attributes.Cast<XmlAttribute>())
                .Where(a => (a.Prefix == "xmlns") || (a.Name == "xmlns"))
                .Select(a => a.Value)
                .Distinct(StringComparer.Ordinal)
                .ToList();
        }

        public int length => _namespaces.Count;

        public string namespaceURI(int index) => ((index >= 0) && (index < _namespaces.Count)) ? _namespaces[index] : "";
    }

    [SourceClassName("IXMLDOMSchemaCollection2")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class MyXMLDOMSchemaCollection2 : MyXMLDOMSchemaCollection
    {
        public MyXMLDOMSchemaCollection2(XmlDocument document) : base(document)
        {
        }
    }
}

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The parse error of an MSXML 6 validation (TypeName IXMLDOMParseError2)
    /// </summary>
    [SourceClassName("IXMLDOMParseError2")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonXmlParseError2 : ScriptonXmlParseError
    {
        public ScriptonXmlParseError2(int errorCode, string reason)
            : base(typeof(ScriptonXmlParseError2), errorCode, reason, "", 0, 0, 0, "")
        {
        }

        public ScriptonXmlParseError2(int errorCode, string reason, string srcText, int line, int linepos, int filepos, string url)
            : base(typeof(ScriptonXmlParseError2), errorCode, reason, srcText, line, linepos, filepos, url)
        {
        }
    }
}
