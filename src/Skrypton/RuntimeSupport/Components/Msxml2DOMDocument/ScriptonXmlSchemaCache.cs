// The members are bound by name from scripts, so they must be instance members
#pragma warning disable CA1822
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml;
using System.Xml.Schema;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Exceptions;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Msxml2.XMLSchemaCache (IXMLDOMSchemaCollection2): the XSD schemas that a DOMDocument (MSXML 6) validates with (doc.schemas) - add (a path
    /// or a DOMDocument with the schema), length, namespaceURI, addCollection, validate. As MSXML 6: get and remove are E_NOTIMPL "Not
    /// implemented"; MSXML 3 knows only XDR schemas, so add of an XSD is "Incorrect definition for the root element in schema." (verified with cscript)
    /// </summary>
    [SourceClassName("IXMLDOMSchemaCollection2")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal class ScriptonXmlSchemaCache : ScriptonIReflectOnClrType, IEnumerable
    {
        public static readonly IReadOnlyCollection<string> ProgIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Msxml2.XMLSchemaCache", "Msxml2.XMLSchemaCache.3.0", "Msxml2.XMLSchemaCache.6.0",
        };

        private readonly bool _msxml6;
        private readonly List<KeyValuePair<string, string>> _schemas = new List<KeyValuePair<string, string>>();

        public ScriptonXmlSchemaCache() : this(typeof(ScriptonXmlSchemaCache), msxml6: true)
        {
        }

        private protected ScriptonXmlSchemaCache(Type type, bool msxml6) : base(type)
        {
            _msxml6 = msxml6;
        }

        /// <summary>
        /// The schema cache of MSXML 3 (TypeName IXMLDOMSchemaCollection)
        /// </summary>
        internal static ScriptonXmlSchemaCache Create(bool msxml6) => msxml6 ? new ScriptonXmlSchemaCache() : new ScriptonXmlSchemaCache30();

        private string Source => _msxml6 ? "msxml6.dll" : "msxml3.dll";

        [DispId(2)] public int length => _schemas.Count;

        private bool _validateOnLoad = true;

        /// <summary>
        /// validateOnLoad (IXMLDOMSchemaCollection2, MSXML 6): True by default; MSXML 3 has no such member (438)
        /// </summary>
        [DispId(9)]
        public bool validateOnLoad
        {
            get => _msxml6 ? _validateOnLoad : throw new ObjectDoesNotSupportPropertyOrMemberException("'validateOnLoad'");
            set => _validateOnLoad = _msxml6 ? value : throw new ObjectDoesNotSupportPropertyOrMemberException("'validateOnLoad'");
        }

        /// <summary>
        /// add(namespaceURI, var) - the schema of a file / URL or of a DOMDocument for the namespace; its targetNamespace must be the namespace
        /// </summary>
        [DispId(3)]
        public void add([In, MarshalAs(UnmanagedType.BStr)] string namespaceURI, [In, MarshalAs(UnmanagedType.Struct)] object? var)
        {
            if (!_msxml6)
                throw Error(0x80004005, "Incorrect definition for the root element in schema.\r\n");
            object? source = (var is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : var;
            string name;
            string schemaText;
            XmlSchema schema;
            try
            {
                switch (source)
                {
                    case ScriptonMsxml2DOMDocument document:
                        name = string.IsNullOrEmpty(document.url) ? "" : Path.GetFileName(new Uri(document.url).LocalPath);
                        schemaText = document.xml;
                        schema = Read(schemaText);
                        break;
                    case string path:
                        name = Path.GetFileName(path);
                        schemaText = File.ReadAllText(path);
                        schema = Read(schemaText);
                        break;
                    default:
                        throw Error(0x80070057, "The parameter is incorrect.\r\n");
                }
            }
            catch (Exception e) when ((e is FileNotFoundException) || (e is DirectoryNotFoundException))
            {
                throw Error(0x800C0006, "The system cannot locate the object specified.\r\n");
            }
            catch (Exception e) when ((e is XmlException) || (e is XmlSchemaException))
            {
                throw Error(0x80004005, e.Message + "\r\n");
            }
            string ns = namespaceURI ?? "";
            if ((schema.TargetNamespace ?? "") != ns)
                throw Error(0x80004005, $"{Prefix(name)}/schema/targetNamespace[1]\r\nThe namespace '{ns}' provided differs from the schema's targetNamespace '{schema.TargetNamespace}' .\r\n");
            if (_schemas.Any(s => s.Key == ns))
            {
                string? duplicate = schema.Items.OfType<XmlSchemaElement>().Select(e => e.Name).FirstOrDefault();
                throw Error(0x80004005, $"{Prefix(name)}/schema/element[1][@name = '{duplicate}']\r\nDuplicate named <element> : name = '{{{ns}}}{duplicate}'.\r\n");
            }
            _schemas.Add(new KeyValuePair<string, string>(ns, schemaText));
        }

        /// <summary>
        /// namespaceURI(index) - the namespace of the schema at the index (from 0)
        /// </summary>
        [DispId(5)]
        public string namespaceURI(int index)
        {
            if ((index < 0) || (index >= _schemas.Count))
                throw CustomException.AsGiven(unchecked((int)0x80004005), "", "The text associated with this error code could not be found.\r\n");
            return _schemas[index].Key;
        }

        /// <summary>
        /// get / remove: E_NOTIMPL in MSXML 6
        /// </summary>
        [DispId(4)]
        public object get([In, MarshalAs(UnmanagedType.BStr)] string namespaceURI) => throw NotImplemented();

        [DispId(6)]
        public void remove([In, MarshalAs(UnmanagedType.BStr)] string namespaceURI) => throw NotImplemented();

        /// <summary>
        /// addCollection(otherCollection) - the schemas of the other collection (a namespace that this one has already is kept)
        /// </summary>
        [DispId(7)]
        public void addCollection([In, MarshalAs(UnmanagedType.Struct)] object? otherCollection)
        {
            if (((otherCollection is ScriptDispatchWrapper wrapper) ? wrapper.WrappedObject : otherCollection) is ScriptonXmlSchemaCache other)
            {
                foreach (KeyValuePair<string, string> schema in other._schemas.Where(s => _schemas.All(own => own.Key != s.Key)))
                    _schemas.Add(schema);
            }
        }

        /// <summary>
        /// validate - the schemas are compiled together (an error of a schema is reported)
        /// </summary>
        [DispId(8)]
        public void validate()
        {
            try
            {
                _ = SchemaSet();
            }
            catch (XmlSchemaException e)
            {
                throw Error(0x80004005, e.Message + "\r\n");
            }
        }

        public IEnumerator GetEnumerator() => _schemas.Select(s => s.Key).ToList().GetEnumerator();

        /// <summary>
        /// The schemas for a validating reader (null without schemas)
        /// </summary>
        internal XmlSchemaSet? SchemaSet()
        {
            if (_schemas.Count == 0)
                return null;
            var set = new XmlSchemaSet();
            foreach (KeyValuePair<string, string> schema in _schemas)
                set.Add(Read(schema.Value));
            set.Compile();
            return set;
        }

        private static XmlSchema Read(string text)
        {
            using var reader = XmlReader.Create(new StringReader(text), new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null });
            return XmlSchema.Read(reader, null)!;
        }

        // MSXML names the file of the schema before the path in it ("s.xsd#/schema/..")
        private static string Prefix(string name) => (name.Length == 0) ? "" : name + "#";

        private CustomException Error(uint code, string description) => CustomException.AsGiven(unchecked((int)code), Source, description);

        private static CustomException NotImplemented() => CustomException.AsGiven(unchecked((int)0x80004001), "", "Not implemented\r\n");
    }
}

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// Msxml2.XMLSchemaCache.3.0 (IXMLDOMSchemaCollection)
    /// </summary>
    [SourceClassName("IXMLDOMSchemaCollection")]
    [System.Runtime.InteropServices.ComVisible(true)]
    [System.Runtime.InteropServices.ClassInterface(System.Runtime.InteropServices.ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonXmlSchemaCache30 : ScriptonXmlSchemaCache
    {
        public ScriptonXmlSchemaCache30() : base(typeof(ScriptonXmlSchemaCache30), msxml6: false)
        {
        }
    }
}
