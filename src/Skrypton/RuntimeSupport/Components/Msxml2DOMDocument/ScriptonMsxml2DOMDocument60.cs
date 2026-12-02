using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Skrypton.RuntimeSupport.Attributes;
using Skrypton.RuntimeSupport.Implementations;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The built-in MSXML 6 DOM document (Msxml2.DOMDocument.6.0): the MSXML 3 document, but with TypeName DOMDocument60 and XPath as its
    /// selection language, as with Windows VBScript (issue #108)
    /// </summary>
    [SourceClassName("DOMDocument60")]
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    internal sealed class ScriptonMsxml2DOMDocument60 : ScriptonMsxml2DOMDocument
    {
        /// <summary>
        /// The ProgIDs of the MSXML 6 document
        /// </summary>
        public static readonly new IReadOnlyCollection<string> ProgIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Msxml2.DOMDocument.6.0", "Msxml2.FreeThreadedDOMDocument.6.0",
        };

        public ScriptonMsxml2DOMDocument60(IRuntimeHost runtimeHost) : base(runtimeHost)
        {
            setProperty("SelectionLanguage", MsxmlSelection.XPath);
            resolveExternals = false; // as with MSXML 6 (issue #164)
        }

        internal override bool IsMsxml6 => true;

        /// <summary>
        /// Validates a node against the DTD / schemas (MSXML 6 only): Skrypton has none - the error of MSXML for a node without a definition
        /// </summary>
        public ScriptonXmlParseError validateNode(object node)
        {
            _ = MyXMLDOMNodeBase.NodeOf(node) ?? throw new ArgumentNullException(nameof(node));
            return ScriptonXmlParseError.NoDefinition(IsMsxml6);
        }
    }
}
