#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// Msxml2.DOMDocument: element.attributes (setNamedItem, getNamedItem, removeNamedItem), dataType and nodeTypedValue - members that the element
        /// overrides; on .NET Framework (Skrypton.Windows.NetFx.Tests) reading them was "Subscript out of range" (issue #388)
        /// </summary>
        [TestMethod]
        public void MsxmlOverriddenMembersAsCscript()
        {
            AssertSameOutputAsCscriptForThisRun("MsxmlOverriddenMembers.vbs");
        }
    }
}
