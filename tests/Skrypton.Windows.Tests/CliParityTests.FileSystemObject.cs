#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// FileSystemObject (wildcards, CopyFolder, File / Folder members, TextStream Line / Column): the script runs with cscript and with the
        /// command line tool (a folder of its own in the temporary folder) - the outputs must be the same
        /// </summary>
        [TestMethod]
        public void FileSystemObjectAsScrrun()
        {
            AssertSameOutputAsCscriptForThisRun("FileSystemObject.vbs");
        }
    }
}
