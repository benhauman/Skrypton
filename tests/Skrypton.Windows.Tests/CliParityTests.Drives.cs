#nullable enable
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace Skrypton.Windows.Tests
{
    public sealed partial class CliParityTests
    {
        /// <summary>
        /// FileSystemObject.Drives / GetDrive / the Drive object / File.Drive / Folder.Drive / GetDriveName: the script runs with cscript and with the
        /// command line tool on the drives of the machine - the outputs must be the same
        /// </summary>
        [TestMethod]
        public void DrivesAsScrrun()
        {
            AssertSameOutputAsCscriptForThisRun("Drives.vbs");
        }
    }
}
