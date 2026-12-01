#nullable enable
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.ScriptControlSupport;
using Skrypton.Tests.RuntimeSupport.Components.FileSystemSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// FileSystemObject.Drives / GetDrive and the Drive object on the host's IHostFileSystemHostService (TestFileSystem: one drive "T:") - the
    /// same on every platform (CliParityTests.DrivesAsScrrun compares the drives of Windows with cscript)
    /// </summary>
    [TestClass]
    public sealed class ScriptonFileSystemObjectDriveTests : TestBase
    {
        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();
            public void Report(object value) => Values.Add(value);
        }

        [TestMethod]
        public void DrivesComeFromTheHostService()
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s => s.RegisterHostService<IHostFileSystemHostService>(() => new TestFileSystem()))),
                CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement(
                "Dim fso : Set fso = CreateObject(\"Scripting.FileSystemObject\")\r\n" +
                "Sub R : collector.Report Err.Number & \" \" & Err.Description : Err.Clear : End Sub\r\n" +
                "Dim ds : Set ds = fso.Drives\r\n" +
                "collector.Report TypeName(ds) & \" \" & ds.Count & \" \" & ds(\"t:\").Path\r\n" +
                "Dim d : For Each d In ds : collector.Report TypeName(d) & \" \" & d : Next\r\n" +
                "Set d = fso.GetDrive(\"t\")\r\n" +
                "collector.Report d.DriveLetter & \" \" & d.DriveType & \" \" & d.IsReady & \" \" & d.FileSystem & \" \" & d.VolumeName & \" \" & d.SerialNumber & \" [\" & d.ShareName & \"]\"\r\n" +
                "collector.Report TypeName(d.TotalSize) & \" \" & d.TotalSize & \" \" & d.FreeSpace & \" \" & d.AvailableSpace\r\n" +
                "On Error Resume Next\r\n" +
                "Set d = fso.GetDrive(\"Q:\") : R\r\n" +
                "Set d = fso.GetDrive(\"T:\\x\") : R\r\n" +
                "Set d = ds(0) : R\r\n" +
                "Set d = ds(\"Q\") : R\r\n" +
                "collector.Report fso.GetDriveName(\"\\\\server\\share\\x\") & \"|\" & fso.GetDriveName(\"\\\\server\") & \"|\" & fso.GetDriveName(\"T:x\")\r\n");
            CollectionAssert.AreEqual(
                new object[]
                {
                    "Drives 1 T:",
                    "Drive T:",
                    "T 2 True NTFS TEST 1234 []",
                    "Double 3000000000 2000000000 1000000000",
                    "68 Device unavailable",
                    "5 Invalid procedure call or argument",
                    "5 Invalid procedure call or argument",
                    "68 Device unavailable",
                    @"\\server\share||T:",
                },
                collector.Values.ToArray());
        }
    }
}
