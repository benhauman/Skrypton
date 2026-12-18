using System;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    [TestClass]
    public sealed class ScriptonFileSystemObjectTests : TestBase
    {
        private sealed class RootPathInfo
        {
            public string RootPath { get; }
            public string RootName { get; }

            public RootPathInfo(string rootPath, string rootName)
            {
                RootPath = rootPath;
                RootName = rootName;
            }
        }
        private RootPathInfo EnsureRootPath()
        {
            // Path.GetTempPath()
            const string DT_FMT_ID = "yyyyMMdd_hhmmss_fff";
            string rootDir = Path.Combine(this.TestRunResultsDirectory, "FS_" + DateTime.UtcNow.ToString(DT_FMT_ID), TestName);
            Console.WriteLine($"rootDir:{rootDir}");
            var di = Directory.CreateDirectory(rootDir);
            return new RootPathInfo(rootDir, di.Name);
        }

        // ---------- MyFileSystemObject tests ----------

        [TestMethod]
        public void CreateFolder_ShouldCreateDirectory()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            string folderPath = Path.Combine(root.RootPath, "SubFolder");

            var folder = fso.CreateFolder(folderPath);

            Assert.IsTrue(Directory.Exists(folderPath));
            Assert.AreEqual("SubFolder", folder.Name);
        }

        [TestMethod]
        public void FileExists_ShouldReturnTrue_WhenFileExists()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            string filePath = Path.Combine(root.RootPath, "test.txt");
            File.WriteAllText(filePath, "Hello");

            Assert.IsTrue(fso.FileExists(filePath));
            Assert.IsFalse(fso.FileExists(Path.Combine(root.RootPath, "missing.txt")));
        }

        [TestMethod]
        public void GetFile_ShouldReturnCorrectFile()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            string filePath = Path.Combine(root.RootPath, "data.txt");
            File.WriteAllText(filePath, "ABC");

            IFile file = fso.GetFile(filePath);

            Assert.AreEqual("data.txt", file.Name);
            //Assert.AreEqual(3L, file.Size);
        }

        [TestMethod]
        public void CreateTextFile_ShouldCreateAndWrite()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            string filePath = Path.Combine(root.RootPath, "newfile.txt");

            {
                var stream = fso.CreateTextFile(filePath);
                try
                {
                    stream.WriteLine("Hello!");
                }
                finally
                {
                    stream.Close();
                }
            }

            Assert.IsTrue(File.Exists(filePath));
            var normalized = File.ReadAllText(filePath).Replace("\r\n", "\n");
            Assert.AreEqual("Hello!\n", normalized);
        }

        [TestMethod]
        public void OpenTextFile_ForReadingAfterWriting_ShouldReadBack()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            string filePath = Path.Combine(root.RootPath, "open.txt");

            {
                var ts = fso.CreateTextFile(filePath);
                try
                {
                    ts.Write("First");
                    ts.WriteLine();
                    ts.Write("Second");
                }
                finally
                {
                    ts.Close();
                }
            }

            {
                var ts = fso.OpenTextFile(filePath, IOMode.ForReading);
                try
                {
                    var line1 = ts.ReadLine();
                    var rest = ts.ReadAll();
                    Assert.AreEqual("First", line1);
                    Assert.AreEqual("Second", rest);
                }
                finally
                {
                    ts.Close();
                }
            }
        }

        // ---------- MyFolder tests ----------

        [TestMethod]
        public void Folder_ShouldReturnCorrectFiles()
        {
            var root = EnsureRootPath();
            File.WriteAllText(Path.Combine(root.RootPath, "a.txt"), "A");
            File.WriteAllText(Path.Combine(root.RootPath, "b.txt"), "BB");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var folder = fso.GetFolder(root.RootPath);
            var files = folder.Files;

            Assert.HasCount(2, files);
            Assert.IsTrue(files.Any(f => f.Name == "a.txt"));
            Assert.IsTrue(files.Any(f => f.Name == "b.txt"));
        }

        /// <summary>
        /// Files and SubFolders list by name, case-insensitive, as on NTFS - also on Linux, where a listing has the order of the directory entries
        /// (the demo FileSystem-Inventory failed there now and then)
        /// </summary>
        [TestMethod]
        public void Folder_ListsFilesAndSubFoldersByName()
        {
            var root = EnsureRootPath();
            string[] names = Enumerable.Range(0, 40).Select(i => (i % 2 == 0 ? "Item-" : "item-") + i.ToString("D2", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
            foreach (string name in names.Reverse())
            {
                File.WriteAllText(Path.Combine(root.RootPath, name + ".txt"), name);
                Directory.CreateDirectory(Path.Combine(root.RootPath, name));
            }

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var folder = fso.GetFolder(root.RootPath);

            CollectionAssert.AreEqual(names.Select(name => name + ".txt").ToArray(), folder.Files.Select(f => f.Name).ToArray());
            CollectionAssert.AreEqual(names, folder.SubFolders.Select(f => f.Name).ToArray());
        }

        [TestMethod]
        public void Folder_ShouldReturnCorrectSubFolders()
        {
            var root = EnsureRootPath();
            Directory.CreateDirectory(Path.Combine(root.RootPath, "A"));
            Directory.CreateDirectory(Path.Combine(root.RootPath, "B"));

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var folder = fso.GetFolder(root.RootPath);
            var subs = folder.SubFolders;

            Assert.HasCount(2, subs);
            Assert.IsTrue(subs.Any(f => f.Name == "A"));
            Assert.IsTrue(subs.Any(f => f.Name == "B"));
        }

        [TestMethod]
        public void Folder_Copy_ShouldCopyContent()
        {
            // Arrange
            var root = EnsureRootPath();
            Directory.CreateDirectory(Path.Combine(root.RootPath, "src"));
            File.WriteAllText(Path.Combine(root.RootPath, "src", "source.txt"), "X");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var src = fso.GetFolder(Path.Combine(root.RootPath, "src"));
            //var src = new MyFolder();
            string dst = Path.Combine(root.RootPath, "dst");

            // Act
            src.Copy(dst, overwrite: true);

            // Assert
            Assert.IsTrue(File.Exists(Path.Combine(dst, "source.txt")));
            Assert.AreEqual("X", File.ReadAllText(Path.Combine(dst, "source.txt")));
        }

        [TestMethod]
        public void Folder_Move_ShouldMoveDirectory()
        {
            // Arrange
            var root = EnsureRootPath();
            string from = Path.Combine(root.RootPath, "moveFrom");
            string to = Path.Combine(root.RootPath, "moveTo");
            Directory.CreateDirectory(from);
            File.WriteAllText(Path.Combine(from, "f.txt"), "x");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var folder = fso.GetFolder(from);

            // Act
            folder.Move(to);

            // Assert
            Assert.IsFalse(Directory.Exists(from));
            Assert.IsTrue(Directory.Exists(to));
            Assert.IsTrue(File.Exists(Path.Combine(to, "f.txt")));
        }

        [TestMethod]
        public void Folder_Delete_ShouldRemoveDirectory()
        {
            var root = EnsureRootPath();
            string dir = Path.Combine(root.RootPath, "del");
            Directory.CreateDirectory(dir);
            File.WriteAllText(Path.Combine(dir, "x.txt"), "x");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var folder = fso.GetFolder(dir);
            folder.Delete(force: true);

            Assert.IsFalse(Directory.Exists(dir));
        }

        // ---------- MyFile tests ----------

        [TestMethod]
        public void File_ShouldReturnCorrectProperties()
        {
            var root = EnsureRootPath();
            string filePath = Path.Combine(root.RootPath, "info.txt");
            File.WriteAllText(filePath, "1234");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var f = fso.GetFile(filePath);

            Assert.AreEqual("info.txt", f.Name);
            //Assert.AreEqual(4L, f.Size);
            //Assert.AreEqual("File", f.Type);
        }

        [TestMethod]
        public void File_Move_ShouldMoveFile()
        {
            var root = EnsureRootPath();
            string filePath = Path.Combine(root.RootPath, "move.txt");
            File.WriteAllText(filePath, "Data");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var f = fso.GetFile(filePath);

            string newPath = Path.Combine(root.RootPath, "moved.txt");
            f.Move(newPath);

            Assert.IsFalse(File.Exists(filePath));
            Assert.IsTrue(File.Exists(newPath));
            Assert.AreEqual("Data", File.ReadAllText(newPath));
        }

        [TestMethod]
        public void File_Copy_ShouldCopyFile()
        {
            var root = EnsureRootPath();
            string filePath = Path.Combine(root.RootPath, "copy.txt");
            File.WriteAllText(filePath, "OK");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var f = fso.GetFile(filePath);

            string dest = Path.Combine(root.RootPath, "copy2.txt");
            f.Copy(dest, overwrite: true);

            Assert.IsTrue(File.Exists(dest));
            Assert.AreEqual("OK", File.ReadAllText(dest));
        }

        [TestMethod]
        public void File_Delete_ShouldRemoveFile()
        {
            var root = EnsureRootPath();
            string filePath = Path.Combine(root.RootPath, "del.txt");
            File.WriteAllText(filePath, "del");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            var f = fso.GetFile(filePath);
            f.Delete(force: true);

            Assert.IsFalse(File.Exists(filePath));
        }

        // ---------- MyTextStream tests ----------

        [TestMethod]
        public void TextStream_Write_And_Read()
        {
            var root = EnsureRootPath();
            string filePath = Path.Combine(root.RootPath, "ts.txt");
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)

            {
                var ts = fso.OpenTextFile(filePath, IOMode.ForWriting, create: true);
                try
                {
                    ts.WriteLine("Line1");
                    ts.Write("Line2");
                }
                finally
                {
                    ts.Close();
                }
            }

            {
                var ts = fso.OpenTextFile(filePath, IOMode.ForReading);
                try
                {
                    string line1 = ts.ReadLine();
                    string rest = ts.ReadAll();

                    Assert.AreEqual("Line1", line1);
                    Assert.AreEqual("Line2", rest);
                }
                finally
                {
                    ts.Close();
                }
            }
        }

        [TestMethod]
        public void TextStream_ReadLine_AtEndOfStream_ShouldBeTrue()
        {
            var root = EnsureRootPath();
            string file = Path.Combine(root.RootPath, "lines.txt");
            File.WriteAllLines(file, new[] { "A", "B", "C" });

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            {
                var ts = fso.OpenTextFile(file, IOMode.ForReading);
                try
                {
                    Assert.AreEqual("A", ts.ReadLine());
                    Assert.AreEqual("B", ts.ReadLine());
                    Assert.AreEqual("C", ts.ReadLine());
                    Assert.IsTrue(ts.AtEndOfStream);
                }
                finally
                {
                    ts.Close();
                }
            }
        }

        [TestMethod]
        public void TextStream_AppendMode_ShouldAppend()
        {
            var root = EnsureRootPath();
            string file = Path.Combine(root.RootPath, "append.txt");
            File.WriteAllText(file, "X");

            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject"); // the built-in, on the process file system (no host service registered)
            {
                var ts = fso.OpenTextFile(file, IOMode.ForAppending);
                try
                {
                    ts.Write("Y");
                    ts.Write("Z");
                }
                finally
                {
                    ts.Close();
                }
            }

            var content = File.ReadAllText(file);
            Assert.AreEqual("XYZ", content);
        }

        // ---------- Path functions and file operations ----------

        [TestMethod]
        public void PathFunctions()
        {
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject");
            Assert.AreEqual("a" + Path.DirectorySeparatorChar + "b.txt", fso.BuildPath("a", "b.txt"));
            Assert.AreEqual(@"a\b.txt", fso.BuildPath(@"a\", "b.txt"));
            Assert.AreEqual("b.txt", fso.GetFileName(Path.Combine("a", "b.txt")));
            Assert.AreEqual("b", fso.GetBaseName(Path.Combine("a", "b.txt")));
            Assert.AreEqual("txt", fso.GetExtensionName(Path.Combine("a", "b.txt")));
            Assert.AreEqual("", fso.GetExtensionName("noextension"));
            Assert.AreEqual("a", fso.GetParentFolderName(Path.Combine("a", "b.txt")));
            StringAssert.EndsWith(fso.GetTempName(), ".tmp");
        }

        [TestMethod]
        public void CopyMoveAndDeleteFiles()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject");
            string source = Path.Combine(root.RootPath, "source.txt");
            File.WriteAllText(source, "data");
            string folder = Path.Combine(root.RootPath, "target");
            Directory.CreateDirectory(folder);

            fso.CopyFile(source, folder + Path.DirectorySeparatorChar);
            Assert.IsTrue(File.Exists(Path.Combine(folder, "source.txt")), "copied into the folder");

            string moved = Path.Combine(root.RootPath, "moved.txt");
            fso.MoveFile(source, moved);
            Assert.IsFalse(File.Exists(source));
            Assert.IsTrue(File.Exists(moved));

            fso.DeleteFile(moved);
            Assert.IsFalse(File.Exists(moved));
            Assert.AreEqual(53, Assert.ThrowsExactly<Skrypton.RuntimeSupport.Exceptions.CustomException>(() => fso.DeleteFile(moved)).ErrorNumber, "File not found (as scrrun)");

            fso.DeleteFolder(folder);
            Assert.IsFalse(Directory.Exists(folder));
        }

        [TestMethod]
        public void CreateTextFileOverwritesUnlessOverwriteIsFalse()
        {
            var root = EnsureRootPath();
            var fso = (IFileSystem)TestBuiltInComponents.Create("Scripting.FileSystemObject");
            string file = Path.Combine(root.RootPath, "existing.txt");
            File.WriteAllText(file, "old");
            Assert.AreEqual(58, Assert.ThrowsExactly<Skrypton.RuntimeSupport.Exceptions.CustomException>(() => fso.CreateTextFile(file, false)).ErrorNumber, "File already exists (as scrrun)");
            var ts = fso.CreateTextFile(file, true);
            ts.Write("new");
            ts.Close();
            Assert.AreEqual("new", File.ReadAllText(file));
            var byDefault = fso.CreateTextFile(file); // Overwrite defaults to True (verified with Windows scrrun)
            byDefault.Write("default");
            byDefault.Close();
            Assert.AreEqual("default", File.ReadAllText(file));
        }
    }
}
