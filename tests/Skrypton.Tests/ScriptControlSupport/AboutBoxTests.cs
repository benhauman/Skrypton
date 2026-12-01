#nullable enable
using System;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.ScriptControlSupport
{
    /// <summary>
    /// ScriptControl._AboutBox (DISPID_ABOUTBOX, -552): the dialog with the name and the version of the control - through the message box of the host
    /// </summary>
    [TestClass]
    public sealed class AboutBoxTests : TestBase
    {
        private sealed class RecordingMessageBox : IHostMessageBoxHostService
        {
            public List<(string Prompt, string Title)> Shown { get; } = new List<(string, string)>();

            public MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string v2)
            {
                Shown.Add((prompt, v2));
                return MessageBoxResult.vbOK;
            }

            public MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string title, int secondsToWait)
            {
                Shown.Add((prompt, title));
                return MessageBoxResult.vbOK;
            }
        }

        private static ScriptControlConfiguration Configuration() => new ScriptControlConfiguration(tempEnabled: false, tempDirectoryPath: null, enabledLoadFromDisk: false, translationSuppression: Array.Empty<string>(), noWarn: Array.Empty<string>(), treatWarningsAsErrors: false, undeclaredVariablesAreErrors: false);

        [TestMethod]
        public void AboutBoxShowsTheNameAndTheVersion()
        {
            var messageBox = new RecordingMessageBox();
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices(services => services.RegisterHostService<IHostMessageBoxHostService>(() => messageBox))), Configuration());
            scriptControl._AboutBox();
            Assert.HasCount(1, messageBox.Shown);
            Assert.AreEqual("About Skrypton Script Control", messageBox.Shown[0].Title);
            StringAssert.StartsWith(messageBox.Shown[0].Prompt, "Skrypton Script Control ");
        }

        [TestMethod]
        public void AboutBoxWithoutUserInterfaceShowsNothing()
        {
            IScriptControl scriptControl = CreateScriptControlClass(CreateRuntimeHost(CreateTestHostServices()), Configuration());
            scriptControl._AboutBox(); // no message box service: no error
        }
    }
}
