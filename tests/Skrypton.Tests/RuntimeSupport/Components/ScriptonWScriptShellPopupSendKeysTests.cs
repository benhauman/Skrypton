#nullable enable
using System;
using System.Collections.Generic;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.RuntimeSupport.Components;
using Skrypton.RuntimeSupport.Implementations;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    /// <summary>
    /// WshShell.Popup (through the host's IHostMessageBoxHostService) and WshShell.SendKeys (through the host's IHostSendKeysHostService)
    /// </summary>
    [TestClass]
    public sealed class ScriptonWScriptShellPopupSendKeysTests : TestBase
    {
        private sealed class RecordingMessageBox : IHostMessageBoxHostService
        {
            public List<string> Shown { get; } = new List<string>();

            public MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string v2) => throw new InvalidOperationException("MsgBox is not used");

            // the time runs out if there is a time; otherwise the user chooses Yes (6)
            public MessageBoxResult ShowMessageBox(string prompt, MessageBoxButtons buttons, string title, int secondsToWait)
            {
                Shown.Add(prompt + "|" + (int)buttons + "|" + title + "|" + secondsToWait);
                return (secondsToWait > 0) ? MessageBoxResult.TimedOut : (MessageBoxResult)6;
            }
        }

        private sealed class RecordingKeyboard : IHostSendKeysHostService
        {
            public List<string> Sent { get; } = new List<string>();

            public void SendKeys(string keys, bool wait)
            {
                if (keys.Contains("{BAD}"))
                    throw new ArgumentException("Keyword \"BAD\" is not valid.");
                Sent.Add(keys + "|" + wait);
            }
        }

        public sealed class ValueCollector
        {
            public List<object> Values { get; } = new List<object>();
            public void Report(object value) => Values.Add(value);
        }

        private List<object> Run(string vbs, RecordingMessageBox? messageBox, RecordingKeyboard? keyboard)
        {
            var collector = new ValueCollector();
            IScriptControl scriptengine = CreateScriptControlClass(
                CreateRuntimeHost(CreateTestHostServices(s =>
                {
                    if (messageBox != null)
                        s.RegisterHostService<IHostMessageBoxHostService>(() => messageBox);
                    if (keyboard != null)
                        s.RegisterHostService<IHostSendKeysHostService>(() => keyboard);
                })),
                CreateScriptControlConfiguration(false, [], []));
            scriptengine.AddObject("collector", collector, false);
            scriptengine.ExecuteStatement("Dim sh : Set sh = CreateObject(\"WScript.Shell\")\r\n" + vbs);
            return collector.Values;
        }

        /// <summary>
        /// Popup(Text, [SecondsToWait], [Title], [Type]): the title "Windows Script Host" if there is none, the Type passed as it is; the button
        /// that was chosen or -1 if the time ran out (a Long), as WSH (verified with cscript)
        /// </summary>
        [TestMethod]
        public void PopupShowsAMessageBoxThatClosesItself()
        {
            var messageBox = new RecordingMessageBox();
            List<object> values = Run(
                "Dim r\r\n" +
                "r = sh.Popup(\"text\") : collector.Report TypeName(r) & \" \" & r\r\n" +
                "r = sh.Popup(\"timeout\", 1, \"Parity\", 4 + 32) : collector.Report TypeName(r) & \" \" & r\r\n" +
                "r = sh.Popup(12, \"0\", 5, \"3\") : collector.Report r\r\n",
                messageBox, null);
            CollectionAssert.AreEqual(new object[] { "Long 6", "Long -1", 6 }, values.ToArray());
            CollectionAssert.AreEqual(new[] { "text|0|Windows Script Host|0", "timeout|36|Parity|1", "12|3|5|0" }, messageBox.Shown.ToArray());

            var noService = Assert.Throws<Exception>(() => Run("sh.Popup \"x\"\r\n", null, null));
            StringAssert.Contains(noService.ToString(), nameof(IHostMessageBoxHostService));
        }

        /// <summary>
        /// SendKeys(String, [Wait]): the keystrokes go to the host's service; an invalid syntax is error 5, as WSH (verified with cscript)
        /// </summary>
        [TestMethod]
        public void SendKeysGoesThroughTheHostService()
        {
            var keyboard = new RecordingKeyboard();
            List<object> values = Run(
                "sh.SendKeys \"%{F4}\"\r\n" +
                "sh.SendKeys \"abc~\", True\r\n" +
                "On Error Resume Next\r\n" +
                "sh.SendKeys \"{BAD}\" : collector.Report Err.Number & \" \" & Err.Description\r\n",
                null, keyboard);
            CollectionAssert.AreEqual(new object[] { "5 Invalid procedure call or argument" }, values.ToArray());
            CollectionAssert.AreEqual(new[] { "%{F4}|False", "abc~|True" }, keyboard.Sent.ToArray());

            var noService = Assert.Throws<Exception>(() => Run("sh.SendKeys \"a\"\r\n", null, null));
            StringAssert.Contains(noService.ToString(), nameof(IHostSendKeysHostService));
        }
    }
}
