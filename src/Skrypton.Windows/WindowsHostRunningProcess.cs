using System;
using System.Diagnostics;
using System.IO;
using Skrypton.RuntimeSupport.Components;

namespace Skrypton.Windows
{
    /// <summary>
    /// A command line application of WshShell.Exec while it runs: its standard input, output and error redirected (IHostRunningProcess)
    /// </summary>
    internal sealed class WindowsHostRunningProcess : IHostRunningProcess
    {
        private readonly Process _process;

        internal WindowsHostRunningProcess(Process process)
        {
            _process = process;
        }

        public int ProcessId => _process.Id;

        public bool HasExited => _process.HasExited;

        public int ExitCode => _process.HasExited ? _process.ExitCode : 0;

        public TextWriter StandardInput => _process.StandardInput;

        public TextReader StandardOutput => _process.StandardOutput;

        public TextReader StandardError => _process.StandardError;

        public void Terminate()
        {
            if (!_process.HasExited)
            {
                _process.Kill();
                _process.WaitForExit();
            }
        }

        public void Dispose() => _process.Dispose();
    }
}
