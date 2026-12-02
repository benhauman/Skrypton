using System;
using System.IO;

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The host service that WshShell.Exec starts a command line application through while the script runs (Status 0 until it exits, StdIn,
    /// StdOut / StdErr read while it runs, Terminate). A host without it gets the synchronous IHostProcessControlHostService.ProcessExec (the
    /// application has finished when Exec returns).
    /// </summary>
    public interface IHostProcessExecHostService
    {
        /// <summary>
        /// Start the command line application with redirected standard input, output and error
        /// </summary>
        IHostRunningProcess ProcessExecStart(string command);
    }

    /// <summary>
    /// A command line application that WshShell.Exec started (see IHostProcessExecHostService)
    /// </summary>
    public interface IHostRunningProcess : IDisposable
    {
        int ProcessId { get; }

        bool HasExited { get; }

        /// <summary>
        /// The exit code (once HasExited)
        /// </summary>
        int ExitCode { get; }

        TextWriter StandardInput { get; }

        TextReader StandardOutput { get; }

        TextReader StandardError { get; }

        /// <summary>
        /// End the application (WshScriptExec.Terminate)
        /// </summary>
        void Terminate();
    }
}

namespace Skrypton.RuntimeSupport.Components
{
    /// <summary>
    /// The host service that WshShell.AppActivate activates a window by its title through
    /// </summary>
    public interface IHostWindowActivationHostService
    {
        /// <summary>
        /// Activate the window with the title (as it is, else the one whose title begins with it, else ends with it - without case, as WSH); false
        /// if there is none
        /// </summary>
        bool ActivateWindow(string title);
    }
}
