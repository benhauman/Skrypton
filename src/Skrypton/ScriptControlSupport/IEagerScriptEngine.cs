using System;
using System.Collections.Generic;
using System.Threading;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// A script engine that compiles a script eagerly, once, and then only binds host objects and calls procedures (issue #190) - for a host that
    /// runs one large script version for many requests. Unlike IScriptControl (the MSScriptControl replacement) there is no AddCode, AddObject,
    /// ExecuteStatement, Eval, Modules or Reset: a new code version means a new engine. The phases are strict, a call out of order raises an
    /// InvalidOperationException:
    /// <list type="number">
    /// <item>DeclareObject - the host object names and contract types, without instances</item>
    /// <item>SetCode - the whole script, once</item>
    /// <item>CompileCode - translate and compile (once per version, process-wide), runs nothing, seals the engine</item>
    /// <item>BindObject - the instances of the declared objects, per run</item>
    /// <item>RunGlobalCode / CallProcedure - the global code runs once per engine, the module state is kept between calls</item>
    /// </list>
    /// An engine is not thread-safe (one per request); the compiled code handle is.
    /// </summary>
    public interface IEagerScriptEngine : IDisposable
    {
        /// <summary>
        /// Phase 1: declare a host object by name and contract type (no instance). typeof(object) (or a COM interface without a managed type)
        /// means late-bound. With addMembers the public methods of the type are callable without the object name (as AddObject's AddMembers).
        /// </summary>
        void DeclareObject(string name, Type type, bool addMembers = false);

        /// <summary>
        /// Phase 2: the whole script, once
        /// </summary>
        void SetCode(string code);

        /// <summary>
        /// Phase 3: translate and compile the script through the process-wide cache (an unchanged version is not compiled again, parallel callers
        /// of a new version wait for one compilation, a failed compilation is not cached) and seal the engine. Runs no script code and needs no
        /// host object instances. Compile errors are raised here (and described by Error). The returned handle creates further engines of this
        /// version; dispose it to retire the version.
        /// </summary>
        CompiledCodeHandle CompileCode();

        /// <summary>
        /// A verification session (issue #464 D13-A) with the declared objects, the culture and the configuration of this engine - in phase 1 or 2,
        /// the engine is not changed by it. With a scenario with script domains the session lives in the verification domain of the scenario. One
        /// session per editor session of a program: IScriptVerificationSession.Verify takes the parts of the program on each check.
        /// </summary>
        IScriptVerificationSession StartVerificationSession();

        /// <summary>
        /// How CompileCode reports the errors of the script (issue #422) - FastFailOnFirstErrors (the default, to execute the script): it stops at the
        /// first error; CollectAllIssues (a script editor): it goes through the whole script and Errors lists all the issues (with their fixes). Set it in
        /// phase 1 or 2.
        /// </summary>
        ScriptVerificationMode VerificationMode { get; set; }

        /// <summary>
        /// Phase 4: the instance of a declared host object for this run (before the first RunGlobalCode / CallProcedure) - it must be an instance
        /// of the declared type
        /// </summary>
        void BindObject(string name, object instance);

        /// <summary>
        /// The Subs and Functions of the compiled script (from phase 4 on)
        /// </summary>
        Procedures Procedures { get; }

        bool ContainsProcedure(string name);

        /// <summary>
        /// Phase 5: run the global (outer scope) code of the script - once per engine, every declared object must be bound. A second call raises
        /// an InvalidOperationException; procedures called afterwards see the global variables it set.
        /// </summary>
        void RunGlobalCode();

        /// <summary>
        /// RunGlobalCode, aborted when the host cancels the token (or the ExecutionTimeLimit is exceeded) - see ExecutionTimeLimit
        /// </summary>
        void RunGlobalCode(CancellationToken cancellationToken);

        /// <summary>
        /// Phase 5: call a Sub or Function of the script (the global code runs first if RunGlobalCode was not called). A ByRef parameter that the
        /// procedure changes updates its element of args. No parse, no translation, no compile.
        /// </summary>
        object? CallProcedure(string name, params object?[] args);

        /// <summary>
        /// CallProcedure, aborted when the host cancels the token (or the ExecutionTimeLimit is exceeded) - see ExecutionTimeLimit
        /// </summary>
        object? CallProcedure(string name, CancellationToken cancellationToken, params object?[] args);

        /// <summary>
        /// The time limit of each RunGlobalCode / CallProcedure (Timeout.InfiniteTimeSpan, the default: none) - per run, not part of the compiled version
        /// (issue #202). The translated code checks it at the start of every loop iteration and procedure: an exceeded limit or a cancelled token
        /// raises a ScriptAbortedException (On Error Resume Next does not trap it) and Error describes it (number 0x80004005, the line); the
        /// compiled version stays usable for other engines and the procedures of this one can be called again.
        /// </summary>
        TimeSpan ExecutionTimeLimit { get; set; }

        /// <summary>
        /// The error raised by the most recent CompileCode, RunGlobalCode or CallProcedure (Number is zero if there was none), with the VBScript
        /// line and column
        /// </summary>
#pragma warning disable CA1716 // Identifiers should not match keywords (as IScriptControl.Error)
        Error Error { get; }
#pragma warning restore CA1716

        /// <summary>
        /// All the errors of the most recent CompileCode, RunGlobalCode or CallProcedure (empty if there was none), each with its VBScript line,
        /// column and description, in the order of the lines; Error (the error found first) is one of them. CompileCode finds the errors of the
        /// script one after another: after an error it translates the script again without that line, up to 20 errors - a line that has an
        /// error already ends the search (issue #409). Each entry has its Severity, Code, Length (of the token) and Stage, so that an editor can
        /// underline it (issue #422). With CollectAllIssues CompileCode adds the hints of the code analysis (Severity Hint, Stage Analysis, Number 0,
        /// Code SKY2nn: an unused variable or private procedure, a condition that is always True or False - issue #422 T6), also when the script
        /// compiles; hints do not make CompileCode fail
        /// </summary>
        IReadOnlyList<Error> Errors { get; }
    }

    /// <summary>
    /// How IEagerScriptEngine.CompileCode reports the errors of the script (issue #422)
    /// </summary>
    public enum ScriptVerificationMode
    {
        /// <summary>
        /// Not set (not a valid mode)
        /// </summary>
        Unknown = 0,

        /// <summary>
        /// To execute the script: CompileCode stops at the first error (Error, Errors has that one) - the default
        /// </summary>
        FastFailOnFirstErrors = 1,

        /// <summary>
        /// For a script editor: CompileCode goes through the whole script and Errors lists all the issues, with their fixes
        /// </summary>
        CollectAllIssues = 2,
    }

    /// <summary>
    /// Which engine a ScriptEngineConfiguration is for (issue #190)
    /// </summary>
    public enum ScriptEngineMode
    {
        /// <summary>
        /// IScriptControl / ScriptControlClass, the MSScriptControl replacement
        /// </summary>
        ScriptControl = 0,

        /// <summary>
        /// IEagerScriptEngine / EagerScriptEngine: declare, set code, compile once, then bind and call procedures
        /// </summary>
        EagerScript = 1,
    }

    /// <summary>
    /// A ScriptControlConfiguration with the engine mode (issue #190) - EagerScriptEngine requires ScriptEngineMode.EagerScript, ScriptControlClass
    /// refuses it
    /// </summary>
    public class ScriptEngineConfiguration : ScriptControlConfiguration
    {
        /// <summary>
        /// The MaximumVersionsPerDomain of a configuration that does not set it
        /// </summary>
        public const int DefaultMaximumVersionsPerDomain = 50;

        public ScriptEngineConfiguration(bool tempEnabled, string? tempDirectoryPath, bool enabledLoadFromDisk, string[] translationSuppression, string[] noWarn, bool treatWarningsAsErrors = true, bool undeclaredVariablesAreErrors = true, ScriptEngineMode mode = ScriptEngineMode.ScriptControl, ScriptDomainScenario domainScenario = ScriptDomainScenario.PrimaryDomain, int maximumVersionsPerDomain = DefaultMaximumVersionsPerDomain)
            : base(tempEnabled, tempDirectoryPath, enabledLoadFromDisk, translationSuppression, noWarn, treatWarningsAsErrors, undeclaredVariablesAreErrors)
        {
            if (!Enum.IsDefined(typeof(ScriptEngineMode), mode))
                throw new ArgumentOutOfRangeException(nameof(mode));
            if ((domainScenario == ScriptDomainScenario.Unknown) || !Enum.IsDefined(typeof(ScriptDomainScenario), domainScenario))
                throw new ArgumentOutOfRangeException(nameof(domainScenario));
            if (maximumVersionsPerDomain < 1)
                throw new ArgumentOutOfRangeException(nameof(maximumVersionsPerDomain), "A domain holds at least one version");
            if ((domainScenario != ScriptDomainScenario.PrimaryDomain) && (mode != ScriptEngineMode.EagerScript))
                throw new ArgumentException($"Only an {nameof(ScriptEngineMode.EagerScript)} engine runs in a script domain", nameof(domainScenario));
            Mode = mode;
            DomainScenario = domainScenario;
            MaximumVersionsPerDomain = maximumVersionsPerDomain;
        }

        public ScriptEngineMode Mode { get; }

        /// <summary>
        /// Where an EagerScriptEngine translates, compiles and runs its versions (issue #457) - the runtime host provides the domains
        /// (IHostScriptDomainHostService); the code of the host is the same in every scenario
        /// </summary>
        public ScriptDomainScenario DomainScenario { get; }

        /// <summary>
        /// SharedDomain: the versions that a domain takes before it is renewed (default: DefaultMaximumVersionsPerDomain) - the other scenarios do not
        /// use it
        /// </summary>
        public int MaximumVersionsPerDomain { get; }

        /// <summary>
        /// The configuration as plain values (bool, string, string[], int), so that it reaches the copy of Skrypton in a script domain (another
        /// AppDomain or AssemblyLoadContext) - InsideScriptDomain makes it again. A derived configuration arrives as a ScriptEngineConfiguration.
        /// </summary>
        internal object?[] ToValues() => new object?[] { TempEnabled, TempDirectoryPath, EnabledLoadFromDisk, _translationSuppression, NoWarn, TreatWarningsAsErrors, UndeclaredVariablesAreErrors, (int)Mode, (int)DomainScenario, MaximumVersionsPerDomain };

        /// <summary>
        /// The configuration of an engine inside a script domain (InsideScriptDomain): it runs in the primary domain of the script domain, where the
        /// exceptions of a failure cross to the host (issue #459)
        /// </summary>
        internal bool IsInsideScriptDomain { get; private set; }

        /// <summary>
        /// The configuration of ToValues for the engine inside a script domain: it runs in the primary domain there (issues #457, #459)
        /// </summary>
        internal static ScriptEngineConfiguration InsideScriptDomain(object?[] values)
        {
            if ((values == null) || (values.Length != 10))
                throw new ArgumentException("The values of ScriptEngineConfiguration.ToValues are expected", nameof(values));
            return new ScriptEngineConfiguration(
                (bool)values[0]!,
                (string?)values[1],
                (bool)values[2]!,
                (string[])values[3]!,
                (string[])values[4]!,
                (bool)values[5]!,
                (bool)values[6]!,
                (ScriptEngineMode)(int)values[7]!,
                ScriptDomainScenario.PrimaryDomain,
                (int)values[9]!)
            {
                IsInsideScriptDomain = true,
            };
        }
    }
    /// <summary>
    /// Where an EagerScriptEngine translates, compiles and runs its versions (issue #457) - the host chooses it in the ScriptEngineConfiguration
    /// </summary>
    public enum ScriptDomainScenario
    {
        /// <summary>
        /// Not set (not a valid scenario)
        /// </summary>
        Unknown = 0,

        /// <summary>
        /// The fastest: in the domain of the host. On the .NET Framework the assembly of every version stays loaded - for code that rarely changes
        /// </summary>
        PrimaryDomain = 1,

        /// <summary>
        /// Old and new: each version in a domain of its own - a new version gets a new domain, the domain of the previous one takes no new engines
        /// and is unloaded once its engines are disposed and its handles released. For a few changes a day
        /// </summary>
        DomainPerVersion = 2,

        /// <summary>
        /// Verification: the versions share a domain until it has MaximumVersionsPerDomain, then a new domain takes the next ones and the full one is
        /// unloaded once its engines are disposed and its handles released. For many changes an hour, and for runs against simulated components (the
        /// runtime host of the domain - WindowsRuntimeHostSetup)
        /// </summary>
        SharedDomain = 3,
    }
}
