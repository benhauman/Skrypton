# Skrypton
Seamlessly migrate legacy VBScript to C# — translated into readable source and executed with identical runtime behavior.

[![Build Status](https://img.shields.io/azure-devops/build/lubennaumov0149/Skrypton/3/main)](https://dev.azure.com/lubennaumov0149/Skrypton/_build/latest?definitionId=3&branchName=main) [![Test Status](https://img.shields.io/azure-devops/tests/lubennaumov0149/Skrypton/3/main)](https://dev.azure.com/lubennaumov0149/Skrypton/_build/latest?definitionId=3&branchName=main) [![Code coverage](https://img.shields.io/azure-devops/coverage/lubennaumov0149/Skrypton/3/main)](https://dev.azure.com/lubennaumov0149/Skrypton/_build/latest?definitionId=3&branchName=main)

## Artifacts
| Name | nuget.org | GitHub Packages |
| - | - | - |
| Skrypton (+ the command line tools in `tools`) | [![NuGet](https://img.shields.io/nuget/v/Skrypton)](https://www.nuget.org/packages/Skrypton) | [![GitHub Packages](https://img.shields.io/badge/GitHub%20Packages-Skrypton-24292e?logo=github)](https://github.com/benhauman/Skrypton/packages) |
| Skrypton.Windows (.NET 10, Windows) | [![NuGet](https://img.shields.io/nuget/v/Skrypton.Windows)](https://www.nuget.org/packages/Skrypton.Windows) | [![GitHub Packages](https://img.shields.io/badge/GitHub%20Packages-Skrypton.Windows-24292e?logo=github)](https://github.com/benhauman/Skrypton/packages) |
| Skrypton.Windows.NetFx (.NET Framework 4.8) | [![NuGet](https://img.shields.io/nuget/v/Skrypton.Windows.NetFx)](https://www.nuget.org/packages/Skrypton.Windows.NetFx) | [![GitHub Packages](https://img.shields.io/badge/GitHub%20Packages-Skrypton.Windows.NetFx-24292e?logo=github)](https://github.com/benhauman/Skrypton/packages) |

## Background
VBScript is being retired. Microsoft has deprecated it and is removing it from Windows, which puts every classic ASP page, `.vbs` automation script, and `MSScriptControl`-hosted rules engine on a countdown. The obvious answer — "just rewrite it in C#" — is a trap, because VBScript's behavior is not the syntax on the page:

- **Variants** — `Empty`, `Null`, and `Nothing` are three distinct kinds of "no value", each with its own comparison and coercion rules.
- **ByRef by default** — every argument is passed by reference unless declared `ByVal`.
- **`On Error Resume Next`** — errors don't halt execution; they are swallowed and inspected later through `Err`.
- **Late binding and default members** — `obj`, `obj(0)`, and `obj.Value` can all resolve to the same call.
- **Literal-driven coercion** — a comparison can behave differently depending on which side the literal sits on.

A hand rewrite silently changes these semantics, and the regressions surface in production. Skrypton exists to remove that risk: it **translates VBScript to readable C#** and ships a **runtime support library** that reproduces VBScript's semantics at execution time, so the generated code doesn't just look like the original — it behaves like it.

```
VBScript source ──▶ Skrypton ──▶ C# source ──▶ (Roslyn) ──▶ .NET assembly
                                    │
                                    └── references Skrypton.RuntimeSupport (the `_` compat layer)
```

## Getting started
Skrypton targets `netstandard2.0` and is built with the **.NET 10 SDK** (pinned in `global.json`). Install the [NuGet package](https://www.nuget.org/packages/Skrypton):

```bash
dotnet add package Skrypton
```

or build from source:

```bash
git clone https://github.com/benhauman/Skrypton.git
dotnet build Skrypton.slnx -c Release
```

There are three entry points, depending on how far you want to go:

| Goal | API |
| - | - |
| Inspect the C# a script becomes | `DefaultTranslator.TranslateExecutable(...)` / `TranslateWithoutScaffolding(...)` |
| Analyse a script's structure without translating | `DefaultTranslator.Parse(...)` → an `ICodeBlock` tree |
| Translate **and run** VBScript like the old COM engine | `ScriptControlSupport.ScriptControlClass` |

## Translating a script
Given a small VBScript program:

```vbscript
Dim name
name = "World"
WScript.Echo "Hello, " & name
```

translate it to C# with `DefaultTranslator`. Any names that exist in the host environment (`WScript`, `Request`, `Response`, `Session`, …) are declared as external dependencies so the translator doesn't warn about them:

```csharp
using System.Globalization;
using Skrypton.CSharpWriter;
using Skrypton.CSharpWriter.Lists;

string csharp = DefaultTranslator.TranslateWithoutScaffolding(
    culture:               CultureInfo.CurrentCulture,
    scriptContent:         vbscript,
    externalDependencies:  NonNullImmutableList<string>.Empty.Add("WScript"),
    externalMemberMethods: [],
    suppressions:          []);
```

The generated program has a fixed shape. Outer-scope statements go into a `Runner`, global variables and functions into `GlobalReferences`, host objects into `EnvironmentReferences`, and each VBScript `Class` becomes a C# class:

```csharp
namespace TranslatedProgram
{
    public sealed class Runner : RunnerBaseT<EnvironmentReferences, GlobalReferences>
    {
        protected override void Go(...) { /* outer-scope statements */ }
    }
    public sealed class GlobalReferences : ...      { /* global vars + functions */ }
    public sealed class EnvironmentReferences : ... { /* WScript, Request, ... */ }
    // ...translated VBScript classes
}
```

Every operation routes through the runtime support layer (referenced as `_`): `_.ADD(a, b)`, `_.CALL(...)`, `_.IF(...)`, `_.HANDLEERROR(token, ...)`. That layer is where Variant rules, error trapping, late binding, `CreateObject`, and the built-in functions actually live — which is why the translated code reproduces VBScript behavior rather than merely resembling it.

## Compiling the generated code
The translated C# is ordinary source. Compile it with Roslyn (or `dotnet build`) against the `Skrypton` runtime assembly, which supplies `RunnerBase`, `GlobalReferencesBase`, `EnvironmentReferencesBase`, and the `IProvideVBScriptCompatFunctionalityToIndividualRequests` compat layer. The `ScriptControl` path (below) does exactly this in-process.

## Hosting
`ScriptControlSupport.ScriptControlClass` is a managed drop-in for the `MSScriptControl.ScriptControl` COM component that legacy applications used to host VBScript. Instead of the retired scripting engine, it **translates the added code to C#, compiles it with Roslyn, and executes it**:

```csharp
var control = new ScriptControlSupport.ScriptControlClass { Language = "VBScript" };
control.AddObject("Host", myHostObject, addMembers: true); // wired in as an EnvironmentReference
control.AddCode(vbscript);
control.ExecuteStatement("DoTheThing");                    // translate → compile → run
```

The whole script is compiled once per version (keyed by a hash of the script text, culture, host objects and options) and reused: a second request with an unchanged script does not parse, translate or compile again - for `Procedures`, `ExecuteStatement` of a bare procedure call (`"Name"`, `"Call Name()"`) and `Run(name, ref args)`. `LastCompiledScriptKey` / `LastCompiledScriptReused` tell which compiled script a call used and whether it was reused.

### EagerScript mode: compile once, then bind and call
A host that runs one large script version for many requests can use `IEagerScriptEngine` instead (a `ScriptEngineConfiguration` in `ScriptEngineMode.EagerScript`). The phases are strict - a call out of order throws `InvalidOperationException` - and there is no `AddCode`, `AddObject`, `ExecuteStatement`, `Eval`, `Modules` or `Reset`:

```csharp
var config = new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript);
IEagerScriptEngine engine = new EagerScriptEngine(host, logger, culture, config);
engine.DeclareObject("session", typeof(ISession));  // 1. name + contract type, no instance
engine.SetCode(code);                               // 2. the whole script, once
CompiledCodeHandle handle = engine.CompileCode();   // 3. translate + compile once per version, runs nothing (eg. at process start)
engine.Dispose();

// per request
using IEagerScriptEngine run = handle.CreateEngine(host, logger);
run.BindObject("session", session);                 // 4. an instance of the declared type
run.RunGlobalCode();                                // 5. the top-level code, once per engine (optional)
object result = run.CallProcedure("OnSave", 1, 2);  //    procedures keep the module state between calls
```

A run can be limited: `run.ExecutionTimeLimit = TimeSpan.FromSeconds(5)` applies to each `RunGlobalCode` / `CallProcedure` (not part of the compiled version), and `RunGlobalCode(token)` / `CallProcedure("OnSave", token, 1, 2)` take a `CancellationToken`. The translated code checks both at the start of every loop iteration and procedure; an exceeded limit or a cancelled token raises a `ScriptAbortedException` (`TimedOut` tells which) that `On Error Resume Next` does not trap, and `Error` describes it (number `0x80004005`, the line). The engine's procedures can be called again and the version stays usable.

`ScriptWeight.Measure(code)` tells how much work a script is for Skrypton: `Tokens` (without comments and ends of statements), `Statements`, `Lines`, `Characters` and `Weight` = Tokens / 100,000. The weight is the same on every machine and adds up over the parts of a program. The time of a verification is about proportional to it, so a machine's speed can be given in seconds per weight unit (issue #464).

`engine.StartVerificationSession()` verifies a program that an editor changes again and again (issue #464): `session.Verify(parts)` takes the program as `ScriptPart`s (a name and its code - for example the global script and each handler with its `Sub` and `End Sub` lines), joins them in their order and returns the errors, warnings and hints of `CompileCode` with `CollectAllIssues`, without loading an assembly. Each `ScriptPartError` names its `Part`, and its line is the line in that part. A line of a part that does not parse is empty in the program, so the rest of the part and the other parts are verified as by `CompileCode`. A block that a part does not close is one error, at the line that opens it, without the errors that it causes (the procedure around it, the `End Sub` that does not match), and the other parts are verified as they are. A `Variable is undefined` error is at the column and length of its name (a run keeps the column of the statement). `Weight` is the weight of the parts, `ReusedWeight` the weight that was not verified again (all of it when no part changed). Each procedure and class of the script is a C# syntax tree of its own: while the declarations of the program stay the same, the C# compiler checks only the trees that changed. A part that did not change is not broken into tokens again. The session starts in phase Declare or Code, with the objects that are declared at that time; with a script domain scenario it verifies in the script domain of the engine. A kept session holds the tokens, the C# syntax trees and the compilation of its program, about 40 MB per weight unit (4 MB for a program of weight 0.1): dispose it when the editor closes, which releases them, also in a script domain.

`handle.Key` / `handle.Reused` tell the version and whether `CompileCode` reused it; parallel callers of a new version wait for one compilation. Dispose the handle to retire a version: once its last engine is disposed too, it is released - with `WindowsRuntimeHost.CreateDefault()` (`IHostCodeLoadContextHostService`) on .NET its collectible `AssemblyLoadContext` is unloaded, on the .NET Framework only the reference goes (the assembly stays loaded).

#### Script domains: where the versions live
The configuration chooses the scenario; the code of the host stays the same, and the runtime host provides the domains (`WindowsRuntimeHost`, `IHostScriptDomainHostService`):

| `ScriptDomainScenario` | For | The versions |
| - | - | - |
| `PrimaryDomain` (default) | code that rarely changes - the fastest | translated, compiled and run in the domain of the host |
| `DomainPerVersion` | a few changes a day (old and new) | each version in a domain of its own: a new version gets a new domain, the old one takes no new versions and is unloaded once its engines are disposed and its handles released |
| `SharedDomain` | many changes an hour (verification, simulation) | the versions share a domain until it has `maximumVersionsPerDomain`, then a new domain takes the next ones and the full one is unloaded as above |

A script domain is an `AppDomain` on the .NET Framework and a collectible `AssemblyLoadContext` with its own copy of Skrypton on .NET, so unloading it frees its versions. Each engine runs there with a runtime host that its `WindowsRuntimeHostSetup` builds inside the domain. The same setup works in the primary domain, so a run can use the real components, managed replacements or simulated ones without changing the code:

```csharp
var setup = WindowsRuntimeHostSetup.CreateDefault();
setup.ConfiguratorType = typeof(MyComponents);
setup.ConfiguratorState = requestContext;
setup.UnregisteredHostServices.Add(typeof(IHostMessageBoxHostService)); // a server has no desktop
WindowsRuntimeHost host = WindowsRuntimeHost.Create(setup);           // MyComponents.Configure(host, requestContext) registers the services

var config = new ScriptEngineConfiguration(false, null, false, [], [], mode: ScriptEngineMode.EagerScript,
    domainScenario: ScriptDomainScenario.SharedDomain, maximumVersionsPerDomain: 50);
IEagerScriptEngine engine = new EagerScriptEngine(host, logger, culture, config); // as above: declare, set code, compile, bind, call
```

`MyComponents` implements `IWindowsRuntimeHostConfigurator` (a public constructor without parameters). It is created inside the domain, for example to register an `IHostObjectFactoryHostService` for `CreateObject` or a MsgBox that records its prompts. In a script domain:
- bound objects, arguments and results cross the boundary of the domain. On the .NET Framework a `MarshalByRefObject` is called in the domain of the host (late-bound members, `ByRef` arguments, `For Each`, its exceptions in `Err`), and other values must be serializable.
- the configurator's state must be a `MarshalByRefObject` or serializable on the .NET Framework. On .NET it should be a BCL type, such as a delegate, because the configurator's assembly gets its own copy in the domain.
- an aborted run is a `ScriptAbortedException` (`TimedOut`) in the host as well. The other errors of the script are a `ScriptEngineException`, which `Error` and `Errors` describe (also after `Dispose`). `OriginalTypeName` names the exception in the domain, and its `InnerException` chain is the chain of the domain:
  - an exception that a host object threw is the original instance, also when its type is not serializable;
  - a serializable exception is a copy;
  - any other exception is a `DeputyException` (`OriginalTypeName`, message, stack, `HResult`, `Data`, `Values`, `InnerExceptions`).
- the engine in the domain logs, for example a trapped error, synchronously to the `IRuntimeLogger` of the engine in the host. The exception crosses as in a failure. A logger that fails does not change the run, in every scenario: its exception goes to the trace listeners.
- making an exception type serializable is the fix for an exception that becomes a deputy. Until then, `WindowsRuntimeHost.RegisterExceptionDataCollector<TException>` in the configurator adds its values to the deputy's `Values`. The collectors run base class first, and a value of the derived type replaces a value of the same name. A collector is refused for a serializable type, for a type that already has one, on .NET (exceptions cross as themselves there) and by an engine in `PrimaryDomain`.

## Running .vbs files from the command line
Two command line tools run VBScript files like `cscript.exe` - the script is translated to C#, compiled and run, `WScript.Echo` writes to the console, `WScript.Arguments` are the script arguments and `WScript.Quit` sets the exit code:

| Tool | Runtime | In the `Skrypton` package |
| - | - | - |
| `Skrypton.Windows.Cli.exe` | .NET 10 (Windows x64) | `tools\Skrypton.Windows.Cli\` |
| `Skrypton.Windows.NetFx.Cli.exe` | .NET Framework 4.8 | `tools\Skrypton.Windows.NetFx.Cli\` |

```
Skrypton.Windows.Cli.exe /help
Skrypton.Windows.Cli.exe report.vbs arg1 arg2
Skrypton.Windows.Cli.exe /culture:de-DE import.vbs C:\data\input.csv
Skrypton.Windows.Cli.exe /translate report.vbs > report.cs
```

`CreateObject` provides `Scripting.FileSystemObject`, `Scripting.Dictionary`, `VBScript.RegExp`, `WScript.Shell`, `Shell.Application`, `ADODB`, `MSXML`, WMI (`winmgmts:`), `Word.Application` and `Excel.Application` (.docx / .xlsx without Office), `Outlook.Application`, `InternetExplorer.Application` and `htmlfile`. The tools use the host services of Windows (`Skrypton.Windows` / `Skrypton.Windows.NetFx`): processes, the clipboard, `MsgBox` / `InputBox` dialogs, ADO through the OLE DB providers and Outlook through its COM automation. Runtime errors are reported as cscript reports them (`script.vbs(3, 1) Microsoft VBScript runtime error: Type mismatch`).

The demo scripts in [samples/Windows](samples/Windows) (Outlook, Edge, ADO, Excel, Word, processes, files) show the use cases; their output is compared with the output of `cscript.exe` (with the real Office applications) in the tests of both tools.

### Running scripts from a Windows application
On Windows, `WindowsRuntimeHost.CreateDefault()` (`Skrypton.Windows` / `Skrypton.Windows.NetFx`) provides the host services that the built-in components use, and `ScriptonScriptRunner` runs whole scripts with a `WScript` object, as the command line tools do:

```csharp
var runner = new ScriptonScriptRunner(WindowsRuntimeHost.CreateDefault(), Console.Out, Console.Error, Console.In, CultureInfo.CurrentCulture);
int exitCode = runner.RunFile("report.vbs", args);
```

## Project status

**Coverage:** [docs/coverage](docs/coverage/README.md) tracks, per member, how much of the VBScript language, MSScriptControl and each COM object that `CreateObject` provides is implemented and which parity tests compare it with Windows.

Skrypton works for the translate-and-run path but is still under active construction. Honest status:

**Working today**
- Full VBScript front-end covering `If`/`ElseIf`/`Else`, `For`/`For Each`, `Do`/`While`/`Loop`/`Wend`, `Select Case`, `Class`, `Function`/`Sub`/`Property`, `Dim`/`ReDim Preserve`/`Const`/`Public`/`Private`, `Erase`, `Exit`, `On Error Resume Next`/`Goto 0`, `Randomize`, `With`, `Option Explicit`.
- C# code generation including the hard parts: ByRef aliasing (VBScript ByRef ↔ C# lambdas), `On Error` trapping, deterministic `Class_Terminate` → `IDisposable`, and literal-driven comparison coercion.
- Runtime support library: Variant semantics, the full operator set, 100+ built-in functions, the VBScript error hierarchy, and late/`IDispatch` binding.
- `ScriptControl` emulation (`AddCode` / `AddObject` / `ExecuteStatement`) and `Parse(...)` for structural analysis.

**In progress**
- Some `ScriptControl` members (`Modules`, `CodeObject`, setting `UseSafeSubset` / `State`) are `NotImplementedException` stubs; `Eval` needs the session (`keepSession: true`). See [docs/coverage/scriptcontrol.md](docs/coverage/scriptcontrol.md).
- `CreateObject` provides managed implementations of the common COM components (see above); for other ProgIDs register managed factories.
- Internals still carry the upstream `VBScriptTranslator.*` namespaces (see Credits).

**Not there yet**
- No migration cookbook (see `todos.txt` for the running list of edge cases).

**Known differences from Windows VBScript**
- `WScript.Echo Nothing` writes an empty line; Windows Script Host raises error 13 (Type mismatch). A method of a host object receives Nothing as `null`, the same as Empty, so it cannot tell them apart (#288).
- `Eval`, `Execute` and `ExecuteGlobal` work with code that is known when the script is translated - a string literal, a constant expression (literals, `Const`, `vbCrLf`, `&`), a variable assigned once from one, or (`Execute` / `ExecuteGlobal`) a variable that holds one of known constant values: the code is translated with the script, so a syntax error in it is reported before the script runs (Windows VBScript reports it when the statement runs). Code that is built at run time is translated and compiled when the statement runs (cached) - in the code of the script, in a procedure and in a method of a class (the scope of the call: parameters, local variables, the members of the class and Me, the On Error state of a call); a Sub / Function / Class that ExecuteGlobal defines belongs to the script (#256). A syntax error in code of the run time is error 1002 (Syntax error), Windows VBScript reports the specific error (eg. 1006 Expected ')'). `GetRef` is implemented.
- `ScriptControl` keeps a session only with `ScriptControlConfiguration(..., keepSession: true)` (#302): then `AddCode` runs its statements once and keeps its variables and procedures, `ExecuteStatement` / `Eval` / `Run` use them and `Reset` ends the session, as MSScriptControl. By default (opt-in decided) each `ExecuteStatement` compiles the code of `AddCode` together with the statement and runs it from the start, with new global variables.
- `ScriptControl.Eval` (#300) needs the session (`keepSession: true`); without it it is a `NotImplementedException`.

## Syntax reference
How Skrypton maps the front-end pipeline and the language it accepts.

### Pipeline
```
raw string
  → StringBreaker       split out strings, comments, date literals
  → TokenBreaker        break the rest into atoms (names, operators, braces…)
  → OperatorCombiner    fold  <  + =  into  <= ,  collapse  -- ++  runs
  → NumberRebuilder     reassemble numeric literals ( .1 → 0.1 ), resolve  .
  → CodeBlockHandler    build an ICodeBlock tree (If / For / Class / Sub / …)
  → ExpressionGenerator (on demand) precedence-correct expression trees
```

### Supported constructs
| Category | Constructs |
| - | - |
| Conditionals | `If` / `ElseIf` / `Else`, `Select Case` |
| Loops | `For…Next`, `For Each`, `Do…Loop`, `While…Wend` |
| Declarations | `Dim`, `ReDim [Preserve]`, `Const`, `Public`, `Private` |
| Procedures | `Function`, `Sub`, `Property Get/Let/Set` (with `Default`) |
| Types | `Class` (incl. `Class_Initialize` / `Class_Terminate`) |
| Error handling | `On Error Resume Next`, `On Error Goto 0`, `Err.Raise`, `Err.Clear` |
| Statements | `Set` / `Let`, `Call`, `Erase`, `Exit`, `Randomize`, `With`, `Option Explicit` |

### Built-in functions
100+ VBScript intrinsics, including type conversion (`CInt`, `CLng`, `CDbl`, `CStr`, `CDate`, `CBool`, `Int`, `Fix`), strings (`Len`, `Mid`, `Left`, `Right`, `InStr`, `Replace`, `Split`, `Join`, `Trim`, `LCase`, `UCase`), math (`Abs`, `Round`, `Sqr`, `Rnd`, `Sgn`), type tests (`IsNull`, `IsEmpty`, `IsNumeric`, `IsObject`, `IsArray`, `TypeName`, `VarType`), arrays (`Array`, `LBound`, `UBound`), date/time (`Now`, `DateAdd`, `DateDiff`, `DatePart`, `FormatDateTime`), and objects (`CreateObject`, `GetObject`, `GetRef`), and `Eval`, `Execute`, `ExecuteGlobal` with code known when the script is translated (#256).

### Project layout
```
src/Skrypton/
├── LegacyParser/          front-end stage 1: tokenizing + block parsing
├── StageTwoParser/        front-end stage 2: number/operator combining + expressions
├── CSharpWriter/          back-end: ICodeBlock tree → C# source
│   └── CodeTranslation/   scope tracking, block & statement translators
├── RuntimeSupport/        the `_` compat layer the generated code runs against
└── ScriptControlSupport/  managed MSScriptControl.ScriptControl replacement
src/Skrypton.Windows/            Windows host services, WScript, script runner (.NET 10)
src/Skrypton.Windows.NetFx/      the same for the .NET Framework 4.8
src/Skrypton.Windows.Cli/        command line tool (.NET 10)
src/Skrypton.Windows.NetFx.Cli/  command line tool (.NET Framework 4.8)
samples/Windows/                 demo scripts (with the output of cscript)
```

## Credits
Skrypton builds on the [**VBScriptTranslator**](https://github.com/productiverage/VBScriptTranslator) project by Dan Roberts, which pioneered the parser, translator, and runtime-compat approach used here. It is reworked and extended under the same Apache-2.0 license.

## License
[Apache License 2.0](LICENSE) — © BENLENA.
