using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using Skrypton.ScriptControlSupport;

namespace Skrypton.Windows
{
    /// <summary>
    /// The verification of IEagerScriptEngine.VerifyCode (issue #415): the compiled program is loaded into a context of its own - on the .NET Framework
    /// a verification AppDomain, on .NET a collectible AssemblyLoadContext - its types are loaded and its methods compiled to native code, then the
    /// context is unloaded. The program is never loaded into the AppDomain / load context of the host and no code of the program runs.
    /// </summary>
    public sealed class WindowsHostCodeVerificationHostService : IHostCodeVerificationHostService
    {
        public IReadOnlyList<string> Verify(string name, byte[] assemblyImage, byte[] symbols)
        {
            if (string.IsNullOrEmpty(name)) throw new ArgumentException("Value cannot be null or empty.", nameof(name));
            if (assemblyImage == null) throw new ArgumentNullException(nameof(assemblyImage));
            if (symbols == null) throw new ArgumentNullException(nameof(symbols));
#if NETFRAMEWORK
            // the verification AppDomain resolves Skrypton and its dependencies as the AppDomain of the host (the directory of Skrypton.Windows and the
            // configuration file with its binding redirects)
            AppDomainSetup setup = new AppDomainSetup
            {
                ApplicationBase = Path.GetDirectoryName(typeof(ProgramChecker).Assembly.Location),
                ConfigurationFile = AppDomain.CurrentDomain.SetupInformation.ConfigurationFile,
            };
            AppDomain domain = AppDomain.CreateDomain(name, null, setup);
            try
            {
                domain.SetData(ProgramChecker.ImageKey, assemblyImage);
                domain.SetData(ProgramChecker.SymbolsKey, symbols);
                domain.DoCallBack(ProgramChecker.CheckInCurrentDomain);
                return (string[])domain.GetData(ProgramChecker.ProblemsKey);
            }
            finally
            {
                AppDomain.Unload(domain);
            }
#else
            CollectibleLoadContext loadContext = new CollectibleLoadContext(name);
            try
            {
                using MemoryStream image = new MemoryStream(assemblyImage, writable: false);
                using MemoryStream pdb = new MemoryStream(symbols, writable: false);
                return ProgramChecker.Check(loadContext.LoadFromStream(image, pdb));
            }
            finally
            {
                loadContext.Unload();
            }
#endif
        }

        /// <summary>
        /// Checks a loaded program: its types load, it has the runner of a translated program and every method compiles to native code
        /// </summary>
        private static class ProgramChecker
        {
#if NETFRAMEWORK
            internal const string ImageKey = "Skrypton.Verify.Image";
            internal const string SymbolsKey = "Skrypton.Verify.Symbols";
            internal const string ProblemsKey = "Skrypton.Verify.Problems";

            /// <summary>
            /// Runs in the verification AppDomain: the program is loaded there (with its symbols) and only the problems go back (AppDomain data)
            /// </summary>
            internal static void CheckInCurrentDomain()
            {
                AppDomain domain = AppDomain.CurrentDomain;
                domain.SetData(ProblemsKey, Check(Assembly.Load((byte[])domain.GetData(ImageKey), (byte[])domain.GetData(SymbolsKey))));
            }

#endif
            internal static string[] Check(Assembly program)
            {
                Type[] types;
                try
                {
                    types = program.GetTypes();
                }
                catch (ReflectionTypeLoadException e)
                {
                    return e.LoaderExceptions.Where(loaderException => loaderException != null).Select(loaderException => loaderException!.Message).Distinct().ToArray();
                }
                List<string> problems = new List<string>();
                if (program.GetType("TranslatedProgram.Runner") == null)
                    problems.Add("The program has no type TranslatedProgram.Runner");
                foreach (Type type in types.Where(t => !t.ContainsGenericParameters))
                {
                    const BindingFlags all = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;
                    foreach (MethodBase method in type.GetMethods(all).Cast<MethodBase>().Concat(type.GetConstructors(all)).Where(m => !m.IsAbstract && !m.ContainsGenericParameters))
                    {
                        try
                        {
                            RuntimeHelpers.PrepareMethod(method.MethodHandle); // the JIT compilation: a missing member or type of a reference fails here
                        }
                        catch (Exception e) when ((e is TypeLoadException) || (e is MissingMemberException) || (e is BadImageFormatException) || (e is InvalidProgramException) || (e is FileNotFoundException) || (e is FileLoadException))
                        {
                            problems.Add(type.FullName + "." + method.Name + ": " + e.Message);
                        }
                    }
                }
                return problems.ToArray();
            }
        }
    }
}
