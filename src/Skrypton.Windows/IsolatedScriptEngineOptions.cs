using System;

namespace Skrypton.Windows
{
    /// <summary>
    /// The configuration of an IEagerScriptEngine of an IsolatedScriptDomain (issue #419) - the arguments of ScriptEngineConfiguration (EagerScript mode), as plain values so
    /// that they reach the copy of Skrypton inside the isolated domain
    /// </summary>
    public sealed class IsolatedScriptEngineOptions
    {
        public bool TempEnabled { get; set; }

        public string? TempDirectoryPath { get; set; }

        public bool EnabledLoadFromDisk { get; set; }

        public string[] TranslationSuppression { get; set; } = Array.Empty<string>();

        public string[] NoWarn { get; set; } = Array.Empty<string>();

        public bool TreatWarningsAsErrors { get; set; } = true;

        public bool UndeclaredVariablesAreErrors { get; set; } = true;

        /// <summary>
        /// The values in the order of IsolatedScriptDomainEntry.CreateConfiguration
        /// </summary>
        internal object?[] ToValues() => new object?[] { TempEnabled, TempDirectoryPath, EnabledLoadFromDisk, TranslationSuppression ?? Array.Empty<string>(), NoWarn ?? Array.Empty<string>(), TreatWarningsAsErrors, UndeclaredVariablesAreErrors };
    }
}
