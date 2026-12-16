using System;
using System.Collections.Generic;

namespace Skrypton.ScriptControlSupport
{
    /// <summary>
    /// The exception data collectors of a runtime host (issue #459): for the types of exceptions that can not cross from a script domain to the host
    /// (not serializable), the values that the deputy of such an exception (DeputyException) keeps. Skrypton.Windows registers it with the first
    /// collector (WindowsRuntimeHost.RegisterExceptionDataCollector) - collectors run only where an exception crosses a script domain, so an
    /// EagerScriptEngine in ScriptDomainScenario.PrimaryDomain refuses a runtime host that has them.
    /// </summary>
    public interface IHostExceptionDataHostService
    {
        /// <summary>
        /// The values of the collectors registered for the type of the exception and its base classes - the base class first; a value of a more
        /// derived type replaces the one of the same name
        /// </summary>
        IReadOnlyList<KeyValuePair<string, string?>> Collect(Exception exception);
    }
}
