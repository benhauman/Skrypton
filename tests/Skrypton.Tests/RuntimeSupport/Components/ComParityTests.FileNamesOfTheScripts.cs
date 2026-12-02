#nullable enable
using System.Linq;
using System.Text.RegularExpressions;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Skrypton.Tests.Application;

namespace Skrypton.Tests.RuntimeSupport.Implementations
{
    public sealed partial class ComParityTests
    {
        /// <summary>
        /// The parity scripts run in parallel (in Skrypton.Tests and in Skrypton.Windows.NetFx.Tests at the same time): a file of a fixed name in the
        /// temporary folder (fso.BuildPath(folder, "name.xml")) must belong to one script - ComParity_Msxml2DomDocument30 and ..60 both wrote and
        /// deleted skr_dom.xml, so one of them failed now and then with File not found (issue #388)
        /// </summary>
        [TestMethod]
        public void ParityScriptsDoNotShareFileNames()
        {
            const string prefix = "Skrypton.Tests.VbsResources.";
            var fileName = new Regex(@"BuildPath\([^,()]*(\([^()]*\))*[^,()]*,\s*""(?<name>[^""]+\.[A-Za-z0-9]+)""\)", RegexOptions.IgnoreCase);
            var shared = typeof(ComParityTests).Assembly.GetManifestResourceNames()
                .Where(resource => resource.StartsWith(prefix + "ComParity_", System.StringComparison.Ordinal) && resource.EndsWith(".vbs", System.StringComparison.Ordinal))
                .SelectMany(resource => fileName.Matches(TextResourceHelper.LoadResourceText<CncIn>(resource)).Cast<Match>()
                    .Select(match => new { Script = resource.Substring(prefix.Length), Name = match.Groups["name"].Value.ToUpperInvariant() })
                    .Distinct())
                .GroupBy(use => use.Name)
                .Where(group => group.Count() > 1)
                .Select(group => group.Key + ": " + string.Join(", ", group.Select(use => use.Script)))
                .ToArray();
            Assert.IsEmpty(shared, "file names that several parity scripts use: " + string.Join("; ", shared));
        }
    }
}
