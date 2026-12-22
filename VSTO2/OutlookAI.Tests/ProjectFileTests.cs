using System.Linq;
using System.Xml.Linq;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests
{
    public class ProjectFileTests
    {
        [Fact]
        public void PackageReferences_PointAtTheSolutionPackagesFolder()
        {
            // NuGet restores next to the solution. A path relative to the
            // project only resolves on a machine with a leftover copy there.
            var project = XDocument.Load(RepoFiles.Find("VSTO2", "OutlookAI", "OutlookAI.csproj"));
            var stray = project.Descendants()
                .Where(e => e.Name.LocalName == "HintPath")
                .Select(e => e.Value)
                .Where(path => path.Contains("packages") && !path.StartsWith(@"..\packages\"))
                .ToList();

            Assert.Empty(stray);
        }
    }
}
