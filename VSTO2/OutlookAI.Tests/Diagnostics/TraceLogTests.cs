using OutlookAI.Diagnostics;
using Xunit;

namespace OutlookAI.Tests.Diagnostics
{
    public class TraceLogTests
    {
        [Fact]
        public void TestHost_DoesNotWriteToTheUsersTraceLog()
        {
            TraceLog.Write("from a test");

            Assert.False(TraceLog.Enabled);
        }

        [Theory]
        [InlineData("OUTLOOK", true)]
        [InlineData("outlook", true)]
        [InlineData("testhost", false)]
        [InlineData("powershell", false)]
        [InlineData("", false)]
        public void IsOutlookProcess_MatchesOnlyOutlook(string name, bool expected)
            => Assert.Equal(expected, TraceLog.IsOutlookProcess(name));
    }
}
