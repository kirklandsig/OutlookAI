using OutlookAI.Services.Chat;
using Xunit;

namespace OutlookAI.Tests.Services.Chat
{
    public class MarkdownTextTests
    {
        [Theory]
        [InlineData("Hi **Alice**,\r\n\r\nTuesday *works*.", "Hi Alice,\n\nTuesday works.")]
        [InlineData("## Agenda ##\n* one\n  * two\n- three\n1. four", "Agenda\n- one\n  - two\n- three\n1. four")]
        [InlineData("> quoted\n---\nafter", "quoted\nafter")]
        [InlineData("```text\nDear **all**,\n```", "Dear **all**,")]
        [InlineData("See [the form](https://example.com/a) or [a@example.com](mailto:a@example.com)", "See the form (https://example.com/a) or a@example.com")]
        [InlineData("Run `setup`", "Run setup")]
        [InlineData(null, "")]
        public void ToPlain_RemovesTheMarks(string markdown, string plain) => Assert.Equal(plain, MarkdownText.ToPlain(markdown));

        [Theory]
        [InlineData("5 * 3 * 2 = 30 and 2 ** 3")]
        [InlineData("file_name_v2 costs $5* (*excl. tax)")]
        [InlineData("#1234 is paid; reference [A](B)")]
        [InlineData("Hello Alice,\n\nsee you at 5.\n\nBob")]
        public void ToPlain_LeavesOrdinaryTextAlone(string text) => Assert.Equal(text, MarkdownText.ToPlain(text));
    }
}
