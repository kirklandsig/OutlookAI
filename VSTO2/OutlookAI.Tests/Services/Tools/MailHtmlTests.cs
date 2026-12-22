using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    public class MailHtmlTests
    {
        private const string Quoted = "<div><p class=MsoNormal><b>From:</b> Alice</p><img src=\"cid:logo@example.com\"></div></body></html>";

        [Theory]
        [InlineData("<html><head><style>body{}</style></head><body lang=EN-US link=\"#0563C1\">")]
        [InlineData("<HTML><BODY\r\n title='a > b'>")]
        public void InsertAtStart_AddsParagraphsAndKeepsEverythingElse(string start)
        {
            var html = MailHtml.InsertAtStart(start + Quoted, "Hi <Alice>,\r\n\r\nTom & I agree.\n");
            Assert.Equal(start
                + "<p class=\"MsoNormal\">Hi &lt;Alice&gt;,</p>\r\n<p class=\"MsoNormal\">&nbsp;</p>\r\n"
                + "<p class=\"MsoNormal\">Tom &amp; I agree.</p>\r\n<p class=\"MsoNormal\">&nbsp;</p>\r\n" + Quoted, html);
        }

        [Fact]
        public void InsertAtStart_WithoutABody_ComesFirst()
        {
            Assert.StartsWith("<p class=\"MsoNormal\">Hi</p>", MailHtml.InsertAtStart("<b>x</b>", "Hi"));
            Assert.StartsWith("<p class=\"MsoNormal\">Hi</p>", MailHtml.InsertAtStart(null, "Hi"));
        }
    }
}
