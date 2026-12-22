using System.Linq;
using System.Windows.Forms;
using OutlookAI.Services;
using OutlookAI.TaskPane.Variants;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.TaskPane.Variants
{
    [Collection("Config")]
    public class VariantsControllerTests
    {
        [Fact]
        public void RegenerateAll_ComesBack_WhenGeneratingEndsOnAnotherTab() => Sta.Run(() =>
        {
            using (var form = new Form { ShowInTaskbar = false, Opacity = 0 })
            using (var auth = new CodexAuthService(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "outlookai-no-such-auth.json")))
            using (var chat = new CodexChatService(auth))
            {
                var tabs = new TabControl { Dock = DockStyle.Fill };
                var variants = new TabPage("Variants");
                tabs.TabPages.Add(variants);
                tabs.TabPages.Add(new TabPage("Chat"));
                form.Controls.Add(tabs);
                form.Show();
                var controller = new VariantsController(variants, chat, new FakeToolHost(), null, null, null);
                controller.BuildUi();
                Button Named(string text) => variants.Controls.OfType<Button>().Single(b => b.Text.Contains(text));

                controller.ShowCancel(true);
                Assert.True(Named("Cancel").Visible);
                Assert.False(Named("Regenerate").Visible);

                tabs.SelectedIndex = 1;
                controller.ShowCancel(false);
                tabs.SelectedIndex = 0;

                Assert.True(Named("Regenerate").Visible);
                Assert.False(Named("Cancel").Visible);
                controller.Dispose();
            }
        });
    }
}
