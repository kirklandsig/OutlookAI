using System;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookAI
{
    internal static class OfficeStyle
    {
        public static readonly Color Ink = SystemInformation.HighContrast ? SystemColors.WindowText : Color.FromArgb(24, 45, 72);
        public static readonly Color Muted = SystemInformation.HighContrast ? Ink : Color.FromArgb(83, 103, 130);
        public static readonly Color Accent = SystemInformation.HighContrast ? SystemColors.Highlight : Color.FromArgb(15, 100, 181);
        public static readonly Color Canvas = SystemInformation.HighContrast ? SystemColors.Window : Color.FromArgb(245, 247, 250);
        public static readonly Color Paper = SystemInformation.HighContrast ? SystemColors.Window : Color.White;
        public static readonly Color Line = SystemInformation.HighContrast ? Ink : Color.FromArgb(212, 222, 234);
        public static readonly Font Body = new Font("Segoe UI", 9.5F);
        public static readonly Font Strong = new Font("Segoe UI Semibold", 9.5F);
        public static readonly Font Title = new Font("Segoe UI Semibold", 14F);

        public static void ButtonStyle(Button button, bool primary = false)
        {
            button.FlatStyle = FlatStyle.Flat;
            button.UseVisualStyleBackColor = false;
            button.Font = Strong;
            button.BackColor = primary ? Accent : Paper;
            button.ForeColor = primary ? SystemColors.HighlightText : Ink;
            button.FlatAppearance.BorderColor = primary ? Accent : Line;
            if (!SystemInformation.HighContrast)
            {
                button.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(11, 80, 145) : Color.FromArgb(235, 244, 254);
                button.FlatAppearance.MouseDownBackColor = primary ? Ink : Line;
            }
        }

        public static Label Heading(string text, int x, int y)
        {
            return new Label { Text = text, ForeColor = Ink, Font = Title, AutoSize = true, Location = new Point(x, y) };
        }

        public static void Tabs(TabControl tabs)
        {
            tabs.Font = Strong;
            tabs.Padding = new Point(14, 9);
            tabs.DrawMode = TabDrawMode.OwnerDrawFixed;
            tabs.DrawItem += (sender, e) =>
            {
                if (e.Index < 0 || e.Index >= tabs.TabCount) return;
                bool current = e.Index == tabs.SelectedIndex;
                var area = e.Bounds;
                using (var background = new SolidBrush(current ? Paper : Canvas))
                    e.Graphics.FillRectangle(background, area);
                TextRenderer.DrawText(e.Graphics, tabs.TabPages[e.Index].Text, Strong, area,
                    current ? Accent : Muted, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                if (current)
                    using (var pen = new Pen(Accent, 2))
                        e.Graphics.DrawLine(pen, area.Left + 8, area.Bottom - 2, area.Right - 8, area.Bottom - 2);
                if (tabs.Focused && current) ControlPaint.DrawFocusRectangle(e.Graphics, area);
            };
        }

        public static void Password(Control parent, TextBox box)
        {
            box.Font = Body;
            box.BorderStyle = BorderStyle.FixedSingle;
            var reveal = new CheckBox {
                Text = "Show", Appearance = Appearance.Button,
                AccessibleName = "Show password", TextAlign = ContentAlignment.MiddleCenter,
                Font = Body, FlatStyle = FlatStyle.Flat, BackColor = Paper, ForeColor = Ink,
                Bounds = new Rectangle(box.Right + 6, box.Top - 2, 62, box.Height + 4)
            };
            reveal.FlatAppearance.BorderColor = Line;
            reveal.CheckedChanged += (s, e) => {
                box.PasswordChar = reveal.Checked ? '\0' : '*';
                reveal.Text = reveal.Checked ? "Hide" : "Show";
                reveal.AccessibleName = reveal.Text + " password";
            };
            parent.Controls.Add(reveal);
        }
    }
}
