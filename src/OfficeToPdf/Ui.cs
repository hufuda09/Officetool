using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>Shared look: colours, fonts, DPI scaling and a few custom-painted controls.</summary>
    internal static class Ui
    {
        public static readonly Color Accent = Color.FromArgb(0x25, 0x63, 0xEB);
        public static readonly Color AccentHover = Color.FromArgb(0x1C, 0x4F, 0xC4);
        public static readonly Color AccentDown = Color.FromArgb(0x0B, 0x2A, 0x6B);
        public static readonly Color AccentSoft = Color.FromArgb(0xE8, 0xF0, 0xFE);
        public static readonly Color Bg = Color.FromArgb(0xF4, 0xF7, 0xFB);
        public static readonly Color Card = Color.White;
        public static readonly Color Border = Color.FromArgb(0xDC, 0xE5, 0xF3);
        public static readonly Color Text = Color.FromArgb(0x0F, 0x1B, 0x33);
        public static readonly Color Muted = Color.FromArgb(0x5B, 0x6B, 0x86);
        public static readonly Color RowAlt = Color.FromArgb(0xF5, 0xF8, 0xFE);
        public static readonly Color Ok = Color.FromArgb(0x1E, 0x8A, 0x4C);
        public static readonly Color Error = Color.FromArgb(0xD3, 0x2F, 0x2F);
        public static readonly Color Navy = Color.FromArgb(0x0B, 0x2A, 0x6B);
        public static readonly Color Word = Color.FromArgb(0x1F, 0x4E, 0x99);

        public const string FontName = "Segoe UI";
        public static Font Body => new Font(FontName, 9.75f);
        public static Font BodyBold => new Font(FontName, 9.75f, FontStyle.Bold);
        public static Font Small => new Font(FontName, 8.75f);
        public static Font Title => new Font(FontName, 15f, FontStyle.Bold);
        public static Font Section => new Font(FontName, 9f, FontStyle.Bold);

        /// <summary>Screen scale factor (1.0 at 96 DPI). The process is DPI aware, so sizes are scaled by hand.</summary>
        public static float K { get; private set; } = 1f;

        public static int S(int v) => (int)Math.Round(v * K);
        public static Size S(int w, int h) => new Size(S(w), S(h));

        [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();

        /// <summary>Call once at start-up, before any window is created.</summary>
        public static void Init()
        {
            try { if (Environment.OSVersion.Version.Major >= 6) SetProcessDPIAware(); } catch { }
            try { using (var g = Graphics.FromHwnd(IntPtr.Zero)) K = Math.Max(1f, g.DpiX / 96f); } catch { K = 1f; }
        }

        /// <summary>Base setup for every window.</summary>
        public static void StyleForm(Form f, string title, int width, int height)
        {
            f.Text = title;
            f.Font = Body;
            f.BackColor = Bg;
            f.ForeColor = Text;
            f.AutoScaleMode = AutoScaleMode.None;
            f.StartPosition = FormStartPosition.CenterScreen;
            f.ClientSize = S(width, height);
            try { f.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
        }

        public static GraphicsPath Round(RectangleF r, float radius)
        {
            var p = new GraphicsPath();
            float d = Math.Max(1, radius * 2);
            if (d > r.Height) d = r.Height;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        public static Label Label(string text, Font font = null, Color? color = null)
        {
            return new Label
            {
                Text = text,
                AutoSize = false,
                Font = font ?? Body,
                ForeColor = color ?? Text,
                BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft
            };
        }

        /// <summary>Makes ListView rows taller and gives them alternating colours.</summary>
        public static void StyleList(ListView list)
        {
            list.BorderStyle = BorderStyle.None;
            list.GridLines = false;
            list.FullRowSelect = true;
            list.HideSelection = false;
            list.View = View.Details;
            list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            list.Font = Body;
            list.BackColor = Card;
            list.ForeColor = Text;
            list.SmallImageList = new ImageList { ImageSize = new Size(1, S(28)) };
        }

        public static void Stripe(ListView list)
        {
            for (int i = 0; i < list.Items.Count; i++)
                list.Items[i].BackColor = i % 2 == 1 ? RowAlt : Card;
        }
    }

    /// <summary>Flat rounded button; Primary = filled accent colour, otherwise white with a border.</summary>
    internal sealed class RoundButton : Button
    {
        private bool _hover, _down;
        public bool Primary { get; set; }

        public RoundButton(string text = "", bool primary = false)
        {
            Text = text;
            Primary = primary;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            Font = primary ? Ui.BodyBold : Ui.Body;
            Size = Ui.S(120, 36);
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; _down = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { _down = true; Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e) { _down = false; Invalidate(); base.OnMouseUp(e); }
        protected override void OnEnabledChanged(EventArgs e) { Invalidate(); base.OnEnabledChanged(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Ui.Bg);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
            Color fill, border, text;
            if (Primary)
            {
                fill = !Enabled ? Color.FromArgb(0xA9, 0xC1, 0xF5) : _down ? Ui.AccentDown : _hover ? Ui.AccentHover : Ui.Accent;
                border = fill;
                text = Color.White;
            }
            else
            {
                fill = !Enabled ? Color.FromArgb(0xF6, 0xF8, 0xFB) : _down ? Color.FromArgb(0xDC, 0xE7, 0xFB) : _hover ? Ui.AccentSoft : Color.White;
                border = Enabled && (_hover || Focused) ? Color.FromArgb(0x9D, 0xB7, 0xEE) : Ui.Border;
                text = Enabled ? Ui.Text : Color.FromArgb(0xA3, 0xAE, 0xC2);
            }
            using (var path = Ui.Round(r, Ui.S(6)))
            using (var b = new SolidBrush(fill))
            using (var p = new Pen(border))
            {
                g.FillPath(b, path);
                g.DrawPath(p, path);
            }
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
        }
    }

    /// <summary>White panel with a rounded border, used to group content.</summary>
    internal sealed class CardPanel : Panel
    {
        public CardPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            BackColor = Ui.Card;
            Padding = new Padding(1);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Ui.Bg);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = Ui.Round(new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f), Ui.S(8)))
            using (var b = new SolidBrush(Ui.Card))
            using (var p = new Pen(Ui.Border))
            {
                g.FillPath(b, path);
                g.DrawPath(p, path);
            }
        }
    }

    /// <summary>Coloured header band: app icon, title and a subtitle line.</summary>
    internal sealed class HeaderPanel : Panel
    {
        public readonly Label TitleLabel, SubtitleLabel;
        private readonly Image _icon;

        public HeaderPanel(string title, string subtitle)
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Dock = DockStyle.Top;
            Height = Ui.S(78);
            BackColor = Ui.Navy;
            try { _icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath)?.ToBitmap(); } catch { }

            TitleLabel = Ui.Label(title, Ui.Title, Color.White);
            TitleLabel.SetBounds(Ui.S(78), Ui.S(12), Ui.S(600), Ui.S(30));
            TitleLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            SubtitleLabel = Ui.Label(subtitle, Ui.Body, Color.FromArgb(0xD6, 0xE2, 0xFF));
            SubtitleLabel.SetBounds(Ui.S(78), Ui.S(42), Ui.S(600), Ui.S(26));
            SubtitleLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            SubtitleLabel.AutoEllipsis = true;
            Controls.Add(TitleLabel);
            Controls.Add(SubtitleLabel);
            Resize += (s, e) =>
            {
                TitleLabel.Width = Math.Max(Ui.S(100), Width - Ui.S(96));
                SubtitleLabel.Width = Math.Max(Ui.S(100), Width - Ui.S(96));
            };
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            // navy -> blue gradient, like the banner
            using (var grad = new LinearGradientBrush(new Rectangle(0, 0, Math.Max(1, Width), Math.Max(1, Height)),
                       Ui.Navy, Ui.Accent, LinearGradientMode.Horizontal))
                g.FillRectangle(grad, 0, 0, Width, Height);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            // white rounded tile behind the icon
            var tile = new RectangleF(Ui.S(20), Ui.S(15), Ui.S(46), Ui.S(46));
            using (var path = Ui.Round(tile, Ui.S(10)))
            using (var b = new SolidBrush(Color.White))
                g.FillPath(b, path);
            if (_icon != null)
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                int s = Ui.S(32);
                g.DrawImage(_icon, tile.X + (tile.Width - s) / 2, tile.Y + (tile.Height - s) / 2, s, s);
            }
        }
    }

    /// <summary>Bottom bar: white background with a thin top border.</summary>
    internal sealed class FooterPanel : Panel
    {
        public FooterPanel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Dock = DockStyle.Bottom;
            Height = Ui.S(68);
            BackColor = Color.White;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
            using (var p = new Pen(Ui.Border)) e.Graphics.DrawLine(p, 0, 0, Width, 0);
        }
    }

    /// <summary>Thin flat progress bar in the accent colour.</summary>
    internal sealed class SlimProgress : Control
    {
        private int _value, _max = 100;
        public int Value { get => _value; set { _value = Math.Max(0, Math.Min(value, _max)); Invalidate(); } }
        public int Maximum { get => _max; set { _max = Math.Max(1, value); _value = Math.Min(_value, _max); Invalidate(); } }

        public SlimProgress()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Height = Ui.S(6);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Color.White);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var r = new RectangleF(0, 0, Width - 1, Height - 1);
            using (var path = Ui.Round(r, Height / 2f))
            using (var b = new SolidBrush(Color.FromArgb(0xE6, 0xEE, 0xFE)))
                g.FillPath(b, path);
            float w = (Width - 1) * (float)_value / _max;
            if (w >= 1)
                using (var path = Ui.Round(new RectangleF(0, 0, Math.Max(w, Height), Height - 1), Height / 2f))
                using (var b = new LinearGradientBrush(new RectangleF(0, 0, Math.Max(w, Height) + 1, Height), Ui.Navy, Ui.Accent, LinearGradientMode.Horizontal))
                    g.FillPath(b, path);
        }
    }
}
