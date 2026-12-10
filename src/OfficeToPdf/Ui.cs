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
        // ---- Hufuda design system (designapp skill) ----
        public static readonly Color Indigo = Color.FromArgb(0x4F, 0x46, 0xE5);
        public static readonly Color Blue = Color.FromArgb(0x25, 0x63, 0xEB);
        public static readonly Color Cyan = Color.FromArgb(0x06, 0xB6, 0xD4);
        public static readonly Color Amber = Color.FromArgb(0xFB, 0xBF, 0x24);
        public static readonly Color Navy = Color.FromArgb(0x1E, 0x3A, 0x8A);
        public static readonly Color Accent = Color.FromArgb(0x3B, 0x82, 0xF6);      // primary button
        public static readonly Color AccentHover = Color.FromArgb(0x25, 0x63, 0xEB);
        public static readonly Color AccentDown = Color.FromArgb(0x1D, 0x4E, 0xD8);
        public static readonly Color AccentSoft = Color.FromArgb(0xEA, 0xF2, 0xFF);
        public static readonly Color Bg = Color.FromArgb(0xF3, 0xF7, 0xFD);
        public static readonly Color Card = Color.White;
        public static readonly Color Border = Color.FromArgb(0xD6, 0xDC, 0xE4);
        public static readonly Color Text = Color.FromArgb(0x1B, 0x1F, 0x24);
        public static readonly Color Muted = Color.FromArgb(0x6B, 0x77, 0x88);
        public static readonly Color RowAlt = Color.FromArgb(0xF6, 0xF9, 0xFE);
        public static readonly Color Ok = Color.FromArgb(0x1F, 0x9D, 0x55);
        public static readonly Color Warn = Color.FromArgb(0xE0, 0x8A, 0x00);
        public static readonly Color Error = Color.FromArgb(0xD6, 0x45, 0x45);
        public static readonly Color Word = Color.FromArgb(0x1E, 0x3A, 0x8A);

        public const string FontName = "Segoe UI";
        public static Font Body => new Font(FontName, 10.5f);                       // 14 px
        public static Font BodyBold => new Font(FontName, 10.5f, FontStyle.Bold);
        public static Font Small => new Font(FontName, 9f);                         // 12 px
        public static Font Title => new Font(FontName, 16f, FontStyle.Bold);       // ~21 px
        public static Font Section => new Font(FontName, 11.5f, FontStyle.Bold);   // card title, ~15 px

        public static string Version
        {
            get { var v = typeof(Ui).Assembly.GetName().Version; return v.Major + "." + v.Minor + "." + v.Build; }
        }

        public static DateTime BuildDate
        {
            get { try { return System.IO.File.GetLastWriteTime(typeof(Ui).Assembly.Location); } catch { return DateTime.Today; } }
        }

        /// <summary>The app logo drawn as vectors (crisp at any DPI): gradient tile, document, arrow, amber bar.</summary>
        public static void DrawLogo(Graphics g, RectangleF r)
        {
            var old = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float k = r.Width / 512f;
            using (var path = Round(r, 112 * k))
            using (var br = new LinearGradientBrush(new PointF(r.Left, r.Top), new PointF(r.Right + 1, r.Bottom + 1), Indigo, Cyan))
            {
                br.InterpolationColors = new ColorBlend
                {
                    Colors = new[] { Indigo, Blue, Cyan },
                    Positions = new[] { 0f, 0.55f, 1f }
                };
                g.FillPath(br, path);
            }
            PointF P(float x, float y) => new PointF(r.Left + x * k, r.Top + y * k);
            using (var pen = new Pen(Color.White, 30 * k) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawLines(pen, new[] { P(300, 96), P(150, 96), P(130, 116), P(130, 396), P(150, 416), P(346, 416), P(366, 396), P(366, 162), P(300, 96) });
                g.DrawLines(pen, new[] { P(296, 100), P(296, 166), P(362, 166) });
                pen.Width = 32 * k;
                g.DrawLine(pen, P(248, 196), P(248, 306));
                g.DrawLines(pen, new[] { P(202, 262), P(248, 308), P(294, 262) });
            }
            using (var bar = Round(new RectangleF(r.Left + 190 * k, r.Top + 344 * k, 116 * k, 30 * k), 15 * k))
            using (var amber = new SolidBrush(Amber))
                g.FillPath(amber, bar);
            g.SmoothingMode = old;
        }

        /// <summary>Screen scale factor (1.0 at 96 DPI). The process is DPI aware, so sizes are scaled by hand.</summary>
        public static float K { get; private set; } = 1f;

        public static int S(int v) => (int)Math.Round(v * K);
        public static Size S(int w, int h) => new Size(S(w), S(h));

        [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();
        [DllImport("dwmapi.dll")] private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        /// <summary>Title bar colour (BGR) = header tint, so caption and header read as one block (Windows 11; ignored on Windows 10).</summary>
        public static readonly Color TitleBar = Color.FromArgb(0xEC, 0xF2, 0xFF);

        /// <summary>
        /// Windows 11 title bar: light Mica backdrop tinted to the header colour, navy caption text, soft border.
        /// Every call is a no-op on systems that do not support the attribute.
        /// </summary>
        public static void TintTitleBar(Form f)
        {
            if (Environment.OSVersion.Platform != PlatformID.Win32NT || Environment.OSVersion.Version.Major < 10) return;
            try
            {
                int Bgr(Color c) => c.R | (c.G << 8) | (c.B << 16);
                int off = 0;
                int caption = Bgr(TitleBar), text = Bgr(Navy), border = Bgr(Color.FromArgb(0xD6, 0xE2, 0xF5));
                int round = 2;                               // DWMWCP_ROUND
                DwmSetWindowAttribute(f.Handle, 20, ref off, 4);      // DWMWA_USE_IMMERSIVE_DARK_MODE = light
                DwmSetWindowAttribute(f.Handle, 35, ref caption, 4);  // DWMWA_CAPTION_COLOR
                DwmSetWindowAttribute(f.Handle, 36, ref text, 4);     // DWMWA_TEXT_COLOR
                DwmSetWindowAttribute(f.Handle, 34, ref border, 4);   // DWMWA_BORDER_COLOR
                DwmSetWindowAttribute(f.Handle, 33, ref round, 4);    // DWMWA_WINDOW_CORNER_PREFERENCE
            }
            catch { }
        }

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
            f.HandleCreated += (o, e) => TintTitleBar(f);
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
                fill = !Enabled ? Color.FromArgb(0xB9, 0xD2, 0xFB) : _down ? Ui.AccentDown : _hover ? Ui.AccentHover : Ui.Accent;
                border = fill;
                text = Color.White;
            }
            else
            {
                fill = !Enabled ? Color.FromArgb(0xF7, 0xF9, 0xFC) : _down ? Color.FromArgb(0xDB, 0xE8, 0xFE) : _hover ? Ui.AccentSoft : Color.White;
                border = Enabled && (_hover || Focused) ? Color.FromArgb(0x93, 0xB8, 0xF8) : Ui.Border;
                text = Enabled ? Ui.Navy : Color.FromArgb(0xA3, 0xAE, 0xC2);
            }
            using (var path = Ui.Round(r, Primary ? r.Height / 2f : Ui.S(8)))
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

    /// <summary>White card with 14 px corners and a soft shadow, used to group content.</summary>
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
            float sh = Ui.S(3), rad = Ui.S(14);
            var r = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f - sh);
            // soft shadow under the card
            for (int i = 3; i >= 1; i--)
                using (var sp = Ui.Round(new RectangleF(r.X, r.Y + i * sh / 3f, r.Width, r.Height), rad))
                using (var sb = new SolidBrush(Color.FromArgb(10, 0x1E, 0x3A, 0x8A)))
                    g.FillPath(sb, sp);
            using (var path = Ui.Round(r, rad))
            using (var b = new SolidBrush(Ui.Card))
            using (var p = new Pen(Color.FromArgb(0xE3, 0xE8, 0xF0)))
            {
                g.FillPath(b, path);
                g.DrawPath(p, path);
            }
        }
    }

    /// <summary>
    /// Brand header: very light blue gradient with soft blobs, the gradient logo tile, a navy title,
    /// a grey subtitle and a version pill on the right. With <see cref="UseCustomChrome"/> it also
    /// draws the window's title bar (icon, caption, min/max/close) so header and title bar are one block.
    /// </summary>
    internal sealed class HeaderPanel : Panel
    {
        public readonly Label TitleLabel, SubtitleLabel;
        private Form _form;
        private int _cap;                 // caption strip height (0 = system title bar)
        private int _hot = -1, _down = -1; // 0 = min, 1 = max, 2 = close

        public HeaderPanel(string title, string subtitle)
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Dock = DockStyle.Top;
            Height = Ui.S(92);
            BackColor = Ui.TitleBar;

            TitleLabel = Ui.Label(title, Ui.Title, Ui.Navy);
            TitleLabel.SetBounds(Ui.S(96), Ui.S(16), Ui.S(560), Ui.S(32));
            SubtitleLabel = Ui.Label(subtitle, Ui.Body, Ui.Muted);
            SubtitleLabel.SetBounds(Ui.S(96), Ui.S(48), Ui.S(560), Ui.S(26));
            SubtitleLabel.AutoEllipsis = true;
            Controls.Add(TitleLabel);
            Controls.Add(SubtitleLabel);
            Resize += (s, e) =>
            {
                int w = Math.Max(Ui.S(100), Width - Ui.S(96) - Ui.S(110));
                TitleLabel.Width = w;
                SubtitleLabel.Width = Math.Max(Ui.S(100), Width - Ui.S(96) - Ui.S(20));
            };
        }

        public int CaptionHeight => _cap;

        /// <summary>Hides the system title bar of <paramref name="form"/> and draws it inside this header.</summary>
        public void UseCustomChrome(Form form)
        {
            _form = form;
            _cap = Ui.S(32);
            Height += _cap;
            TitleLabel.Top += _cap;
            SubtitleLabel.Top += _cap;
            form.TextChanged += (s, e) => Invalidate();
            form.Activated += (s, e) => Invalidate();
            form.Deactivate += (s, e) => Invalidate();
            form.Resize += (s, e) => Invalidate();
            if (!WindowChrome.Attach(form, this))
                form.ClientSize = new Size(form.ClientSize.Width, form.ClientSize.Height + _cap); // no system caption to reclaim (preview runtimes)
        }

        private bool CanMax => _form != null && _form.MaximizeBox && _form.FormBorderStyle == FormBorderStyle.Sizable;

        /// <summary>Caption buttons from the right: close, max (if allowed), min (if allowed).</summary>
        private Rectangle ButtonRect(int which)
        {
            int bw = Ui.S(46), x = Width;
            for (int k = 2; k >= which; k--)
            {
                bool shown = k == 2 || (k == 1 && CanMax) || (k == 0 && _form != null && _form.MinimizeBox);
                if (!shown) { if (k == which) return Rectangle.Empty; continue; }
                x -= bw;
            }
            return new Rectangle(x, 0, bw, _cap);
        }

        internal int ButtonsLeft
        {
            get
            {
                int left = Width;
                for (int k = 0; k < 3; k++) { var r = ButtonRect(k); if (!r.IsEmpty) left = Math.Min(left, r.Left); }
                return left;
            }
        }

        private int HitButton(Point p)
        {
            if (_cap == 0 || p.Y >= _cap) return -1;
            for (int k = 0; k < 3; k++) { var r = ButtonRect(k); if (!r.IsEmpty && r.Contains(p)) return k; }
            return -1;
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_NCHITTEST = 0x84, HTTRANSPARENT = -1;
            if (m.Msg == WM_NCHITTEST && _cap > 0)
            {
                var p = PointToClient(new Point((short)((long)m.LParam & 0xFFFF), (short)(((long)m.LParam >> 16) & 0xFFFF)));
                if (p.Y < _cap && HitButton(p) < 0) { m.Result = (IntPtr)HTTRANSPARENT; return; } // the form makes it a caption / resize edge
            }
            base.WndProc(ref m);
        }

        protected override void OnMouseMove(MouseEventArgs e) { int h = HitButton(e.Location); if (h != _hot) { _hot = h; Invalidate(new Rectangle(0, 0, Width, _cap)); } base.OnMouseMove(e); }
        protected override void OnMouseLeave(EventArgs e) { _hot = -1; _down = -1; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { _down = HitButton(e.Location); Invalidate(); base.OnMouseDown(e); }
        protected override void OnMouseUp(MouseEventArgs e)
        {
            int h = HitButton(e.Location), d = _down;
            _down = -1;
            Invalidate();
            if (e.Button == MouseButtons.Left && h >= 0 && h == d && _form != null)
            {
                if (h == 0) _form.WindowState = FormWindowState.Minimized;
                else if (h == 1) _form.WindowState = _form.WindowState == FormWindowState.Maximized ? FormWindowState.Normal : FormWindowState.Maximized;
                else _form.Close();
            }
            base.OnMouseUp(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            using (var grad = new LinearGradientBrush(new Rectangle(0, 0, Math.Max(1, Width), Math.Max(1, Height)),
                       Ui.TitleBar, Color.FromArgb(0xF3, 0xFB, 0xFD), LinearGradientMode.Horizontal))
                g.FillRectangle(grad, 0, 0, Width, Height);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            // soft background blobs (they run up into the title bar)
            using (var b1 = new SolidBrush(Color.FromArgb(28, Ui.Indigo)))
                g.FillEllipse(b1, Width - Ui.S(260), -Ui.S(70), Ui.S(270), Ui.S(170) + _cap);
            using (var b2 = new SolidBrush(Color.FromArgb(24, Ui.Cyan)))
                g.FillEllipse(b2, Width - Ui.S(130), Ui.S(10), Ui.S(210), Ui.S(140) + _cap);
            using (var b3 = new SolidBrush(Color.FromArgb(16, Ui.Blue)))
                g.FillEllipse(b3, Width / 2 - Ui.S(60), Height - Ui.S(46), Ui.S(320), Ui.S(120));
            using (var line = new Pen(Color.FromArgb(0xDF, 0xE7, 0xF3)))
                g.DrawLine(line, 0, Height - 1, Width, Height - 1);

            if (_cap > 0) PaintCaption(g);

            // logo tile with a soft blue glow
            var tile = new RectangleF(Ui.S(20), _cap + Ui.S(14), Ui.S(62), Ui.S(62));
            using (var glow = Ui.Round(new RectangleF(tile.X + Ui.S(2), tile.Y + Ui.S(5), tile.Width - Ui.S(4), tile.Height), Ui.S(16)))
            using (var gb = new SolidBrush(Color.FromArgb(40, Ui.Blue)))
                g.FillPath(gb, glow);
            Ui.DrawLogo(g, tile);

            // version pill
            string ver = "Ver " + Ui.Version;
            using (var f = new Font(Ui.FontName, 9f, FontStyle.Bold))
            {
                var sz = TextRenderer.MeasureText(ver, f);
                var pill = new RectangleF(Width - Ui.S(20) - sz.Width - Ui.S(16), _cap + Ui.S(20), sz.Width + Ui.S(16), Ui.S(26));
                using (var pp = Ui.Round(pill, pill.Height / 2))
                using (var pb = new SolidBrush(Color.White))
                using (var pen = new Pen(Color.FromArgb(0xDB, 0xEA, 0xFE)))
                {
                    g.FillPath(pb, pp);
                    g.DrawPath(pen, pp);
                }
                TextRenderer.DrawText(g, ver, f, Rectangle.Round(pill), Ui.Blue,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
            }
        }

        private void PaintCaption(Graphics g)
        {
            bool active = _form == null || Form.ActiveForm == _form;
            Color fg = active ? Ui.Text : Color.FromArgb(0x8A, 0x94, 0xA6);
            Ui.DrawLogo(g, new RectangleF(Ui.S(12), (_cap - Ui.S(16)) / 2f, Ui.S(16), Ui.S(16)));
            using (var f = new Font(Ui.FontName, 9f))
                TextRenderer.DrawText(g, _form?.Text ?? "", f, new Rectangle(Ui.S(36), 0, Math.Max(1, ButtonsLeft - Ui.S(44)), _cap), fg,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);

            var old = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.None;
            for (int k = 0; k < 3; k++)
            {
                var r = ButtonRect(k);
                if (r.IsEmpty) continue;
                bool hot = _hot == k, down = _down == k && hot;
                if (hot)
                {
                    Color bg = k == 2 ? (down ? Color.FromArgb(0xB0, 0x26, 0x19) : Color.FromArgb(0xC4, 0x2B, 0x1C))
                                      : Color.FromArgb(down ? 34 : 20, 0x1E, 0x3A, 0x8A);
                    using (var b = new SolidBrush(bg)) g.FillRectangle(b, r);
                }
                Color gc = hot && k == 2 ? Color.White : fg;
                int s = Ui.S(10), cx = r.Left + r.Width / 2, cy = r.Top + r.Height / 2;
                using (var pen = new Pen(gc, Math.Max(1f, Ui.K)))
                {
                    if (k == 0) g.DrawLine(pen, cx - s / 2, cy, cx + s / 2, cy);
                    else if (k == 1)
                    {
                        if (_form != null && _form.WindowState == FormWindowState.Maximized)
                        {
                            int d = Ui.S(2);
                            g.DrawRectangle(pen, cx - s / 2, cy - s / 2 + d, s - d, s - d);
                            g.DrawLines(pen, new[] { new Point(cx - s / 2 + d, cy - s / 2 + d), new Point(cx - s / 2 + d, cy - s / 2), new Point(cx + s / 2, cy - s / 2), new Point(cx + s / 2, cy + s / 2 - d), new Point(cx + s / 2 - d, cy + s / 2 - d) });
                        }
                        else g.DrawRectangle(pen, cx - s / 2, cy - s / 2, s, s);
                    }
                    else
                    {
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.DrawLine(pen, cx - s / 2, cy - s / 2, cx + s / 2, cy + s / 2);
                        g.DrawLine(pen, cx + s / 2, cy - s / 2, cx - s / 2, cy + s / 2);
                        g.SmoothingMode = SmoothingMode.None;
                    }
                }
            }
            g.SmoothingMode = old;
        }
    }

    /// <summary>
    /// Removes the system caption (WM_NCCALCSIZE) while keeping the resize borders, DWM shadow and rounded
    /// corners, and turns the header's caption strip into a draggable title bar (WM_NCHITTEST).
    /// Windows only; under other runtimes the header still draws the strip.
    /// </summary>
    internal sealed class WindowChrome : NativeWindow
    {
        private readonly Form _form;
        private readonly HeaderPanel _header;

        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] private static extern int GetSystemMetrics(int i);

        private WindowChrome(Form f, HeaderPanel h) { _form = f; _header = h; }

        public static bool Attach(Form f, HeaderPanel h)
        {
            if (Type.GetType("Mono.Runtime") != null || Environment.OSVersion.Platform != PlatformID.Win32NT) return false;
            var c = new WindowChrome(f, h);
            void Hook()
            {
                c.AssignHandle(f.Handle);
                SetWindowPos(f.Handle, IntPtr.Zero, 0, 0, 0, 0, 0x0020 | 0x0002 | 0x0001 | 0x0004); // FRAMECHANGED|NOMOVE|NOSIZE|NOZORDER
            }
            if (f.IsHandleCreated) Hook(); else f.HandleCreated += (s, e) => Hook();
            f.HandleDestroyed += (s, e) => c.ReleaseHandle();
            return true;
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_NCCALCSIZE = 0x83, WM_NCHITTEST = 0x84;
            if (m.Msg == WM_NCCALCSIZE && m.WParam != IntPtr.Zero)
            {
                var r = (RECT)Marshal.PtrToStructure(m.LParam, typeof(RECT));
                int top = r.Top;
                base.WndProc(ref m);
                r = (RECT)Marshal.PtrToStructure(m.LParam, typeof(RECT));
                r.Top = top;
                if (_form.WindowState == FormWindowState.Maximized)
                    r.Top += GetSystemMetrics(33) + GetSystemMetrics(92); // SM_CYFRAME + SM_CXPADDEDBORDER
                Marshal.StructureToPtr(r, m.LParam, false);
                m.Result = IntPtr.Zero;
                return;
            }
            base.WndProc(ref m);
            if (m.Msg == WM_NCHITTEST && (int)m.Result == 1) // HTCLIENT
            {
                var p = _form.PointToClient(new Point((short)((long)m.LParam & 0xFFFF), (short)(((long)m.LParam >> 16) & 0xFFFF)));
                int edge = Ui.S(6);
                bool sizable = _form.FormBorderStyle == FormBorderStyle.Sizable || _form.FormBorderStyle == FormBorderStyle.SizableToolWindow;
                if (sizable && _form.WindowState == FormWindowState.Normal && p.Y < edge)
                    m.Result = (IntPtr)(p.X < edge * 2 ? 13 : p.X > _form.ClientSize.Width - edge * 2 ? 14 : 12); // HTTOPLEFT/HTTOPRIGHT/HTTOP
                else if (p.Y < _header.CaptionHeight && p.X < _header.ButtonsLeft)
                    m.Result = (IntPtr)2; // HTCAPTION: drag, double-click to maximise, system menu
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
            Height = Ui.S(70);
            BackColor = Color.White;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.Clear(BackColor);
            using (var p = new Pen(Color.FromArgb(0xE3, 0xE8, 0xF0))) e.Graphics.DrawLine(p, 0, 0, Width, 0);
        }
    }

    /// <summary>Status line: a coloured dot (green = ready, amber = working, red = error) and a short text.</summary>
    internal sealed class StatusLabel : Label
    {
        private Color _dot = Ui.Ok;
        public Color Dot { get => _dot; set { _dot = value; Invalidate(); } }

        public StatusLabel()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint, true);
            Font = Ui.Body;
            ForeColor = Ui.Text;
            BackColor = Color.Transparent;
            AutoEllipsis = true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(Parent?.BackColor ?? Color.White);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float d = Ui.S(10);
            float y = (Height - d) / 2f;
            using (var halo = new SolidBrush(Color.FromArgb(50, _dot))) g.FillEllipse(halo, 0, y - Ui.S(3), d + Ui.S(6), d + Ui.S(6));
            using (var b = new SolidBrush(_dot)) g.FillEllipse(b, Ui.S(3), y, d, d);
            var r = new Rectangle(Ui.S(22), 0, Width - Ui.S(22), Height);
            TextRenderer.DrawText(g, Text, Font, r, ForeColor,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
        }
    }

    /// <summary>Check box with a larger rounded blue box (Fluent style).</summary>
    internal class BlueCheck : CheckBox
    {
        private bool _hover;

        public BlueCheck()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Ui.Body;
            ForeColor = Ui.Text;
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            Color back = Parent?.BackColor ?? Ui.Card;
            if (back == Color.Transparent) back = Ui.Card;
            g.Clear(back);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float s = Ui.S(18);
            var box = new RectangleF(Ui.S(1), (Height - s) / 2f, s, s);
            using (var path = Ui.Round(box, Ui.S(5)))
            {
                if (Checked)
                {
                    using (var b = new SolidBrush(Enabled ? (_hover ? Ui.AccentHover : Ui.Accent) : Color.FromArgb(0xB9, 0xD2, 0xFB))) g.FillPath(b, path);
                    using (var pen = new Pen(Color.White, Ui.S(2)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                        g.DrawLines(pen, new[] { new PointF(box.X + s * 0.25f, box.Y + s * 0.52f), new PointF(box.X + s * 0.43f, box.Y + s * 0.70f), new PointF(box.X + s * 0.76f, box.Y + s * 0.32f) });
                }
                else
                {
                    using (var b = new SolidBrush(Color.White)) g.FillPath(b, path);
                    using (var pen = new Pen(_hover && Enabled ? Ui.Accent : Color.FromArgb(0xAE, 0xB9, 0xC9), Ui.S(1) * 1.5f)) g.DrawPath(pen, path);
                }
            }
            var r = new Rectangle(Ui.S(28), 0, Width - Ui.S(28), Height);
            TextRenderer.DrawText(g, Text, Font, r, Enabled ? ForeColor : Color.FromArgb(0xA3, 0xAE, 0xC2),
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
        }
    }

    /// <summary>Radio button with a blue ring (Fluent style).</summary>
    internal sealed class BlueRadio : RadioButton
    {
        public BlueRadio()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            Font = Ui.Body;
            ForeColor = Ui.Text;
            BackColor = Color.Transparent;
            Cursor = Cursors.Hand;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            Color back = Parent?.BackColor ?? Ui.Card;
            if (back == Color.Transparent) back = Ui.Card;
            g.Clear(back);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            float s = Ui.S(18);
            var box = new RectangleF(Ui.S(1), (Height - s) / 2f, s, s);
            Color c = Enabled ? Ui.Accent : Color.FromArgb(0xB9, 0xD2, 0xFB);
            using (var b = new SolidBrush(Color.White)) g.FillEllipse(b, box);
            using (var pen = new Pen(Checked ? c : Color.FromArgb(0xAE, 0xB9, 0xC9), Ui.S(1) * 1.5f)) g.DrawEllipse(pen, box);
            if (Checked)
                using (var b = new SolidBrush(c)) g.FillEllipse(b, box.X + s * 0.25f, box.Y + s * 0.25f, s * 0.5f, s * 0.5f);
            var r = new Rectangle(Ui.S(28), 0, Width - Ui.S(28), Height);
            TextRenderer.DrawText(g, Text, Font, r, Enabled ? ForeColor : Color.FromArgb(0xA3, 0xAE, 0xC2),
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
        }
    }

    /// <summary>Thin rounded progress bar with the brand gradient.</summary>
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
            using (var b = new SolidBrush(Color.FromArgb(0xE4, 0xEC, 0xF8)))
                g.FillPath(b, path);
            float w = (Width - 1) * (float)_value / _max;
            if (w >= 1)
                using (var path = Ui.Round(new RectangleF(0, 0, Math.Max(w, Height), Height - 1), Height / 2f))
                using (var b = new LinearGradientBrush(new RectangleF(0, 0, Math.Max(1, Width), Height), Ui.Indigo, Ui.Cyan, LinearGradientMode.Horizontal))
                    g.FillPath(b, path);
        }
    }
}
