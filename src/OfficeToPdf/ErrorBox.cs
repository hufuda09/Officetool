using System;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>Writes errors to OfficeToPdf.log next to the exe (falls back to %LOCALAPPDATA%\OfficeToPdf).</summary>
    internal static class AppLog
    {
        private static readonly object Gate = new object();

        public static string Path
        {
            get
            {
                string dir = AppDomain.CurrentDomain.BaseDirectory;
                string p = System.IO.Path.Combine(dir, "OfficeToPdf.log");
                try
                {
                    using (File.Open(p, FileMode.Append, FileAccess.Write, FileShare.ReadWrite)) { }
                    return p;
                }
                catch
                {
                    string alt = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeToPdf");
                    try { Directory.CreateDirectory(alt); } catch { }
                    return System.IO.Path.Combine(alt, "OfficeToPdf.log");
                }
            }
        }

        public static string Write(string text)
        {
            string p = Path;
            try
            {
                lock (Gate)
                {
                    if (File.Exists(p) && new FileInfo(p).Length > 2 * 1024 * 1024) File.Delete(p);
                    File.AppendAllText(p, text + Environment.NewLine, Encoding.UTF8);
                }
            }
            catch { }
            return p;
        }
    }

    /// <summary>
    /// Standard error dialog: which step failed, the error code, a "send a screenshot to Claude" hint,
    /// a Copy details button and the log file location.
    /// </summary>
    internal sealed class ErrorBox : Form
    {
        public static string Code(Exception ex) => ex == null ? "—" : "0x" + ex.HResult.ToString("X8");

        public static string Details(string step, string message, Exception ex)
        {
            var sb = new StringBuilder();
            sb.AppendLine("Office to PDF " + Ui.Version + "  •  " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            sb.AppendLine("Bước lỗi: " + step);
            sb.AppendLine("Lỗi: " + message);
            if (ex != null)
            {
                sb.AppendLine("Mã lỗi: " + Code(ex) + "  (" + ex.GetType().FullName + ")");
                sb.AppendLine(ex.ToString());
            }
            sb.AppendLine("Windows: " + Environment.OSVersion + (Environment.Is64BitOperatingSystem ? " x64" : " x86"));
            return sb.ToString();
        }

        /// <summary>Logs and shows the error. Safe to call from the UI thread only.</summary>
        public static void Show(IWin32Window owner, string step, string message, Exception ex = null)
        {
            string details = Details(step, message, ex);
            string log = AppLog.Write(details + new string('-', 60));
            using (var f = new ErrorBox(step, message, ex, details, log))
                if (owner != null) f.ShowDialog(owner); else f.ShowDialog();
        }

        private ErrorBox(string step, string message, Exception ex, string details, string log)
        {
            Ui.StyleForm(this, "Có lỗi - " + ProgressForm.Caption, 560, 400);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterParent;
            TopMost = true;
            int W = ClientSize.Width;
            int S(int v) => Ui.S(v);

            var body = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Bg };
            var badge = new Panel { BackColor = Ui.Bg };
            badge.SetBounds(S(22), S(22), S(44), S(44));
            badge.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                using (var b = new SolidBrush(Color.FromArgb(0xFD, 0xEC, 0xEC))) e.Graphics.FillEllipse(b, 0, 0, S(42), S(42));
                using (var f = new Font(Ui.FontName, 16f, FontStyle.Bold))
                    TextRenderer.DrawText(e.Graphics, "!", f, new Rectangle(0, 0, S(42), S(42)), Ui.Error,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            };
            var title = Ui.Label("Lỗi ở bước: " + step, Ui.Section, Ui.Error);
            title.SetBounds(S(80), S(20), W - S(100), S(26));
            title.AutoEllipsis = true;
            var code = Ui.Label("Mã lỗi: " + Code(ex), Ui.Small, Ui.Muted);
            code.SetBounds(S(80), S(46), W - S(100), S(20));

            var msg = new TextBox
            {
                Multiline = true, ReadOnly = true, BorderStyle = BorderStyle.None, BackColor = Color.White,
                Font = Ui.Body, ForeColor = Ui.Text, ScrollBars = ScrollBars.Vertical, Text = message, TabStop = false
            };
            var card = new CardPanel { Padding = new Padding(S(14), S(12), S(14), S(14)) };
            card.SetBounds(S(20), S(80), W - S(40), S(150));
            msg.Dock = DockStyle.Fill;
            card.Controls.Add(msg);

            var hint = Ui.Label("Chụp màn hình gửi Claude, hoặc bấm \"Copy chi tiết\" rồi dán vào khung chat.", Ui.Body, Ui.Navy);
            hint.SetBounds(S(22), S(240), W - S(44), S(24));
            var logLink = new LinkLabel { Text = "File log: " + log, Font = Ui.Small, AutoSize = false, BackColor = Color.Transparent, LinkColor = Ui.Blue, AutoEllipsis = true };
            logLink.SetBounds(S(22), S(266), W - S(44), S(20));
            logLink.LinkClicked += (s, e) => { try { System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + log + "\""); } catch { } };

            body.Controls.AddRange(new Control[] { badge, title, code, card, hint, logLink });

            var footer = new FooterPanel { Width = W };
            var copy = new RoundButton("Copy chi tiết");
            copy.SetBounds(S(20), S(17), S(140), S(36));
            copy.Click += (s, e) =>
            {
                try { Clipboard.SetText(details); copy.Text = "Đã copy ✓"; } catch { }
            };
            var ok = new RoundButton("Đóng", true);
            ok.SetBounds(W - S(20) - S(120), S(17), S(120), S(36));
            ok.DialogResult = DialogResult.OK;
            footer.Controls.AddRange(new Control[] { copy, ok });

            Controls.Add(body);
            Controls.Add(footer);
            AcceptButton = ok;
            CancelButton = ok;
            Shown += (s, e) => ok.Focus();
        }
    }
}
