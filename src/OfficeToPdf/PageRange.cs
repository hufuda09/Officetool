using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>Page selections like "1-3, 5, 8-10" or "4-" (page 4 to the end). Empty = all pages.</summary>
    internal static class PageRange
    {
        public const string All = "Tất cả";

        public static bool IsAll(string text) =>
            string.IsNullOrWhiteSpace(text) || text.Trim().Equals(All, StringComparison.OrdinalIgnoreCase);

        /// <summary>Checks the syntax only (page count unknown yet). Returns null when valid, else a message.</summary>
        public static string Validate(string text)
        {
            if (IsAll(text)) return null;
            try { Parse(text, int.MaxValue); return null; }
            catch (FormatException ex) { return ex.Message; }
        }

        /// <summary>Normalises the text for display ("1 - 3 ;5" -> "1-3, 5").</summary>
        public static string Normalize(string text)
        {
            if (IsAll(text)) return All;
            var parts = new List<string>();
            foreach (var raw in Split(text))
            {
                var p = raw.Replace(" ", "");
                parts.Add(p);
            }
            return string.Join(", ", parts);
        }

        private static string[] Split(string text) =>
            text.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);

        /// <summary>Returns 0-based page indexes in the given order (duplicates kept, e.g. "1,1" prints page 1 twice).</summary>
        public static List<int> Parse(string text, int pageCount)
        {
            var result = new List<int>();
            if (IsAll(text))
            {
                for (int i = 0; i < pageCount; i++) result.Add(i);
                return result;
            }
            foreach (var raw in Split(text))
            {
                string part = raw.Trim().Replace(" ", "").Replace('–', '-').Replace('—', '-');
                if (part.Length == 0) continue;
                int dash = part.IndexOf('-');
                int from, to;
                if (dash < 0)
                {
                    from = to = Num(part, raw);
                }
                else
                {
                    string a = part.Substring(0, dash), b = part.Substring(dash + 1);
                    from = a.Length == 0 ? 1 : Num(a, raw);
                    to = b.Length == 0 ? pageCount : Num(b, raw);
                    if (b.Length == 0 && pageCount == int.MaxValue) to = from; // syntax check only
                }
                if (from > to) throw new FormatException($"Khoảng \"{raw.Trim()}\" bị ngược (số đầu lớn hơn số sau).");
                if (pageCount != int.MaxValue && to > pageCount)
                    throw new FormatException($"File chỉ có {pageCount} trang, không có trang {to}.");
                for (int p = from; p <= to; p++) result.Add(p - 1);
            }
            if (result.Count == 0) throw new FormatException("Chưa nhập trang nào.");
            return result;
        }

        private static int Num(string s, string raw)
        {
            if (!int.TryParse(s, out int n) || n < 1)
                throw new FormatException($"\"{raw.Trim()}\" không phải số trang hợp lệ. Ví dụ đúng: 1-3, 5, 8-10");
            return n;
        }
    }

    /// <summary>Small dialog to type the pages to print.</summary>
    internal sealed class PageRangeForm : Form
    {
        private readonly TextBox _box = new TextBox();
        public string Value { get; private set; }

        public PageRangeForm(string fileLabel, string current)
        {
            Ui.StyleForm(this, "Chọn trang in", 460, 250);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            int W = ClientSize.Width;
            int S(int v) => Ui.S(v);

            var title = Ui.Label("Trang cần in", Ui.BodyBold, Ui.Text);
            title.SetBounds(S(20), S(16), W - S(40), S(24));
            var file = Ui.Label(fileLabel, Ui.Small, Ui.Muted);
            file.SetBounds(S(20), S(40), W - S(40), S(20));
            file.AutoEllipsis = true;

            _box.Font = new Font(Ui.FontName, 11f);
            _box.BorderStyle = BorderStyle.FixedSingle;
            _box.SetBounds(S(20), S(68), W - S(40), S(30));
            _box.Text = PageRange.IsAll(current) ? "" : current;

            var hint = Ui.Label("Ví dụ: 1-3, 5, 8-10   •   4- (từ trang 4 đến hết)   •   để trống = in tất cả",
                Ui.Small, Ui.Muted);
            hint.SetBounds(S(20), S(104), W - S(40), S(36));

            var footer = new FooterPanel { Width = W };
            var ok = new RoundButton("OK", true);
            ok.SetBounds(W - S(20) - S(100) - S(10) - S(100), S(16), S(100), S(36));
            var cancel = new RoundButton("Hủy");
            cancel.SetBounds(W - S(20) - S(100), S(16), S(100), S(36));
            cancel.DialogResult = DialogResult.Cancel;
            var all = new RoundButton("In tất cả");
            all.SetBounds(S(20), S(16), S(110), S(36));
            all.Click += (s, e) => { Value = PageRange.All; DialogResult = DialogResult.OK; };
            ok.Click += (s, e) =>
            {
                string err = PageRange.Validate(_box.Text);
                if (err != null) { MessageBox.Show(this, err, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning); _box.Focus(); return; }
                Value = PageRange.Normalize(_box.Text);
                DialogResult = DialogResult.OK;
            };
            footer.Controls.AddRange(new Control[] { all, ok, cancel });

            var body = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Bg };
            body.Controls.AddRange(new Control[] { title, file, _box, hint });
            Controls.Add(body);
            Controls.Add(footer);
            AcceptButton = ok;
            CancelButton = cancel;
            Shown += (s, e) => { _box.Focus(); _box.SelectAll(); };
        }
    }
}
