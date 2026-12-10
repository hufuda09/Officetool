using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>
    /// "In tùy biến": one file printed as several page groups, each with its own options
    /// (e.g. pages 1-2 on A3 in colour, pages 3-20 on A4 black and white, two-sided).
    /// </summary>
    internal sealed class CustomPrintForm : Form
    {
        public const string Marker = "In tùy biến";

        private readonly TextBox _pages = new TextBox();
        private readonly PrintOptionsPanel _opts;
        private readonly ListView _groups = new ListView();
        private readonly RoundButton _addGroup = new RoundButton("＋  Thêm tùy chọn", true), _update = new RoundButton("✎  Cập nhật nhóm"),
                                     _del = new RoundButton("✕  Xóa nhóm"), _up = new RoundButton("▲  Lên"), _down = new RoundButton("▼  Xuống"),
                                     _ok = new RoundButton("OK", true), _cancel = new RoundButton("Hủy");
        private readonly Label _groupsTitle = Ui.Label("", Ui.Section, Ui.Blue);
        private readonly List<PrintOptions> _list = new List<PrintOptions>();

        public List<PrintOptions> Groups => _list.Select(g => g.Clone()).ToList();

        public CustomPrintForm(string fileName, IEnumerable<PrintOptions> current, PrintOptions start)
        {
            Ui.StyleForm(this, "In tùy biến - Office Pi", 900, 760);
            MinimumSize = new Size(Ui.S(760), Ui.S(640));
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MaximizeBox = false;
            KeyPreview = true;
            int W = ClientSize.Width;
            int S(int v) => Ui.S(v);

            var header = new HeaderPanel("In tùy biến", fileName + "  •  Chia file thành nhiều nhóm trang, mỗi nhóm một kiểu in");
            header.Width = W;
            header.UseCustomChrome(this);

            // ----- editor card: pages + options -----
            int cardW = W - S(32);
            int editorH = S(40) + S(46) + PrintOptionsPanel.RowsHeight + S(12);
            var editorHost = new Panel { Dock = DockStyle.Top, Height = editorH + S(16), BackColor = Ui.Bg, Padding = new Padding(S(16), S(16), S(16), 0) };
            editorHost.Width = W;
            var editor = new CardPanel();
            editor.SetBounds(S(16), S(16), cardW, editorH); // real size first, so anchored children keep their layout
            var editorTitle = Ui.Label("Nhóm trang cần in", Ui.Section, Ui.Blue);
            editorTitle.SetBounds(S(16), S(10), S(400), S(22));
            var pagesLabel = Ui.Label("Trang in", Ui.Body, Ui.Muted);
            pagesLabel.SetBounds(S(16), S(42), S(90), S(30));
            _pages.Font = new Font(Ui.FontName, 11f);
            _pages.BorderStyle = BorderStyle.FixedSingle;
            _pages.SetBounds(S(110), S(43), S(220), S(28));
            var hint = Ui.Label("Ví dụ: 1-3, 5, 8-10  •  4- (từ trang 4 đến hết)  •  để trống = tất cả", Ui.Small, Ui.Muted);
            hint.SetBounds(S(346), S(42), cardW - S(346) - S(16), S(30));
            hint.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            hint.AutoEllipsis = true;
            _opts = new PrintOptionsPanel(cardW) { Location = new Point(0, S(86)) };
            _opts.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            editor.Controls.AddRange(new Control[] { editorTitle, pagesLabel, _pages, hint, _opts });
            editorHost.Controls.Add(editor);
            editor.Dock = DockStyle.Fill;

            // ----- groups card -----
            var groupsHost = new Panel { Dock = DockStyle.Fill, BackColor = Ui.Bg, Padding = new Padding(S(16), S(12), S(4), S(16)) };
            var groupsCard = new CardPanel { Dock = DockStyle.Fill, Padding = new Padding(S(2), S(40), S(2), S(6)) };
            _groupsTitle.SetBounds(S(16), S(10), S(400), S(22));
            groupsCard.Controls.Add(_groupsTitle);
            Ui.StyleList(_groups);
            _groups.Dock = DockStyle.Fill;
            _groups.MultiSelect = false;
            _groups.Columns.Add("#", S(32), HorizontalAlignment.Right);
            _groups.Columns.Add("Trang in", S(90));
            _groups.Columns.Add("Máy in", S(132));
            _groups.Columns.Add("Khổ giấy", S(74));
            _groups.Columns.Add("Tỉ lệ", S(50));
            _groups.Columns.Add("2 mặt", S(112));
            _groups.Columns.Add("Số bản", S(60), HorizontalAlignment.Right);
            _groups.Columns.Add("Màu", S(78));
            _groups.Columns.Add("Chế độ", S(56));
            _groups.SelectedIndexChanged += (s, e) => OnSelect();
            groupsCard.Controls.Add(_groups);
            groupsHost.Controls.Add(groupsCard);

            var side = new Panel { Dock = DockStyle.Right, Width = S(176), BackColor = Ui.Bg };
            int by = S(12);
            foreach (var (b, click) in new (RoundButton, EventHandler)[]
            {
                (_update, (s, e) => UpdateSelected()),
                (_del, (s, e) => DeleteSelected()),
                (_up, (s, e) => MoveGroup(-1)),
                (_down, (s, e) => MoveGroup(+1)),
            })
            {
                b.SetBounds(0, by, S(160), S(36));
                b.Click += click;
                side.Controls.Add(b);
                by += S(44);
            }

            // ----- footer -----
            var footer = new FooterPanel { Width = W };
            _addGroup.SetBounds(S(20), S(16), S(190), S(36));
            _addGroup.Click += (s, e) => AddGroup();
            var tip = Ui.Label("Thêm nhóm theo thứ tự in. Bấm một nhóm để xem hoặc sửa lại.", Ui.Small, Ui.Muted);
            tip.SetBounds(S(222), S(14), W - S(222) - S(250), S(40));
            tip.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _cancel.SetBounds(W - S(20) - S(100), S(16), S(100), S(36));
            _cancel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _cancel.DialogResult = DialogResult.Cancel;
            _ok.SetBounds(W - S(20) - S(100) - S(10) - S(100), S(16), S(100), S(36));
            _ok.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _ok.Click += (s, e) => Confirm();
            footer.Controls.AddRange(new Control[] { _addGroup, tip, _ok, _cancel });
            CancelButton = _cancel;

            Controls.Add(groupsHost);
            Controls.Add(side);
            Controls.Add(editorHost);
            Controls.Add(footer);
            Controls.Add(header);

            if (current != null) _list.AddRange(current.Select(g => g.Clone()));
            if (start != null) _opts.SetOptions(start);
            Refill();
            KeyDown += (s, e) => { if (e.KeyCode == Keys.Delete && _groups.Focused) { DeleteSelected(); e.Handled = true; } };
            Shown += (s, e) => _pages.Focus();
        }

        private PrintOptions ReadEditor()
        {
            string err = PageRange.Validate(_pages.Text);
            if (err != null)
            {
                MessageBox.Show(this, err, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _pages.Focus();
                return null;
            }
            var o = _opts.GetOptions(this, Text);
            if (o == null) return null;
            o.Pages = PageRange.Normalize(_pages.Text);
            return o;
        }

        private void AddGroup()
        {
            var o = ReadEditor();
            if (o == null) return;
            _list.Add(o);
            Refill(_list.Count - 1, false);
            _pages.Text = "";
            _pages.Focus();
        }

        private void UpdateSelected()
        {
            int i = Selected;
            if (i < 0) return;
            var o = ReadEditor();
            if (o == null) return;
            _list[i] = o;
            Refill(i, false);
        }

        private void DeleteSelected()
        {
            int i = Selected;
            if (i < 0) return;
            _list.RemoveAt(i);
            Refill(Math.Min(i, _list.Count - 1), false);
        }

        private void MoveGroup(int d)
        {
            int i = Selected, j = i + d;
            if (i < 0 || j < 0 || j >= _list.Count) return;
            var t = _list[i]; _list[i] = _list[j]; _list[j] = t;
            Refill(j, false);
        }

        private int Selected => _groups.SelectedIndices.Count > 0 ? _groups.SelectedIndices[0] : -1;

        private bool _filling;

        private void Refill(int select = -1, bool load = true)
        {
            _filling = true;
            _groups.BeginUpdate();
            _groups.Items.Clear();
            for (int i = 0; i < _list.Count; i++)
            {
                var g = _list[i];
                _groups.Items.Add(new ListViewItem(new[]
                {
                    (i + 1).ToString(), g.Pages, g.Settings?.PrinterName ?? "", g.PaperText, g.ScaleText, g.DuplexText,
                    g.Settings?.Copies.ToString() ?? "1", g.Gray ? "Đen trắng" : "Màu", g.AsImage ? "Ảnh" : "Chuẩn"
                }));
            }
            Ui.Stripe(_groups);
            _groups.EndUpdate();
            if (select >= 0 && select < _groups.Items.Count) _groups.Items[select].Selected = true;
            _filling = false;
            if (load) OnSelect();
            _groupsTitle.Text = _list.Count == 0 ? "Các nhóm in (chưa có)" : $"Các nhóm in ({_list.Count})";
            UpdateButtons();
        }

        private void OnSelect()
        {
            UpdateButtons();
            if (_filling) return;
            int i = Selected;
            if (i < 0) return;
            _pages.Text = PageRange.IsAll(_list[i].Pages) ? "" : _list[i].Pages;
            _opts.SetOptions(_list[i]);
        }

        private void UpdateButtons()
        {
            int i = Selected;
            _update.Enabled = _del.Enabled = i >= 0;
            _up.Enabled = i > 0;
            _down.Enabled = i >= 0 && i < _list.Count - 1;
        }

        private void Confirm()
        {
            if (_list.Count == 0)
            {
                // Nothing added yet: the editor itself becomes the only group.
                var o = ReadEditor();
                if (o == null) return;
                _list.Add(o);
            }
            DialogResult = DialogResult.OK;
        }
    }
}
