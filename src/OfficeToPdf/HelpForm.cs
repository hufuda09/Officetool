using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>
    /// Start screen ("Giới thiệu & Hướng dẫn"): brand header, sidebar with the features, guide pages as cards
    /// on the right, status bar with the page's main action.
    /// </summary>
    internal sealed class HelpForm : Form
    {
        private readonly WebBrowser _web = new WebBrowser();
        private readonly NavPanel _nav;
        private readonly StatusLabel _status = new StatusLabel();
        private readonly RoundButton _action = new RoundButton("", true);
        private readonly string _version;

        internal static readonly NavItem[] Pages =
        {
            new NavItem(NavIcon.Home, "Tổng quan", "Tất cả chức năng", null, null),
            new NavItem(NavIcon.Ribbon, "Trong Word / Excel", "Nút PDF nhanh trên ribbon", null, null),
            new NavItem(NavIcon.Convert, "Chuyển sang PDF", "Chuột phải file, cả thư mục", "Chọn file để chuyển...", "--pick"),
            new NavItem(NavIcon.Combine, "Gộp PDF", "Nhiều file thành 1, có bookmark", "Mở Gộp PDF...", "--combine"),
            new NavItem(NavIcon.Print, "In PDF", "Chọn trang, khổ giấy, in tùy biến", "Mở In PDF...", "--print"),
            new NavItem(NavIcon.Printer, "Hufuda Printer", "Máy in ảo ra file PDF", "Cài lại máy in ảo...", "--install-printer"),
            new NavItem(NavIcon.Help, "Lưu ý & sự cố", "Khi không chạy như mong đợi", null, null),
            new NavItem(NavIcon.Info, "Giới thiệu", "Phiên bản, góp ý", null, null),
        };

        public HelpForm()
        {
            _version = Ui.Version;
            Ui.StyleForm(this, "Office Pi " + _version + " - Giới thiệu & Hướng dẫn", 980, 790);
            MinimumSize = new Size(Ui.S(760), Ui.S(520));
            try
            {
                int maxH = Screen.PrimaryScreen.WorkingArea.Height - (Height - ClientSize.Height) - Ui.S(20);
                if (ClientSize.Height > maxH) ClientSize = new Size(ClientSize.Width, Math.Max(Ui.S(520), maxH));
            }
            catch { }
            int W = ClientSize.Width;
            int S(int v) => Ui.S(v);

            var header = new HeaderPanel("Office Pi", "Chuyển, gộp và in PDF chỉ với chuột phải · Máy in ảo Hufuda Printer") { Width = W };
            header.UseCustomChrome(this);

            _nav = new NavPanel(Pages) { Dock = DockStyle.Left, Width = S(256) };
            _nav.SelectedChanged += (s, e) => ShowPage(_nav.Selected);

            var footer = new FooterPanel { Width = W };
            _status.SetBounds(S(20), S(17), W - S(300), S(36));
            _status.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _action.SetBounds(W - S(20) - S(220), S(17), S(220), S(36));
            _action.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _action.Click += (s, e) =>
            {
                var a = Pages[_nav.Selected].Arg;
                if (a == null) return;
                if (a.StartsWith("http", StringComparison.OrdinalIgnoreCase))
                    try { Process.Start(new ProcessStartInfo(a) { UseShellExecute = true }); } catch { }
                else Launch(a);
            };
            footer.Controls.AddRange(new Control[] { _status, _action });

            _web.Dock = DockStyle.Fill;
            _web.AllowWebBrowserDrop = false;
            _web.IsWebBrowserContextMenuEnabled = false;
            _web.WebBrowserShortcutsEnabled = true;
            _web.ScriptErrorsSuppressed = true;
            _web.Navigating += OnNavigating;

            Controls.Add(_web);
            Controls.Add(_nav);
            Controls.Add(footer);
            Controls.Add(header);

            bool printer = false;
            try { printer = VirtualPrinter.IsInstalled(); } catch { }
            _status.Text = "Sẵn sàng · " + (printer ? "Hufuda Printer đã cài" : "Hufuda Printer chưa cài");
            _status.Dot = printer ? Ui.Ok : Ui.Warn;
            ShowPage(0);
        }

        private void ShowPage(int i)
        {
            var p = Pages[i];
            _action.Visible = p.Action != null;
            if (p.Action != null) _action.Text = p.Action;
            _web.DocumentText = PageHtml(i, _version);
        }

        private static void Launch(string arg)
        {
            try { Process.Start(Application.ExecutablePath, arg); } catch { }
        }

        private void OnNavigating(object sender, WebBrowserNavigatingEventArgs e)
        {
            var url = e.Url.ToString();
            if (url.StartsWith("about:", StringComparison.OrdinalIgnoreCase)) return;
            e.Cancel = true;
            if (url.StartsWith("app:send-feedback", StringComparison.OrdinalIgnoreCase))
                SendFeedback();
            else if (url.StartsWith("app:", StringComparison.OrdinalIgnoreCase))
                Launch("--" + url.Substring(4).Trim('/'));
            else if (url.StartsWith("http", StringComparison.OrdinalIgnoreCase) || url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase))
                try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
        }

        private bool _sending;

        /// <summary>Reads the text area and posts it to the author's form in the background.</summary>
        private void SendFeedback()
        {
            if (_sending) return;
            var doc = _web.Document;
            var box = doc?.GetElementById("fb");
            string text = box?.GetAttribute("value") ?? "";
            if (string.IsNullOrWhiteSpace(text)) { Note("Anh chị nhập nội dung góp ý trước khi gửi nhé.", "#E08A00"); box?.Focus(); return; }
            _sending = true;
            Note("Đang gửi...", "#6B7788");
            _status.Text = "Đang gửi góp ý...";
            _status.Dot = Ui.Warn;
            var t = new System.Threading.Thread(() =>
            {
                Exception err = null;
                try { Feedback.Send(text); } catch (Exception ex) { err = ex; }
                try
                {
                    BeginInvoke((Action)(() =>
                    {
                        _sending = false;
                        if (err == null)
                        {
                            var b = _web.Document?.GetElementById("fb");
                            if (b != null) b.SetAttribute("value", "");
                            Note("✓ Đã gửi. Cảm ơn anh chị đã góp ý!", "#1F9D55");
                            _status.Text = "Đã gửi góp ý";
                            _status.Dot = Ui.Ok;
                        }
                        else
                        {
                            Note("✘ Chưa gửi được. Kiểm tra mạng rồi bấm gửi lại.", "#D64545");
                            _status.Text = "Gửi góp ý không thành công";
                            _status.Dot = Ui.Error;
                            ErrorBox.Show(this, "Gửi góp ý", err.Message +
                                "\r\n\r\nNội dung góp ý vẫn còn trong ô nhập. Có thể gửi lại sau, hoặc gửi email tới " + Feedback.Mail + ".", err);
                        }
                    }));
                }
                catch (InvalidOperationException) { }
            }) { IsBackground = true, Name = "feedback" };
            t.Start();
        }

        private void Note(string text, string color)
        {
            var n = _web.Document?.GetElementById("fbmsg");
            if (n == null) return;
            n.InnerText = text;
            n.Style = "color:" + color;
        }

        internal static string PageHtml(int i, string version)
        {
            var p = Pages[i];
            string body = i < Sections.Length ? Sections[i]
                : About.Replace("{VER}", version).Replace("{BUILD}", Ui.BuildDate.ToString("dd/MM/yyyy"));
            return "<!DOCTYPE html><html><head><meta charset='utf-8'><meta http-equiv='X-UA-Compatible' content='IE=edge'><style>" + Css +
                   "</style></head><body><div class='ph'><h1>" + p.Title + "</h1><p>" + (p.Icon == NavIcon.Info ? "Phiên bản, tác giả Hufuda, góp ý" : p.Sub) + "</p></div><div class='wrap'><div class='card'>" +
                   body + "</div></div></body></html>";
        }

        private const string Css = @"
 body { font-family: 'Segoe UI', system-ui, Arial, sans-serif; font-size: 14px; line-height: 1.5; color: #1B1F24; margin: 0; background: #F3F7FD; }
 .hero { background-color: #EEF4FF; background-image: linear-gradient(90deg, #ECF2FF, #F3FBFD); padding: 20px 26px; border-bottom: 1px solid #DFE7F3; }
 .hero table.brand { width: 100%; margin: 0; border: 0; }
 .hero table.brand td { border: 0; padding: 0; vertical-align: middle; }
 .hero td.logo { width: 82px; }
 .hero .name { font-size: 24px; font-weight: 800; letter-spacing: 3px; color: #1E3A8A; }
 .hero .slogan { font-size: 14px; color: #6B7788; margin-top: 2px; }
 .hero td.meta { text-align: right; white-space: nowrap; }
 .pill { display: inline-block; background: #fff; border: 1px solid #DBEAFE; color: #2563EB; font-weight: 700; font-size: 12px; padding: 3px 12px; border-radius: 14px; }
 .about { font-size: 12px; color: #6B7788; margin-top: 6px; }
 .wrap { padding: 4px 26px 22px; }
 .ph { padding: 20px 26px 2px; }
 .ph h1 { margin: 0; font-size: 21px; font-weight: 700; color: #1E3A8A; }
 .ph p { margin: 2px 0 0; color: #6B7788; }
 .about td.k { width: 150px; }
 .card { background: #fff; border: 1px solid #E3E8F0; border-radius: 14px; padding: 14px 20px 14px; margin: 16px 0; box-shadow: 0 2px 6px rgba(30,58,138,.08); }
 h2 { font-size: 16px; font-weight: 600; color: #2563EB; margin: 14px 0 6px; }
 table { border-collapse: collapse; width: 100%; margin: 8px 0; }
 th, td { border: 1px solid #E3E8F0; padding: 8px 10px; vertical-align: top; text-align: left; }
 tr:nth-child(even) td { background: #F6F9FE; }
 th { background: #EAF2FF; color: #1E3A8A; font-weight: 600; }
 td.k { white-space: nowrap; font-weight: 600; width: 190px; }
 ol, ul { margin: 6px 0; padding-left: 22px; }
 li { margin: 3px 0; }
 .kbd { border-radius: 10px; padding: 1px 8px; background: #EAF2FF; color: #2563EB; font-size: 12px; font-weight: 600; }
 .tip { background: #EAF2FF; border-left: 4px solid #3B82F6; border-radius: 8px; padding: 8px 12px; margin: 10px 0; }
 .btn { display: inline-block; background: #3B82F6; color: #fff; text-decoration: none; padding: 6px 18px; border-radius: 18px; font-weight: 600; font-size: 13px; }
 a { color: #2563EB; }
 .card h2:first-child { margin-top: 0; }
 textarea { width: 100%; box-sizing: border-box; border: 1px solid #D6DCE4; border-radius: 10px; padding: 10px 12px; font: 14px 'Segoe UI', Arial, sans-serif; color: #1B1F24; resize: vertical; margin: 4px 0 10px; }
 textarea:focus { border-color: #3B82F6; outline: none; }
 .fbrow { margin-bottom: 4px; }
 .fbrow .btn { padding: 7px 22px; font-size: 14px; }
 .fbnote { margin-left: 14px; font-size: 12px; color: #6B7788; }
 .btn2 { display: inline-block; background: #fff; color: #1E3A8A; border: 1px solid #D6DCE4; text-decoration: none; padding: 5px 18px; border-radius: 8px; font-weight: 600; font-size: 13px; }
 .muted { color: #6B7788; font-size: 12px; }
";

        private static readonly string About = @"<table class='about'><tr><td class='k'>Phần mềm</td><td><b>Office Pi</b> (tên cũ: Office to PDF)</td></tr><tr><td class='k'>Phiên bản</td><td>{VER}</td></tr><tr><td class='k'>Ngày build</td><td>{BUILD}</td></tr><tr><td class='k'>Tác giả</td><td><b>Hufuda</b></td></tr><tr><td class='k'>Yêu cầu</td><td>Windows 10/11, Microsoft Office 2010 trở lên (để chuyển Word/Excel)</td></tr></table><div class='tip'>Có lỗi: chụp màn hình hộp thoại lỗi gửi Claude, hoặc bấm <b>Copy chi tiết</b> rồi dán vào khung chat. File log <i>OfficeToPdf.log</i> nằm cạnh file chương trình.</div></div><div class='card'><h2>Góp ý</h2><textarea id='fb' rows='4' placeholder='Viết góp ý ở đây...'></textarea><div class='fbrow'><a class='btn' id='fbsend' href='app:send-feedback'>Gửi góp ý</a><span id='fbmsg' class='fbnote'>Lỗi, ý tưởng, chức năng cần thêm... gửi thẳng cho tác giả.</span></div>";

        private static readonly string[] Sections =
        {
            @"<table>
<tr><th>Chức năng</th><th>Dùng ở đâu</th><th>Làm gì</th></tr>
<tr><td class='k'>Xuất PDF trong Word/Excel</td><td>Tab <b>Home</b> → nhóm <b>PDF nhanh</b></td><td>Lưu tài liệu đang mở thành PDF ngay cạnh file gốc.</td></tr>
<tr><td class='k'>Convert to PDF</td><td>Chuột phải file Word/Excel (chọn nhiều file được)</td><td>Chuyển hàng loạt file sang PDF, cùng tên, cùng thư mục.</td></tr>
<tr><td class='k'>Chuyển cả thư mục</td><td>Chuột phải thư mục → <b>Convert Word/Excel in folder to PDF</b></td><td>Chuyển mọi file Word/Excel trong thư mục (không gồm thư mục con).</td></tr>
<tr><td class='k'>Combine PDF</td><td>Chọn nhiều file PDF/Word/Excel → chuột phải</td><td>Gộp thành 1 file PDF, sắp xếp thứ tự bằng kéo thả.</td></tr>
<tr><td class='k'>Máy in ảo Hufuda Printer</td><td>Lệnh <b>In</b> (Ctrl+P) trong bất kỳ phần mềm nào</td><td>In ra file PDF: chọn máy in <b>Hufuda Printer</b>, đặt tên và nơi lưu.</td></tr>
<tr><td class='k'>Print PDF</td><td>Chọn nhiều file PDF/Word/Excel → chuột phải</td><td>In hàng loạt theo thứ tự, chọn máy in, khổ giấy, tỉ lệ, số bản, 2 mặt.</td></tr>
</table>
<div class='tip'>Windows 11: các mục chuột phải nằm trong <b>Show more options</b> (hoặc giữ <span class='kbd'>Shift</span> khi chuột phải).</div>",
            @"<ul>
<li><b>Word</b>: <b>Xuất PDF</b> lưu cạnh file gốc, cùng tên · <b>Lưu PDF ở...</b> chọn nơi lưu.</li>
<li><b>Excel</b>: <b>PDF cả file</b> (tất cả sheet thành 1 PDF) · <b>PDF sheet này</b> (chỉ sheet đang mở) · <b>Lưu PDF ở...</b>.</li>
<li>Xuất xong sẽ hỏi có mở file PDF không. Tài liệu chưa lưu thì chương trình hỏi nơi lưu.</li>
<li>Nút <b>Hướng dẫn</b> mở lại bảng này.</li>
<li>Excel in theo vùng in (Print Area) và thiết lập trang (Page Layout) của từng sheet.</li>
</ul>",
            @"<ol>
<li>Chọn một hoặc nhiều file <i>.doc, .docx, .rtf, .odt, .xls, .xlsx, .xlsm, .xlsb, .ods</i>.</li>
<li>Chuột phải → <b>Convert to PDF</b>. Cửa sổ tiến trình hiện kết quả từng file.</li>
<li>PDF được lưu cạnh file gốc, cùng tên (ghi đè nếu đã có). Nhấp đúp vào dòng để mở PDF, nút <b>Mở thư mục</b> để xem file.</li>
</ol>
<p><a class='btn' href='app:pick'>Chọn file để chuyển...</a></p>",
            @"<ol>
<li>Chọn nhiều file PDF (có thể lẫn Word/Excel) → chuột phải → <b>Combine PDF</b>.</li>
<li>Sắp xếp thứ tự: <b>kéo thả</b> dòng lên/xuống, hoặc nút <b>▲ Lên / ▼ Xuống</b> (<span class='kbd'>Ctrl</span>+<span class='kbd'>↑</span>/<span class='kbd'>↓</span>), <b>Sắp xếp A→Z</b>.</li>
<li>Thêm file: kéo từ Explorer vào bảng hoặc nút <b>Thêm file...</b>; bỏ file: phím <span class='kbd'>Delete</span>.</li>
<li>Đặt tên file lưu (mặc định <i>Combined.pdf</i> cạnh file đầu tiên) → <b>Gộp PDF</b>.</li>
</ol>
<p>File Word/Excel được tự chuyển sang PDF trước khi gộp. Mỗi file gốc thành một <b>bookmark</b> trong PDF kết quả.</p>
<p><a class='btn' href='app:combine'>Mở Gộp PDF...</a></p>",
            @"<ol>
<li>Chọn file PDF/Word/Excel → chuột phải → <b>Print PDF</b>.</li>
<li>Kéo thả để sắp xếp thứ tự in, rồi chọn các tùy chọn:</li>
</ol>
<table>
<tr><td class='k'>Máy in</td><td>Danh sách máy in đã cài; nút <b>Tùy chọn...</b> mở hộp thoại máy in của Windows (khay giấy, chất lượng...).</td></tr>
<tr><td class='k'>Trang in</td><td>Mặc định in <b>tất cả</b>. Chọn file rồi bấm <b>Chọn trang in...</b> (hoặc nhấp đúp, phím <span class='kbd'>F2</span>) và gõ ví dụ <b>1-3, 5, 8-10</b> hoặc <b>4-</b> (từ trang 4 đến hết). Mỗi file có thể chọn trang riêng; chọn nhiều file cùng lúc để áp dụng chung.</td></tr>
<tr><td class='k'>Khổ giấy</td><td><b>Tự động</b>: in ra khổ giấy trùng với trang PDF (bản vẽ A3 → giấy A3). <b>A4 / A3</b>: ép tất cả trang in ra khổ đó.</td></tr>
<tr><td class='k'>Tỉ lệ</td><td><b>Fit to printer margins</b>: thu/phóng vừa vùng in (nên dùng). <b>None</b>: giữ nguyên 100%, căn giữa tờ giấy; phần vượt khổ giấy bị cắt.</td></tr>
<tr><td class='k'>Số bản · In 2 mặt</td><td>Số bản in mỗi file; 2 mặt lật cạnh dài/ngắn (nếu máy in hỗ trợ).</td></tr>
<tr><td class='k'>In đen trắng</td><td>Chuyển trang sang thang xám trước khi in.</td></tr>
<tr><td class='k'>Chế độ in</td><td><b>Chuẩn</b>: chữ và nét in sắc nét (nên dùng). <b>Dạng ảnh</b>: in mỗi trang như một tấm ảnh, dùng khi máy in nào đó in sai.</td></tr>
<tr><td class='k'>In file tùy biến</td><td>Chọn 1 file → <b>In file tùy biến...</b>. Gõ trang cần in, chọn tùy chọn riêng rồi bấm <b>Thêm tùy chọn</b>; lặp lại cho từng nhóm (ví dụ trang 1-2 khổ A3 màu, trang 3- khổ A4 đen trắng 2 mặt). Bấm OK, cột Trang in hiện <b>In tùy biến</b>. Mỗi nhóm in thành một lệnh in riêng.</td></tr>
</table>
<p>Trang ngang/dọc được xoay tự động. Mỗi file là một lệnh in riêng nên in 2 mặt không bị dính trang giữa các file. Không cần mở Acrobat/Foxit. In xong cửa sổ vẫn mở để in tiếp.</p>
<div class='tip'>Ví dụ: in bản vẽ A3 thu nhỏ ra giấy A4 → chọn <b>A4</b> + <b>Fit</b>. In đúng tỉ lệ bản vẽ → chọn khổ đúng + <b>None</b>.</div>
<p><a class='btn' href='app:print'>Mở In PDF...</a></p>",
            @"<ol>
<li>Trong bất kỳ phần mềm nào (Word, Excel, AutoCAD, trình duyệt, phần mềm kế toán...) bấm <b>In</b> / <span class='kbd'>Ctrl</span>+<span class='kbd'>P</span>.</li>
<li>Chọn máy in <b>Hufuda Printer</b> → chỉnh khổ giấy, hướng giấy như máy in thường → <b>In</b>.</li>
<li>Bảng <b>Lưu PDF</b> hiện ra: tên file tự lấy theo tên tài liệu, chọn thư mục (nhớ thư mục lần trước), tích <b>Mở file PDF sau khi lưu</b> nếu muốn → <b>Lưu PDF</b>.</li>
</ol>
<p>Bản vẽ AutoCAD, Revit... ra PDF giữ nguyên <b>nét vector</b> (phóng to không vỡ), chữ vẫn chọn/tìm được. Hufuda Printer dùng driver PostScript của Windows và Ghostscript để tạo PDF; có các khổ A4, A3, A2, A1.</p>
<p>Biểu tượng PDF ở khay hệ thống (góc phải thanh Taskbar) cho biết Hufuda Printer đang chạy; chuột phải vào đó để mở file vừa lưu hoặc cài lại máy in.</p>
<div class='tip'>Không thấy bảng Lưu PDF sau khi in? Mở <b>Office Pi</b> từ Start menu một lần, hoặc đăng xuất/đăng nhập lại Windows. Nếu không có máy in Hufuda Printer: bấm nút dưới đây (cần quyền Administrator).</div>
<p><a class='btn' href='app:install-printer'>Cài / cài lại máy in ảo...</a></p>",
            @"<ul>
<li>Cần <b>Microsoft Office</b> (2010 trở lên) để chuyển Word/Excel; WPS Office không hỗ trợ. In PDF cần Windows 10/11.</li>
<li>File có mật khẩu: mở file và dùng nút trong Word/Excel.</li>
<li>Báo “File PDF đang được mở”: đóng file PDF đó trong trình đọc rồi làm lại.</li>
<li>Không thấy nhóm <b>PDF nhanh</b>: Word/Excel → <i>File → Options → Add-ins</i> → <i>Manage: COM Add-ins → Go...</i> → tích <b>Office Pi</b>.</li>
<li>Gỡ cài đặt: <i>Settings → Apps → Office Pi → Uninstall</i>.</li>
</ul>"
        };
    }

    internal enum NavIcon { Home, Ribbon, Convert, Combine, Print, Printer, Help, Info }

    internal sealed class NavItem
    {
        public readonly NavIcon Icon; public readonly string Title, Sub, Action, Arg;
        public NavItem(NavIcon icon, string title, string sub, string action, string arg)
        { Icon = icon; Title = title; Sub = sub; Action = action; Arg = arg; }
    }

    /// <summary>Left sidebar: two-line items with outline icons, selected item tinted with a blue bar; brand block at the bottom.</summary>
    internal sealed class NavPanel : Control
    {
        private readonly NavItem[] _items;
        private int _selected, _hover = -1;
        public event EventHandler SelectedChanged;
        public int Selected { get => _selected; set { if (value != _selected) { _selected = value; Invalidate(); SelectedChanged?.Invoke(this, EventArgs.Empty); } } }

        private int ItemH => Ui.S(56);
        private int Top0 => Ui.S(14);

        public NavPanel(NavItem[] items)
        {
            _items = items;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.Selectable, true);
            BackColor = Color.White;
            Cursor = Cursors.Hand;
            TabStop = true;
        }

        private int HitTest(Point p)
        {
            int i = (p.Y - Top0) / ItemH;
            return p.Y >= Top0 && i >= 0 && i < _items.Length ? i : -1;
        }

        protected override void OnMouseMove(MouseEventArgs e) { int h = HitTest(e.Location); if (h != _hover) { _hover = h; Invalidate(); } base.OnMouseMove(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = -1; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnMouseDown(MouseEventArgs e) { int h = HitTest(e.Location); if (h >= 0) Selected = h; Focus(); base.OnMouseDown(e); }
        protected override bool IsInputKey(Keys k) => k == Keys.Up || k == Keys.Down || base.IsInputKey(k);
        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Down) Selected = Math.Min(_items.Length - 1, _selected + 1);
            else if (e.KeyCode == Keys.Up) Selected = Math.Max(0, _selected - 1);
            base.OnKeyDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.Clear(BackColor);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            int S(int v) => Ui.S(v);
            using (var line = new Pen(Color.FromArgb(0xE3, 0xE8, 0xF0))) g.DrawLine(line, Width - 1, 0, Width - 1, Height);

            using (var fTitle = new Font(Ui.FontName, 10.5f, FontStyle.Bold))
            using (var fSub = new Font(Ui.FontName, 8.75f))
            for (int i = 0; i < _items.Length; i++)
            {
                var it = _items[i];
                var r = new RectangleF(S(12), Top0 + i * ItemH + S(3), Width - S(26), ItemH - S(6));
                if (i == _selected || i == _hover)
                    using (var path = Ui.Round(r, S(10)))
                    using (var b = new SolidBrush(i == _selected ? Ui.AccentSoft : Color.FromArgb(0xF5, 0xF8, 0xFD)))
                        g.FillPath(b, path);
                if (i == _selected)
                    using (var bar = Ui.Round(new RectangleF(r.X, r.Y + S(12), S(4), r.Height - S(24)), S(2)))
                    using (var bb = new SolidBrush(Ui.Blue))
                        g.FillPath(bb, bar);
                var ic = new RectangleF(r.X + S(16), r.Y + (r.Height - S(24)) / 2, S(24), S(24));
                Icons.Draw(g, it.Icon, ic, i == _selected ? Ui.Blue : Color.FromArgb(0x3B, 0x6E, 0xD8));
                int tx = (int)(r.X + S(54));
                TextRenderer.DrawText(g, it.Title, fTitle, new Rectangle(tx, (int)r.Y + S(9), (int)r.Right - tx, S(22)),
                    i == _selected ? Ui.Navy : Ui.Text, TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
                TextRenderer.DrawText(g, it.Sub, fSub, new Rectangle(tx, (int)r.Y + S(30), (int)r.Right - tx, S(18)),
                    Ui.Muted, TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
            }

            // brand block at the bottom (only when there is room)
            int bottomTop = Height - S(150);
            if (bottomTop > Top0 + _items.Length * ItemH + S(10))
            {
                float lx = (Width - S(56)) / 2f;
                Ui.DrawLogo(g, new RectangleF(lx, bottomTop, S(56), S(56)));
                using (var amber = new SolidBrush(Ui.Amber))
                    g.FillRectangle(amber, (Width - S(28)) / 2f, bottomTop + S(66), S(28), S(3));
                using (var fName = new Font(Ui.FontName, 11.5f, FontStyle.Bold))
                    TextRenderer.DrawText(g, "Office Pi", fName, new Rectangle(0, bottomTop + S(74), Width, S(24)), Ui.Navy,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.SingleLine);
                using (var fTag = new Font(Ui.FontName, 8.75f, FontStyle.Italic))
                    TextRenderer.DrawText(g, "Word, Excel ra PDF chỉ với một cú chuột phải", fTag,
                        new Rectangle(S(8), bottomTop + S(98), Width - S(16), S(36)), Ui.Muted,
                        TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak);
            }
        }
    }

    /// <summary>Outline icons (1.5 px strokes, Fluent-like) drawn with GDI+, so they need no icon font.</summary>
    internal static class Icons
    {
        public static void Draw(Graphics g, NavIcon icon, RectangleF r, Color c)
        {
            float k = r.Width / 24f;
            PointF P(float x, float y) => new PointF(r.X + x * k, r.Y + y * k);
            RectangleF R(float x, float y, float w, float h) => new RectangleF(r.X + x * k, r.Y + y * k, w * k, h * k);
            using (var pen = new Pen(c, Math.Max(1.5f, 1.6f * k)) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                switch (icon)
                {
                    case NavIcon.Home:
                        g.DrawLines(pen, new[] { P(3, 11), P(12, 3.5f), P(21, 11) });
                        g.DrawLines(pen, new[] { P(5.5f, 9.5f), P(5.5f, 20.5f), P(18.5f, 20.5f), P(18.5f, 9.5f) });
                        g.DrawLines(pen, new[] { P(10, 20.5f), P(10, 14.5f), P(14, 14.5f), P(14, 20.5f) });
                        break;
                    case NavIcon.Ribbon:
                        using (var p = Ui.Round(R(3, 4, 18, 16), 2.5f * k)) g.DrawPath(pen, p);
                        g.DrawLine(pen, P(3, 9), P(21, 9));
                        g.DrawLine(pen, P(7, 13), P(17, 13));
                        g.DrawLine(pen, P(7, 16.5f), P(13, 16.5f));
                        break;
                    case NavIcon.Convert:
                        g.DrawLines(pen, new[] { P(14, 3), P(6.5f, 3), P(5, 4.5f), P(5, 19.5f), P(6.5f, 21), P(17.5f, 21), P(19, 19.5f), P(19, 8), P(14, 3) });
                        g.DrawLines(pen, new[] { P(14, 3), P(14, 8), P(19, 8) });
                        g.DrawLine(pen, P(12, 10.5f), P(12, 17));
                        g.DrawLines(pen, new[] { P(9.5f, 14.5f), P(12, 17), P(14.5f, 14.5f) });
                        break;
                    case NavIcon.Combine:
                        using (var p = Ui.Round(R(3, 3, 11, 13), 2 * k)) g.DrawPath(pen, p);
                        using (var p = Ui.Round(R(10, 8, 11, 13), 2 * k)) g.DrawPath(pen, p);
                        g.DrawLine(pen, P(13, 14.5f), P(18, 14.5f));
                        g.DrawLine(pen, P(15.5f, 12), P(15.5f, 17));
                        break;
                    case NavIcon.Print:
                        g.DrawLines(pen, new[] { P(7, 8), P(7, 3), P(17, 3), P(17, 8) });
                        using (var p = Ui.Round(R(3, 8, 18, 9), 2 * k)) g.DrawPath(pen, p);
                        using (var p = Ui.Round(R(7, 13.5f, 10, 7.5f), 1 * k)) g.DrawPath(pen, p);
                        g.DrawLine(pen, P(17.5f, 11), P(18, 11));
                        break;
                    case NavIcon.Printer:
                        g.DrawLines(pen, new[] { P(6, 9), P(6, 3), P(15, 3), P(18, 6), P(18, 9) });
                        using (var p = Ui.Round(R(3, 9, 18, 8), 2 * k)) g.DrawPath(pen, p);
                        g.DrawLine(pen, P(12, 12), P(12, 21));
                        g.DrawLines(pen, new[] { P(9, 18), P(12, 21), P(15, 18) });
                        break;
                    case NavIcon.Help:
                        g.DrawEllipse(pen, R(3, 3, 18, 18));
                        g.DrawLine(pen, P(12, 7.5f), P(12, 13));
                        g.DrawLine(pen, P(12, 16.5f), P(12, 16.6f));
                        break;
                    case NavIcon.Info:
                        g.DrawEllipse(pen, R(3, 3, 18, 18));
                        g.DrawLine(pen, P(12, 11), P(12, 16.5f));
                        g.DrawLine(pen, P(12, 7.5f), P(12, 7.6f));
                        break;
                }
            }
        }
    }
}
