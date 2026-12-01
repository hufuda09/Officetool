using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace OfficeToPdf
{
    /// <summary>"Giới thiệu & Hướng dẫn" window. Also the start screen when the app is opened from the Start menu.</summary>
    internal sealed class HelpForm : Form
    {
        private readonly WebBrowser _web = new WebBrowser();

        public HelpForm()
        {
            string version = typeof(HelpForm).Assembly.GetName().Version.ToString(3);
            Text = "Office to PDF " + version + " - Giới thiệu & Hướng dẫn";
            Font = new Font("Segoe UI", 9f);
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(820, 680);
            MinimumSize = new Size(600, 480);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var bottom = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = 50,
                FlowDirection = FlowDirection.RightToLeft,
                Padding = new Padding(8, 8, 8, 8),
                BackColor = SystemColors.Control
            };
            bottom.Controls.Add(MakeButton("Đóng", (s, e) => Close()));
            bottom.Controls.Add(MakeButton("In PDF...", (s, e) => Launch("--print")));
            bottom.Controls.Add(MakeButton("Gộp PDF...", (s, e) => Launch("--combine")));
            bottom.Controls.Add(MakeButton("Chuyển sang PDF...", (s, e) => Launch("--pick"), 140));

            _web.Dock = DockStyle.Fill;
            _web.AllowWebBrowserDrop = false;
            _web.IsWebBrowserContextMenuEnabled = false;
            _web.WebBrowserShortcutsEnabled = true;
            _web.ScriptErrorsSuppressed = true;
            _web.Navigating += OnNavigating;
            _web.DocumentText = Html(version);

            Controls.Add(_web);
            Controls.Add(bottom);
        }

        private static Button MakeButton(string text, EventHandler click, int width = 110)
        {
            var b = new Button { Text = text, Width = width, Height = 32, Margin = new Padding(6, 0, 0, 0) };
            b.Click += click;
            return b;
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
            if (url.StartsWith("app:", StringComparison.OrdinalIgnoreCase))
                Launch("--" + url.Substring(4).Trim('/'));
            else if (url.StartsWith("http", StringComparison.OrdinalIgnoreCase))
                try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
        }

        private static string Html(string version) => @"<!DOCTYPE html>
<html><head><meta charset='utf-8'><meta http-equiv='X-UA-Compatible' content='IE=edge'>
<style>
 body { font-family: 'Segoe UI', Arial, sans-serif; font-size: 14px; color: #222; margin: 0; background: #fff; }
 .hero { background: #d32f2f; color: #fff; padding: 18px 26px; }
 .hero h1 { margin: 0; font-size: 24px; font-weight: 600; }
 .hero p { margin: 6px 0 0; font-size: 14px; }
 .wrap { padding: 8px 26px 20px; }
 h2 { font-size: 17px; color: #b71c1c; margin: 22px 0 6px; border-bottom: 1px solid #eee; padding-bottom: 4px; }
 table { border-collapse: collapse; width: 100%; margin: 8px 0; }
 th, td { border: 1px solid #ddd; padding: 7px 9px; vertical-align: top; text-align: left; }
 th { background: #f6f6f6; font-weight: 600; }
 td.k { white-space: nowrap; font-weight: 600; width: 190px; }
 ol, ul { margin: 6px 0; padding-left: 22px; }
 li { margin: 3px 0; }
 .kbd { border: 1px solid #bbb; border-radius: 3px; padding: 0 4px; background: #fafafa; font-size: 12px; }
 .tip { background: #fff8e1; border-left: 4px solid #ffb300; padding: 8px 12px; margin: 10px 0; }
 .btn { display: inline-block; background: #d32f2f; color: #fff; text-decoration: none; padding: 4px 12px; border-radius: 3px; font-size: 13px; }
 .muted { color: #777; font-size: 12px; }
</style></head><body>
<div class='hero'><h1>Office to PDF " + version + @"</h1>
<p>Chuyển Word/Excel sang PDF, gộp nhiều PDF, in nhiều PDF chỉ với chuột phải.</p></div>
<div class='wrap'>

<h2>Tổng quan chức năng</h2>
<table>
<tr><th>Chức năng</th><th>Dùng ở đâu</th><th>Làm gì</th></tr>
<tr><td class='k'>Xuất PDF trong Word/Excel</td><td>Tab <b>Home</b> → nhóm <b>PDF nhanh</b></td><td>Lưu tài liệu đang mở thành PDF ngay cạnh file gốc.</td></tr>
<tr><td class='k'>Convert to PDF</td><td>Chuột phải file Word/Excel (chọn nhiều file được)</td><td>Chuyển hàng loạt file sang PDF, cùng tên, cùng thư mục.</td></tr>
<tr><td class='k'>Chuyển cả thư mục</td><td>Chuột phải thư mục → <b>Convert Word/Excel in folder to PDF</b></td><td>Chuyển mọi file Word/Excel trong thư mục (không gồm thư mục con).</td></tr>
<tr><td class='k'>Combine PDF</td><td>Chọn nhiều file PDF/Word/Excel → chuột phải</td><td>Gộp thành 1 file PDF, sắp xếp thứ tự bằng kéo thả.</td></tr>
<tr><td class='k'>Print PDF</td><td>Chọn nhiều file PDF/Word/Excel → chuột phải</td><td>In hàng loạt theo thứ tự, chọn máy in, khổ giấy, tỉ lệ, số bản, 2 mặt.</td></tr>
</table>
<div class='tip'>Windows 11: các mục chuột phải nằm trong <b>Show more options</b> (hoặc giữ <span class='kbd'>Shift</span> khi chuột phải).</div>

<h2>1. Xuất PDF ngay trong Word / Excel</h2>
<ul>
<li><b>Word</b>: <b>Xuất PDF</b> lưu cạnh file gốc, cùng tên · <b>Lưu PDF ở...</b> chọn nơi lưu.</li>
<li><b>Excel</b>: <b>PDF cả file</b> (tất cả sheet thành 1 PDF) · <b>PDF sheet này</b> (chỉ sheet đang mở) · <b>Lưu PDF ở...</b>.</li>
<li>Xuất xong sẽ hỏi có mở file PDF không. Tài liệu chưa lưu thì chương trình hỏi nơi lưu.</li>
<li>Nút <b>Hướng dẫn</b> mở lại bảng này.</li>
<li>Excel in theo vùng in (Print Area) và thiết lập trang (Page Layout) của từng sheet.</li>
</ul>

<h2>2. Convert to PDF (chuột phải)</h2>
<ol>
<li>Chọn một hoặc nhiều file <i>.doc, .docx, .rtf, .odt, .xls, .xlsx, .xlsm, .xlsb, .ods</i>.</li>
<li>Chuột phải → <b>Convert to PDF</b>. Cửa sổ tiến trình hiện kết quả từng file.</li>
<li>PDF được lưu cạnh file gốc, cùng tên (ghi đè nếu đã có). Nhấp đúp vào dòng để mở PDF, nút <b>Mở thư mục</b> để xem file.</li>
</ol>
<p><a class='btn' href='app:pick'>Chọn file để chuyển...</a></p>

<h2>3. Combine PDF – gộp nhiều file</h2>
<ol>
<li>Chọn nhiều file PDF (có thể lẫn Word/Excel) → chuột phải → <b>Combine PDF</b>.</li>
<li>Sắp xếp thứ tự: <b>kéo thả</b> dòng lên/xuống, hoặc nút <b>▲ Lên / ▼ Xuống</b> (<span class='kbd'>Ctrl</span>+<span class='kbd'>↑</span>/<span class='kbd'>↓</span>), <b>Sắp xếp A→Z</b>.</li>
<li>Thêm file: kéo từ Explorer vào bảng hoặc nút <b>Thêm file...</b>; bỏ file: phím <span class='kbd'>Delete</span>.</li>
<li>Đặt tên file lưu (mặc định <i>Combined.pdf</i> cạnh file đầu tiên) → <b>Gộp PDF</b>.</li>
</ol>
<p>File Word/Excel được tự chuyển sang PDF trước khi gộp. Mỗi file gốc thành một <b>bookmark</b> trong PDF kết quả.</p>
<p><a class='btn' href='app:combine'>Mở Gộp PDF...</a></p>

<h2>4. Print PDF – in nhiều file</h2>
<ol>
<li>Chọn file PDF/Word/Excel → chuột phải → <b>Print PDF</b>.</li>
<li>Kéo thả để sắp xếp thứ tự in, rồi chọn các tùy chọn:</li>
</ol>
<table>
<tr><td class='k'>Máy in</td><td>Danh sách máy in đã cài; nút <b>Tùy chọn...</b> mở hộp thoại máy in của Windows (khay giấy, chất lượng...).</td></tr>
<tr><td class='k'>Khổ giấy</td><td><b>Tự động</b>: in ra khổ giấy trùng với trang PDF (bản vẽ A3 → giấy A3). <b>A4 / A3</b>: ép tất cả trang in ra khổ đó.</td></tr>
<tr><td class='k'>Tỉ lệ</td><td><b>Fit to printer margins</b>: thu/phóng vừa vùng in (nên dùng). <b>None</b>: giữ nguyên 100%, căn giữa tờ giấy; phần vượt khổ giấy bị cắt.</td></tr>
<tr><td class='k'>Số bản · In 2 mặt</td><td>Số bản in mỗi file; 2 mặt lật cạnh dài/ngắn (nếu máy in hỗ trợ).</td></tr>
<tr><td class='k'>In đen trắng</td><td>Chuyển trang sang thang xám trước khi in.</td></tr>
</table>
<p>Trang ngang/dọc được xoay tự động. Mỗi file là một lệnh in riêng nên in 2 mặt không bị dính trang giữa các file. Không cần mở Acrobat/Foxit.</p>
<div class='tip'>Ví dụ: in bản vẽ A3 thu nhỏ ra giấy A4 → chọn <b>A4</b> + <b>Fit</b>. In đúng tỉ lệ bản vẽ → chọn khổ đúng + <b>None</b>.</div>
<p><a class='btn' href='app:print'>Mở In PDF...</a></p>

<h2>Lưu ý & xử lý sự cố</h2>
<ul>
<li>Cần <b>Microsoft Office</b> (2010 trở lên) để chuyển Word/Excel; WPS Office không hỗ trợ. In PDF cần Windows 10/11.</li>
<li>File có mật khẩu: mở file và dùng nút trong Word/Excel.</li>
<li>Báo “File PDF đang được mở”: đóng file PDF đó trong trình đọc rồi làm lại.</li>
<li>Không thấy nhóm <b>PDF nhanh</b>: Word/Excel → <i>File → Options → Add-ins</i> → <i>Manage: COM Add-ins → Go...</i> → tích <b>Office to PDF</b>.</li>
<li>Gỡ cài đặt: <i>Settings → Apps → Office to PDF → Uninstall</i>.</li>
</ul>
<p class='muted'>Mã nguồn: <a href='https://github.com/hufuda09/Officetool'>github.com/hufuda09/Officetool</a></p>
</div></body></html>";
    }
}
