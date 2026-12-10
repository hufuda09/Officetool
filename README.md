# Office Pi

_(Tên cũ: Office to PDF. Từ 2.2.0 đổi tên thành Office Pi; thư mục cài và tên file exe giữ nguyên để cài đè lên bản cũ.)_

Công cụ chuyển Word/Excel sang PDF nhanh cho Windows, dùng chính Microsoft Office để xuất PDF (giữ nguyên định dạng, font, bookmark theo Heading).

## Tính năng
1. **Nút trong Word và Excel**: tab **Home** có nhóm **PDF nhanh**
   - Word: `Xuất PDF` (lưu cạnh file, cùng tên) · `Lưu PDF ở...` · `Hướng dẫn`
   - Excel: `PDF cả file` · `PDF sheet này` · `Lưu PDF ở...` · `Hướng dẫn`
2. **Chuột phải file** `.doc .docx .docm .dotx .rtf .odt .xls .xlsx .xlsm .xlsb .ods` → **Convert to PDF**.
   Chọn nhiều file cùng lúc được; tất cả được chuyển bằng một phiên Word/Excel chạy ngầm. File PDF lưu cạnh file gốc, cùng tên (ghi đè nếu đã có).
3. **Chuột phải thư mục** → **Convert Word/Excel in folder to PDF** (chuyển mọi file Word/Excel trong thư mục, không gồm thư mục con).
4. **Gộp PDF**: chọn nhiều file PDF (có thể lẫn Word/Excel) → chuột phải → **Combine PDF**. Cửa sổ hiện danh sách file (mặc định xếp theo tên như Explorer):
   - Kéo thả từng dòng (hoặc nhiều dòng) lên/xuống để đổi thứ tự, hoặc dùng nút **▲ Lên / ▼ Xuống** (Ctrl+↑/↓).
   - Kéo thêm file từ Explorer vào danh sách, hoặc bấm **Thêm file...**; phím Delete để bỏ file.
   - Chọn tên file lưu (mặc định `Combined.pdf` cạnh file đầu tiên) rồi bấm **Gộp PDF**. File Word/Excel được tự chuyển sang PDF trước khi gộp; mỗi file gốc thành một bookmark trong PDF kết quả.
   - Cũng mở được từ Start menu: **Combine PDF**.
5. **In PDF**: chọn một hoặc nhiều file PDF/Word/Excel → chuột phải → **Print PDF**. Cửa sổ giống Gộp PDF:
   - Kéo thả để sắp xếp thứ tự in; chọn **máy in**, **số bản**, **in 2 mặt** (lật cạnh dài/ngắn nếu máy in hỗ trợ), **in đen trắng**; nút **Tùy chọn...** mở hộp thoại máy in của Windows (khay giấy, chất lượng...).
   - **Khổ giấy**: *Tự động* (chọn khổ giấy của máy in trùng với trang PDF, ví dụ bản vẽ A3 → giấy A3), hoặc ép in ra **A4** / **A3**.
   - **Tỉ lệ**: *Fit to printer margins* (thu/phóng vừa vùng in, mặc định) hoặc *None* (giữ nguyên 100%, căn giữa tờ giấy; phần vượt khổ giấy sẽ bị cắt).
   - In trực tiếp bằng bộ đọc PDF có sẵn của Windows 10/11, không cần mở Acrobat/Foxit. Trang được tự xoay ngang/dọc và tự chọn khổ giấy trùng với trang PDF (A3, A4...) nếu máy in có; nếu không thì thu nhỏ vừa khổ giấy.
   - Mỗi file là một lệnh in riêng (in 2 mặt không bị dính trang giữa các file). File Word/Excel được chuyển sang PDF rồi in.
   - Cũng mở được từ Start menu: **Print PDF**.
6. **Máy in ảo Hufuda Printer**: trong bất kỳ phần mềm nào bấm **In** (Ctrl+P) → chọn máy in **Hufuda Printer** → In. Bảng **Lưu PDF** hiện ra với tên file lấy theo tên tài liệu; chọn thư mục (nhớ lần trước), tùy chọn mở file sau khi lưu.
   - Máy in dùng bộ tạo PDF có sẵn của Windows (*Microsoft Print to PDF*). Cài máy in cần quyền Administrator (bộ cài sẽ hỏi; có thể bỏ chọn ở trang *Components*).
   - Một chương trình nhỏ chạy nền (biểu tượng ở khay hệ thống) nhận bản in và hiện bảng lưu; tự chạy khi đăng nhập Windows.
   - Cài lại: Giới thiệu & Hướng dẫn → *Cài / cài lại máy in ảo*, hoặc `OfficeToPdf.exe --install-printer`.
7. Mở **Office Pi** từ Start menu: hiện bảng Giới thiệu & Hướng dẫn, có nút mở nhanh từng chức năng.
8. Dòng lệnh: `OfficeToPdf.exe "a.docx" "b.xlsx" "D:\ThuMuc"`, gộp: `OfficeToPdf.exe --combine "a.pdf" "b.docx"`, in: `OfficeToPdf.exe --print "a.pdf"`, hướng dẫn: `OfficeToPdf.exe --help`.

## Giao diện
Từ bản 1.5.0 các cửa sổ (Chuyển PDF, Gộp PDF, In PDF, Giới thiệu & Hướng dẫn) dùng giao diện mới: header màu có icon, danh sách dạng thẻ với dòng sọc nhạt, nút bo góc, nhóm tùy chọn rõ ràng, hiển thị sắc nét trên màn hình độ phân giải cao (125%, 150%...).

## Giới thiệu & Hướng dẫn trong phần mềm
Mở **Office Pi** từ Start menu (hoặc nút **Hướng dẫn** trong nhóm *PDF nhanh* của Word/Excel, hoặc tích ô cuối bộ cài) để xem bảng giới thiệu và hướng dẫn tất cả chức năng, kèm các nút mở nhanh **Chuyển sang PDF**, **Gộp PDF**, **In PDF**.

## Cài đặt
Chạy `OfficePi-Setup-2.2.0.exe`. Không cần quyền Administrator, cài vào `%LOCALAPPDATA%\Programs\OfficeToPdf`.
- Yêu cầu: Windows 10/11 (.NET Framework 4.8 có sẵn), Microsoft Office 2010 trở lên (32 hoặc 64-bit). WPS Office không được hỗ trợ.
- Bộ cài chưa ký số nên Windows SmartScreen có thể cảnh báo: bấm **More info → Run anyway**.
- Windows 11: mục **Convert to PDF** nằm trong **Show more options** (hoặc giữ **Shift** khi chuột phải).
- Gỡ cài đặt: Settings → Apps → *Office Pi* → Uninstall.

Nếu không thấy nhóm **PDF nhanh**: trong Word/Excel vào *File → Options → Add-ins*, ở *Manage* chọn **COM Add-ins → Go...**, tích **Office Pi**. Nếu nó nằm trong *Disabled Items* thì bật lại.

## Cấu trúc mã nguồn
| Thư mục | Nội dung |
|---|---|
| `src/OfficeToPdf` | Chương trình chuyển đổi và gộp PDF (PDFsharp, MIT) (WinForms, .NET Framework 4.8), dùng Office Automation late-binding, gom nhiều file từ Explorer vào một tiến trình qua named pipe |
| `src/OfficePdfAddin` | COM add-in cho Word và Excel (Ribbon), không cần VSTO hay Office PIA |
| `installer/OfficeToPdf.nsi` | Script bộ cài NSIS: đăng ký COM add-in cho người dùng hiện tại (HKCU), menu chuột phải, Start menu, gỡ cài đặt |
| `assets/app.ico` | Biểu tượng |

## Tự build
Cần .NET SDK 6+ và NSIS 3 (Windows hoặc Linux đều được):
```
dotnet build src/OfficeToPdf/OfficeToPdf.csproj -c Release -o build/OfficeToPdf
dotnet build src/OfficePdfAddin/OfficePdfAddin.csproj -c Release -o build/OfficePdfAddin
makensis installer/OfficeToPdf.nsi        # tạo dist/OfficePi-Setup-2.2.0.exe
```
Trên GitHub: workflow `.github/workflows/build.yml` tự build mỗi lần đẩy code (tải bộ cài ở tab Actions → Artifacts) và tạo Release khi đẩy tag `vX.Y.Z`.
