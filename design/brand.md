# Office to PDF – bộ nhận diện (theo skill designapp)

## Màu
| Vai trò | Mã |
|---|---|
| Gradient logo / thanh tiến trình | #4F46E5 → #2563EB → #06B6D4 (chéo trái trên → phải dưới) |
| Điểm nhấn (dùng ít) | #FBBF24 |
| Tiêu đề, tên app | navy #1E3A8A |
| Nút chính (viên thuốc) | #3B82F6, hover #2563EB |
| Tiêu đề card | #2563EB |
| Nền | #F3F7FD · card trắng · viền #D6DCE4 |
| Chữ / chữ phụ | #1B1F24 / #6B7788 |
| Trạng thái | OK #1F9D55 · cảnh báo/đang chạy #E08A00 · lỗi #D64545 |

## Chữ
Segoe UI. Tên cửa sổ 16pt đậm navy, tiêu đề card 11.5pt đậm xanh, chữ thường 10.5pt (14px), ghi chú 9pt xám.

## Thành phần (src/OfficeToPdf/Ui.cs)
- HeaderPanel: nền xanh rất nhạt + vệt loang, logo gradient 62px vẽ vector, tên navy, mô tả xám, pill "Ver x.y.z".
- CardPanel: bo 14px, bóng mờ. RoundButton: nút chính viên thuốc, nút phụ bo 8px viền.
- BlueCheck / BlueRadio: ô chọn xanh bo góc to hơn mặc định.
- StatusLabel: chấm tròn trạng thái + câu ngắn ở thanh dưới.
- ErrorBox: báo bước lỗi + mã lỗi + "Chụp màn hình gửi Claude" + Copy chi tiết + file log OfficeToPdf.log cạnh exe.

## Icon
design/icon.svg (512), design/png/icon-16…512.png, design/app.ico (16–256). Trang giấy + mũi tên chuyển đổi trắng, thanh vàng nhấn.
Kiểm tra 16/32px, bản 1 màu, nền tối: design/icon-test.png.

## Ngôn ngữ
Tiếng Việt, động từ đầu câu ("Gộp PDF", "Chọn trang in..."). Tool dùng văn phòng nên chưa làm song ngữ VI/EN.
