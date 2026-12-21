# Báo cáo điều hành – SVĐ Hùng Vương (Trống Đồng)

Link báo cáo (đọc tốt trên điện thoại): **https://thuong-khdatt.github.io/BAO-CAO-DU-AN/**

## Cập nhật hằng tuần (chỉ 1 bước)

1. Vào repo, chọn **Add file → Upload files**, kéo thả các file Excel mới (`00 ...xlsx` đến `06 ...xlsx`) để ghi đè file cũ.
2. Bấm **Commit changes**.

Khoảng 1 đến 2 phút sau, GitHub tự đọc Excel và dựng lại trang. Không cần làm gì thêm. Xem tiến trình ở tab **Actions**.

## Quy tắc
- Mỗi file Excel là 1 tab. Tên file bắt đầu bằng số `00` đến `06` (00 Tổng quan, 01 Thiết bị cẩu, 02 Nhân lực, 03 Lắp dựng, 04 Nghiệm thu bu lông, 05 Kích rút, 06 Chân PIN).
- Chỉ lấy **sheet đang hiển thị** và có khai báo **vùng in (Print Area)**. Sheet ẩn và sheet dữ liệu thô bị bỏ qua.
- Muốn bỏ thêm một sheet: thêm tên vào `SKIP_SHEETS` ở đầu file `build_report.py`.
- Muốn lấy cả sheet dữ liệu thô: đặt `SHOW_DATA_SHEETS = True`.

## Cài đặt một lần
- Settings, Actions, General, Workflow permissions: chọn **Read and write permissions**.
- Settings, Pages: Source là **Deploy from a branch**, nhánh **main**, thư mục **/(root)**.

## Chạy thử trên máy
```
pip install openpyxl
python build_report.py . .
```
