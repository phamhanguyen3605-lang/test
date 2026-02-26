# Hướng dẫn lưu macro kèm file Excel (không cần gửi `.bas` rời)

Bạn hỏi: **"Làm sao để lưu kèm cái này với file Excel thay vì add Module 1"**.

## Câu trả lời ngắn
- VBA **bắt buộc** phải nằm trong VBA Project của workbook (thường là trong 1 Module chuẩn).
- Bạn chỉ cần add code **1 lần**, sau đó lưu file dưới dạng **`.xlsm`**.
- Từ lần sau, macro sẽ đi kèm file `.xlsm` khi bạn gửi cho người khác; không cần gửi thêm file `.bas`.

## Các bước chuẩn (1 lần duy nhất)
1. Mở file Excel dữ liệu của bạn.
2. Nhấn `Alt + F11` để mở VBA Editor.
3. `Insert > Module` và dán code từ `vba_export_payment_invoice_list.bas`.
4. Quay lại Excel, chọn **File > Save As**.
5. Chọn định dạng: **Excel Macro-Enabled Workbook (`*.xlsm`)**.
6. Lưu file.

> Sau bước này, macro đã được nhúng vào chính file Excel.

## Cách chạy sau khi đã lưu `.xlsm`
- Mở file `.xlsm`.
- Nhấn `Alt + F8`.
- Chạy macro: `ExportPaymentInvoiceByAccount`.

## Nếu bạn không muốn thấy tên `Module1`
Bạn có thể đổi tên module:
1. Trong VBA Editor, chọn `Module1`.
2. Nhấn `F4` để mở cửa sổ Properties.
3. Đổi `(Name)` thành ví dụ: `modExportPaymentInvoiceList`.

Điều này chỉ là tên hiển thị trong VBA, không ảnh hưởng cách lưu macro kèm `.xlsm`.

## Tuỳ chọn nâng cao (đỡ phải import code mỗi file)
- Tạo một file template `.xlsm` đã có sẵn macro.
- Mỗi lần làm việc mới, mở template đó và lưu thành file mới.

Như vậy bạn không cần import `.bas` lại nhiều lần.
