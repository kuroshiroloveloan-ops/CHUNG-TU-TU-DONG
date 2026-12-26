# Thiết Kế Tính Năng Chuẩn Hóa & Tác Vụ Riêng Làm File `List chứng từ & BBGN PIONEER TPV`

**Ngày:** 2026-12-25  
**Trạng thái:** Đã được người dùng phê duyệt

## 1. Mục đích & Lý do (Intent & Why)

Trong quy trình xuất hàng PIONEER TPV hàng ngày:
1. Thời điểm mở tờ khai hải quan ban đầu thường **chưa có thông tin biển số xe và tài xế** vào lấy hàng.
2. File `{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx` trước đây chỉ là bản sao thô của file `Tổng hợp chi tiết xuất hàng` (còn nguyên 3 sheet `Invoice`, `Packing list`, `SALES CONTRACT`, còn lưu thông tin xe cũ từ file mẫu `99E-01279     Mr Từ`, chưa sort mã hàng A→Z, chưa đóng khung theo cụm mã trên `Chi tiết hàng XH hàng ngày`, và chưa xóa/gạch chéo phần dòng thừa `#N/A` trên `TPV phôi in`).
3. Khi điều vận báo thông tin xe (ví dụ `99F-00966     Mr Huy`), người dùng cần một **tác vụ độc lập ngay trên phần mềm** để chọn lô tờ khai vừa mở (hoặc tải file Excel lẻ từ máy lên), dán thông tin xe và xuất ngay file `{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx` hoàn chỉnh.

## 2. Mục tiêu & Phi mục tiêu (Goals, Non-goals & Constraints)

### Mục tiêu (Goals)
- **Chuẩn hóa 100% cấu trúc file `{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx`** đúng theo quy trình thao tác chuẩn quay màn hình ngày `28.Dec`:
  1. **Xóa 3 sheet tờ khai:** Xóa `Invoice`, `Packing list`, `SALES CONTRACT` nếu còn tồn tại; chỉ giữ lại đúng 4 sheet `Tổng hợp`, `Chi tiết hàng XH hàng ngày`, `TPV phôi in`, `bbgn `.
  2. **Đồng bộ thông tin xe & tài xế tại 3 nơi:**
     - `Chi tiết hàng XH hàng ngày`: cột `I` (`I3:I{last_data}`).
     - `TPV phôi in`: ô `C2`.
     - `bbgn `: ô `E3` (ô `E40 = E3` ở liên 2 tự động cập nhật theo).
     - Khi mở tờ khai ban đầu chưa có xe: cả 3 vị trí này phải **để trống hoàn toàn** (xóa sạch tên xe cũ `99E-01279     Mr Từ` từ template trên cả file `Tổng hợp` lẫn file `List chứng từ & BBGN`).
  3. **Sắp xếp & đóng khung sheet `Chi tiết hàng XH hàng ngày`:**
     - Sắp xếp ổn định (stable sort) các dòng hàng `3..last_data` theo mã hàng `Part No` (cột `A`) từ `A → Z`, đồng thời cập nhật chính xác tham chiếu dòng trong công thức (`VLOOKUP` và `ArrayFormula` `XLOOKUP`).
     - Bỏ đường kẻ lưới bên trong vùng dữ liệu `A3:K{last_data}` và kẻ khung viền mảnh bao ngoài (`Outside Borders`) cho từng cụm dòng liên tiếp cùng `Part No` trên `A..K`.
  4. **Xử lý dòng trống & kẻ gạch chéo sheet `TPV phôi in`:**
     - Khôi phục công thức `C..F` cho toàn bộ các dòng có mã hàng `6..(5 + số_mã_duy_nhất)` (kể cả dòng 41 nếu lô hàng có đủ 36 mã).
     - Với phần dòng trống từ `first_blank = 6 + số_mã_duy_nhất` đến dòng `41` (khi `số_mã_duy_nhất < 36`): xóa nội dung `A{first_blank}:H41` (để loại bỏ `#N/A` và giúp `F42 = SUM(F6:F41)` cộng đúng tổng số thùng), gộp ô `A{first_blank}:H41` và kẻ đường chéo mảnh từ dưới-trái lên trên-phải (`diagonalUp=True`).
  5. **Tính lại toàn bộ công thức bằng Excel COM** để các hàm mảng động (`UNIQUE`, `FILTER`, `LET`, `XLOOKUP`) trên `TPV phôi in` và số lượng pallet/thùng nhựa xanh-tím trên `bbgn ` lưu giá trị chuẩn xác 100%.
- **Ở bước Mở tờ khai ban đầu:** Vẫn xuất kèm file `{dd.mmm} List chứng từ & BBGN PIONEER TPV.xlsx` đã chuẩn hóa đầy đủ 4 bước trên và **để trống tên xe**.
- **Thêm tác vụ độc lập "Làm List Chứng Từ & BBGN (Khi có xe)" trên giao diện App:**
  - Hỗ trợ chọn nguồn từ **Lô tờ khai đã tạo trên App** (mặc định chọn lô mới nhất, đồng thời cập nhật luôn file `List chứng từ & BBGN` trong thư mục lô và gói `.ZIP` của lô đó) **hoặc** **Tải file `.xlsx` bất kỳ từ máy lên** (`Tổng hợp chi tiết xuất hàng` hoặc `List chứng từ & BBGN`).
  - Có nút tắt **"Điền xe · Xuất List CT"** ngay trên khung tải kết quả và lịch sử lô đã tạo.

### Phi mục tiêu & Ràng buộc (Non-goals & Constraints)
- **Không** chạm vào hoặc ghi đè trực tiếp các file gốc trong `D:\TPV`.
- **Không** làm thay đổi thứ tự dòng theo Pallet của file `{dd.mmm} Tổng hợp chi tiết xuất hàng PIONEER TPV.xlsx` (file `Tổng hợp` gốc vẫn giữ nguyên 7 sheet và thứ tự dòng theo Pallet của Kho; chỉ xóa thông tin xe mẫu cũ ở `TPV phôi in!C2` và `bbgn !E3`).

## 3. Các phương án kiến trúc đã cân nhắc (Approaches)

1. **Phương án A (Đã chọn): Bộ xử lý workbook `build_list_chung_tu_workbook` dùng chung cho cả Bước Mở tờ khai (trống tên xe) và Tác vụ riêng trên App (chọn lô có sẵn hoặc tải file lẻ).**
   - *Ưu điểm:* Một logic chuẩn duy nhất cho cả 2 luồng; người dùng mở tờ khai trên App xong chỉ cần 1 click chọn lô + dán dòng xe từ Zalo là lấy file ngay, mà vẫn tải file ngoài từ `D:\TPV` lên làm được bình thường.
2. **Phương án B (Loại): Chỉ cho phép tải file thủ công lên ở tác vụ mới.**
   - *Nhược điểm:* Bắt người dùng phải tải file `Tổng hợp` từ App xuống máy rồi lại chọn tải ngược lên App khi có số xe — thừa thao tác.
3. **Phương án C (Loại): Tái tạo toàn bộ workbook từ lại file Kho + Lịch giao khi điền số xe.**
   - *Nhược điểm:* Bắt người dùng chọn lại nhiều file đầu vào trong khi toàn bộ dữ liệu xuất hàng đã nằm sẵn trong file `Tổng hợp chi tiết xuất hàng`.
