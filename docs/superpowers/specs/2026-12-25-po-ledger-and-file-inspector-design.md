# Thiết Kế Nâng Cấp: Xem Chi Tiết File 1–2–3 & Sổ Cái Tồn PO Lưu Trữ Tự Động (PIONEER TPV)

**Ngày thiết kế:** 2026-12-25
**Dự án:** `tpv-automation` (`tpv_auto` + `tpv_auto.webapp`)

---

## 1. Mục Đích & Bối Cảnh Thực Tế (Intent & Why)

Trong quy trình mở tờ khai hàng ngày cho khách hàng **PIONEER TPV**:
1. Người dùng muốn **xem trực tiếp chi tiết nội dung các File 1, File 2, File 3 ngay trong ứng dụng** khi bấm vào từng ô file, tách biệt hoàn toàn với **nút `Tải file lên`** (hiện tại bấm vào đâu trên ô cũng bị bật hộp chọn file của hệ điều hành).
2. Với **File 1 (Tồn PO trừ lùi FIFO)**:
   - Người dùng nhập 1 bảng tồn PO chuẩn ban đầu (ví dụ sổ tính đến hết ngày hôm qua / lô gần nhất). Từ đó trở đi, mỗi khi mở tờ khai ngày mới (ví dụ ngày `05/01`), ứng dụng **trừ trực tiếp vào Sổ Tồn PO đang lưu trong ứng dụng** mà không bắt tải lại file mỗi ngày.
   - **Sửa tay tồn PO khi mở tờ khai sớm:** Đôi khi cần mở tờ khai sớm trước khi khách kịp gửi PO mới, một số mã bị thiếu tồn PO; người dùng cần **sửa tay trực tiếp số lượng tồn PO ngay trên ứng dụng** (hoặc thêm dòng PO tạm) để khớp đủ số lượng hàng xuất ngày cần mở tờ khai.
   - **Đối chiếu hàng tuần (Kiểm tra, không tự ghi đè):** Trong tuần khách gửi bảng `PO BALANCE VONMAX` chốt đến một ngày `D`. Người dùng tải file này lên để ứng dụng **kiểm tra đối chiếu xem tồn PO đang theo dõi có chính xác hay không** (có tính đến các lô tờ khai đã mở sớm có ngày giao `> D` mà kho khách chưa nhận/chưa trừ).
   - **Cộng dồn PO mới tinh:** Sau khi đối chiếu, người dùng tải file `PO VONMAX YYYY.MM.DD.xlsx` (PO mới tinh) lên để **nối tiếp vào lượng tồn PO đang còn** theo từng mã hàng (`PO_NUM` mới khác `PO_NUM` cũ nên xếp nối đuôi theo thứ tự FIFO: trừ hết PO cũ mới sang PO mới, tuyệt đối không ghi đè PO cũ và không nhân đôi nếu tải trùng file).
3. Định hướng tương lai: Giữ ranh giới module đọc/ánh xạ dữ liệu sạch sẽ để sau này dễ dàng mở rộng sang **Hồ sơ Khách hàng khác (Multi-Customer Profile + AI đọc ánh xạ biểu mẫu Excel)**.

---

## 2. Mục Tiêu, Phi Mục Tiêu & Điều Cấm Kỵ

### Mục tiêu (Goals)
- **Tách thao tác trên 3 ô File 1, File 2, File 3:** Bấm vào vùng thân thẻ -> mở hộp thoại `<dialog>` xem bảng dữ liệu chi tiết (có tìm kiếm/lọc); bấm vào nút hành động riêng (`Tải file lên`, `Nhập sổ gốc`, `Đối chiếu`, `+ Cộng dồn PO mới`) -> mới mở chọn file hoặc hộp thoại nghiệp vụ. Vẫn hỗ trợ kéo-thả file vào ô.
- **Sổ Cái Tồn PO Lưu Trữ Bền Vững (`app_data/po_ledger/`):**
  - Khởi tạo từ file `PO balance` hiện có (`LỌC PO` giữ nguyên toàn bộ cột lịch sử ngày đã trừ, hoặc `CU` từ `PO BALANCE VONMAX` tự chuyển sang cấu trúc `LỌC PO`).
  - Tự động dùng Sổ Cái này cho `Kiểm tra & Xem trước` (chỉ đọc) và `Tạo bộ chứng từ` (trừ lùi nguyên tử khi tạo thành công, bất biến/idempotent khi chạy lại cùng 1 ngày giao).
  - Hỗ trợ **Sửa tay số tồn PO** trên bất kỳ dòng PO nào (kể cả dòng đã về `0`) và **Thêm dòng PO thủ công**, tự gắn nhãn `Đã sửa tay` để theo dõi khi đối chiếu.
  - Hỗ trợ **Đối chiếu tồn khách gửi** theo `Ngày khách chốt tồn` (chế độ chỉ kiểm tra và báo cáo khớp/lệch, không tự ý đè dữ liệu).
  - Hỗ trợ **Cộng dồn PO mới** từ file đơn hàng tuần `PO VONMAX YYYY.MM.DD.xlsx` (nhiều sheet `PO`, `PO (2)`, `PO (3)`...) hoặc bảng danh sách PO chuẩn, chèn nối đuôi đúng cụm mã `ITEM` để bảo toàn thứ tự trừ FIFO.
  - Có **Hoàn tác (Undo)** từ bản sao lưu tự động trước mỗi thao tác thay đổi sổ và **Tải xuất file Excel Sổ tồn PO** bất cứ lúc nào.

### Phi mục tiêu trong đợt này (Non-Goals)
- Chưa xây dựng giao diện cấu hình AI đa khách hàng trong đợt nâng cấp này (chỉ tổ chức module parser/inspector tách biệt để sẵn sàng mở rộng về sau).

### Điều cấm kỵ (Anti-Goals)
- **Tuyệt đối không đụng chạm thư mục `D:\TPV` gốc của người dùng.** Mọi dữ liệu lưu hoàn toàn trong `app_data/` của ứng dụng.
- **Không tự động chép đè Sổ Cái** khi người dùng tải file `PO BALANCE` của khách lên để đối chiếu.
- **Không làm hỏng Sổ Cái nếu quá trình xuất chứng từ / đóng dấu PDF gặp lỗi giữa chừng** (chỉ lưu cập nhật Sổ Cái sau khi toàn bộ bước tạo file và kiểm tra bất biến hoàn tất 100%).
- **Không trừ trùng 2 lần** nếu người dùng bấm tạo lại chứng từ cho cùng 1 `Ngày giao` đã trừ trước đó, và **không cộng trùng PO mới** nếu tải lại cùng 1 file `PO mới`.

---

## 3. Các Phương Án Đã Xét & Lý Do Chọn

1. **Cách A1 (Được chọn):** Lưu Sổ Cái PO trực tiếp bằng cặp `active_po_balance.xlsx` (chuẩn cấu trúc sheet `LỌC PO` có đầy đủ các cột ngày trừ lùi bên trái & số lượng xuất từng ngày bên phải) kết hợp `ledger_meta.json` (lưu lịch sử sửa tay, lịch sử cộng dồn, lịch sử lô trừ) + thư mục `backups/` chụp bản sao trước mọi thay đổi.
   - *Ưu điểm:* Tương thích 100% với bộ máy cắt FIFO và kiểm tra lùi ngày có sẵn trong `fifo_po.py`, bảo toàn nguyên vẹn định dạng Excel `PO balance` quen thuộc của người dùng khi tải về hoặc đóng gói vào `.ZIP`, đồng thời có đủ dữ liệu lịch sử xuất từng ngày để quy đổi ngược về `Ngày khách chốt tồn` khi đối chiếu hàng tuần.
2. **Cách A2 (Loại):** Chỉ lưu trong cơ sở dữ liệu riêng, bỏ lịch sử cột ngày và không đối chiếu bảng tồn tuần của khách -> khó xuất lại đúng mẫu `LỌC PO` nhiều cột ngày và dễ trôi lệch với khách.
3. **Cách A3 (Loại):** Đầu tuần chép đè Sổ Cái bằng bảng tồn khách gửi -> làm mất dấu các lô tờ khai mở trước ngày giao chưa được kho khách nhập ERP, gây lấy trùng số PO.

---

## 4. Thiết Kế Chi Tiết Hệ Thống

### 4.1. Giao Diện 3 Ô Hồ Sơ Đầu Vào (`File 1`, `File 2`, `File 3`)

Bỏ thẻ `<label for="file-...">` bọc toàn bộ thẻ card. Thay bằng cấu trúc thẻ `<div class="upload-card">` gồm 2 vùng rõ rệt:
1. **Vùng Thân Thẻ (`button.slot-inspect-trigger` hoặc vùng bấm xem chi tiết):**
   - Hiển thị tiêu đề file, trạng thái hiện tại, tóm tắt nhanh (ví dụ File 1: *"Đang lưu 269 dòng PO · 81 mã · Tồn 1.425.300 pcs"*; File 2: *"tpv 29.12.xlsm · 16 Pallet · 266.600 pcs"*; File 3: *"Lịch KH · 9 ngày giao"*).
   - Khi bấm vào thân thẻ:
     - Nếu đã có dữ liệu (File 1 đã nạp Sổ Cái; File 2 hoặc File 3 đã chọn file): **Mở ngay hộp thoại `<dialog>` Xem Chi Tiết** tương ứng.
     - Nếu File 2 / File 3 chưa có file nào được chọn: hiện thông báo nhẹ ngay trong hộp xem hoặc gợi ý bấm nút `Tải file lên`.
2. **Thanh Nút Hành Động Riêng Biệt Dưới Chân Thẻ:**
   - **Ô File 1 (Sổ Tồn PO FIFO — Lưu tự động):**
     - `Xem & Sửa tồn PO` (mở cửa sổ chi tiết Sổ Cái PO)
     - `+ Cộng dồn PO mới` (tải file `PO VONMAX` / PO mới nối đuôi FIFO)
     - `Đối chiếu tồn khách` (mở hộp đối chiếu file `PO BALANCE` khách gửi theo ngày chốt)
     - `Nhập sổ gốc` (nạp lần đầu hoặc thay sổ gốc mới khi người dùng chủ động xác nhận)
   - **Ô File 2 (Chi tiết đóng gói Kho):**
     - `Xem chi tiết` (mở bảng toàn bộ dòng đóng gói/thùng/pallet/số Lot)
     - `Tải file lên` (mở hộp chọn file `.xlsm`/`.xlsx`)
   - **Ô File 3 (Lịch giao KH / Hàng xuất):**
     - `Xem chi tiết` (mở bảng số lượng lịch giao theo ngày / mã hàng)
     - `Tải file lên` (mở hộp chọn file `.xlsx`/`.xlsm`) + nút `Bỏ chọn` nhỏ nếu muốn xóa file tùy chọn.

*(Kéo-thả file trực tiếp vào Ô File 2 và Ô File 3 vẫn hoạt động bình thường qua sự kiện `drop` trên thẻ card).*

---

### 4.2. Cửa Sổ Xem Chi Tiết File 2 & File 3 (`file_inspectors.py`)

- **`POST /api/inspect-file` (mở rộng trả về dữ liệu chi tiết để hiển thị ngay không cần tải lại nhiều lần):**
  - **Khi `kind = "warehouse"` (File 2):**
    - Trả về: `filename`, `detected_delivery_date`, `total_rows`, `total_pallets`, `total_boxes`, `total_pcs`, `lot_groups`, và mảng `rows`:
      - Mỗi phần tử: `stt`, `pallet_no`, `part_no`, `lot_no`, `lot_prefix` (`B`/`V`), `full_cartons`, `pcs_per_carton`, `odd_pcs`, `total_boxes`, `total_pcs`, `pack_case` (`full` | `full_and_odd` | `odd_only`).
    - Giao diện `<dialog id="warehouse-dialog">`: Thanh KPI + Ô tìm nhanh theo `Mã hàng / Số Lot / Pallet` + Bảng chi tiết cố định tiêu đề.
  - **Khi `kind = "schedule"` (File 3):**
    - Nếu là file Lịch giao nhiều ngày (`KH.xlsx` — sheet `Xác nhận 1`): trả về `schedule_type = "kh_plan"`, `available_dates`, và `matrix` (danh sách từng `part_no` kèm số lượng theo từng ngày `quantities_by_date` + tổng từng ngày `totals_by_date`). Trong `<dialog id="schedule-dialog">`, người dùng có thể lọc mã hàng, xem toàn bộ các cột ngày hoặc lọc riêng các mã có giao (`SL > 0`) trong ngày đang chọn, và bấm chọn ngày giao ngay từ bảng.
    - Nếu là file Hàng xuất 1 ngày (`HÀNG GIAO DO`): trả về `schedule_type = "hang_xuat"`, `total_parts`, `total_pcs`, và danh sách `rows` (`part_no`, `part_name`, `qty_pcs`).

---

### 4.3. Nghiệp Vụ Sổ Cái Tồn PO (`po_ledger.py`)

Thư mục lưu trữ mặc định: `app_data/po_ledger/` (có thể truyền đường dẫn riêng trong unit test để cô lập 100%).
- `active_po_balance.xlsx`: File Excel chuẩn có sheet `LỌC PO` (và `DO`).
- `ledger_meta.json`:
  - `initialized`: `bool`
  - `source_filename`: tên file gốc nạp lần gần nhất
  - `updated_at`: ISO timestamp
  - `last_action`: mô tả ngắn thao tác vừa thực hiện
  - `manual_edits`: danh sách & bản đồ theo khóa `"<PO_NUM>|<ITEM>"` lưu tổng lượng chỉnh tay và lịch sử các lần chỉnh (`old_balance`, `new_balance`, `delta_pcs`, `note`, `edited_at`). *(Kiểm chứng thực tế 1.652 dòng PO TPV: `PO_NUM` là duy nhất toàn cục và `PO_LINE` luôn là `"0001"`, dùng khóa `(po_num, item)` đồng bộ 100% với `fifo_po.py` và `PoLineAllocation`).*
  - `po_extra`: bản đồ phụ lưu `unit_price` đọc từ file PO (chỉ dùng để hiển thị tham khảo trên bảng xem chi tiết; đơn giá tính tiền Invoice vẫn tuân thủ tuyệt đối theo `Danh mục Mã hàng & Đơn giá` chuẩn của hệ thống).
  - `history`: tối đa 30 bản ghi thao tác gần nhất kèm tên file snapshot trong `backups/` để phục vụ `Hoàn tác`.

#### Quy tắc 1: Nhập sổ tồn PO gốc (`init_po_ledger_from_upload`)
- Nhận 2 định dạng phổ biến:
  1. **Định dạng `PO balance` có sheet `LỌC PO`:** Sao chép nguyên bản workbook để giữ toàn bộ lịch sử cột ngày đã trừ. Đồng bộ cột `J` (`col 10`, `BALANCE_QTY`) khớp với cột ngày đã trừ gần nhất bên trái `CREATE_DATE` (nếu có cột ngày đã trừ mà cột `J` đang là công thức chưa lưu giá trị).
  2. **Định dạng `PO BALANCE VONMAX` có sheet `CU` (dòng 1 là tiêu đề `PO_NUM..STATUS`):** Đọc cột `BALANCE_QTY` (`col J`; nếu `STATUS` là đóng `'C'` hoặc `BALANCE_QTY <= 0` thì lấy tồn `= 0`), nhóm theo `ITEM` `A–Z` nhưng giữ nguyên thứ tự dòng vật lý (FIFO) trong từng `ITEM`, dựng thành workbook chuẩn có sheet `LỌC PO` (dòng 1–3 tiêu đề chuẩn, điền `col A..K`, cột `CREATE_DATE`, công thức `V/W/X` và sheet `DO`).
- Trước khi ghi đè sổ cũ (nếu đã có), tự động lưu snapshot vào `backups/`.

#### Quy tắc 2: Xem chi tiết & Sửa tay số tồn PO (`get_po_ledger_detail`, `manual_edit_po_row`, `manual_add_po_row`)
- **Đọc chi tiết Sổ Cái (`GET /api/po-ledger`):**
  - Trả về trạng thái `initialized`, thống kê tổng quan (`total_po_rows`, `open_po_rows`, `total_remaining_pcs`, `distinct_parts`, `deducted_dates`, `can_undo`), bảng tổng hợp theo mã hàng (`by_part`: `part_no`, `open_po_count`, `remaining_pcs`), và toàn bộ danh sách dòng PO (`rows`: `row_index`, `po_num`, `po_line`, `item`, `reqd_date`, `ord_qty`, `rec_qty`, `current_balance`, `unit_price`, `deductions_by_date`, `manual_delta_pcs`, `manual_note`).
- **Sửa tay số tồn dòng PO có sẵn (`POST /api/po-ledger/manual-edit`):**
  - Đầu vào: `row_index` (hoặc `po_num` + `item`), `new_balance` (`>= 0`), `note` (tùy chọn, mặc định `"Sửa tay khớp SL mở tờ khai"`).
  - Snapshot vào `backups/`.
  - Tính `delta = new_balance - old_balance` (trong đó `old_balance` là tồn hiện tại ở `col J`). Cập nhật `col J` (`col 10`) `= new_balance`, đồng thời tịnh tiến `col K` (`col 11`) và mọi cột ngày bên trái `CREATE_DATE` đã có dữ liệu thêm `+delta` (`max(0, val + delta)`), giữ nguyên toàn bộ các cột số lượng đã xuất bên phải. Cách tịnh tiến đồng bộ này bảo đảm dù người dùng **tạo mới ngày tiếp theo** hay **chạy lại (re-run) chính ngày vừa trừ**, lượng sửa tay `+delta` vẫn được bảo toàn 100%, không bị xóa mất khi `fifo_po.py` lùi cột tính lại.
  - Lưu vết `delta` vào `ledger_meta.json`.
- **Thêm dòng PO thủ công (`POST /api/po-ledger/manual-add`):**
  - Cho phép nhập `po_num`, `item` (`part_no`), `balance_pcs` (`> 0`), `reqd_date` (tùy chọn), `unit_price` (tham khảo, tự lấy từ Danh mục nếu bỏ trống), `note`.
  - Chèn nối đuôi ngay sau dòng PO cuối cùng của mã `item` đó trong `LỌC PO` (điền `balance_pcs` vào `col H`, `col J`, `col K` và các cột ngày bên trái đã có dữ liệu, giống quy tắc chèn PO mới) và gắn nhãn `Đã sửa tay`.
- **Liên kết nhanh khi thiếu tồn PO:** Khi bấm `Kiểm tra & Xem trước` mà bị lỗi `INSUFFICIENT_PO_BALANCE`, khung cảnh báo hiển thị nút **`Mở Sổ PO để sửa tay ngay`** trên từng mã bị thiếu — bấm vào sẽ mở thẳng `<dialog>` Sổ Cái PO, tự động điền mã hàng đó vào ô lọc để người dùng sửa tồn trong vài giây rồi bấm kiểm tra lại ngay.

#### Quy tắc 3: Trừ trực tiếp vào Sổ Cái khi Tạo bộ chứng từ
- Trên giao diện chính, khi Sổ Cái đã được khởi tạo:
  - Ô File 1 hiển thị trạng thái xanh **"Đang dùng Sổ Cái lưu trong App"** (không bắt chọn file từ máy tính nữa).
  - Tham số `po_balance` trên `POST /api/preview` và `POST /api/generate` chuyển thành tùy chọn (`UploadFile | None = File(None)`):
    - **Chế độ mặc định trên Web App (không gửi file `po_balance` rời):** Nếu Sổ Cái chưa khởi tạo thì trả lỗi `400 LEDGER_NOT_INITIALIZED` nhắc nạp sổ gốc ở Ô File 1. Nếu đã khởi tạo: `/api/preview` đọc trên bản sao tạm của `active_po_balance.xlsx` (không ghi vào Sổ Cái); `/api/generate` chạy trọn vẹn `execute_sandbox_job` và **chỉ khi thành công 100%** mới snapshot bản cũ vào `backups/` rồi cập nhật nguyên tử `active_po_balance.xlsx` (bên trong `_COM_GENERATION_LOCK`).
    - **Chế độ gửi kèm file `po_balance` rời (dành cho chạy thử độc lập / tương thích ngược API & bộ test cũ):** Chạy độc lập hoàn toàn trên file tải lên đó, **không ghi đè `active_po_balance.xlsx`**.

#### Quy tắc 4: Đối chiếu `PO balance` khách gửi hàng tuần (`reconcile_customer_po_balance`)
- Đầu vào (`POST /api/po-ledger/reconcile`): File Excel khách gửi (hỗ trợ cả sheet `CU` của `PO BALANCE VONMAX` — đọc cột `BALANCE_QTY`, và sheet `LỌC PO` — đọc cột ngày khớp `cutoff_date` nếu đã có dữ liệu, ngược lại đọc `col J`) + `cutoff_date` (`YYYY-MM-DD`, giao diện tự gợi ý ngày đọc từ tên file như `21.DEC` / `2026.12.14`, người dùng chỉnh lại được).
- Thuật toán đối chiếu **chỉ đọc (không ghi đè Sổ Cái)**:
  - Với mỗi dòng PO `(po_num, item)` trong Sổ Cái:
    - Tính tổng số lượng đã trừ trên các cột ngày xuất bên phải có **`delivery_date > cutoff_date`**: gọi là `shipped_after_cutoff`.
    - Số tồn quy đổi của Sổ Cái tại thời điểm cuối ngày `cutoff_date` là:
      `app_balance_at_cutoff = current_balance + shipped_after_cutoff`.
  - So sánh với `customer_balance` của cùng `po_num` trong file khách gửi:
    - **`MATCH` (Khớp chính xác):** `app_balance_at_cutoff == customer_balance` (hoặc không có trong file khách và `app_balance_at_cutoff == 0`).
    - **`MISMATCH` (Lệch số tồn):** Khác nhau giữa `app_balance_at_cutoff` và `customer_balance`. Hiển thị rõ cột *Tồn khách chốt*, *Tồn App quy về ngày chốt*, *Đã mở tờ khai sau ngày chốt*, *Tồn App hiện tại*, *Chênh lệch*, và *Nhãn sửa tay* (nếu dòng đó từng sửa tay).
    - **`ONLY_IN_CUSTOMER` (Có ở file khách, chưa có trong Sổ App):** Các PO đang mở (`customer_balance > 0`) phía khách có mà Sổ App chưa từng ghi nhận.
    - **`ONLY_IN_APP` (Có tồn trong Sổ App tại ngày chốt, không thấy trong file khách):** Gồm các PO mới phát hành sau ngày chốt (nếu người dùng nạp PO mới trước) hoặc PO cũ khách đã đóng sớm.
  - Trả về báo cáo chi tiết hiển thị ngay trên bảng đối chiếu để người dùng kiểm chứng độ chính xác.

#### Quy tắc 5: Cộng dồn `File PO mới tinh` (`append_new_pos_to_ledger`)
- Đầu vào (`POST /api/po-ledger/append-new`): File `PO VONMAX YYYY.MM.DD.xlsx` (hoặc `-TRD.xlsx`, hoặc bảng danh sách PO mới chuẩn `CU`).
- Bộ đọc tự động nhận diện:
  1. **Mẫu đơn đặt hàng `PO VONMAX`:** Quét toàn bộ các sheet (bỏ qua sheet `Tổng hợp`), tìm dòng tiêu đề có `PO number` & `Part No` & `Quantity` (thường ở dòng 18), đọc từng dòng dữ liệu có số `PO number` hợp lệ (`po_line` mặc định `"0001"`, `item = Part No`, `ord_qty = Quantity`, `unit_price = UnitPrice`, `reqd_date = Delivery date`). Nếu cùng 1 `PO_NUM` lặp lại trong nhiều sheet của cùng 1 file thì bỏ qua dòng trùng.
  2. **Mẫu bảng `CU` / `New PO` dạng cột:** Tìm dòng tiêu đề `PO_NUM`, `ITEM`, `ORD_QTY` / `BALANCE_QTY`.
- Quy tắc ghép nối FIFO không đè dữ liệu:
  - Tạo tập khóa đã tồn tại `existing_po_nums = {po_num}` (kèm cặp `(po_num, item)`) của toàn bộ dòng trong `LỌC PO` (kể cả các PO cũ đã trừ về `0`, để không bao giờ nạp trùng lại PO cũ).
  - Nếu `po_num` đã nằm trong `existing_po_nums` -> đưa vào danh sách **`skipped_existing`** (giữ nguyên 100% số tồn PO cũ).
  - Nếu `po_num` là PO mới tinh -> chèn dòng mới **ngay phía dưới dòng PO cuối cùng của cùng mã `ITEM`** trong sheet `LỌC PO` (nếu là mã `ITEM` chưa từng có dòng nào trong `LỌC PO`, chèn đúng vị trí thứ tự chữ cái `A–Z` của cột `ITEM`).
  - Giá trị dòng PO mới chèn vào `LỌC PO`:
    - `PO_NUM`, `PO_LINE = "0001"`, `MAS_LOC = "SP"`, `VENDOR = "7Z0023"`, `PUR_LOC = "USD"`, `ITEM`, `REQD_DATE`, `ORD_QTY = qty`, `REC_QTY = 0`, `col J (BALANCE_QTY) = qty`, `col K = qty`.
    - Trên các cột ngày bên trái `CREATE_DATE` mà Sổ Cái đã từng ghi số tồn của các ngày trước, điền `qty` (và để trống toàn bộ cột số lượng đã xuất bên phải) để khi nhìn trên Excel hoặc chạy lại ngày gần nhất, dòng PO mới luôn phản ánh đúng tồn khả dụng `= qty`.
    - Cập nhật lại công thức 3 cột phụ `V, W, X` cho toàn bộ các dòng dữ liệu.
  - Lưu snapshot vào `backups/` trước khi ghi, trả về số lượng PO mới đã cộng dồn, tổng số `pcs` cộng thêm và số PO trùng đã bỏ qua.

---

## 5. Phần Để Cho Người Xây Dựng Chủ Động Quyết Định (Left to Builder)
- Bố cục CSS chi tiết của các thẻ nút bấm, thanh tìm kiếm và bảng cuộn trong 3 hộp thoại `<dialog>` (tuân thủ hệ màu nền sáng, tương phản cao và chuẩn accessibility hiện có của ứng dụng).
- Cấu trúc chi tiết JSON trong `ledger_meta.json` và quy ước đặt tên file snapshot trong `app_data/po_ledger/backups/` (giới hạn giữ 30 bản backup gần nhất để gọn dung lượng đĩa).
