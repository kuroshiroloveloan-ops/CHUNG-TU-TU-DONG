# CustomsHub — Hệ Thống Chứng Từ Xuất Hàng (PIONEER TPV)

Ứng dụng Windows độc lập tự động hóa trọn bộ chứng từ tờ khai hải quan & hồ sơ xuất hàng hằng ngày cho **PIONEER TPV**, đóng gói sẵn **Python Runtime + FastAPI + Giao diện WebView2 + Phôi chuẩn** trong **1 file `.exe` duy nhất**.

## Tải về & Chạy ngay (Không cần cài thêm Python hay thư viện)

1. Vào mục **[Releases (Bản mới nhất)](../../releases/latest)** ở cột bên phải trên GitHub.
2. Tải file duy nhất **`CustomsHub-TPV.exe`** về máy tính Windows 10/11.
3. Nhấp đúp mở **`CustomsHub-TPV.exe`** để sử dụng ngay lập tức.
   - Toàn bộ dữ liệu **Sổ Cái Tồn PO (`po_ledger`)**, lịch sử lô xuất (`jobs`) và danh mục mã hàng được lưu tự động tại thư mục `app_data/` nằm ngay cạnh file `CustomsHub-TPV.exe`.
   - *Yêu cầu trên máy tính xuất chứng từ:* Có sẵn **Microsoft Excel** hoặc **WPS Office** để tính toán công thức workbook và xuất bản PDF đóng dấu.

### Cơ chế Tự động Cập nhật 100%

- **Tự động xuất bản Release mỗi khi Push lên `main`:** Bất cứ khi nào có cải tiến mới đẩy lên nhánh `main`, GitHub Actions tự động chạy kiểm thử, tự tăng số bản dựng (`v1.0.<run_number>`) và xuất lại file **`CustomsHub-TPV.exe`** mới nhất lên đường dẫn `releases/latest` (không cần tạo tag thủ công).
- **Cập nhật 1-click ngay trong phần mềm:** Đồng nghiệp đã tải từ trước chỉ cần bấm nút **"Kiểm tra & Cập nhật bản mới"** ở góc trên bên phải của phần mềm là ứng dụng tự tải bản `.exe` mới nhất về kiểm tra `SHA-256`, nâng cấp tại chỗ và tự khởi động lại ngay (giữ nguyên 100% Sổ Cái Tồn PO, danh mục mã hàng và lịch sử chứng từ).

## Tính năng chính

- **Tác vụ 1 — Làm trọn bộ chứng từ tờ khai xuất hàng:**
  - Tự động trừ lùi **Sổ Cái Tồn PO theo chuẩn FIFO** (hỗ trợ hoàn tác 1 chạm, đối chiếu tồn khách hàng, cộng dồn PO tuần mới và sửa tồn trực tiếp).
  - Tự động tách bộ chứng từ **`-1` (Lô B)** / **`-2` (Lô V)** hoặc gộp 1 bộ tùy theo thực tế đóng gói của Kho.
  - Xuất trọn bộ `.zip` gồm: `TPV-VM<YYMMDD>.pdf` (đã đóng dấu), `KHÁCH HÀNG.xlsx`, `XNK.xlsx`, `PO balance - da tru.xlsx`, `Tổng hợp chi tiết xuất hàng.xlsx`, `List chứng từ & BBGN.xlsx` (bản nháp trống tên xe) và `Hàng xuất ngày.xlsx`.
- **Tác vụ 2 — Xuất riêng `List chứng từ & BBGN` khi có biển số xe:**
  - Khi điều vận báo biển số xe & tài xế, điền thông tin xe để xuất ngay file `dd.mmm List chứng từ & BBGN PIONEER TPV.xlsx` chuẩn công thức và xóa sạch các sheet thừa.

## Phát triển & Tự đóng gói file `.exe` từ mã nguồn

```powershell
# Cài đặt môi trường với uv
uv sync

# Chạy bộ kiểm thử tự động
uv run pytest

# Đóng gói thành 1 file .exe độc lập duy nhất (xuất ra dist/release/CustomsHub-TPV.exe)
uv run python scripts/build_desktop_exe.py --onefile --name CustomsHub-TPV --version 1.0.2
```
