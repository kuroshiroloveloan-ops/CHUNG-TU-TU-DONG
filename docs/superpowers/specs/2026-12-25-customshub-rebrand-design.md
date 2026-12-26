# Thiết Kế Thương Hiệu & Logo Đa Khách Hàng `CustomsHub` (Bước 1)

**Ngày:** 2026-12-25  
**Phương án người dùng chọn:** Phương án B (`CustomsHub`)

## 1. Mục tiêu
Chuyển đổi nhận diện hình ảnh và tên gọi phần mềm từ bản gắn cố định `TPV` sang nền tảng đa doanh nghiệp / đa khách hàng **`CustomsHub — Hệ Thống Chứng Từ Xuất Hàng`**, đồng thời hiển thị khách hàng hiện tại dưới dạng huy hiệu hồ sơ đang mở (`Hồ sơ đang mở: PIONEER TPV`) làm nền tảng cho Bước 2 (Quản lý nhiều Profile & Tự học file mẫu).

## 2. Chi tiết nhận diện (Phương án B)
- **Biểu tượng phần mềm (`assets/app_icon.ico` & Topbar SVG + Favicon):**
  - Nền bo góc gradient xanh chàm đậm (`#1D4ED8` → `#172554`) với viền sáng mảnh (`#93C5FD`).
  - Khối kiện hàng Isometric 3D ở trung tâm (3 mặt `#F8FAFC`, `#93C5FD`, `#3B82F6`) — không chứa chữ `TPV` hay tên riêng của công ty nào.
  - Huy hiệu tròn cam vàng (`#F59E0B`, viền `#172554`) kèm mũi tên xuất khẩu trắng ở góc dưới phải.
  - Render siêu lấy mẫu `1024×1024` hạ mẫu `LANCZOS` xuống đủ 6 kích thước chuẩn Windows ICO (`16, 32, 48, 64, 128, 256`).
- **Tiêu đề cửa sổ & ứng dụng:**
  - `WINDOW_TITLE` (`desktop.py`), FastAPI `title` (`webapp/app.py`), HTML `<title>` và `.brand-title` (`index.html`): `CustomsHub — Hệ Thống Chứng Từ Xuất Hàng`.
  - Dòng mô tả phụ `.brand-sub`: `Tự động hóa Hồ sơ Hải quan · Sổ Cái PO FIFO · Đa khách hàng`.
- **Huy hiệu Hồ sơ khách hàng trên thanh công cụ (`.topbar-actions`):**
  - `#active-profile-badge`: `Hồ sơ đang mở: PIONEER TPV`.
- **Đóng gói & Shortcut Desktop:**
  - Giữ nguyên cấu trúc thư mục `dist/PIONEER_TPV_Chung_Tu/` để bảo toàn tuyệt đối dữ liệu `app_data/` (`po_ledger`, `jobs`, `bundled`), nhúng `app_icon.ico` mới vào `.exe` và cập nhật Shortcut ngoài Desktop kèm làm mới bộ nhớ đệm icon của Windows Explorer.
