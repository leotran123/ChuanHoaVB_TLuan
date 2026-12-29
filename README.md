# Add-in Thể thức Văn bản (Word & Excel) — Bản cá nhân hóa xã Ia Ly

**T'Luan (`0903533468`) — Phòng Kinh tế, UBND xã Ia Ly, tỉnh Gia Lai**

Bộ Add-in hỗ trợ chuẩn hóa thể thức văn bản hành chính theo **Nghị định 30/2020/NĐ-CP** (Chính quyền, Công an, Quân đội, MTTQ) và **Hướng dẫn 05-HD/VPTW** (Khối Đảng) trên Microsoft Word, kèm chuẩn hóa trang in A4 trên Microsoft Excel.

---

## Cấu trúc thư mục

- `TheThucVanBan.dotm` — Add-in Microsoft Word (tab **THỂ THỨC VĂN BẢN**).
- `TheThucVanBan_Excel.xlam` — Add-in Microsoft Excel (tab **CHUẨN HÓA IN**).
- `CaiDat.bat` / `GoCaiDat.bat` — Cài đặt / gỡ cài đặt tự động vào `Word\STARTUP` và `Excel\XLSTART`.
- `HuongDan.txt` — Tài liệu hướng dẫn cài đặt và sử dụng chi tiết.
- `src/word/` — Toàn bộ mã nguồn VBA (`.bas`, `.cls`, `.frm`) và giao diện Ribbon (`customUI14.xml`) của Add-in Word.
- `src/excel/` — Toàn bộ mã nguồn VBA (`.bas`, `.frm`) và giao diện Ribbon (`customUI14.xml`) của Add-in Excel.

---

## Các điểm đã cá nhân hóa cho xã Ia Ly

- **Thông tin hiển thị & liên hệ:** `T'Luan 0903533468 - Phòng Kinh tế, UBND xã Ia Ly`; nút **Góp ý** kết nối trực tiếp Zalo `0903533468`.
- **Cập nhật chủ động qua GitHub Releases:** Nút **Cập nhật** mở trực tiếp [trang phát hành mới nhất](https://github.com/leotran123/ChuanHoaVB_TLuan/releases/latest) để tải `ChuanHoaVB_TLuan.zip` (Add-in vẫn hoạt động hoàn toàn ngoại tuyến, không tự gửi dữ liệu ra ngoài).
- **Nạp sẵn danh sách đơn vị chuẩn xã Ia Ly** (mặc định Khối **Chính quyền**, địa danh **`Ia Ly`**):
  - *Chính quyền:* UBND xã Ia Ly, Phòng Kinh tế (Trưởng phòng: Nguyễn Tiến Hoàn), Văn phòng HĐND - UBND, Phòng Văn hóa - Xã hội, Trung tâm Phục vụ Hành chính công.
  - *MTTQ:* Ủy ban MTTQ Việt Nam xã Ia Ly.
  - *Công an:* Công an xã Ia Ly.
  - *Quân đội:* Ban Chỉ huy Quân sự xã Ia Ly.
  - *Đảng:* Đảng ủy xã Ia Ly, Văn phòng Đảng ủy, Ban Xây dựng Đảng, Ủy ban Kiểm tra.

---

## Cài đặt nhanh

### Cách 1: Dùng duy nhất 1 tệp cài đặt `.exe` (Khuyên dùng)
1. Tải tệp `CaiDat_ChuanHoaVB_TLuan.exe` tại [trang phát hành mới nhất](https://github.com/leotran123/ChuanHoaVB_TLuan/releases/latest).
2. Lưu và đóng toàn bộ Microsoft Word và Excel.
3. Nhấp đúp `CaiDat_ChuanHoaVB_TLuan.exe` → bấm **Cài đặt ngay**.

### Cách 2: Dùng bộ cài giải nén `.zip`
1. Lưu và đóng toàn bộ cửa sổ Microsoft Word và Excel.
2. Nhấp đúp `CaiDat.bat` và chờ thông báo `Cai dat xong`.
3. Mở lại Word (tab **THỂ THỨC VĂN BẢN**) hoặc Excel (tab **CHUẨN HÓA IN**) để sử dụng.
