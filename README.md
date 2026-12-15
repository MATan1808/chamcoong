# 📋 360 ORG — Bảng Chấm Công (Desktop & CLI)

Ứng dụng quản lý và xuất bảng chấm công tự động từ Odoo ERP (`vuahethong.net`) dành cho cán bộ nhân viên **360 CORP**. Hỗ trợ cả giao diện đồ họa **PyQt5 Desktop** và công cụ dòng lệnh **CLI**.

---

## ✨ Tính năng nổi bật

- 🔐 **Xác thực an toàn**: Đăng nhập trực tiếp qua REST API Odoo của hệ thống `vuahethong.net`.
- ⏱️ **Làm sạch & Chuẩn hóa thông minh**:
  - Tự động chuẩn hóa **8 giờ chuẩn** cho các ngày quên check-out hoặc lỗi micro-check.
  - Sắp xếp các ca trong ngày theo trình tự thời gian check-in.
  - Tự động nhận diện và tính công cho ngày hiện tại (trạng thái "Đang làm việc").
- 📅 **Đầy đủ ngày công & Nghỉ lễ (Cập nhật 2026)**:
  - Tự động điền đủ toàn bộ ngày làm việc T2 – T7 (loại trừ Chủ Nhật).
  - Tự động nhận diện đầy đủ các ngày nghỉ lễ có lương theo quy định Nhà nước năm 2026: Tết Dương lịch (01/01), Tết Nguyên đán Bính Ngọ (16–20/02/2026), Nghỉ bù Giỗ Tổ Hùng Vương (27/04/2026), 30/4 & 01/5, Quốc khánh (01/09 & 02/09/2026), và **Ngày Văn hóa Việt Nam (24/11)**.
- 📊 **Phân nhóm theo tháng dương lịch**:
  - Chia kỳ công chuẩn theo từng tháng dương lịch (Tháng 7, Tháng 8, Tháng 9...).
  - Checkbox cho phép chọn xuất riêng từng tháng hoặc gộp nhiều tháng vào 1 file Excel.
  - Tự động đặt tên file theo tháng được chọn (VD: `cham_cong_T07_2026.xlsx`, `cham_cong_T07_T08_2026.xlsx`).
- 👁️ **Tùy chọn hiển thị giờ làm**: Cho phép bật/tắt cột "Giờ làm (h)" trong file Excel theo yêu cầu của phòng Nhân sự.
- 🚪 **Đa tài khoản**: Hỗ trợ nút Đăng xuất để chuyển đổi giữa các tài khoản nhân viên nhanh chóng.
- 📱 **Giao diện Responsive**: Tự động co giãn theo kích thước cửa sổ, hỗ trợ cuộn mượt mà trên màn hình nhỏ.

---

## 📦 Tải bản cài đặt Release (Không cần cài Python)

Truy cập mục [Releases](https://github.com/MATan1808/chamcoong/releases) để tải bản phù hợp với hệ điều hành:

| Hệ điều hành | Định dạng | Tải về |
|---|---|---|
| **Linux (x86_64)** | `.tar.gz` (Executable) | `chamcong-linux-x86_64.tar.gz` |
| **Windows (x64)** | `.zip` (`.exe`) | `chamcong-windows-x64.zip` |
| **macOS** | `.zip` (App bundle) | `chamcong-macos.zip` |

---

## 🛠️ Cài đặt từ mã nguồn (Dành cho Developer)

### Yêu cầu:
- Python 3.10 trở lên
- Git

### Các bước cài đặt:
```bash
# Clone repository
git clone git@github.com:MATan1808/chamcoong.git
cd chamcoong

# Tạo môi trường ảo
python3 -m venv .venv
source .venv/bin/activate  # Trên Windows: .venv\Scripts\activate

# Cài đặt thư viện
pip install -r requirements.txt
```

### Chạy ứng dụng Desktop (GUI):
```bash
python3 app.py
```

### Chạy công cụ dòng lệnh (CLI):
```bash
# Lấy và xuất bảng công từ ngày 20/07/2026
python3 export_chamcong.py -e your_email@360.org.vn -p your_password -s 2026-07-20
```

---

## 🏗️ Hướng dẫn đóng gói ứng dụng (Build Executable)

Để đóng gói ứng dụng thành file chạy độc lập:

```bash
pip install pyinstaller

# Trên Linux:
pyinstaller --noconfirm --onefile --windowed --name "chamcong-linux-x86_64" app.py

# Trên Windows (PowerShell / CMD):
pyinstaller --noconfirm --onefile --windowed --name "chamcong-windows-x64" app.py

# Trên macOS:
pyinstaller --noconfirm --onefile --windowed --name "chamcong-macos" app.py
```

File thực thi sau khi đóng gói sẽ nằm trong thư mục `dist/`.

---

## 🚀 Tự động hóa CI/CD Release

Repository được tích hợp sẵn GitHub Actions workflow `.github/workflows/release.yml`.
Khi push git tag mới:
```bash
git tag -a v1.0.0 -m "Release v1.0.0"
git push origin v1.0.0
```
GitHub Actions sẽ tự động build trên cả 3 môi trường **Ubuntu**, **Windows**, **macOS** và tạo bản GitHub Release chính thức đính kèm đầy đủ file tải.

---

## 📝 Lịch sử thay đổi (Changelog)

### v1.2.0 (2026-12-15)
- **[IMPROVE]** Thiết kế lại toàn diện giao diện Desktop PyQt5 theo chuẩn Unslop (Ledger Paper + Navy Ink): loại bỏ toàn bộ emoji trang trí, thay bằng bộ icon vector SVG sắc nét (`QSvgRenderer`) và `CrispControlStyle` vẽ dấu tick checkbox vector.
- **[IMPROVE]** Tách riêng màn hình đăng nhập (card căn giữa gọn gàng, không còn khoảng trống thừa) và màn hình làm việc (top bar 1 dòng kèm chấm xanh trạng thái kết nối `vuahethong.net`).
- **[IMPROVE]** Chuyển 3 thẻ thống kê sang thẻ trắng viền mảnh hairline, số liệu monospace thẳng hàng; gom nhóm rõ ràng phần chọn kỳ công và tùy chọn xử lý.
- **[FIX]** Xử lý dứt điểm lỗi cắt chữ tên tab (`T07/2026` … `T11/2026`), ẩn cột số thứ tự dọc bị trùng với cột `STT`, và căn lại độ rộng từng cột bảng chấm công (cột `Check In` / `Check Out` dùng font monospace).

### v1.1.0 (2026-12-15)
- **[NEW]** Tùy chọn **`Chuẩn hóa 8h (chỉnh ngày lố/thiếu giờ)`**: tự động đưa check-in bất thường (`< 07:00` hoặc `>= 09:00`) về `08:00 – 17:00`, và tự kéo check-out bị lố (`>= 18:00`) hoặc thiếu giờ (`< 8h45`) về đủ 8h công (+1h nghỉ trưa).
- **[NEW]** Tùy chọn **`Bù đủ 26 công/tháng`**: tự động bù thêm 1 ngày công (`08:00 – 17:00`) cho các tháng đủ tháng có 5 Chủ Nhật (chỉ được 25 ngày T2–T7 như Tháng 11/2026).
- **[NEW]** Tùy chọn **`Hiển thị cột Ghi chú`**: bỏ tick để xuất file Excel 4 cột sạch đẹp (`STT | Ngày | Check In | Check Out`), tiêu đề căn giữa chuẩn `A1:D1`, nền xen kẽ trắng/xanh đồng nhất; khi bật tự mở rộng cột Ghi chú (`width = 44`) không bị cắt chữ.
- **[NEW]** Cho phép **bấm đúp sửa trực tiếp** `Check In`, `Check Out`, `Ghi chú` ngay trên bảng xem trước trong ứng dụng trước khi xuất Excel.
- **[NEW]** Tùy chọn **`Lưu thêm ra Desktop`** khi xuất Excel và tự động nhớ Email / Ngày bắt đầu (không lưu mật khẩu) qua `.chamcong_config.json`.

### v1.0.1 (2026-12-15)
- **[NEW]** Cập nhật đầy đủ lịch nghỉ lễ có lương năm 2026: bổ sung **Ngày Văn hóa Việt Nam (24/11)**, Tết Nguyên đán Bính Ngọ (16–20/02/2026), Nghỉ bù Giỗ Tổ Hùng Vương (27/04/2026), Quốc khánh (01/09 & 02/09/2026).
- **[FIX]** Sửa đường dẫn xuất file Excel khi chạy từ bản đóng gói `.exe` PyInstaller (`--onefile`): lưu trực tiếp vào thư mục `<app_root>/<year>/` thay vì thư mục tạm `Temp\_MEI...`.
- **[FIX]** Sửa đường dẫn `OUTPUT_DIR` cứng của Linux trong `export_chamcong.py` sang đường dẫn động theo thư mục ứng dụng.
- **[IMPROVE]** Cải thiện giao diện chọn tháng (lưới 3 cột) và bật cuộn tab khi có nhiều tháng.

---

## 📄 Bản quyền & Tác giả

- **Phát triển bởi**: 360 CORP Dev Team
- **Liên hệ hỗ trợ**: support@360.org.vn
