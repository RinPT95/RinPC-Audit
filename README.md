# RINPC-AUDIT — Công Cụ Kiểm Tra, Nghiệm Thu Cấu Hình, Bản Quyền & Bảo Mật Máy Tính Toàn Diện

> **Bản quyền:** `Copyright © - Tiến Phạm - BQLDA ĐTXD Công trình Nông Nghiệp TP Đồng Nai`  
> **Chuẩn kỹ thuật:** `CLAUDE.md` (Kế thừa kỷ luật kỹ thuật từ hệ sinh thái `RinKey`)  
> **Tương thích:** Windows 10 / Windows 11 / Windows Server (Windows PowerShell 5.1 mặc định & PowerShell 7+)

---

## 1. Cách Chạy Nhanh Nhất (2 Phương Thức Linh Hoạt)

### Phương thức A — Thực thi trực tiếp 1 dòng lệnh ngay trên máy có Internet *(Không cần tải thủ công)*

#### 1. Mở Menu Tương Tác Đầy Đủ bằng **PowerShell** (Khuyên dùng `Run as Administrator`):
```powershell
irm https://raw.githubusercontent.com/RinPT95/RinPC-Audit/main/RinPC-Audit.ps1 | iex
```

#### 2. Mở Menu Tương Tác Đầy Đủ ngay từ **CMD (`cmd.exe`)**:
```cmd
powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; irm https://raw.githubusercontent.com/RinPT95/RinPC-Audit/main/RinPC-Audit.ps1 | iex"
```

#### 3. Lệnh 1 Dòng **Tự Nâng Quyền Admin + Quét Nghiệm Thu Toàn Diện A–Z + Xuất Thẳng Biên Bản Word (`.docx`) Ra Desktop & Mở Xem Ngay**:
* **Trong PowerShell:**
  ```powershell
  & ([scriptblock]::Create((irm https://raw.githubusercontent.com/RinPT95/RinPC-Audit/main/RinPC-Audit.ps1))) -Mode FullAll -AutoElevate -ExportWord -OpenReport
  ```
* **Trong CMD (`cmd.exe`):**
  ```cmd
  powershell -NoProfile -ExecutionPolicy Bypass -Command "[Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; & ([scriptblock]::Create((irm 'https://raw.githubusercontent.com/RinPT95/RinPC-Audit/main/RinPC-Audit.ps1'))) -Mode FullAll -AutoElevate -ExportWord -OpenReport"
  ```

---

### Phương thức B — Tải Bộ Công Cụ Về Máy / USB Đi Nghiệm Thu Offline

1. Tải kho mã nguồn (ZIP) hoặc tải 2 tệp [`RinPC-Audit.ps1`](RinPC-Audit.ps1) và [`CHAY_KIEM_TRA_MAY_1CLICK.bat`](CHAY_KIEM_TRA_MAY_1CLICK.bat) về cùng một thư mục (hoặc chép sẵn vào USB nghiệm thu).
2. Nhấp đúp **`CHAY_KIEM_TRA_MAY_1CLICK.bat`** — Công cụ tự động xin quyền **Administrator cao nhất**, bật chuẩn hiển thị tiếng Việt UTF-8 và mở Menu điều khiển.
3. Hoặc chạy trực tiếp từ PowerShell với từng tùy chọn chuyên biệt:
   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File .\RinPC-Audit.ps1 -Mode 1
   powershell -NoProfile -ExecutionPolicy Bypass -File .\RinPC-Audit.ps1 -Mode 4
   powershell -NoProfile -ExecutionPolicy Bypass -File .\RinPC-Audit.ps1 -Mode 6
   powershell -NoProfile -ExecutionPolicy Bypass -File .\RinPC-Audit.ps1 -Mode 7 -ExportWord -OpenReport
   ```

---

## 2. Bảng Phân Chia Các Tùy Chọn Chức Năng (`[1]` → `[8]`)

| Tùy chọn / Tham số `-Mode` | Nội dung kiểm tra chuyên sâu |
|---|---|
| **`[1]`** / `HardwareFull` | **Nghiệm thu Phần cứng Toàn diện:** Định danh máy (Tên máy, Hãng, Model, Tên mã Family, Mã SKU, Serial BIOS, UUID, Phát hiện Máy ảo VM, BIOS/UEFI, Secure Boot, TPM 2.0, Độ chai Pin Laptop) + CPU + Mainboard + RAM + Ổ cứng + Card Đồ họa + Màn hình + Thiết bị Ngoại vi. |
| **`[2]`** / `CoreUpgrade` | **Kiểm tra CPU, Mainboard, RAM & Khả năng Nâng cấp:** Xung cơ bản / Xung thực tế / Maximum Turbo CPU; Tên Mainboard, Chipset, Socket chuẩn, **hỗ trợ những dòng chip đời thứ bao nhiêu**, số khe RAM trống, **hỗ trợ RAM tối thiểu – tối đa bao nhiêu GB** và các hãng RAM chuẩn JEDEC tương thích. |
| **`[3]`** / `StorageGpuDevices` | **Kiểm tra Ổ cứng, Card Đồ họa & Ngoại vi Kết nối:** Dung lượng ổ cứng danh định & thực tế máy đọc, sức khỏe S.M.A.R.T & số giờ đã chạy (`PowerOnHours`); **Tách bạch Card Onboard (iGPU), VRAM Share từ RAM hệ thống & Card Rời (dGPU đọc chuẩn 64-bit không bị tràn 4GB)**; Màn hình EDID; Bàn phím, Chuột, Loa, Tai nghe, Webcam, Máy in, LAN/Wi-Fi giải mã đúng tên hãng sản xuất (`VID_xxxx`). |
| **`[4]`** / `LicenseAudit` | **Kiểm toán Bản quyền Toàn diện:** Bản quyền Windows (OEM BIOS / Retail / MAK / phát hiện KMS 180 ngày), Microsoft Office (phát hiện cả KMS & crack `Ohook`), **AutoCAD / Autodesk**, **WinRAR (`rarreg.key`)**, **Adobe (`AGS` / DLL / chặn `hosts`)**, **IDM** và **danh sách mọi phần mềm đang cài trên máy** kèm kiểm tra chữ ký số `Authenticode`. |
| **`[5]`** / `SecurityQuick` | **Quét Nhanh Virus / Hack Tools / Crack:** Kiểm tra Windows Defender, phát hiện lỗ hổng thư mục miễn quét (`ExclusionPath`), tiến trình giả mạo hệ thống, khóa khởi động ngầm (`Run`/`Scheduled Tasks`), file `hosts` và các thư mục nóng (`Temp`, `AppData`, `ProgramData`, `Public`, `Downloads`). |
| **`[6]`** / `SecurityDeep` | **Quét Sâu Toàn Bộ Ổ Đĩa (`Full Disk Deep Scan` — Quyền Admin cao nhất + `SeBackupPrivilege`):** Quét toàn bộ các phân vùng tìm Virus, RAT, CoinMiner, Hack Tools, KMS/Crack, tệp giả mạo hai đuôi (`.pdf.exe`). **Chỉ rõ đường dẫn mở thẳng tới file (`explorer.exe /select`) và đề xuất câu lệnh CMD & PowerShell dọn dẹp sạch** *(tuyệt đối không tự ý xóa ngầm)*. |
| **`[7]`** / `FullAll` | **CHẠY TẤT CẢ (Tổng Nghiệm Thu A–Z):** Thực thi trọn bộ Phần cứng `[1]` + Bản quyền `[4]` + Quét Bảo mật `[5]`. |
| **`[8]`** / `ExportWord` | **Xuất Biên bản Nghiệm thu Hoàn chỉnh ra Microsoft Word (`.docx`):** Kết xuất trực tiếp tệp `.docx` chuẩn quốc tế OpenXML thuần .NET (**chạy ngay cả trên máy mới nghiệm thu chưa cài Microsoft Office**), định dạng bảng biểu phân màu chuyên nghiệp, có khung ký nghiệm thu và đóng dấu bản quyền ở mọi trang. |

---

## 3. Kiểm Định Chất Lượng Mã Nguồn (`CLAUDE.md` Verification)

```bash
python3 scripts/verify_locks.py
```

---
*Copyright © - Tiến Phạm - BQLDA ĐTXD Công trình Nông Nghiệp TP Đồng Nai*
