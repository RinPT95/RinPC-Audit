# Hệ Thống Kiểm Tra, Nghiệm Thu Cấu Hình, Bản Quyền & Bảo Mật Máy Tính Toàn Diện

> **Bản quyền:** `Copyright © - Tiến Phạm - BQLDA ĐTXD Công trình Nông Nghiệp TP Đồng Nai`  
> **Tương thích:** Windows 10 / Windows 11 / Windows Server (CMD, Windows PowerShell 5.1 mặc định & PowerShell 7+, hỗ trợ tiếng Việt đầy đủ cả khi chạy quyền Administrator)

---

## 1. Chạy Trực Tiếp Bằng 1 Lệnh Ngắn Gọn Duy Nhất *(Máy Có Internet)*

Chỉ cần chạy **1 lệnh duy nhất** dưới đây, công cụ sẽ tự động cấu hình font tiếng Việt chuẩn và mở **Menu đầy đủ các chức năng `[1]` → `[9]`** để lựa chọn thao tác cần dùng:

* **Trong PowerShell** *(khuyên mở `Run as Administrator`)*:
  ```powershell
  irm rinpt95.github.io/pc|iex
  ```
* **Trong CMD (`cmd.exe`)**:
  ```cmd
  powershell "irm rinpt95.github.io/pc|iex"
  ```
* **Trang Web bấm Copy 1-Click & Tải Tool:** https://rinpt95.github.io/pc/web

---

## 2. Tải Bộ Công Cụ Về Máy / USB Đi Nghiệm Thu Offline

1. Tải trọn bộ ZIP mới nhất tại: https://github.com/RinPT95/RinPC-Audit/archive/refs/heads/main.zip (hoặc tải 2 tệp [`RinPC-Audit.ps1`](RinPC-Audit.ps1) và [`CHAY_KIEM_TRA_MAY_1CLICK.bat`](CHAY_KIEM_TRA_MAY_1CLICK.bat)).
2. Nhấp đúp **`CHAY_KIEM_TRA_MAY_1CLICK.bat`** — Công cụ tự động xin quyền **Administrator cao nhất**, bật chuẩn font tiếng Việt UTF-8 và mở Menu chọn chức năng `[1]..[9]`.

---

## 3. Các Chức Năng Trong Menu Tùy Chọn (`[1]` → `[9]`)

| Tùy chọn trên Menu | Nội dung thực thi chuyên sâu |
|---|---|
| **`[1]`** | **Nghiệm thu Phần cứng Toàn diện:** Định danh máy (Tên máy, Hãng, Model, Family, Mã SKU, Serial BIOS, UUID, Phát hiện Máy ảo VM, BIOS/UEFI, Secure Boot, TPM 2.0, Độ chai Pin Laptop) + CPU + Mainboard + RAM + Ổ cứng + Card Đồ họa + Màn hình + Thiết bị Ngoại vi. |
| **`[2]`** | **Kiểm tra CPU, Mainboard, RAM & Khả năng Nâng cấp:** Xung cơ bản / Xung thực tế / Maximum Turbo CPU; Tên Mainboard, Chipset, Socket chuẩn, **hỗ trợ những dòng chip đời thứ bao nhiêu**, số khe RAM trống, **hỗ trợ RAM tối thiểu – tối đa bao nhiêu GB** và các hãng RAM tương thích. |
| **`[3]`** | **Kiểm tra Ổ cứng, Card Đồ họa & Ngoại vi Kết nối:** Dung lượng ổ cứng danh định & thực tế máy đọc, sức khỏe S.M.A.R.T & số giờ đã chạy; **Tách bạch Card Onboard (iGPU), VRAM Share từ RAM hệ thống & Card Rời (dGPU đọc chuẩn 64-bit >4GB)**; Màn hình EDID; Bàn phím, Chuột, Loa, Tai nghe, Webcam, Máy in, LAN/Wi-Fi giải mã tên hãng sản xuất (`VID_xxxx`). |
| **`[4]`** | **Kiểm toán Bản quyền Toàn diện:** Bản quyền Windows (OEM BIOS / Retail / MAK / phát hiện KMS 180 ngày), Microsoft Office (phát hiện cả KMS & crack `Ohook`), **AutoCAD / Autodesk**, **WinRAR (`rarreg.key`)**, **Adobe (`AGS` / DLL / chặn `hosts`)**, **IDM** và **danh sách mọi phần mềm đang cài trên máy** kèm kiểm tra chữ ký số `Authenticode`. |
| **`[5]`** | **Quét Nhanh Virus / Hack Tools / Crack:** Kiểm tra Windows Defender, phát hiện lỗ hổng thư mục miễn quét (`ExclusionPath`), tiến trình giả mạo hệ thống, khóa khởi động ngầm (`Run`/`Scheduled Tasks`), file `hosts` và các thư mục nóng (`Temp`, `AppData`, `ProgramData`, `Public`, `Downloads`). |
| **`[6]`** | **Quét Sâu Toàn Bộ Ổ Đĩa (`Full Disk Deep Scan` — Quyền Admin cao nhất + `SeBackupPrivilege`):** Quét toàn bộ các phân vùng tìm Virus, RAT, CoinMiner, Hack Tools, KMS/Crack, tệp giả mạo hai đuôi (`.pdf.exe`). **Chỉ rõ đường dẫn mở thẳng tới file (`explorer.exe /select`) và đề xuất câu lệnh CMD & PowerShell dọn dẹp sạch** *(không tự ý xóa ngầm)*. |
| **`[7]`** | **CHẠY TẤT CẢ (Tổng Nghiệm Thu A–Z):** Thực thi trọn bộ Phần cứng `[1]` + Bản quyền `[4]` + Quét Bảo mật `[5]`. |
| **`[8]`** | **Xuất Biên bản Nghiệm thu Hoàn chỉnh ra Microsoft Word (`.docx`):** Kết xuất trực tiếp tệp `.docx` chuẩn quốc tế OpenXML thuần .NET (**chạy ngay cả trên máy mới nghiệm thu chưa cài Microsoft Office**), định dạng bảng biểu phân màu chuyên nghiệp, có khung ký nghiệm thu và đóng dấu bản quyền ở mọi trang. |
| **`[9]`** | **Gỡ Cài Đặt Sạch Phần Mềm (bắt buộc quyền Admin, tự xin UAC):** Chọn 1 hoặc nhiều danh mục: AutoCAD (mọi phiên bản), Photoshop (mọi phiên bản), Microsoft Office (mọi phiên bản), Phần mềm PDF (Foxit, Adobe Acrobat/Reader, ABBYY...), Windows.old, Bộ Adobe Creative Cloud, Diệt virus bên thứ ba (McAfee, Norton, Kaspersky...), Tiện ích hãng phần cứng (Armoury Crate, MSI Center, Intel DSA, GeForce Experience — **giữ nguyên driver**), Thành phần Windows (Edge, Copilot, OneDrive). Hiển thị **danh sách xem trước + cảnh báo đỏ sao lưu dữ liệu + xác nhận `Y/N`** (Windows.old / thành phần Windows phải gõ thêm `XOA`), tạo **System Restore Point**, gỡ tự động ẩn bằng trình gỡ chính hãng (MSI / Office C2R / Autodesk ODIS / Adobe HDBox / Inno / NSIS), dọn thư mục sót an toàn và lưu nhật ký `.txt` ra Desktop. **Không bao giờ gỡ** Visual C++, .NET, WebView2, Windows Defender, DirectX, driver; **không đụng** Desktop/Documents/Downloads/OneDrive của người dùng. |
| **`[A]`** | **Nâng lên Quyền hạn Cao nhất (`Administrator + SeBackupPrivilege`)** ngay từ trong Menu. |

---

## 4. Kiểm Định Chất Lượng Mã Nguồn (`CLAUDE.md` Verification)

```bash
python3 scripts/verify_locks.py
```

---
*Copyright © - Tiến Phạm - BQLDA ĐTXD Công trình Nông Nghiệp TP Đồng Nai*
