# Thiết kế: Kho hóa đơn đầu vào

Trạng thái: **đề xuất, chưa triển khai**.

## 1. Bối cảnh và phạm vi

- Người dùng: 1–2 công ty (MST) của chủ repo, chạy trên **một máy Windows**.
- Dữ liệu lưu **trên máy**, không có server, không có cơ sở dữ liệu ngoài.
- Nguồn hóa đơn:
  1. Cổng GDT (đã có): danh sách + XML hóa đơn **mua vào**.
  2. Gmail cá nhân: email có **file đính kèm** XML/PDF.
  3. Gmail cá nhân: email chỉ có **link tải** (ưu tiên nhà cung cấp **VNPT**).
  4. **Ảnh chụp/scan** hóa đơn in ra.
- Giữ nguyên quy tắc của repo: PowerShell 5.1/7, không thêm thư viện ngoài,
  không lưu mật khẩu/token dạng rõ, không đưa dữ liệu thật vào test.

## 2. Ý tưởng chính

Danh sách hóa đơn mua vào trên **GDT là nguồn gốc**. Mỗi hóa đơn có một khóa:

```
<MST người bán>|<KHMSHDon><KHHDon>|<SHDon bỏ số 0 đầu>
ví dụ: 0100684378|1C26TAA|123
```

Mọi nguồn khác (Gmail, link VNPT, ảnh) chỉ **gắn file vào đúng khóa đó**.
Nhờ vậy:

- Biết ngay hóa đơn nào **đã có / còn thiếu** XML, PDF gốc.
- Phát hiện hóa đơn nhận qua email nhưng **không có trên GDT** (cần kiểm tra).
- Phát hiện **lệch tiền** giữa XML nhà cung cấp gửi và dữ liệu GDT.

## 3. Cấu trúc lưu trữ

Thư mục mặc định `kho/` (cấu hình bằng `KHO_DIR`, thêm vào `.gitignore`):

```
kho/
  <MST công ty>/
    danh-muc.json            # danh mục hóa đơn đầu vào (nguồn sự thật cục bộ)
    gmail-da-xu-ly.json      # id email đã quét, để không xử lý lại
    cho-ghep/                # file chưa xác định được hóa đơn (chờ ghép tay)
    hoa-don/
      <MST người bán>/
        <KHMSHDon><KHHDon>_<SHDon>/
          gdt.xml            # XML tải từ GDT
          ncc.xml            # XML gốc nhà cung cấp gửi (email/link)
          ncc.pdf            # PDF gốc nhà cung cấp
          anh-1.jpg          # ảnh hóa đơn in (nếu có)
```

Một bản ghi trong `danh-muc.json`:

| Trường | Ý nghĩa |
|---|---|
| `Khoa` | khóa ở mục 2 |
| `MstBan`, `TenBan` | người bán |
| `KyHieuMau`, `KyHieu`, `SoHoaDon`, `NgayLap` | định danh hóa đơn |
| `TienTruocThue`, `TienThue`, `TongTien` | số tiền theo GDT |
| `TrangThaiGdt` | `tthai` từ GDT (dùng nhãn trong `src/LinkTraCuu.ps1`) |
| `CoXmlGdt`, `CoXmlNcc`, `CoPdfNcc`, `SoAnh` | đã có file nào |
| `DoiChieu` | `Khop`, `LechTien`, `KhongCoTrenGdt`, `ThieuFile` |
| `NguonNcc` | `gmail:<messageId>`, `link`, `anh`, `tay` |
| `GhiChu`, `CapNhatLuc` | ghi chú của người dùng, thời điểm cập nhật |

JSON đủ cho vài chục nghìn hóa đơn/năm của 1–2 công ty. Ghi file theo kiểu
ghi tạm rồi đổi tên (giống `Save-HddtDesktopSettings`) để không hỏng khi tắt
ngang.

## 4. Lộ trình

### Giai đoạn 1 — Kho + đồng bộ từ GDT + báo cáo

- `src/InvoiceStore.ps1`: đọc/ghi `danh-muc.json`, tạo khóa, gắn file.
- Đồng bộ: sau khi `Invoke-Hddt.ps1` tải hóa đơn **mua vào**, nạp XML trong
  `output/xml/purchase` vào kho (tái sử dụng `ConvertFrom-InvoiceXml`).
- Báo cáo Excel riêng `KhoHoaDon_<MST>_<từ>_<đến>.xlsx`: danh sách, cột trạng
  thái file, lọc "còn thiếu PDF/XML gốc". Tách khỏi workbook GDT để không đụng
  bố cục trong `docs/EXCEL_FORMAT.md`.
- Entry point `Invoke-KhoHoaDon.ps1 -Action DongBoGdt|BaoCao`, sau đó thêm tab
  trên giao diện WPF.

### Giai đoạn 2 — Gmail: file đính kèm

- **Gmail API** (không dùng IMAP): API trả sẵn từng phần đính kèm nên không phải
  tự viết bộ đọc MIME.
- Đăng nhập Google kiểu ứng dụng desktop: OAuth 2.0 + PKCE, redirect về
  `http://127.0.0.1:<cổng ngẫu nhiên>` (`HttpListener`), quyền
  **`gmail.readonly`** (chỉ đọc, không xóa/gửi mail).
- Refresh token lưu **mã hóa DPAPI** theo user Windows
  (`ConvertFrom-SecureString`), không lưu dạng rõ, không ghi vào log.
- Quét: `has:attachment (filename:xml OR filename:pdf OR filename:zip)` trong
  khoảng ngày chọn; bỏ qua email đã có trong `gmail-da-xu-ly.json`.
- Xử lý từng file:
  - XML: parse → lấy khóa → kiểm tra **MST người mua đúng công ty** → lưu `ncc.xml`.
  - PDF đi cùng XML trong một email → gắn cùng khóa.
  - PDF đi một mình → thử đoán từ tên file/tiêu đề email; không chắc thì để
    `cho-ghep/` cho người dùng ghép tay.
  - ZIP → giải nén có giới hạn dung lượng và chặn đường dẫn ra ngoài thư mục.
- File từ email là **dữ liệu không tin cậy**: đọc XML tắt DTD/entity ngoài,
  không bao giờ chạy file đính kèm.

Việc người dùng tự làm một lần (có hướng dẫn kèm theo): tạo project Google
Cloud → bật Gmail API → tạo OAuth client loại *Desktop app* → tải
`client_secret.json`. Lưu ý: nếu để màn hình đồng ý ở chế độ *Testing*, Google
hết hạn refresh token sau khoảng 7 ngày và phải đăng nhập lại; cần kiểm tra
lại cách cấu hình để dùng lâu dài cho cá nhân khi triển khai.

### Giai đoạn 3 — Gmail: link tải VNPT

- Email VNPT thường có link cổng tra cứu và **mã tra cứu (Fkey)**; bảng
  `LinkTraCuu` đã ghi VNPT dùng trường `Fkey`.
- **Chưa thể viết ngay**: cần email mẫu thật (đã che MST/tên) và bản ghi HAR
  khi tải tay trên cổng VNPT để biết chính xác các bước. Không đoán endpoint
  (quy tắc trong `AGENTS.md`).
- Nếu cổng VNPT có CAPTCHA hoặc chặn tự động: ghi lại link + mã tra cứu vào
  danh mục để người dùng bấm mở và tải tay, rồi kéo file vào kho.

### Giai đoạn 4 — Ảnh hóa đơn in ra

- Không cố "tải file từ ảnh". Đọc chữ trong ảnh để lấy **MST người bán, ký
  hiệu, số hóa đơn**, rồi tìm trong kho; nếu chưa có thì tra GDT
  (`Get-GdtInvoiceDetail` đã có) để lấy XML.
- OCR dùng **Windows.Media.Ocr** có sẵn trong Windows 10/11 (cần gói ngôn ngữ
  tiếng Việt), không gọi dịch vụ ngoài.
- Ký hiệu theo TT78 có dạng `C26TAA`/`K26TAA` nên lọc được bằng biểu thức
  chính quy; người dùng **xác nhận** kết quả đọc trước khi lưu.

## 5. Kiểm thử

- Fixture XML giả (MST giả), mô phỏng Gmail API bằng cách ghi đè
  `Invoke-RestMethod` như `tests/Run-UpdateTests.ps1` đang làm.
- Test hồi quy: tạo khóa, chống trùng, ghép XML+PDF cùng email, từ chối XML
  không đúng MST người mua, ZIP chứa đường dẫn `..`, ghi `danh-muc.json` an toàn.

## 6. Câu hỏi còn mở

1. Email mẫu VNPT (đã che thông tin) và HAR tải tay — cần cho giai đoạn 3.
2. PDF gốc có bắt buộc không, hay XML (GDT hoặc nhà cung cấp) là đủ cho kế toán?
3. Phiên bản Windows trên máy dùng (để kiểm tra OCR tiếng Việt).
