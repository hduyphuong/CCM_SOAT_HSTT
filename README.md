# Soát HSTT — webapp quản lý chi phí & hợp đồng (V1)

Trang web (GitHub Pages) + **engine chạy trên máy anh**. Hồ sơ thanh toán chỉ đi qua trang tới engine ở `127.0.0.1`; **không có dữ liệu nào lưu lên mạng**. Repo này chỉ chứa code.

## Chạy
1. Bấm đúp `chay_engine.bat` (hoặc `python engine\app.py`) → engine chạy tại `http://127.0.0.1:8765`.
2. Mở trang (`docs/index.html` trên GitHub Pages, hoặc chạy thử tại máy: `python -m http.server 5500 --directory docs` rồi mở `http://localhost:5500`).
3. Lần đầu Chrome hỏi **"cho phép truy cập thiết bị trong mạng nội bộ"** → bấm **Cho phép** (Chrome 142+ bắt buộc, chỉ hỏi 1 lần).

## Luồng
Nạp HSTT (đội / NTP / NCC) **hoặc hồ sơ thanh toán gửi CĐT (doanh thu)** → phân loại (HĐ, đối tác, đợt, loại hồ sơ) → tự kiểm 4 lớp (hồ sơ · theo HĐ · số học · đợt trước + ngân sách) → anh duyệt
(**Đồng ý** ghi sổ · **Yêu cầu chỉnh sửa** · **Trả đội**; còn cờ CHẶN thì khoá Đồng ý) → ghi sổ vào file khung Excel → báo cáo.

Engine chỉ nhận lệnh từ trang ghi trong `<DATA>\_CAU_HINH\trang.txt` (VD `https://ten-tai-khoan.github.io`) và từ `localhost`.

## Chạy engine
- **Chạy ẩn, tự bật khi đăng nhập Windows** (khuyên dùng): Task Scheduler tác vụ `Engine soat HSTT` → `pythonw engine\chay_an.pyw` (không cửa sổ, log ở `<DATA>\_CAU_HINH\log\engine.log`, đã chạy thì không bật bản thứ 2). Bật tay: `schtasks /run /tn "Engine soat HSTT"` · tắt: `tat_engine.bat`.
- Chạy có cửa sổ (gỡ lỗi): `chay_engine.bat` — đóng cửa sổ là engine tắt.

## Vị trí dữ liệu (`<DATA>`)
Ghi ở **một file trên máy chạy engine**, không lên git: `engine\cau_hinh_may.json`
```json
{"DATA": "<thư mục dữ liệu — ổ máy, hoặc thư mục Google Drive đồng bộ>"}
```
Đổi ổ / đổi máy / đổi công ty ⇒ chuyển nguyên thư mục `<DATA>` rồi **sửa đúng 1 dòng này** và khởi động lại engine.
Mọi đường dẫn bên trong `<DATA>` (file khung, hồ sơ đã nạp, hồ sơ đã xếp) đều lưu **tương đối** nên không phải sửa gì thêm.
Để trên Drive: chỉ **một máy** chạy engine ghi sổ; người khác được chia sẻ quyền **Người xem**.

## Cây thư mục `<DATA>` (xem `engine/cay.py`)
```
_CAU_HINH\        du_an.json · trang.txt · log\
_DUNG_CHUNG\      hồ sơ dùng cho nhiều dự án (HĐ nguyên tắc NCC, bảng giá chung)
<MÃ_DỰ_ÁN>\
  00_KHUNG\       file khung Excel CCM v3 (+ _backup\ trước mỗi lần ghi sổ)
  01_THIET_LAP\   01_BOQ_CDT · 02_NGAN_SACH · 03_GOI_THAU\CHON_THAU
  10_THU_CDT\     HOP_DONG · HSTT\Dxx_YYYYMMDD
  20_CHI_DOI_TAC\ <DTC|NTP|NCC|DVK>_<mã đối tác>\ HOP_DONG · BAO_GIA · HSTT\Dxx_YYYYMMDD · QUYET_TOAN
  30_BAO_CAO\     <YYYY-MM-DD>
  _HE_THONG\      nap\ (bản gốc đã nạp, chỉ đọc) · so_nap.json — engine quản lý
```
`_CAU_HINH\du_an.json` — mỗi dự án trỏ tới file khung (đường dẫn tương đối so với `<DATA>`):
```json
{"DU_AN_A": {"ten": "Tên dự án", "khung": "DU_AN_A\\00_KHUNG\\CCM_DU_AN_A.xlsx"}}
```
HSTT được duyệt và ghi sổ thành công ⇒ engine tự chép bản gốc vào `…\HSTT\Dxx_YYYYMMDD\` của đúng CĐT / đối tác.

## Nguồn số liệu: file Excel BCTC trên máy (không cần engine)

Cụm báo cáo **Tổng quan · Hợp đồng · Bill thanh toán · BC Tài chính · Đối tác** giữ nguyên. Ngoài engine, trang có thể lấy số trực tiếp từ file BCTC Excel (VĐ4: `CCM_VD4_BAO_CAO_TAI_CHINH.xlsx`). Tên sheet được phép có tiền tố như `B3.Data-Thanh toán` hay `B1. BCTC`.

- Ở góc dưới menu trái, bấm **＋ Thêm file BCTC Excel** để nạp file. Mỗi file là một dự án trong ô **DỰ ÁN**, nằm ở nhóm "📄 File Excel trên máy" cạnh các dự án của engine. Nhiều dự án thì nạp nhiều file.
- Trình duyệt nhớ danh sách file. Lần sau mở trang, nếu trình duyệt hỏi quyền đọc file thì bấm **↻ Mở lại file**.
- Dự án đang chọn được kiểm mỗi 5 giây và mỗi khi quay lại tab: anh **Lưu (Ctrl+S) trong Excel** là các tab tự vẽ lại.
- Nút **✕** bỏ dự án khỏi danh sách; file trên máy không bị xoá. Các tab Nghiệp vụ vẫn cần dự án của engine.
- File được đọc ngay trong trình duyệt (SheetJS), **không gửi lên mạng**. Trang chỉ đọc giá trị Excel đã tính.
- Tự cập nhật cần **Chrome hoặc Edge**. Trình duyệt khác phải chọn lại file sau mỗi lần lưu.

Sheet trang đọc và tab dùng sheet đó:

| Sheet | Dùng cho |
|---|---|
| BC_TongQuan_In | Các chỉ số CVR (thay R1_CVR) |
| R_NS | Ngân sách theo mã NS (thay R2) — tự dò mã NS ở A. BCTC |
| HD_DoiTac | Danh mục hợp đồng — **anh nhập** |
| HD_ChiTiet (B5.1) | Dòng HĐ theo khối lượng × đơn giá — **anh nhập**; KL lũy kế tự cộng từ Data-Thanh toán |
| TT_CDT | Thanh toán với CĐT theo đợt — **anh nhập** khấu trừ; giá trị kỳ tự cộng từ B4.1 |
| TT_CDT_ChiTiet (B4.1) | KL nghiệm thu CĐT theo đợt × dòng BOQ — **anh nhập** |
| Data-Thanh toán (cột Y Mã HĐ) | Bill đối tác |
| DongTien | Dòng tiền (thay R5) — tháng tự sinh theo thời gian HĐ |
| Kiem_Tra | Phép kiểm (thay 90_Check) |
| A. BCTC | Đơn vị dự kiến, lãi lỗ theo hạng mục (thay R7) |
| Data | Danh sách đối tác |

Mã nguồn: `docs/nguon_excel.js`.

## An toàn ghi sổ
Backup trước · Excel COM `DispatchEx` (không đụng Excel đang mở) · chép dòng mẫu giữ công thức · tính lại và **tự kiểm lũy kế = HSTT (≤ 10 đ)** · lệch ⇒ **không lưu**, file giữ nguyên · kiểm lại ngay trước khi ghi · hồ sơ đã ghi sổ không ghi lần 2.

## Mã nguồn
| File | Việc |
|---|---|
| `engine/doc_hstt.py` | đọc HSTT đội / NTP / NCC (tự dò cột theo tiêu đề) |
| `engine/kiem.py` | đọc khung · phân loại · 4 lớp kiểm |
| `engine/ghi_so.py` | kế hoạch ghi + ghi sổ bằng Excel COM |
| `engine/cdt.py` | phía CĐT: đọc hồ sơ gửi CĐT, kiểm với BOQ HĐ CĐT; khấu trừ/phạt/cấp vật tư ghi CHI bên đối tác |
| `engine/app.py` | API (stdlib, không cần cài thêm gói) |
| `docs/index.html` | giao diện |
