# Chế độ QLCL GXD (template .xlsm của phần mềm Quản lý chất lượng GXD)

Dùng khi file mẫu là template QLCL GXD (có sheet `Danh muc NT cong viec`). Skill **không vẽ lại
biên bản**: phần mềm QLCL GXD in biên bản từ các sheet dữ liệu, nên skill điền đúng các sheet đó
rồi người dùng mở file trong Excel có cài QLCL GXD để xuất/in.

## Mục lục
1. Template đọc dữ liệu ở đâu
2. Quy trình lệnh
3. Cấu trúc ke_hoach_qlcl.json
4. Khối số liệu (BM Cao do, Bang mau, BM Khoi luong, BM Lay mau)
5. Ngày tháng
6. Rủi ro hay gặp trong file của người dùng

## 1. Template đọc dữ liệu ở đâu

| Sheet | Nội dung | Skill làm gì |
|---|---|---|
| `Thong tin` | Dự án, công trình, các bên, người ký | Ghi theo `o` (tên vùng `TTIN_*` hoặc `Sheet!Ô`) |
| `Danh muc NT cong viec` | Danh mục biên bản; mỗi biên bản gồm dòng BB + các dòng CV/LM/KT | Xoá dữ liệu cũ, ghi lại toàn bộ |
| `BM Cao do`, `Bang mau`, `BM Khoi luong`, `BM Lay mau` | Khối số liệu chèn vào phiếu kiểm tra / biên bản lấy mẫu | Bỏ khối của công trình cũ (tiêu đề có `Km…`), giữ khối thư viện, thêm khối mới |
| `Danh muc NT vat lieu` | Biên bản nghiệm thu vật liệu | Xoá dữ liệu cũ, ghi `vat_lieu` |
| `Danh muc NT giai doan` | Do lệnh "Xuất danh mục nghiệm thu giai đoạn" của phần mềm sinh ra | Xoá dữ liệu cũ (người dùng chạy lại lệnh) |
| `Tieu chuan` | Nhóm tiêu chuẩn (cột B) | Chỉ đọc; cột Tiêu chuẩn của danh mục trỏ `='Tieu chuan'!$B$<dòng>` |
| Các sheet biểu mẫu in (`NT cong viec`, `Phieu kiem tra`, `YCNT cong viec`…) | Biểu mẫu | Không đụng (trừ khi bật `sua_lien_ket_ngoai`) |

Cột của danh mục được xác định qua tên vùng `DMBB_*` / `DMVL_*`, nên dù template chèn thêm cột
thì vẫn ghi đúng. Một số tên hay dùng: `STT`, `MACV` (mã hiệu định mức, cũng là cột đánh dấu HM/GD),
`MH` (CV/KT/LM), `MAHS` (mã hồ sơ nghiệm thu), `ND` (nội dung / tham chiếu khối), `DTLMAU`
(tên thay thế), `DOT`, `DV`, `KL`, `VT` (vị trí), `KH` (ký hiệu bản vẽ), `TC`, `HK_NGAYBD`,
`HK_NGAYKT`, `HK_TONGNGAY`, `HK_TNMAY`, `TN_NGAY`, `TN_GIO`, `PHIEUYC`, `AB_NGAY`, `AB_GIO`,
`BBKT`, `MAUKTBT`, `MAUTDBT`, `YKKHAC`. Liệt kê đủ: `qlcl_quet.py` → `cot_cong_viec` trong qlcl_mau.json.

## 2. Quy trình lệnh

```bash
python3 scripts/qlcl_quet.py template.xlsm -o qlcl_mau.json          # hiểu template, xem rủi ro
python3 scripts/doc_du_toan.py du_toan.xlsx -o du_toan.json
python3 scripts/qlcl_khung.py du_toan.json qlcl_mau.json -o ke_hoach_qlcl.json
# ... Claude hoàn thiện ke_hoach_qlcl.json từ bản vẽ (mục 3, 4) ...
python3 scripts/qlcl_tao_ho_so.py ke_hoach_qlcl.json -o "QLCL <tên công trình>.xlsm"
python3 scripts/qlcl_kiem_tra.py "QLCL <tên công trình>.xlsm" --khoi-cong dd/mm/yyyy --hoan-thanh dd/mm/yyyy
```

Xem kỹ một khối mẫu trước khi điền: `qlcl_quet.py template.xlsm --khoi "BM Cao do" 81`.
Xem các dòng danh mục: `qlcl_quet.py file.xlsm --dong 9 80`.

Kết quả phải giữ đuôi `.xlsm` (để còn macro). File ghi bằng cách sửa trực tiếp XML từng sheet;
mọi phần khác (VBA, nút bấm, chú thích, định dạng có điều kiện) giữ nguyên.

## 3. Cấu trúc ke_hoach_qlcl.json

```json
{
 "mau": "đường dẫn template .xlsm",
 "o": {"TTIN_CTRINH": "Tên công trình", "TTIN_HMUC": "...", "Thong tin!D6": "Số hợp đồng", "Thong tin!E15": "Họ tên"},
 "sua_lien_ket_ngoai": true,
 "noi_ngay": true,
 "khoi": [ ...xem mục 4... ],
 "cong_viec": [
  {"loai": "HM", "ma": "HM1", "ten": "Vị trí Km105+705"},
  {"loai": "GD", "ma": "01/GD", "ten": "Lề gia cố BTXM"},
  {"ma_cv": "AF.11323", "ma_hsnt": "2/LGC.Km105+705",
   "ten": "Bê tông đá dăm ... (tên công tác dự toán)", "ten_thay_the": "Bê tông gia cố lề M250",
   "dot": 1, "vi_tri": "Km105+700,41 - Km105+713,41", "ban_ve": "BV-05", "tieu_chuan": "TC Bê tông",
   "gio_nghiem_thu": "07h00-17h00",
   "cong_viec": [{"ten_thay_the": "Đổ bê tông gia cố lề M250", "don_vi": "m³", "khoi_luong": "=15.99*0.2",
                  "ngay_bat_dau": "02/04/2026", "so_ngay": 1, "nhan_cong": 6, "may": "Máy trộn 250l [1]"}],
   "lay_mau": [{"khoi": "Bê tông M250 đá 1x2", "ten": "Bê tông gia cố lề M250",
                "dk_do_bt": "Kiểm tra điều kiện trước khi đổ bê tông", "theo_doi": "Theo dõi đổ bê tông M250 mẻ 1/4"}],
   "kiem_tra": [{"khoi": "K2", "ten": "Kiểm tra bê tông gia cố lề sau khi tháo ván khuôn"},
                {"khoi": "K3", "ten": "Kiểm tra cao độ, KTHH bê tông gia cố lề"}],
   "ngay": {"phieu_yc": null, "nghiem_thu": null},
   "cot": {"YKKHAC": "...", "$AU": "..."}}
 ],
 "vat_lieu": [
  {"loai": "HM", "ma": "HM1", "ten": "Vật liệu"},
  {"ma_vl": "V001", "ma_hsnt": "01/XM", "ten": "Xi măng PCB40", "xuat_xu": "...", "tieu_chuan": "TC VL Xi măng"},
  {"loai": "LM", "ten": "Lấy mẫu xi măng | 1;Xi măng PCB40;50;Kg;"}
 ]
}
```

- Dòng không có `loai` là một biên bản (BB). Thứ tự ghi: BB → các CV → LM → KT, đúng cách template sắp.
- `khoi` của `kiem_tra` là `id` của khối mới; của `lay_mau` thường là tiêu đề khối thư viện có sẵn
  trong `BM Lay mau`. Có thể viết `"Tên sheet!Tiêu đề khối"`.
- `tieu_chuan` là tên nhóm trong sheet `Tieu chuan` (không phân biệt dấu); hoặc công thức `=...`.
- `cot`: ghi thêm cột bất kỳ - theo tên vùng (`YKKHAC`) hoặc chữ cột có `$` (`$AU`).
- `khoi_luong` có thể là số hoặc công thức diễn giải (`=0.3*8*0.5`) - nên dùng diễn giải từ dự toán
  để truy được nguồn.
- `qlcl_khung.py` dựng HM/GD theo cây nhóm dự toán (dự toán GXD: `*`, `I`, `II.1`, nhóm con như
  "Thân rãnh"), bỏ khối lượng 0 và nhóm vận chuyển / đảm bảo giao thông, gộp công tác phụ (phá
  dỡ, khoan lỗ, đào thủ công 5%...) vào biên bản chính, đưa vật tư mua sẵn (mã TT) vào `_vat_tu`.
  Mã HSNT tự thêm tiền tố nhóm cha khi nhóm con trùng tên. Quy tắc nằm ở `assets/qlcl-anh-xa.json`.
- Khi bản vẽ chỉ đủ số liệu cho một đoạn: tách biên bản thành đợt có số liệu (`dot`: 1, khối lượng
  bằng công thức diễn giải từ bản vẽ) và phần còn lại (khối lượng = dự toán − đợt 1), ghi rõ
  "chờ tách theo THKL" - không tự chia khối lượng.
- Sheet `Danh muc NT vat lieu` của template chỉ có ~23 dòng: hết chỗ thì bớt dòng lấy mẫu hoặc nhờ
  người dùng chèn dòng trong Excel.
- Một biên bản có thể gồm nhiều công tác dự toán (ví dụ lề gia cố: đào móng + đá dăm + bạt dứa là
  các dòng CV của một biên bản "Móng gia cố lề"). `qlcl_khung.py` sinh mỗi công tác một biên bản;
  gộp lại theo trình tự thi công và theo cách người dùng làm.
- Các khoá bắt đầu bằng `_` là ghi chú của khung, bị bỏ qua khi sinh.
- Chuỗi còn dạng `<...>` (ví dụ `<lý trình>`) sẽ bị cảnh báo - phải điền trước khi giao.

## 4. Khối số liệu

```json
{"id": "K3", "sheet": "BM Cao do", "mau_khoi": 244,
 "tieu_de": "Kiểm tra cao độ, KTHH bê tông gia cố lề Km105+700,41 - Km105+713,41",
 "mo_ta": ["Km105+700,41 - Km105+713,41", "Gia cố lề", "Bê tông gia cố lề"],
 "dong": [
   {"D": "2", "F": "Km105+705,41", "AE": 190.02, "AF": 0.3, "R": 0.5, "V": 0.5},
   {"D": "3", "F": "Km105+710,53", "AE": 190.05, "AF": 0.3, "R": 0.5, "V": 0.5}
 ],
 "o": {}}
```

- `mau_khoi`: số dòng tiêu đề hoặc tiêu đề đầy đủ của khối mẫu trong template (lấy từ qlcl_mau.json).
- Có `dong` → **chế độ dòng**: chép phần đầu khối, mỗi phần tử của `dong` thành một dòng số liệu theo
  định dạng dòng số liệu đầu tiên của khối mẫu. Khoá là **chữ cột** của khối mẫu (xem `--khoi`).
  `{r}` trong giá trị được thay bằng số dòng, ví dụ chênh cao: `"X": "=IF(U{r}=\"\",\"\",U{r}-R{r})"`.
  Cột STT tự đánh số. Công thức mẫu ở cột thiết kế được dịch theo dòng (ví dụ CĐTK = AE − AF).
- Không có `dong` → **chế độ chép nguyên** (bảng kiểm tra dạng danh mục như "Kiểm tra bê tông sau
  khi tháo ván khuôn"): chép cả khối, sửa nội dung bằng `o` theo địa chỉ ô **của khối mẫu**.
- Cột số liệu hiện trường (`cot_hien_truong` - nhãn có TT, thực tế, kết quả, chênh) không bao giờ lấy
  công thức hay giá trị cũ từ khối mẫu. Chỉ điền khi người dùng đưa sổ đo / kết quả; nếu không để
  trống và báo trong `_bao-cao.json`.
- `dong_dau_du_lieu`: ghi đè khi tự nhận dòng số liệu đầu tiên sai.
- Công thức hằng số trong khối mẫu (`=190.02`) là số liệu công trình cũ - không được chép; chỉ giữ
  công thức có tham chiếu ô.
- Vùng ảnh trắc ngang của khối mẫu (ô gộp lớn) được giữ chỗ nhưng ảnh không được chép.
- Tiêu đề khối nên kèm lý trình (giống cách người dùng đặt) để lần sau skill nhận ra đây là khối của
  công trình và dọn đúng.

## 5. Ngày tháng

Với `noi_ngay` (mặc định bật) và khi dòng CV có `ngay_bat_dau`, skill ghi công thức nối ngày
theo đúng quy ước template: kết thúc CV = bắt đầu + số ngày − 1 + ngày nghỉ; phiếu yêu cầu = ngày
kết thúc CV cuối; nghiệm thu = phiếu yêu cầu + 1; lấy mẫu = ngày đổ; phiếu kiểm tra = ngày
nghiệm thu. Ngày bắt đầu thi công phải lấy từ nhật ký / báo cáo hiện trường - không tự đặt.
Thiếu ngày thì để trống, báo trong `_bao-cao.json`. `ngay` của biên bản ghi đè trực tiếp.

## 6. Rủi ro hay gặp trong file của người dùng

`qlcl_quet.py` và `qlcl_kiem_tra.py` báo ra; nói rõ với người dùng vì đây là chỗ bị thanh tra hỏi:

- **RANDBETWEEN**: số "thực tế" sinh ngẫu nhiên từ số thiết kế (cao độ, kích thước, khối lượng
  nhật ký, mẻ trộn). Giá trị đổi mỗi lần Excel tính lại, nên bản in và file lưu không khớp nhau, và
  công thức lộ ra khi kiểm tra file. Skill không chép các công thức này sang hồ sơ mới.
- **#REF!**: phiếu kiểm tra trỏ tới khối đã bị xoá → in ra phiếu rỗng hoặc lỗi.
- **Liên kết file ngoài** (`'[1]Tieu chuan'!`, `'[3]Ky bien ban'!`): lấy tiêu chuẩn / người ký từ
  file của công trình khác; mở trên máy khác sẽ sai hoặc trống. `sua_lien_ket_ngoai` trỏ về sheet
  cùng tên trong file.
- Sheet `Thi nghiem` tham chiếu dòng cụ thể của danh mục cũ - sau khi lập lại danh mục phải nhập lại
  kết quả thí nghiệm theo dòng mới.
