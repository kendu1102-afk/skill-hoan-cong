# Đọc bản vẽ để điền hồ sơ

## Cách đọc

- PDF vẽ từ CAD (có lớp chữ): thử `pdfplumber` lấy chữ từng trang trước - nhanh và chính xác với
  bảng khối lượng, bảng tọa độ, bảng thống kê cốt thép. Sau đó mở trang dưới dạng ảnh (Read với
  `pages`) để hiểu hình vẽ và kích thước ghi trên hình.
- PDF scan / ảnh: đọc bằng hình. Bản vẽ A1/A3 thu nhỏ rất dễ nhầm số (3↔8, 1↔7, dấu phẩy) -
  cắt/phóng to vùng cần đọc (render 150-200 dpi theo vùng) và ghi nhận số nào không chắc.
- Bộ bản vẽ dài: đọc mục lục/danh mục bản vẽ trước, rồi chỉ mở các tờ liên quan tới công tác
  đang lập hồ sơ. Không cần đọc cả bộ trong một lượt.
- DWG không đọc được - đề nghị người dùng xuất PDF (hoặc DXF).

## Bản vẽ scan (không có lớp chữ)

Hồ sơ thiết kế đã ký đóng dấu thường là scan - `pdfplumber` trả về chữ rỗng. Cách làm đã dùng được:

1. `pdftoppm -r 40` cả bộ rồi ghép 12 trang/ảnh để lập mục lục (bìa, điển hình, bình đồ duỗi
   thẳng, bình đồ, trắc dọc, trắc ngang, chi tiết công trình) - không đọc từng trang to.
2. Bình đồ duỗi thẳng (200-400 dpi, cắt từng dải): lấy phạm vi lý trình và kích thước từng đoạn
   kết cấu, rãnh, gia cố lề, vị trí cống. **Phóng to ô chú giải ký hiệu** và so với ô gạch của
   từng đoạn trước khi gán loại kết cấu - các mẫu gạch rất giống nhau ở độ phân giải thấp.
   Đối chiếu chéo với chữ ghi trên trắc ngang (ví dụ "Đào thay kết cấu").
3. Trắc ngang (260 dpi): cắt từng mặt cắt, ghép phần tên cọc + hai dòng "Cao độ thiết kế /
   Khoảng cách lẻ thiết kế" thành ảnh gọn 4 mặt cắt/ảnh để đọc nhanh. Ghi lại cọc nào chữ số đè
   nhau / đọc không chắc và đưa vào ghi chú khối.
4. Ghi nguồn từng số (file, trang) vào cột Ghi chú của khối để người dùng kiểm lại được.

Khuyến nghị người dùng: PDF xuất thẳng từ AutoCAD (có lớp chữ) đọc tự động và chính xác hơn
nhiều so với bản scan; bảng tổng hợp khối lượng chi tiết (THKL) cho khối lượng theo từng đoạn.

## Cao độ từng lớp kết cấu

Trắc ngang cho cao độ mặt hoàn thiện. Cao độ mặt/đáy từng lớp = cao độ hoàn thiện − chiều dày các
lớp bên trên (lấy từ bản vẽ kết cấu điển hình). Template của người dùng đã có quy ước này trong khối
mẫu "móng đá dăm": AE = CĐ mặt hoàn thiện, AF/AG/AH = chiều dày, R = AE−AF−AG−AH. Dùng đúng các
cột đó thay vì tự trừ ra số - công thức để lại giúp giải trình nguồn gốc số liệu.

## Cần lấy gì

| Nguồn trong bản vẽ | Dùng cho |
|---|---|
| Khung tên, trang bìa, thuyết minh | `chung`: tên công trình, gói thầu, chủ đầu tư, tư vấn thiết kế, địa điểm, tiêu chuẩn thiết kế |
| Bình đồ, trắc dọc | Phạm vi lý trình từng hạng mục, tên cọc, cao độ thiết kế tim/vai |
| Trắc ngang điển hình + trắc ngang chi tiết | Bề rộng nền/mặt/lề, độ dốc ngang, mái taluy, chiều dày từng lớp kết cấu, vị trí rãnh |
| Bản vẽ kết cấu áo đường | Thứ tự và chiều dày lớp → thứ tự nghiệm thu các lớp, yêu cầu độ chặt (K95/K98), loại vật liệu |
| Bản vẽ cống, rãnh, tường chắn, cầu | Kích thước hình học cấu kiện, mác bê tông, loại và đường kính cốt thép, cao độ đáy/đỉnh |
| Bảng khối lượng trên bản vẽ | Đối chiếu với dự toán |
| Ghi chú chung | Yêu cầu vật liệu, tiêu chuẩn thi công nghiệm thu thiết kế chỉ định |

Ghi số hiệu bản vẽ cho từng số liệu lấy ra (`ban_ve_so`) - đây là thứ người dùng cần khi giải
trình nguồn gốc số liệu.

## Lập bảng kiểm tra từ bản vẽ

Với phiếu kiểm tra kích thước hình học: mỗi dòng là một (vị trí, nội dung kiểm tra, giá trị
thiết kế). Vị trí lấy theo các cọc/mặt cắt có trong trắc ngang hoặc theo mật độ kiểm tra mà
tiêu chuẩn ở TRINH_TU / người dùng yêu cầu. Nội dung kiểm tra thường là bề rộng, cao độ, chiều
dày, độ dốc ngang - nhưng lấy theo đúng các cột/mục trong biểu mẫu của người dùng, đừng thêm
hạng mục kiểm tra mà biểu mẫu và tiêu chuẩn của họ không yêu cầu. Sai số cho phép chỉ điền khi
file mẫu, TRINH_TU hoặc người dùng đã nêu; nếu tự tra theo tiêu chuẩn thì nói rõ nguồn và nhờ
họ xác nhận.

## Đối chiếu dự toán - bản vẽ

Trong lúc đọc, so nhanh những thứ dễ lệch và ghi lại để báo cáo (không tự sửa):

- Khối lượng dự toán so với bảng khối lượng trên bản vẽ hoặc tính lại từ kích thước
  (dài × rộng × dày), nhớ quy đổi đơn vị định mức (100m3, 100m2, tấn).
- Chiều dày lớp, mác bê tông, loại vật liệu trong tên công tác so với bản vẽ.
- Phạm vi lý trình trong diễn giải khối lượng so với bình đồ.
- Công tác có trên bản vẽ nhưng không có trong dự toán và ngược lại.
