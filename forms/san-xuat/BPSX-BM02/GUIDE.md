# BPSX-BM02 — Phiếu yêu cầu sửa chữa - Cấp phát vật tư - PTTT - Phiếu xuất kho

> **Lưu ý:** File này được sinh tự động từ `rules.json` (Single Source of Truth). Mọi chỉnh sửa quy tắc phải cập nhật vào `rules.json` rồi chạy lại `render_guide.py`.

## 1. Thông tin tổng quan
- **Mã biểu mẫu:** `BPSX-BM02`
- **Nhóm / Phòng ban:** `san-xuat` (Bộ phận Sản xuất / Cơ điện)
- **Định dạng gốc:** `original.docx` (`docx`)
- **Trạng thái:** `approved` (v1.0.0)
- **Từ khóa nhận diện (aliases):** phiếu yêu cầu sửa chữa - cấp phát vật tư - pttt - phiếu xuất kho, phiếu yêu cầu sửa chữa, phiếu cấp phát vật tư, phiếu xuất kho vật tư, bpsx-bm02, bpsx/bm02
- **Khổ trang mẫu:** A4 portrait (Lề mm: T=5.1, B=5.1, L=17.5, R=5.1; Dự kiến 1 trang)

## 2. Văn phong chung & Quy tắc toàn cục
- **Văn phong:** Văn phong hành chính/kỹ thuật nội bộ doanh nghiệp: ngắn gọn, chuẩn xác thuật ngữ, không dùng văn nói.
- **Yêu cầu đặc biệt:** Giữ nguyên tuyệt đối file gốc original.docx, chỉ chèn dữ liệu lên bản sao.
- **Yêu cầu đặc biệt:** Giữ nguyên layout 1 trang A4 khi số dòng vật tư <= 9 và độ dài các mục mô tả súc tích.
- **Yêu cầu đặc biệt:** Không tự bịa số phiếu, ngày giờ hoặc chữ ký nếu nguồn thô không cung cấp.

## 3. Quy tắc từng Placeholder

| Key | Nhãn | Kiểu | Bắt buộc | Định dạng mẫu | Ngữ cảnh trích xuất | Văn phong & Yêu cầu đặc biệt |
| :--- | :--- | :--- | :---: | :--- | :--- | :--- |
| `don_vi` | Đơn vị | `string` | Có | Arial, 10pt, Đậm, căn left | Tên bộ phận/đơn vị gửi yêu cầu, nằm ở ô bên trái phần Header, ngay dưới tên công ty BÌNH TIÊN | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. / Kiểm tra đối chiếu tên thiết bị/bộ phận thống nhất với nội dung thô. |
| `so_phieu` | SỐ | `string` | Không | Arial, 12pt, Đậm, căn left | Số phiếu quản lý yêu cầu xuất kho/sửa chữa, nằm ở góc trên cùng bên phải | Viết hoa đúng chuẩn danh từ riêng/họ tên hoặc mã số nội bộ. / Nếu thiếu thông tin chữ ký/số phiếu thì giữ nguyên đường chấm để ký tay. |
| `trang` | Trang | `string` | Không | Arial, 12pt, Đậm, căn left | Số thứ tự của trang biểu mẫu, nằm dưới số phiếu | Viết hoa đúng chuẩn danh từ riêng/họ tên hoặc mã số nội bộ. / Nếu thiếu thông tin chữ ký/số phiếu thì giữ nguyên đường chấm để ký tay. |
| `ten_mmtb` | Tên MMTB | `string` | Có | Arial, 12pt, căn left | Tên máy móc thiết bị (MMTB) được đề cập trong phần 1: YÊU CẦU KIỂM TRA | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. / Kiểm tra đối chiếu tên thiết bị/bộ phận thống nhất với nội dung thô. |
| `msts` | MSTS | `string` | Có | Arial, 12pt, căn left | Mã số tài sản (MSTS) của máy móc thiết bị đang yêu cầu sửa chữa | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. / Kiểm tra đối chiếu tên thiết bị/bộ phận thống nhất với nội dung thô. |
| `hieu_may` | Hiệu máy | `string` | Có | Arial, 12pt, căn left | Nhãn hiệu/Thương hiệu của máy móc | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. / Kiểm tra đối chiếu tên thiết bị/bộ phận thống nhất với nội dung thô. |
| `vi_tri_de_mmtb` | Vị trí để MMTB | `string` | Có | Arial, 12pt, căn left | Vị trí không gian/phân xưởng đang đặt máy móc | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. / Kiểm tra đối chiếu tên thiết bị/bộ phận thống nhất với nội dung thô. |
| `hien_trang` | Hiện trạng | `string` | Có | Arial, 12pt, căn left | Mô tả chi tiết hiện trạng hư hỏng, lỗi của thiết bị do người sử dụng báo cáo | Văn phong kỹ thuật súc tích, câu hoàn chỉnh, nêu rõ hiện tượng/nguyên nhân/hướng xử lý; không dùng văn nói. / Tổng hợp gọn từ nguồn thô nhưng giữ đầy đủ thông số kỹ thuật, mã lỗi hoặc tên bộ phận. |
| `nguyen_nhan` | Nguyên nhân | `string` | Không | Arial, 12pt, căn left | Phán đoán nguyên nhân gây ra hư hỏng máy móc | Văn phong kỹ thuật súc tích, câu hoàn chỉnh, nêu rõ hiện tượng/nguyên nhân/hướng xử lý; không dùng văn nói. / Tổng hợp gọn từ nguồn thô nhưng giữ đầy đủ thông số kỹ thuật, mã lỗi hoặc tên bộ phận. |
| `thoi_gian_dung_may` | Thời gian dừng máy(nếucó) | `string` | Không | Arial, 12pt, Gạch chân, căn left | Thời gian (giờ, ngày, tháng, năm) bắt đầu dừng thiết bị do sự cố | Định dạng ngày/giờ chuẩn hành chính Việt Nam (dd/mm/yyyy hoặc HHhMM ngày dd/mm/yyyy). / Không tự bịa thời điểm nếu nguồn thô không đề cập. |
| `nguoi_lap_phieu` | Người lập phiếu | `string` | Có | Arial, 10pt, Đậm, căn center | Chữ ký/Họ tên của người thực hiện lập phiếu yêu cầu | Viết hoa đúng chuẩn danh từ riêng/họ tên hoặc mã số nội bộ. / Nếu thiếu thông tin chữ ký/số phiếu thì giữ nguyên đường chấm để ký tay. |
| `tham_gia_xac_dinh` | Tham gia xác định | `string` | Không | Arial, 12pt, căn justify | Thành phần tham gia xác định tình trạng hỏng hóc ở mục 2 | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. / Kiểm tra đối chiếu tên thiết bị/bộ phận thống nhất với nội dung thô. |
| `hien_trang_xac_dinh` | Hiện trạng xác định | `string` | Có | Arial, 12pt, căn justify | Tình trạng lỗi kỹ thuật cụ thể của máy móc sau khi được xác định chuyên môn | Văn phong kỹ thuật súc tích, câu hoàn chỉnh, nêu rõ hiện tượng/nguyên nhân/hướng xử lý; không dùng văn nói. / Tổng hợp gọn từ nguồn thô nhưng giữ đầy đủ thông số kỹ thuật, mã lỗi hoặc tên bộ phận. |
| `de_xuat` | Đề xuất | `string` | Không | Arial, 12pt, căn justify | Ý kiến đề xuất chuyên môn (vd: bảo trì, thay phụ kiện, thay mới) | Văn phong kỹ thuật súc tích, câu hoàn chỉnh, nêu rõ hiện tượng/nguyên nhân/hướng xử lý; không dùng văn nói. / Tổng hợp gọn từ nguồn thô nhưng giữ đầy đủ thông số kỹ thuật, mã lỗi hoặc tên bộ phận. |
| `muc_dich_su_dung` | Mục đích sử dụng | `enum` | Không | Arial, 11pt, Đậm, căn center | Chọn một trong các mục đích: ThayThế, Trang bị mới. | Trả về đúng key trong enum: ['thaythe', 'trang_bi_moi']. / Tự động đánh dấu ✓ vào ô TextBox tương ứng, để trống ô còn lại. |

## 4. Quy tắc Bảng dữ liệu

### Bảng `danh_sach_vat_tu` — Bảng dữ liệu (STT, TÊN VẬT TƯ, MÃ SỐ CATALOGUE, MÃ SỐ VT...)
- **Chính sách tràn dòng (`overflow_policy`):** `clone_rows` (dòng mẫu sẵn có: 9)
- **Ngữ cảnh trích xuất:** Bảng danh sách vật tư/phụ tùng thay thế bao gồm 10 cột, ghi rõ số lượng và mã số tương ứng
- **Yêu cầu đặc biệt:** Đánh STT từ 1; dùng chữ 9pt không in đậm giãn dòng 1.0 trong bảng để tránh xuống dòng làm tràn trang A4.

| Cột | Key | Kiểu | Định dạng | Văn phong / Công thức |
| :---: | :--- | :--- | :--- | :--- |
| 0 | `stt` (STT) | `number` | Arial, 9pt, căn center | Chỉ ghi giá trị số thuần, chuẩn hóa dấu thập phân. |
| 1 | `ten_vat_tu` (TÊN VẬT TƯ) | `string` | Arial, 9pt, căn left | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. |
| 2 | `ma_so_catalogue` (MÃ SỐ CATALOGUE) | `string` | Arial, 9pt, căn center | Viết hoa đúng chuẩn danh từ riêng/họ tên hoặc mã số nội bộ. |
| 3 | `ma_so_vt` (MÃ SỐ VT) | `string` | Arial, 9pt, căn center | Viết hoa đúng chuẩn danh từ riêng/họ tên hoặc mã số nội bộ. |
| 4 | `dvt` (ĐVT) | `string` | Arial, 9pt, căn center | Ngắn gọn, chuẩn xác thuật ngữ nội bộ doanh nghiệp; không lặp lại nhãn trường. |
| 5 | `sl_yeu_cau` (SL yêu cầu) | `number` | Arial, 9pt, căn right | Chỉ ghi giá trị số thuần, chuẩn hóa dấu thập phân. |
| 6 | `sl_ton` (SL tồn) | `number` | Arial, 9pt, căn right | Chỉ ghi giá trị số thuần, chuẩn hóa dấu thập phân. |
| 7 | `sl_thuc_cap` (SLthực cấp) | `number` | Arial, 9pt, căn right | Chỉ ghi giá trị số thuần, chuẩn hóa dấu thập phân. |
| 8 | `sl_can_mua` (SLcần mua) | `number` | Arial, 9pt, căn right | Chỉ ghi giá trị số thuần, chuẩn hóa dấu thập phân. |
| 9 | `ngay_can` (Ngày cần) | `string` | Arial, 9pt, căn center | Định dạng ngày/giờ chuẩn hành chính Việt Nam (dd/mm/yyyy hoặc HHhMM ngày dd/mm/yyyy). |

## 5. Lệnh điền & Kiểm định chuẩn
```powershell
python scripts/fill_form.py --form BPSX-BM02 --data payload.json --out output.docx
python scripts/verify_form.py --form BPSX-BM02 --file output.docx
```
