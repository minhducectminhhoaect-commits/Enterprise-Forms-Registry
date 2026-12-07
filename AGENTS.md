# Enterprise Form Registry — Universal AI Agent Protocol

Repository này chứa **kho biểu mẫu chuẩn của doanh nghiệp** (`forms/<nhom>/<ma-bieu-mau>/`) cùng quy tắc chi tiết cho từng placeholder (`rules.json`, `GUIDE.md`) và bộ công cụ chạy tất định (`scripts/`).

Mọi AI agent (Antigravity, Claude Code, Codex CLI, Cursor, Gemini CLI...) khi làm việc trong repository này **BẮT BUỘC** tuân thủ đúng thứ tự từng bước sau:

## Quy trình chuẩn khi người dùng đưa nội dung thô để điền biểu mẫu

1. **Bước 1 — Đồng bộ bản mới nhất từ GitHub:**
   ```powershell
   python scripts/sync_registry.py pull
   ```
2. **Bước 2 — Nhận diện đúng biểu mẫu từ `catalog.json`:**
   - Tra cứu bằng: `python scripts/sync_registry.py search "<từ khóa từ yêu cầu hoặc nội dung>"`
   - Chỉ sử dụng biểu mẫu có `"status": "approved"`. Nếu có nhiều biểu mẫu ứng viên hoặc chưa chắc chắn, hỏi lại người dùng xác nhận mã biểu mẫu trước khi điền.
3. **Bước 3 — Đọc kỹ Rule của biểu mẫu đã chọn:**
   - Đọc `forms/<category>/<form_code>/rules.json` (Single Source of Truth) và `GUIDE.md`.
   - Nắm rõ: `global_writing_tone`, `special_instructions`, từng placeholder (`type`, `constraints`, `formatting`, `ai_rules.extraction_context`, `ai_rules.writing_tone`, `ai_rules.special_requirements`, `ai_rules.empty_behavior`), và cấu trúc `tables` (`overflow_policy`, `columns`, `formula_columns`).
4. **Bước 4 — Bóc tách & hệ thống hóa nội dung thô đa nguồn:**
   - Hỗ trợ mọi đầu vào: chat/email/text, `.txt`/`.md`/`.json`, `.docx`, `.xlsx`/`.csv`, `.pdf`, **hình ảnh/chữ viết tay** (đọc trực tiếp bằng vision, không đoán mờ), **file âm thanh** (chuyển ngữ/trích xuất nội dung bằng công cụ/skill audio có sẵn như `gemini-api-cli` / `scriptivox` / transcription tool).
   - Tổng hợp, đối chiếu chéo nếu có nhiều nguồn, viết lại từng trường theo **đúng văn phong (`writing_tone`) và yêu cầu đặc biệt (`special_requirements`)** quy định trong `rules.json`.
   - **QUY TẮC THIẾU DỮ LIỆU:** Nếu thiếu bất kỳ trường `required: true` nào, **DỪNG LẠI** liệt kê rõ các trường còn thiếu để người dùng bổ sung (chỉ dùng `--allow-draft-markers` khi người dùng yêu cầu xuất bản nháp ngay). Trường `required: false` bị thiếu xử lý theo `empty_behavior` (mặc định giữ dấu chấm chờ ký tay hoặc để trống).
   - Không tự chế số liệu, không ghi đè vào cột/ô công thức (`formula_columns`).
5. **Bước 5 — Chèn dữ liệu tất định (Single hoặc Batch):**
   - **Tuyệt đối không sửa file `original.<ext>`.** Luôn xuất ra thư mục `outputs/` (hoặc đường dẫn người dùng chỉ định) qua script:
   - Điền 1 biểu mẫu:
     ```powershell
     python scripts/fill_form.py --form <FORM_CODE> --data payload.json --out outputs/<ten_file>.<ext>
     ```
   - Điền hàng loạt (từ `.json`/`.csv`/`.xlsx`):
     ```powershell
     python scripts/fill_form.py --form <FORM_CODE> --batch records.xlsx --out outputs/batch_dir --name-field <truong_dat_ten>
     ```
6. **Bước 6 — Kiểm định chất lượng 2 lớp trước khi bàn giao:**
   ```powershell
   python scripts/verify_form.py --form <FORM_CODE> --file outputs/<ten_file>.<ext> --data payload.json
   ```
   - Chỉ bàn giao file khi `"verified": true` và `layer1_errors` rỗng. Nếu `layer2_render.page_overflow` cảnh báo tràn trang A4, báo rõ cho người dùng biết.
