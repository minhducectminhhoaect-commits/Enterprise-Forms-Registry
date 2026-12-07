---
name: enterprise-form-filler
description: Sync enterprise form rules from GitHub, identify matching forms from catalog.json, extract and synthesize unstructured inputs (text, chat, PDF, Word, Excel, images/handwriting, audio) following exact per-placeholder tone, formatting, formulas, and special rules, then fill and verify output forms. Use whenever the user wants to fill a company form, tổng hợp nội dung vào biểu mẫu, điền phiếu hàng loạt, or convert raw data into a standard template.
---

# Enterprise Form Filler (Consumer Workflow)

Thực hiện nghiêm ngặt từng bước theo quy trình dưới đây — không bỏ bước, không tự ý sửa trực tiếp file mẫu `original.*`.

## Step 1: Sync Latest Registry from GitHub
```powershell
python scripts/sync_registry.py pull
```
Nếu ở chế độ offline hoặc chưa gắn remote, tiếp tục với bản local nhưng ghi chú rõ cho người dùng.

## Step 2: Identify Matching Form(s)
```powershell
python scripts/sync_registry.py search "<keywords>"
```
- Chọn biểu mẫu `"status": "approved"` phù hợp nhất dựa trên `form_code`, `title`, `aliases`, `department`.
- Nếu có >1 ứng viên ngang nhau hoặc mơ hồ → hỏi người dùng xác nhận mã biểu mẫu.

## Step 3: Load Placeholder & Table Rules
Đọc toàn bộ `forms/<category>/<form_code>/rules.json` (và `GUIDE.md` để tóm tắt nhanh). Kiểm tra:
- `placeholders[]`: `key`, `type`, `kind`, `constraints`, `formatting`, `ai_rules` (`extraction_context`, `writing_tone`, `special_requirements`, `empty_behavior`).
- `tables[]`: `columns[]`, `overflow_policy`, `formula_columns`, `summary_formulas`.

## Step 4: Parse Raw Inputs & Synthesize Payload JSON
- **Text / Chat / MD / JSON:** đọc trực tiếp.
- **PDF / DOCX / XLSX / CSV:** trích xuất text và bảng bằng Python (`pypdf`/`docx`/`openpyxl`) hoặc skill tương ứng.
- **Hình ảnh / Scan / Chữ viết tay:** phân tích bằng vision; nếu chữ mờ có nguy cơ đọc sai mã số/số lượng, hỏi xác nhận.
- **File âm thanh (`.mp3`, `.wav`, `.m4a`, `.ogg`...):** dùng skill/CLI chuyển âm thanh sang văn bản có sẵn trên máy (vd: `gemini-api` hoặc `scriptivox` hoặc công cụ whisper local) để bóc tách verbatim trước khi tổng hợp; nếu máy chưa có tool audio, báo rõ giới hạn cho người dùng.
- **Chuẩn hóa theo rule từng placeholder:** viết đúng `writing_tone`, tuân thủ `special_requirements`, định dạng ngày/số/enum, đánh giá `textbox_checkbox` theo `options_map`.
- **Kiểm tra thiếu trường bắt buộc:** Nếu thiếu trường `constraints.required == true`, liệt kê chính xác tên trường và hỏi người dùng bổ sung trước khi gọi `fill_form.py` (trừ khi người dùng xác nhận xuất nháp `--allow-draft-markers`).

## Step 5: Execute Deterministic Fill (Single or Batch)
Ghi payload ra file JSON tạm (ví dụ `outputs/payload.json`), rồi chạy:
```powershell
python scripts/fill_form.py --form <FORM_CODE> --data outputs/payload.json --out outputs/<FORM_CODE>_filled.<ext>
```
Với chế độ hàng loạt từ danh sách Excel/CSV/JSON:
```powershell
python scripts/fill_form.py --form <FORM_CODE> --batch <input_file> --out outputs/<batch_folder> --name-field <key>
```

## Step 6: Two-Layer Verification (Mandatory)
```powershell
python scripts/verify_form.py --form <FORM_CODE> --file outputs/<FORM_CODE>_filled.<ext> --data outputs/payload.json
```
- Bắt buộc `"verified": true` mới được bàn giao file cho người dùng.
- Báo cáo rõ: đường dẫn file kết quả, tóm tắt các trường đã điền, các trường tùy chọn được giữ nguyên mẫu (nếu có), và kết quả kiểm tra Layer 1 / Layer 2.
