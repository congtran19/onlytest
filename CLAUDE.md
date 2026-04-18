# CLAUDE.md

## 1) Mục tiêu dự án
**OnlyTest** là công cụ test chatbot theo lô câu hỏi từ Excel.

Dự án hỗ trợ:
- Upload file Excel đầu vào (`question`, `expected_answer`).
- Gọi API chat cho từng câu hỏi.
- Ghi kết quả ra Excel output kèm thời gian phản hồi.
- Theo dõi tiến độ realtime theo `job_id`.
- Resume job dở dang từ file partial.
- Review trực quan trên web và lưu đánh giá ngược lại vào file Excel.
- Tạo sheet thống kê tự động (pie chart cho độ chính xác và pass/fail).

## 2) Cấu trúc chính
- `fastapi_server.py`: entrypoint để expose `app` FastAPI.
- `onlytest/web/fastapi_app.py`: web UI + API backend quản lý job, status, download, review.
- `onlytest/services/chat_client.py`: client gọi API chat upstream (`/test/chat_run`).
- `onlytest/services/excel_runner.py`: xử lý đọc input Excel, chạy test theo batch, ghi output, format và thống kê.
- `call_chat.py`: script test nhanh 1 câu.
- `call_chat_list.py`: script chạy nhanh từ Excel qua service layer.
- `outputs/`: nơi lưu file kết quả và state job.
  - `outputs/chat_test_result_<job_id>.xlsx`
  - `outputs/job_states/<job_id>.json`

## 3) Luồng xử lý end-to-end
1. Người dùng mở `/` để upload file và cấu hình job.
2. `POST /api/start` tạo `job_id`, lưu input tạm, khởi chạy task nền `_execute_job`.
3. `_execute_job` gọi `run_questions_from_excel(...)` trong thread:
   - đọc câu hỏi từ Excel,
   - gọi `call_chat_run(...)` từng câu,
   - lưu tiến độ mỗi câu/batch,
   - ghi file output `outputs/chat_test_result_<job_id>.xlsx`.
4. Frontend poll `GET /api/status/{job_id}` để cập nhật progress bar.
5. Khi hoàn tất, tải file qua `GET /api/download/{job_id}`.
6. Trang `GET /api/view/{job_id}` cho phép reviewer cập nhật `Pass/Fail`, `Độ chính xác`, `Ghi chú` vào đúng dòng Excel qua `POST /api/review/{job_id}/{excel_row}`.

## 4) API chính
- `GET /`: giao diện chạy test.
- `POST /api/start`: tạo job mới hoặc resume job cũ.
- `GET /api/status/{job_id}`: xem trạng thái `queued/running/done/interrupted/error`.
- `GET /api/download/{job_id}`: tải Excel output.
- `GET /api/review/{job_id}`: lấy dữ liệu review để render UI.
- `POST /api/review/{job_id}/{excel_row}`: cập nhật review cho một dòng.
- `GET /api/view/{job_id}`: giao diện review realtime.
- `GET /assets/{asset_path}`: serve ảnh/logo nội bộ.
- `POST /run-test`: endpoint tương thích cũ, xử lý sync và trả file ngay sau khi xong.

## 5) Định dạng dữ liệu Excel
Các cột output chuẩn (`OUTPUT_COLUMNS`):
- `STT`
- `Loại dữ liệu`
- `Câu hỏi`
- `Người thực hiện`
- `Câu trả lời chuẩn`
- `Kết quả đầu ra thực tế (API)`
- `Độ chính xác`
- `Kết quả thực tế`
- `Thời gian xử lý`
- `Ghi chú câu trả lời thực tế`

Dropdown review:
- `Độ chính xác`: `100%`, `70%`, `50%`, `30%`, `SAI`, `Không có câu trả lời`, `Không có phản hồi`
- `Kết quả thực tế`: `Pass`, `Fail`

## 6) Cách chạy nhanh
### Chạy server
```bash
uvicorn fastapi_server:app --reload --host 0.0.0.0 --port 8000
```
Mở trình duyệt tại `http://localhost:8000`.

### Script test nhanh
```bash
python call_chat.py
python call_chat_list.py
```

## 7) Phụ thuộc chính
Từ mã nguồn hiện tại, project dùng các thư viện chính:
- `fastapi`
- `uvicorn`
- `pandas`
- `openpyxl`
- `requests`
- `pydantic`

(Repo hiện chưa có file `requirements.txt`/`pyproject.toml`, nên cần tự quản lý môi trường cài đặt.)

## 8) Lưu ý kỹ thuật
- Job runtime lưu trong memory (`JOBS`) và đồng bộ trạng thái xuống `outputs/job_states/*.json` để có thể khôi phục sau restart.
- Nếu server restart khi job đang chạy, trạng thái có thể chuyển thành `interrupted`, UI hỗ trợ resume bằng `job_id`.
- Khi resume, hệ thống yêu cầu tồn tại file partial `outputs/chat_test_result_<job_id>.xlsx`.
- `chat_client.py` đang hard-code `BASE_URL = http://10.100.140.70:8211`; nên chuyển sang biến môi trường nếu cần deploy linh hoạt.
