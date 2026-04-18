# Tóm tắt dự án OnlyTest

## 1) Dự án này làm gì?
OnlyTest là công cụ kiểm thử chatbot theo lô câu hỏi (từ Excel/CSV), sau đó xuất kết quả ra Excel để review thủ công và thống kê chất lượng.

Các chức năng chính:
- Upload file câu hỏi và chạy test theo batch.
- Gọi chatbot API cho từng câu.
- Theo dõi tiến độ realtime theo `job_id`.
- Resume job dang dở.
- Review kết quả trên web (Pass/Fail, độ chính xác, ghi chú).
- Xuất báo cáo Excel có format + sheet thống kê.

## 2) Cấu trúc mã nguồn
- `fastapi_server.py`: entrypoint expose FastAPI `app`.
- `onlytest/web/fastapi_app.py`: web UI + REST API chính (start/status/review/download/reload...).
- `onlytest/services/chat_client.py`: client gọi API chatbot (`/test/chat_run`).
- `onlytest/services/excel_runner.py`: đọc input, chạy test, ghi file Excel, format, tạo sheet thống kê.
- `onlytest/services/db.py`: SQLite lưu trạng thái job + dữ liệu từng dòng review.
- `call_chat.py`: chạy thử 1 câu hỏi.
- `call_chat_list.py`: chạy test từ file Excel bằng service layer.
- `outputs/`: nơi lưu DB và file kết quả.

## 3) Luồng xử lý end-to-end
1. Người dùng vào `/`, upload file và nhập cấu hình.
2. `POST /api/start` tạo `job_id`, lưu file tạm, tạo background task.
3. Task gọi `run_questions_from_file(...)`:
   - đọc câu hỏi từ file,
   - gọi chatbot từng câu,
   - ghi kết quả incremental vào `outputs/chat_test_result_<job_id>.xlsx`,
   - cập nhật tiến độ vào DB + memory.
4. Frontend poll `GET /api/status/{job_id}` để cập nhật progress bar.
5. Xem/đánh giá qua `GET /api/view/{job_id}` hoặc tab Review.
6. Lưu đánh giá từng dòng qua `POST /api/review/{job_id}/{excel_row}` (ghi cả DB và Excel).
7. Tính thống kê qua `GET /api/stats/{job_id}`.

## 4) API chính
- `GET /`: UI chính (3 tab: Chạy Test, Đánh giá, Tải lại kết quả).
- `POST /api/start`: bắt đầu job mới hoặc resume.
- `GET /api/status/{job_id}`: trạng thái job (`queued/running/done/interrupted/error`).
- `GET /api/review/{job_id}`: dữ liệu để render review.
- `POST /api/review/{job_id}/{excel_row}`: cập nhật đánh giá 1 dòng.
- `GET /api/stats/{job_id}`: thống kê Pass/Fail và độ chính xác.
- `GET /api/download/{job_id}`: tải file Excel kết quả.
- `POST /api/reload`: upload lại file kết quả cũ để review tiếp.
- `GET /api/view/{job_id}`: trang review realtime độc lập.
- `POST /run-test`: endpoint tương thích cũ (chạy xong trả file trực tiếp).

## 5) Dữ liệu đầu vào/đầu ra
Đầu vào:
- Hỗ trợ `.xlsx/.xlsm/.xls/.csv`.
- Cần cột câu hỏi (mặc định `question`).
- Cột câu trả lời chuẩn là tùy chọn (mặc định `expected_answer`).

Đầu ra Excel (`OUTPUT_COLUMNS`):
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

Ngoài sheet kết quả chính, hệ thống tạo thêm sheet `Thống kê` (pie chart và tỷ trọng).

## 6) Cơ chế lưu trạng thái
- Runtime ngắn hạn: lưu trong memory (`JOBS`).
- Runtime bền vững: lưu SQLite tại `outputs/onlytest.db`.
- Khi restart server, hệ thống đọc lại từ DB; job đang `queued/running` có thể được đánh dấu `interrupted` để người dùng resume.
- Có cơ chế migrate dữ liệu cũ từ `outputs/job_states/*.json` vào SQLite.

## 7) Cách chạy nhanh
```bash
uvicorn fastapi_server:app --reload --host 0.0.0.0 --port 8000
```
Mở: `http://localhost:8000`

Script test nhanh:
```bash
python call_chat.py
python call_chat_list.py
```

## 8) Phụ thuộc chính (suy ra từ mã nguồn)
- `fastapi`
- `uvicorn`
- `pandas`
- `openpyxl`
- `requests`
- `pydantic`

Lưu ý: repo hiện chưa có `requirements.txt` hoặc `pyproject.toml`.

## 9) Điểm cần chú ý khi dùng
- `chat_client.py` đang có `BASE_URL` mặc định nội bộ (`http://10.100.140.70:8211`), nhưng UI/API có thể override `chatbot_url`.
- `resume` chỉ hoạt động khi còn file partial theo pattern `outputs/chat_test_result_<job_id>.xlsx`.
- Trạng thái review được lưu vừa trong DB vừa đồng bộ ra Excel để không mất dữ liệu đánh giá.
