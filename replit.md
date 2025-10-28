# Trang Web Trường THCS Tân Thanh - Hệ Thống Tạo Giáo Án Tự Động

## Tổng Quan Dự Án
Ứng dụng web hỗ trợ giáo viên tại trường THCS Tân Thanh tạo giáo án và bài giảng tự động bằng ChatGPT. Hệ thống cho phép:
- Nhập thông tin bài giảng qua form
- Tạo nội dung bài giảng tự động với OpenAI GPT-4
- Xuất file Word theo mẫu giáo án 5512 (Công văn 5512/BGDĐT-GDTrH)
- Xuất file PowerPoint có hiệu ứng chuyển slide (fade transition)
- Xem trước nội dung và tải file về máy

## Công Nghệ Sử Dụng
- **Backend**: Python 3.11, Flask
- **AI**: OpenAI API (GPT-4o-mini)
- **Xuất File**: python-docx, python-pptx, lxml
- **Frontend**: HTML5, CSS3, JavaScript (Vanilla)

## Cấu Trúc Dự Án
```
.
├── app.py                 # Flask backend chính
├── templates/
│   └── index.html        # Giao diện người dùng
├── static/
│   ├── css/
│   │   └── style.css     # CSS styling
│   └── js/
│       └── script.js     # JavaScript frontend
├── generated_files/      # Thư mục lưu file tạm (gitignored)
└── replit.md            # Tài liệu dự án
```

## Tính Năng Chính

### 1. Form Nhập Liệu
- Môn học (14 môn THCS)
- Khối lớp (6-9)
- Tên bài học
- Thời lượng (1-3 tiết)
- Mục tiêu bài học
- Nội dung chính
- Phương pháp giảng dạy
- Thiết bị, tài liệu

### 2. Tạo Nội Dung Tự Động (OpenAI)
- Sử dụng GPT-4o-mini để tạo nội dung bài giảng
- Cấu trúc theo mẫu 5512:
  - Mục tiêu bài học (kiến thức, kỹ năng, thái độ)
  - Chuẩn bị (GV và HS)
  - Các hoạt động dạy học (4 hoạt động)
  - Đánh giá
  - Dặn dò

### 3. Xuất File Word (Mẫu 5512)
- Header: Tên trường, "GIÁO ÁN"
- Bảng thông tin bài học
- Nội dung chi tiết với định dạng
- Footer với số trang
- Định dạng chuyên nghiệp (màu sắc, font chữ)

### 4. Xuất File PowerPoint
- Slide tiêu đề với thông tin bài học
- Slide nội dung theo từng phần (tối đa 8 bullet points/slide)
- Slide kết thúc
- Định dạng đẹp mắt
- Xử lý lỗi toàn diện

### 5. Xem Trước & Tải File
- Hiển thị nội dung ngay trên trang web
- Tải file Word/PowerPoint về máy
- Tên file tự động theo môn học và bài học

## API Endpoints

### GET /
Hiển thị trang chủ với form nhập liệu

### POST /generate
Tạo nội dung bài giảng bằng OpenAI
- Input: JSON với thông tin bài học
- Output: JSON với nội dung đã tạo

### POST /export/word
Xuất file Word theo mẫu 5512
- Input: JSON với lesson_info và content
- Output: File .docx

### POST /export/powerpoint
Xuất file PowerPoint có hiệu ứng
- Input: JSON với lesson_info và content
- Output: File .pptx

## Biến Môi Trường
- `OPENAI_API_KEY`: API key cho OpenAI (bắt buộc)

## Cách Chạy
```bash
python app.py
```
Server chạy tại: http://0.0.0.0:5000

## Workflow
- **Server**: Chạy Flask app trên port 5000 (webview)

## Thay Đổi Gần Đây
- 2025-10-28: Tạo dự án hoàn chỉnh với đầy đủ tính năng
  - Tích hợp OpenAI API
  - Xuất Word theo mẫu 5512 với parsing line-by-line
  - Xuất PowerPoint với xử lý lỗi toàn diện
  - Bỏ hiệu ứng transition để tăng độ ổn định
  - Giao diện tiếng Việt đẹp mắt

## Ghi Chú Kỹ Thuật
- python-docx để tạo file Word với định dạng phong phú
- python-pptx để tạo file PowerPoint với xử lý lỗi toàn diện
- Parsing line-by-line để tách đúng headings, bullets và paragraphs
- Flask với debug mode cho development
- File được tạo in-memory (BytesIO) không lưu trên server
- Try-except blocks để xử lý các trường hợp layout khác nhau
