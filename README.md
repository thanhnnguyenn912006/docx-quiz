# Docx Quiz — Trắc nghiệm trực tiếp từ file Word (`.docx`) & PDF

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

Ứng dụng web **1 file HTML duy nhất** giúp nhập trực tiếp file trắc nghiệm Word (`.docx`) hoặc **PDF dạng chữ** có đáp án đúng **in đậm**, đánh dấu **`X`** hoặc **`*`** (hỗ trợ cả hình ảnh nhúng & lựa chọn 2 cột) và tạo thành bài quiz đầy đủ toàn bộ câu hỏi, chấm đúng/sai ngay trên từng câu.

**Dùng ngay trên trình duyệt (điện thoại & máy tính):**
https://thanhnnguyenn912006.github.io/docx-quiz/

---

## Tính năng chính

- **Đọc trực tiếp `.docx` (offline 100%) và `.pdf` ngay trên trình duyệt:** Tự giải nén `.docx` bằng Web API có sẵn (`DecompressionStream`, `DOMParser`) không cần mạng; khi nạp `.pdf` sẽ tự tải `pdf.js` theo nhu cầu để đọc chữ và cắt hình minh họa ngay trên máy bạn. File của bạn **không bao giờ rời khỏi máy**.
- **Nhận diện đáp án linh hoạt (in đậm, dấu `X`, hoặc dấu `*`):** Hỗ trợ đáp án đánh dấu bằng **chữ in đậm**, ký tự **`X`**, hoặc dấu **`*`** (như đề xuất từ EduQuiz) trước `A./B./C./D.`.
- **Thư viện nhiều môn & lịch sử điểm (`IndexedDB`):** Nạp một lần và lưu sẵn nhiều bộ đề ngay trên trình duyệt (tách kho metadata nhẹ và dữ liệu đề/ảnh riêng để mở nhanh trên điện thoại), tự động lưu tiến độ đang làm và ghi lại lịch sử 30 lượt hoàn thành gần nhất (điểm cao nhất, trung bình, thời gian làm).
- **3 chế độ học & thi linh hoạt:**
  - **Luyện tập:** Chấm đúng/sai ngay trên từng câu, tự hiện hướng dẫn giải, trộn đề, làm lại câu sai hoặc ôn riêng các câu đã đánh dấu `★`.
  - **Thi thử bấm giờ:** Chọn số câu ngẫu nhiên & thời gian đếm ngược, cho phép đổi đáp án trước khi nộp bài, hết giờ tự nộp và chấm toàn bộ cùng lúc.
  - **Học nhanh / Xem đáp án:** Tô xanh sẵn đáp án đúng và mở sẵn hướng dẫn giải để lướt ôn nhanh trước giờ thi.
- **Bản đồ câu hỏi, Đánh dấu câu khó (`★`) & Tìm kiếm không dấu:** Mở ngăn Bản đồ câu để xem trạng thái từng câu và nhảy tới câu bất kỳ; gắn sao `★` những câu dễ nhầm để lọc ôn riêng; tìm câu hỏi/đáp án/số câu tức thì kể cả khi gõ tiếng Việt không dấu.
- **Tự tách & ẩn hướng dẫn giải khi làm bài:** Tự động nhận diện các khối `HƯỚNG DẪN GIẢI CHI TIẾT:`, `Hướng dẫn giải:`, `Giải thích:`, `Lời giải:` (kể cả ảnh nằm trong lời giải), ẩn hoàn toàn lúc đang chọn đáp án để không bị lộ và tự hiện lại ngay sau khi bạn bấm chọn câu trả lời.
- **Hiển thị hình ảnh nhúng trong đề:** Tự trích xuất ảnh trong `.docx` (`word/media/*`) và tự cắt hình minh họa từ trang `.pdf` (nén WebP/JPEG gọn nhẹ).
- **Chịu được định dạng đề thi thực tế:** Hỗ trợ `Câu 1.`, `Câu 18:`, `Câu 79 (1.2đ) :`, phương án 1 cột hoặc **2 cột ngang (`A/B`, `C/D`)**, câu 3 hoặc 4+ lựa chọn, danh sách tự động mất chữ `A/B/C/D`, đề dài nhiều dòng, ngắt dòng mềm (`<w:br/>`), câu nằm trong bảng Word, tự lọc chân trang / `--- HẾT ---` của PDF, và ký tự `<` (`1<e< Phi(n)`, `<<<s`).
- **Tối ưu điện thoại & Dark Mode tự động:** Thanh đầu trang gọn nhẹ trên màn hình hẹp, tự động chuyển giao diện tối theo cài đặt thiết bị.
- **Không đoán bừa đáp án:** Nếu có câu không tìm thấy dấu hiệu đáp án đúng, ứng dụng cảnh báo rõ từng câu thay vì tự gán đáp án `A`.
- **An toàn & không phụ thuộc thư viện ngoài:** 0 npm package, 0 CDN ngoài, toàn bộ nội dung từ `.docx` hiển thị bằng `textContent` để tránh lỗi hiển thị thẻ `<...>` và XSS.

## Cách sử dụng

### Cách 1: Mở trực tuyến (khuyên dùng trên điện thoại)
Truy cập https://thanhnnguyenn912006.github.io/docx-quiz/ → bấm **Chọn file `.docx`** → chọn file đề trên điện thoại hoặc máy tính.

### Cách 2: Chạy hoàn toàn offline trên máy tính
Tải duy nhất file [`index.html`](index.html) về máy và nháy đúp mở bằng Chrome, Edge hoặc Firefox — không cần cài đặt hay kết nối mạng.

## Định dạng file `.docx` được hỗ trợ

- Tiêu đề câu bắt đầu bằng `Câu <số>.` hoặc `Câu <số>:` (không phân biệt hoa/thường).
- Các phương án trả lời nằm mỗi phương án một dòng (có tiền tố `A.`, `B.`, `C.`, `D.` hoặc dùng danh sách đánh số tự động của Word).
- **Đáp án đúng được đánh dấu bằng chữ in đậm (Bold) hoặc ký tự `X` trước `A./B./C./D.`** (có hỗ trợ hình ảnh nhúng trong câu hỏi/đáp án).

Ví dụ:

> **Câu 1.** An toàn máy tính là gì?\
> **A. Là tập hợp các công cụ thiết kế để bảo vệ dữ liệu.**\
> B. Là bảo vệ máy tính khỏi mất mát dữ liệu.\
> C. Là bảo vệ máy tính khỏi Virus.\
> D. Là những phần mềm chống Hacker.

> **Giới hạn hiện tại:** Hỗ trợ `.docx` và `.pdf` dạng chữ (chưa hỗ trợ `.doc` đời Word 97–2003, PDF dạng ảnh chụp/scan cần OCR, file đặt mật khẩu hoặc công thức Equation nhúng). Nạp `.pdf` cần có mạng lần đầu để tải `pdf.js`; `.docx` chạy offline 100%.

## Kiểm thử

Dự án dùng bộ test tích hợp sẵn của Node.js (yêu cầu Node 24+, không cần `npm install`):

```bash
node --test test/parser.test.mjs
```

Bộ test chạy trực tiếp mã nguồn bên trong `index.html` trên các file `.docx` (ZIP + OOXML) tạo tổng hợp, kiểm tra giải nén ZIP (Deflate, Stored, Data Descriptor), kế thừa Style in đậm, đề nhiều dòng, câu thiếu đáp án, và logic chấm điểm.

## Cấu trúc thư mục

```text
docx-quiz/
├── index.html             # Toàn bộ ứng dụng (HTML + CSS + JS, chạy độc lập)
├── test/
│   └── parser.test.mjs    # Bộ kiểm thử tự động (Node native test runner)
├── LICENSE                # Giấy phép MIT
└── README.md
```

## Giấy phép

Phát hành theo giấy phép [MIT](LICENSE).
