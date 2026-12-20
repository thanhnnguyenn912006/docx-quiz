# Docx Quiz — Trắc nghiệm trực tiếp từ file Word (`.docx`)

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

Ứng dụng web **1 file HTML duy nhất** giúp nhập trực tiếp file trắc nghiệm Word (`.docx`) có đáp án đúng **in đậm** hoặc đánh dấu **`X`** (hỗ trợ cả hình ảnh nhúng) và tạo thành bài quiz đầy đủ toàn bộ câu hỏi, chấm đúng/sai ngay trên từng câu.

**Dùng ngay trên trình duyệt (điện thoại & máy tính):**
https://thanhnnguyenn912006.github.io/docx-quiz/

---

## Tính năng chính

- **Đọc trực tiếp file `.docx` không cần backend:** Tự giải nén ZIP và đọc `word/document.xml`, `word/styles.xml`, `word/_rels/document.xml.rels` và `word/media/*` bằng Web API có sẵn (`DecompressionStream`, `DOMParser`). File của bạn **không bao giờ rời khỏi máy**.
- **Nhận diện đáp án linh hoạt (in đậm hoặc dấu `X`):** Hỗ trợ đáp án đánh dấu bằng **chữ in đậm** (kể cả kế thừa Style, bỏ qua cờ tắt `w:val="0"` và `<w:bCs/>` dư của Word) lẫn đáp án đánh dấu bằng **`X` / `*`** trước `A./B./C./D.`.
- **Hiển thị hình ảnh nhúng trong đề:** Tự trích xuất ảnh PNG/JPEG/GIF/WebP trong đề câu hỏi và phương án, tái sử dụng ảnh trùng nhau để tiết kiệm bộ nhớ.
- **Chịu được định dạng đề thi thực tế:** Hỗ trợ `Câu 1.`, `Câu 18:`, `Câu 79 (1.2đ) :`, câu 3 hoặc 4+ lựa chọn, danh sách tự động mất chữ `A/B/C/D`, đề dài nhiều dòng, ngắt dòng mềm (`<w:br/>`), câu nằm trong bảng Word, và ký tự `<` (`1<e< Phi(n)`, `<<<s`).
- **Chấm đúng/sai ngay trên từng câu & tổng kết điểm:** Chọn đúng tô xanh; chọn sai tô đỏ và tự đánh dấu xanh đáp án đúng, kèm thanh tiến độ cố định. Khi làm xong tự tính **điểm thang 10** và **tỷ lệ %**.
- **Làm lại câu sai & trộn đề:** Nút **Làm lại N câu sai** lọc riêng các câu vừa sai để ôn lặp lại; nút **Trộn đề** đảo cả thứ tự câu hỏi lẫn vị trí đáp án `A/B/C/D`.
- **Tự lưu tiến độ & tối ưu điện thoại:** Tự động lưu bài đang làm vào `IndexedDB` (hỗ trợ cả file đề nhiều ảnh dung lượng lớn, dự phòng `localStorage`), thanh đầu trang thu gọn trên điện thoại, nút **Câu chưa làm** nhảy nhanh tới câu bỏ sót và **Dark Mode** tự động theo hệ thống.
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

> **Giới hạn hiện tại:** Chỉ hỗ trợ `.docx` (không đọc `.doc` đời Word 97–2003, `.pdf`, file `.docx` đặt mật khẩu hoặc công thức Equation nhúng).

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
