# LivePoll

Ứng dụng bình chọn trực tiếp trong lớp học, chạy trên **Google Apps Script**.
Giảng viên tạo phiên, chiếu mã QR lên máy chiếu, học viên quét và trả lời ngay trên điện thoại.

## Đây không phải web tĩnh

Kho này **không chạy được trên GitHub Pages** hay bất kỳ máy chủ tĩnh nào:

- Các file `.html` chứa template của Apps Script (`<?!= include('Stylesheet'); ?>`, `<?= baseUrl ?>`).
- Giao tiếp dữ liệu qua `google.script.run`, chỉ tồn tại trong trang do Apps Script phục vụ.
- `Code.js` chạy trên máy chủ Google (`SpreadsheetApp`, `LockService`, `PropertiesService`, `Utilities`).

Muốn chạy thì phải deploy lên Apps Script (xem phần dưới).

## Các trang

| Trang | Đường dẫn | Ai dùng |
|---|---|---|
| Trang chủ | `?` | — |
| Giảng viên | `?page=host` | Giáo viên, quản trị |
| Quản lý tài khoản | `?page=admin` | Chỉ quản trị |
| Bảng điểm | `?page=report&session=<id>` | Chủ phiên hoặc quản trị |
| Màn hình trình chiếu | `?page=present&code=<mã>` | Máy chiếu, không cần đăng nhập |
| Học viên tham gia | `?page=join&code=<mã>` | Học viên, không cần đăng nhập |

## Cấu trúc file

| File | Vai trò |
|---|---|
| `Code.js` | Toàn bộ xử lý phía máy chủ: định tuyến, phiên, câu hỏi, phiếu bầu, tài khoản, phân quyền, bảng điểm |
| `Auth.html` | Cổng đăng nhập dùng chung (nhúng vào Host / Admin / Report) |
| `Host.html` | Tab giảng viên: tạo phiên, QR, câu hỏi, kết quả trực tiếp |
| `Admin.html` | Thêm / khoá / phân quyền tài khoản |
| `Report.html` | Bảng điểm từng học viên, xuất CSV |
| `Present.html` | Màn hình trình chiếu |
| `Join.html` | Giao diện học viên |
| `Index.html` | Trang chủ |
| `Stylesheet.html` | CSS dùng chung |
| `Utils.html` | Hàm tiện ích phía trình duyệt |

Dữ liệu nằm trong một Google Sheet do script tự tạo, gồm các sheet:
`Sessions`, `Questions`, `Votes`, `Players`, `Users`, `AuthTokens`.

## Tài khoản

- Hệ thống tự quản tài khoản (không dùng đăng nhập Google), vì web app phải để chế độ
  `ANYONE_ANONYMOUS` thì học viên mới quét QR vào thẳng được.
- Lần chạy đầu tiên, trang `?page=host` hiện form tạo tài khoản quản trị.
- Quản trị thêm tài khoản giáo viên, hệ thống sinh mật khẩu tạm, người dùng bắt buộc đổi ở lần đăng nhập đầu.
- Giáo viên chỉ thấy phiên do chính mình tạo; quản trị thấy tất cả.

Mật khẩu băm SHA-256 kèm salt riêng từng người, lặp 600 vòng. Mức này phù hợp công cụ
lớp học, **không phù hợp dữ liệu nhạy cảm**: Apps Script không có bcrypt, và hệ thống
chưa giới hạn số lần đăng nhập sai.

## Deploy

Cần [clasp](https://github.com/google/clasp).

```bash
npm install -g @google/clasp
clasp login
clasp clone <scriptId>        # tạo .clasp.json (file này không nằm trong kho)
clasp push
clasp create-version "mô tả thay đổi"
clasp deploy -i <deploymentId> -V <version>
```

Deploy lại **đúng deployment ID cũ** thì URL người dùng đang chia sẻ mới giữ nguyên;
`clasp deploy` không tham số sẽ sinh URL mới.

Sau khi deploy, phản hồi của `/exec` bị CDN của Google cache khoảng 20–40 giây.
