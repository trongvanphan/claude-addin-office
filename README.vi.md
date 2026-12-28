# Claude-office

[English](README.md)

Khung chat trong Office, dùng Claude để đọc và sửa tài liệu đang mở. Chạy trên máy bạn, bằng tài khoản Claude đang đăng nhập trong Claude Code.

> Chỉ dùng cho cá nhân. Anthropic không cho phép đưa đăng nhập hoặc quota thuê bao Claude cho người khác dùng qua app của bạn. Muốn chia sẻ cho team thì phải chuyển sang API key.

Dự án cá nhân, không liên kết với Anthropic hay Microsoft.

## Cài đặt (macOS, một lần)

Cần Node 22 trở lên và Claude Code đã đăng nhập (`claude auth status`).

```sh
npm install
npm run setup   # macOS sẽ hỏi mật khẩu để tin chứng chỉ localhost
```

## Dùng hằng ngày

1. Chạy `npm start` và để cửa sổ đó mở.
2. Mở Word, Excel hoặc PowerPoint. Lần đầu cần thoát hẳn rồi mở lại.
3. Vào **Home > Add-ins**, chọn **Claude-office**. Sau đó có nút **Claude-office** trên tab Home.

**Office trên web:** ở hộp thoại *Upload My Add-in*, chọn file `manifest.xml`. Trình duyệt có thể hỏi quyền truy cập mạng nội bộ; hãy đồng ý, vì khung chat nằm ở `localhost`.

## Nên biết

- Mỗi bước có 180 giây. Bước chạy lâu hơn sẽ bị dừng để Claude thử lại với phần việc nhỏ hơn.
- Office trên web giữ bản sao riêng của `manifest.xml`. Khi đổi tên hoặc icon, hãy upload lại file này.
- Claude sửa tài liệu bằng cách chạy JavaScript (Office.js) trong khung chat. Bật **Approve steps** để xem và duyệt từng bước, nhất là với file người khác gửi.
- Lưu một bản sao trước khi sửa lớn. Không phải thay đổi nào cũng Undo được.
- Nội dung Claude đọc được gửi tới Anthropic theo tài khoản của bạn. Lịch sử chat nằm trong `~/.claude/projects`.
- Claude trong add-in không có quyền chạy lệnh, đọc file trên máy hay dùng connector.
- PowerPoint cũ thiếu một số API. Ví dụ, Claude chỉ tự xem được hình slide khi có PowerPointApi 1.8.

## Gỡ cài đặt

```sh
rm ~/Library/Containers/com.microsoft.{Word,Excel,Powerpoint}/Data/Documents/wef/claude-addin-office.xml
```

Rồi mở Keychain Access và xoá chứng chỉ `localhost` có tổ chức `claude-addin-office`.

## Cấu trúc

- `src/server.js`: server HTTPS chỉ nghe trên `127.0.0.1`.
- `src/agent.js`: prompt, tool `run_office_js` và lời gọi Agent SDK.
- `public/`: khung chat.
- `scripts/setup.js`: tạo chứng chỉ và cài manifest.
- `npm test`: kiểm thử server.

## License

[MIT](LICENSE)
