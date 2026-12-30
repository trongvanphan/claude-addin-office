# Hướng dẫn sử dụng Claude-office

[English](docs/GUIDE.md)

**Claude-office** là khung chat nằm ngay trong Word, Excel và PowerPoint. Bạn nhắn điều muốn làm, Claude đọc tài liệu đang mở rồi sửa trực tiếp trong đó, không cần copy qua lại.

Phù hợp nếu bạn dùng Mac, có gói Claude trả phí và muốn trợ lý AI trong Office. Để cài, bạn chỉ cần biết mở Terminal và dán lệnh.

![Khung chat Claude-office: màn hình chào trong PowerPoint và kết quả trong Excel](docs/images/overview.png)

**Mục lục**

1. [Cách hoạt động](#1-cách-hoạt-động)
2. [Cần chuẩn bị](#2-cần-chuẩn-bị)
3. [Cài đặt](#3-cài-đặt)
4. [Mở khung chat](#4-mở-khung-chat)
5. [Làm quen giao diện](#5-làm-quen-giao-diện)
6. [Cách dùng](#6-cách-dùng)
7. [Mẹo để có kết quả tốt](#7-mẹo-để-có-kết-quả-tốt)
8. [An toàn và quyền riêng tư](#8-an-toàn-và-quyền-riêng-tư)
9. [Xử lý lỗi](#9-xử-lý-lỗi)
10. [Câu hỏi thường gặp](#10-câu-hỏi-thường-gặp)
11. [Cập nhật và gỡ cài đặt](#11-cập-nhật-và-gỡ-cài-đặt)
12. [Giải thích từ ngữ](#12-giải-thích-từ-ngữ)

## 1. Cách hoạt động

![Tài liệu của bạn, khung chat, server nhỏ trên máy bạn và Claude](docs/images/how-it-works-vi.png)

1. Bạn gõ yêu cầu trong khung chat.
2. **Server** trên máy bạn chuyển yêu cầu tới Claude, bằng tài khoản Claude của chính bạn.
3. Claude gửi lại từng **bước**, ví dụ "đọc bảng" rồi "thêm dòng tổng". Khung chat chạy bước đó trong tài liệu.
4. Claude đọc lại kết quả rồi báo đã sửa gì.

Vì vậy server phải đang chạy thì khung chat mới hoạt động.

## 2. Cần chuẩn bị

| Cần có | Kiểm tra | Nếu chưa có |
|---|---|---|
| Máy Mac | | Script cài đặt chưa hỗ trợ Windows và Linux |
| Word, Excel hoặc PowerPoint | | Bản trên máy hoặc trên web đều được; bản càng mới càng nhiều tính năng |
| Node.js 22 trở lên | `node --version` | Tải ở [nodejs.org](https://nodejs.org) |
| Git | `git --version` | macOS sẽ tự hỏi cài khi bạn chạy lệnh này |
| Claude Code | `claude --version` | `curl -fsSL https://claude.ai/install.sh \| bash` |
| Gói Claude trả phí | | Pro, Max, Team hoặc Enterprise; gói miễn phí không dùng được |

Sau khi cài Claude Code, chạy `claude` một lần và đăng nhập trên trình duyệt. Kiểm tra bằng:

```sh
claude auth status
```

Kết quả có `"loggedIn": true` là được.

> Mỗi người tự cài trên máy mình và đăng nhập tài khoản Claude của mình. Đừng dùng chung một tài khoản hay một server.
>
> Nếu dùng máy hoặc tài liệu công ty, hãy hỏi IT trước xem có được cài add-in riêng và dùng Claude với tài liệu đó không.

## 3. Cài đặt

Chỉ làm một lần. Mở **Terminal** (nhấn `⌘ + Space`, gõ `Terminal`) rồi chạy lần lượt:

```sh
git clone https://github.com/trongvanphan/claude-addin-office.git
cd claude-addin-office
npm install
npm run setup
```

Lệnh cuối sẽ hỏi mật khẩu Mac để máy tin **chứng chỉ** của khung chat. Kết quả đúng trông như sau (dòng đầu chỉ có ở lần đầu tiên):

```
Created a certificate in certs/
macOS will ask for your password to trust the certificate...
Certificate is trusted.
Word: add-in installed
Excel: add-in installed
Powerpoint: add-in installed

Done. Now run "npm run autostart", then quit and reopen Office.
```

App nào báo `not found, skipped` nghĩa là máy bạn chưa cài hoặc chưa từng mở app đó. Hãy mở app một lần rồi chạy lại `npm run setup`. Nếu bạn chỉ dùng Office trên web thì bỏ qua thông báo này.

## 4. Mở khung chat

### Bước 1: chạy server

Trong Terminal, ở thư mục `claude-addin-office`, chạy lệnh này một lần:

```sh
npm run autostart
```

Thấy dòng `Claude-office is running` là có thể đóng Terminal. Từ giờ server tự chạy mỗi khi bạn đăng nhập máy, và tự chạy lại nếu bị lỗi. macOS có thể báo vừa thêm một mục chạy nền; mục này có thể mang tên **node**.

Server chạy từ một bản sao khoảng 350 MB trong thư mục Library. Muốn tắt thì chạy `npm run autostart off`; lệnh này xoá luôn bản sao.

**Muốn tự bật bằng tay?** Mỗi lần dùng, chạy `npm start` và để nguyên cửa sổ đó. Nhấn `Ctrl + C` để tắt. Chỉ chọn một trong hai cách, đừng dùng cả hai.

### Bước 2a: Office cài trên máy

1. Thoát hẳn app bằng `⌘ + Q` rồi mở lại. Chỉ cần làm ở lần đầu.
2. Mở một tài liệu.
3. Vào **Home > Add-ins** và chọn **Claude-office**.

Từ lần sau, bấm nút **Claude-office** trên tab Home.

### Bước 2b: Office trên web

1. Mở tài liệu trên trình duyệt, vào **Home > Add-ins** rồi mở phần quản lý add-in để tới cửa sổ **Office Add-ins**. Tên menu có thể khác nhau tuỳ phiên bản.
2. Làm theo số trong hình: **(1)** bấm **Upload My Add-in**, **(2)** bấm **Browse** và chọn file `manifest.xml` trong thư mục `claude-addin-office`, **(3)** bấm **Upload**.

![Cửa sổ Upload Add-in với ba bước được đánh số](docs/images/upload.png)

3. Nếu trình duyệt hỏi quyền truy cập mạng nội bộ, chọn cho phép. Khung chat nằm trên máy bạn nên cần quyền này.

Không thấy **Upload My Add-in** nghĩa là công ty bạn có thể đã tắt tính năng này. Hãy hỏi IT.

## 5. Làm quen giao diện

![Khung chat với các phần được đánh số từ 1 đến 7](docs/images/tour.png)

| Số | Phần | Dùng để |
|---|---|---|
| 1 | Gợi ý | Bấm để chạy ngay một việc thường gặp. Gợi ý thay đổi theo app |
| 2 | Ô nhập | Gõ yêu cầu. `Enter` để gửi, `Shift + Enter` để xuống dòng |
| 3 | Dấu **+** | Bắt đầu chat mới và xoá cuộc chat cũ khỏi khung chat. Claude sẽ quên nó |
| 4 | Kẹp giấy | [Đính kèm file và hình](#đính-kèm-file-và-hình) |
| 5 | Model | Chọn Sonnet 5.6 (chọn sẵn), Opus 5.6 hoặc Haiku 5.5. Khung chat nhớ lựa chọn của bạn |
| 6 | Khi nào hỏi | Claude có phải chờ bạn duyệt không, xem [Duyệt các bước](#duyệt-các-bước) |
| 7 | Gửi / Dừng | Khi Claude đang làm, nút này thành ô vuông để dừng |

Riêng Word có thêm nút [**Track changes**](#duyệt-thay-đổi-trong-word).

Khung chat và phần cài đặt dùng tiếng Anh, nhưng bạn cứ nhắn tiếng Việt, Claude sẽ trả lời tiếng Việt.

## 6. Cách dùng

### Gửi yêu cầu và theo dõi

![Trái: Claude đang làm việc. Phải: Claude hỏi trước khi xoá một cột, có nút Allow và Skip](docs/images/steps.png)

*Trái: Claude đang làm việc. Phải: một bước đang chờ bạn duyệt.*

Bấm vào một bước để xem code của nó. Dấu **✓** là xong. Dấu **✗** là bước đó lỗi hoặc bị bỏ qua; thường Claude sẽ tự thử cách khác nên bạn không cần làm gì.

Mỗi bước có tối đa 180 giây. Quá thời gian, bước bị dừng và Claude thử lại với phần việc nhỏ hơn.

### Duyệt các bước

Menu dưới ô nhập quyết định khi nào Claude phải chờ bạn:

| Lựa chọn | Điều xảy ra |
|---|---|
| **Ask before risky steps** (mặc định) | Bước đọc và sửa bình thường tự chạy. Claude chỉ hỏi trước khi xoá, thay một lượng lớn nội dung, bật tắt **Track changes** hoặc kết nối tới một trang web |
| **Ask before every step** | Bước nào cũng hỏi, kể cả bước đọc. Hợp với file quan trọng hoặc file người khác gửi |
| **Never ask** | Mọi bước tự chạy |

Câu hỏi trông như hình bên phải ở trên. **Allow** là cho chạy. **Skip** là bỏ qua, rồi Claude sẽ hỏi bạn muốn làm thế nào. Bấm vào tên bước để xem code.

Claude hỏi ít hơn với những thay đổi dễ lấy lại: xoá chữ trong Word khi đang bật **Track changes**, hoặc xoá một hình trên slide có thể khôi phục. Xoá cả slide thì luôn hỏi.

Phần kiểm tra này dựa vào điều Claude tự khai và code của bước đó. Nó có thể bỏ sót, nên đừng trông cậy hoàn toàn với file bạn không thể để mất.

### Xem kết quả

![Trái: Claude báo đã thêm dòng tổng trong Excel. Phải: Claude liệt kê các gợi ý sửa trong Word](docs/images/result.png)

Claude nói rõ đã sửa gì và ở đâu. Trong PowerPoint, Claude còn nhận ảnh chụp từng slide vừa sửa, tối đa 4 ảnh mỗi bước, kèm danh sách hình đè lên nhau hoặc lọt ra ngoài slide. Nhờ đó nó tự sửa lỗi của mình trước khi trả lời. Tính năng này cần PowerPoint bản mới hoặc PowerPoint trên web.

Bạn vẫn nên nhìn lại tài liệu trước khi lưu hoặc gửi đi.

### Đính kèm file và hình

Bấm biểu tượng kẹp giấy, kéo thả file vào khung chat, hoặc dán ảnh chụp màn hình bằng `⌘ + V`. Sau đó nói bạn muốn làm gì, ví dụ "làm 5 slide từ PDF này" hoặc "vẽ lại sơ đồ trong hình này".

![Hai file đính kèm nằm trên ô nhập](docs/images/attach.png)

| File | Claude nhận được |
|---|---|
| Hình (PNG, JPEG, GIF, WebP) | Tấm hình. Claude còn đặt được hình vào tài liệu của bạn |
| PDF | Chữ và hình của từng trang, nên bản scan cũng đọc được. Tối đa 100 trang, một số model đọc được 600; không đặt mật khẩu |
| Word, Excel, PowerPoint (docx, xlsx, pptx) | Chỉ phần chữ, không có hình, biểu đồ và bố cục. Nếu cần những thứ đó, hãy lưu thành PDF |
| File chữ (txt, md, csv, json, code) | Nội dung chữ |

Mỗi tin nhắn kèm được tối đa 20 file, tổng cộng 20 MB. File đính kèm được gửi tới Anthropic cùng tin nhắn.

### Duyệt thay đổi trong Word

Nút **Track changes** dưới ô nhập được bật sẵn. Khi đó mọi chỗ Claude sửa hiện thành gợi ý đứng tên bạn, và bạn chấp nhận hoặc từ chối từng chỗ ở tab **Review** của Word.

- Tài liệu trống thì được viết thẳng vào, không đánh dấu, vì bài mới mà đầy dấu sửa sẽ rất khó đọc.
- Nếu bạn vốn đang bật theo dõi thay đổi thì thiết lập của bạn được giữ nguyên. Nếu không, Word trở lại bình thường sau mỗi bước, nên phần bạn tự gõ không bị đánh dấu.
- Tắt nút này nếu muốn Claude sửa thẳng.
- Nếu bạn đóng khung chat đúng lúc Claude đang sửa một tài liệu chưa từng lưu, chế độ theo dõi có thể vẫn còn bật. Hãy tắt nó ở tab **Review**.

### Hoàn tác

**PowerPoint:** sau khi Claude sửa slide, nút **Restore slides** hiện ngay dưới câu trả lời. Bấm vào để trả các slide đó về như trước yêu cầu vừa rồi và gỡ những slide Claude đã thêm.

![Nút Restore slides nằm dưới câu trả lời của Claude](docs/images/restore.png)

- Chỉ hoàn tác được yêu cầu sửa slide gần nhất. Nút mất đi khi có yêu cầu mới sửa slide, khi bạn mở chat mới hoặc đóng khung chat.
- Phần bạn tự sửa trên chính các slide đó sau yêu cầu cũng mất theo. Slide bạn tự thêm thì vẫn còn, trừ khi bạn thêm đúng lúc Claude cũng đang thêm slide.
- **Comment trên slide được trả lại sẽ bị mất,** vì bản sao mà PowerPoint đặt lại không có comment. Đối tượng nhúng, như bảng Excel hoặc biểu đồ think-cell, cũng có thể mất. Nếu slide có những thứ này, hãy quay lại bằng lịch sử phiên bản của file thay vì bấm nút, hoặc lưu một bản sao trước khi làm.
- Chỉ những slide Claude khai trước mỗi bước mới được sao lưu. Sau khi trả lại, khung chat ghi số các slide đã trả, ví dụ `Slides restored: 2, 5.` Nếu có slide khác cũng bị đổi, hãy dùng Undo hoặc lịch sử phiên bản của file.
- Nếu PowerPoint không sao lưu được một slide, khung chat sẽ hỏi bạn trước khi Claude xoá gì trên slide đó, và báo khi slide đó không trả lại được.
- Cần PowerPoint bản mới hoặc PowerPoint trên web.

**Word:** từ chối các gợi ý, xem [Duyệt thay đổi trong Word](#duyệt-thay-đổi-trong-word). **Excel:** nhấn `⌘ + Z`, nhấn nhiều lần nếu Claude đã chạy nhiều bước. Riêng việc xoá hoặc nhân bản cả một sheet thì Excel không hoàn tác được, kể cả những bước trước đó, nên hãy lưu một bản sao trước.

### Vẽ sơ đồ trong PowerPoint

Bạn chỉ cần tả nội dung, hoặc bảo Claude biến phần chữ trên slide thành sơ đồ. Add-in tự dàn trang nên các ô thẳng hàng, không đè nhau và dùng đúng màu theme của bạn.

![Bốn loại sơ đồ: quy trình có rẽ nhánh, kiến trúc nhiều tầng, dòng thời gian và so sánh trước sau](docs/images/diagrams.png)

| Loại | Hợp với |
|---|---|
| Luồng (flow) | Quy trình, rẽ nhánh, các hệ thống gọi nhau, sơ đồ tổ chức |
| Tầng (layers) | Kiến trúc nhiều tầng, như ứng dụng, API, dịch vụ, dữ liệu |
| Dòng thời gian (timeline) | Kế hoạch, các mốc |
| So sánh (comparison) | Trước và sau, hoặc hai đến bốn phương án |

Kết quả là hình PowerPoint bình thường, nên bạn vẫn sửa được chữ, màu và vị trí. Mũi tên được gắn vào ô, để khi bạn kéo ô thì mũi tên đi theo.

- Khi vẽ lên slide có sẵn, Claude thay slide đó bằng một bản sao có sơ đồ rồi xoá bản gốc. **Comment trên slide đó sẽ bị mất.** Nếu cần giữ, hãy yêu cầu vẽ ở slide mới.
- Vẽ lên slide có sẵn cần PowerPoint bản mới hoặc PowerPoint trên web. Bản cũ hơn vẫn thêm được slide mới có sơ đồ.

### Ví dụ để thử

| App | Câu lệnh |
|---|---|
| Excel | `Thêm dòng tổng vào cuối bảng này, dùng công thức SUM` |
| Excel | `Thêm cột tỷ lệ phần trăm của từng tháng so với tổng` |
| Excel | `Tìm các số bất thường trong cột D và giải thích` |
| Word | `Tóm tắt tài liệu này trong 5 ý` |
| Word | `Viết lại đoạn đang chọn cho ngắn và trang trọng hơn` |
| Word | `Tạo bảng so sánh từ ba đoạn đang chọn` |
| App nào cũng được, kèm file | `Tóm tắt PDF này vào tài liệu đang mở` |
| PowerPoint, kèm hình | `Vẽ lại sơ đồ trong hình này ở một slide mới` |
| PowerPoint | `Biến phần chữ trên slide này thành sơ đồ quy trình` |
| PowerPoint | `Thêm slide vẽ kiến trúc: web và mobile gọi API gateway, gateway gọi Orders và Payments` |
| PowerPoint | `Làm slide 5 trực quan hơn, giữ phong cách của slide 4` |
| PowerPoint | `Thêm slide cuối tóm tắt slide 1 đến 20` |
| PowerPoint | `Thêm slide có biểu đồ cột: T1=100, T2=250, T3=175` |

## 7. Mẹo để có kết quả tốt

- **Nói rõ chỗ cần sửa.** "Slide 12", "bảng ở sheet Doanh thu", hoặc bôi đen rồi nói "đoạn này".
- **Nói rõ điều cần giữ.** Ví dụ: "giữ nguyên số liệu và màu, chỉ đổi bố cục".
- **Chia nhỏ việc lớn.** Với deck dài, làm từng nhóm slide thay vì cả file một lần.
- **Sửa tiếp trong cùng cuộc chat.** Claude nhớ những gì vừa làm, nên chỉ cần nhắn "chữ to hơn chút".
- **Mở chat mới khi đổi việc** để Claude không lẫn với việc cũ.
- **Chọn model theo việc.** Haiku cho việc nhanh, Opus cho việc khó như thiết kế slide.

## 8. An toàn và quyền riêng tư

- **Lưu một bản sao trước khi sửa lớn.** Phần [hoàn tác](#hoàn-tác) không khôi phục được mọi thứ.
- **Phần Claude đọc và mọi file bạn đính kèm sẽ được gửi tới Anthropic** qua tài khoản của bạn. Đừng dùng với tài liệu bạn không được phép gửi ra ngoài.
- **Lịch sử chat nằm trên máy bạn** và có thể chứa nội dung tài liệu. Các cuộc chat hiện trong khung, của 200 file gần nhất, nằm trong `~/Library/Application Support/claude-office`. Bấm **+** để xoá cuộc chat của file đang mở. Claude Code giữ một bản riêng trong `~/.claude/projects`.
- **Claude trong khung chat chỉ làm việc với tài liệu đang mở.** Ngoài file bạn đính kèm, nó không đọc được file khác. Nó cũng không chạy được lệnh và không dùng được connector.
- **Đừng dùng trên máy Mac có nhiều người dùng chung.** Khi server đang chạy, tài khoản khác trên cùng máy có thể truy cập và dùng gói Claude của bạn. Máy khác thì không vào được.
- **Cẩn thận với file lạ.** Tài liệu có thể chứa câu chữ nhằm lừa AI sửa bậy hoặc gửi nội dung ra một trang web. Khung chat chặn các cách thường gặp nhưng không chặn được mọi cách. Hãy chọn **Ask before every step** và bấm Skip ở bước nào bạn thấy lạ.

## 9. Xử lý lỗi

![Lỗi Cannot reach the server](docs/images/server-down.png)

| Hiện tượng | Cách xử lý |
|---|---|
| `Cannot reach the server` | Server chưa chạy. Chạy `npm run autostart` trong thư mục `claude-addin-office` rồi gửi lại |
| `The server restarted` | Đóng khung chat rồi mở lại |
| `Unknown model` | Chương trình vừa được cập nhật khi server đang chạy. Khởi động lại server, rồi đóng và mở lại khung chat |
| `Port 52391 is in use` | Server đã chạy rồi, do tự chạy lúc đăng nhập hoặc ở một cửa sổ Terminal khác. Bạn không cần bật thêm |
| `Claude did not start within a minute` | Kiểm tra mạng, và trả lời nếu macOS đang hiện câu hỏi nào |
| Cập nhật xong mà không thấy gì đổi | Chạy lại `npm run autostart`, vì server chạy từ một bản sao |
| `No certificate yet` | Chạy `npm run setup` |
| Khung chat trắng hoặc báo không an toàn | Kiểm tra server đang chạy, chạy lại `npm run setup`, rồi thoát hẳn Office và mở lại |
| Không thấy **Claude-office** trong menu | Trên máy: thoát hẳn app bằng `⌘ + Q` rồi mở lại. Trên web: upload lại `manifest.xml` |
| Trên web vẫn hiện tên hoặc icon cũ | Upload lại `manifest.xml` rồi tải lại trang |
| `Claude Code is not signed in` hoặc `Claude does not accept your sign-in` | Chạy `claude` trong Terminal rồi đăng nhập lại |
| `Your Claude usage limit is reached until …` | Bạn hết hạn mức. Đến giờ ghi trong thông báo, Claude tự làm tiếp; không muốn chờ thì bấm Stop |
| `No connection to Claude. Trying again` | Kiểm tra mạng hoặc VPN |
| Claude nói phiên bản Office không hỗ trợ | Cập nhật Office, hoặc mở file bằng Office trên web |
| Một bước chạy quá lâu | Bấm nút dừng, rồi yêu cầu phần nhỏ hơn |

Vẫn chưa được? Mở một [issue](https://github.com/trongvanphan/claude-addin-office/issues), kèm phiên bản Office và nội dung trong cửa sổ `npm start`, hoặc trong file `~/Library/Logs/claude-office.log` nếu bạn dùng autostart. Hãy xoá thông tin riêng tư trước khi gửi.

## 10. Câu hỏi thường gặp

**Có tốn thêm tiền không?** Claude-office miễn phí, nhưng dùng hạn mức gói Claude của bạn. Cách tính có thể thay đổi, hãy xem trang gói cước của Anthropic.

**Có cần API key không?** Không, nếu bạn dùng một mình bằng tài khoản Claude của mình.

**Tôi cài một server cho cả nhóm dùng chung được không?** Không. Anthropic không cho phép đưa đăng nhập hoặc hạn mức thuê bao của mình cho người khác dùng. Mỗi người tự cài, hoặc nhóm phải chuyển sang API key.

**Đây có phải add-in chính thức không?** Không. Đây là dự án cá nhân, không liên kết với Anthropic hay Microsoft. Anthropic có bản chính thức là [Claude for Microsoft 365](https://claude.com/claude-for-excel); nếu công ty bạn cho cài thì nên dùng bản đó.

**Claude có đọc được email, Teams hay SharePoint không?** Không, chỉ tài liệu đang mở.

**Tôi đóng khung chat thì có mất cuộc chat không?** Không. Mỗi file có cuộc chat riêng: mở lại khung chat trong đúng file đó là làm tiếp được. Có ba thứ không trở lại: nút **Restore slides**, hình đính kèm mà Claude định chèn vào tài liệu, và cuộc chat của file chưa từng lưu. Nếu bạn đổi tên hoặc chuyển chỗ file thì nó được coi là file mới.

## 11. Cập nhật và gỡ cài đặt

**Cập nhật:** trong thư mục `claude-addin-office` chạy:

```sh
git pull
npm install
npm run setup
npm run autostart
```

Nếu bạn tự bật server bằng tay thì dừng nó trước, và dùng `npm start` ở lệnh cuối.

Sau đó mở lại khung chat. Nếu dùng Office trên web và bản mới đổi tên hoặc icon, hãy upload lại `manifest.xml`.

**Gỡ cài đặt:**

1. Chạy `npm run autostart off`, hoặc dừng server bằng `Ctrl + C`.
2. Xoá add-in khỏi Office trên máy:
   ```sh
   rm ~/Library/Containers/com.microsoft.{Word,Excel,Powerpoint}/Data/Documents/wef/claude-addin-office.xml
   ```
3. Mở **Keychain Access**, tìm `localhost` và xoá chứng chỉ có tổ chức là `claude-addin-office`.
4. Xoá thư mục `claude-addin-office`, và các cuộc chat đã lưu:
   ```sh
   rm -r ~/Library/Application\ Support/claude-office
   ```

## 12. Giải thích từ ngữ

| Từ | Nghĩa |
|---|---|
| **Add-in** | Phần mở rộng chạy bên trong Office |
| **Chứng chỉ** | File chứng minh khung chat đúng là từ máy bạn. Office từ chối trang không có chứng chỉ tin cậy |
| **Claude Code** | Công cụ dòng lệnh của Anthropic. Claude-office dùng lại phần đăng nhập của nó |
| **Hạn mức** | Lượng sử dụng mà gói Claude cho phép trong một khoảng thời gian |
| **localhost** | Địa chỉ trỏ về chính máy bạn, người khác trên mạng không vào được |
| **Manifest** | File `manifest.xml`, cho Office biết tên, icon và địa chỉ của add-in |
| **Model** | Phiên bản "bộ não" của Claude, như Opus, Sonnet, Haiku |
| **Office.js** | Bộ lệnh của Microsoft để add-in đọc và sửa tài liệu |
| **Server** | Chương trình chạy nền trên máy bạn, nối khung chat với Claude |
| **Terminal** | App trên Mac để gõ lệnh |

Ảnh minh hoạ dùng yêu cầu và câu trả lời mẫu, nên của bạn sẽ khác.
