# Markdown → OneNote

Viết tài liệu bằng Markdown, import thành trang OneNote: mỗi file một trang, mỗi heading H1/H2 một trang con,
điều hướng bằng danh sách trang có sẵn của OneNote.
Dùng OneNote COM API, **không dùng Graph API**, không tải hay cài thêm gì. Người đọc chỉ cần OneNote.

Cần: Windows, OneNote desktop (kèm thư viện `Microsoft.Office.Interop.OneNote` của Office), .NET Framework 4 (có sẵn),
Windows PowerShell. Đã thử trên Windows 11 với OneNote bản Office 16.

## Dùng

Chép cả thư mục này sang máy Windows. Chọn một trong hai cách.

**Cách 1: add-in (tab trên ribbon).** Đóng OneNote rồi chạy:

```powershell
.\install.ps1
```

Gỡ: `.\uninstall.ps1`.

**Cách 2: cửa sổ rời, không đăng ký gì.** Dùng khi add-in không hiện hoặc bị chính sách công ty chặn:

```powershell
.\run.ps1
```

Nên thử lần đầu trên một section cá nhân, với file `sample.md`.

| Nút | Làm gì |
|---|---|
| Xem trước file (cửa sổ: Mở file .md) | Xem trước, có danh sách heading để nhảy tới. Lưu file trong editor thì preview tự cập nhật. Kéo thả file vào cửa sổ cũng được |
| Import file | Chọn file, rồi chọn notebook và section. File đã import vào notebook đó thì cập nhật đúng trang cũ |
| Import folder | Chọn folder, rồi chọn notebook; giữ cấu trúc (xem dưới). Kéo thả folder vào cửa sổ cũng được |
| Cập nhật từ file | Đọc lại file nguồn của trang đang mở (đứng ở trang con cũng cập nhật cả file) |
| Export ra file .md | Lưu cả file (trang và các trang con) thành Markdown, ảnh nằm trong thư mục `<tên>.assets` |

Khi import, notebook và section đang mở trong OneNote được chọn sẵn.

Preview vẽ từ cùng kết quả chuyển đổi sẽ import, nhưng OneNote có thể hiển thị hơi khác.

## Một file thành những trang nào

```
# Cài đặt              trang "Cài đặt"   (H1 đầu file là tên trang)
## Windows             └ trang con "Windows"
### PowerShell           nằm trong trang "Windows"
## macOS               └ trang con "macOS"
```

- Heading H1 và H2 thành trang con, H3 trở xuống nằm trong trang.
- Nếu ngoài tiêu đề file còn có H1 khác thì H1 là trang con cấp 2, H2 dưới nó là cấp 3. OneNote chỉ có 3 cấp trang.
- Đổi tên hoặc xoá một heading rồi import lại: trang con cũ bị chuyển vào thùng rác của notebook, heading mới
  thành trang mới. Ghi chú viết tay trên trang con cũ đi theo nó vào thùng rác.
- Trang con nhận theo tên heading, nên link tới trang đó giữ nguyên khi tên heading không đổi.

## Import folder

```
docs/README.md           nhóm section "docs" > section "docs"     > trang
docs/api/users.md        nhóm section "docs" > section "api"      > trang
docs/api/v2/login.md     nhóm section "docs" > section "api - v2" > trang
```

Thư mục không có thư mục con thì chỉ tạo một section, không có nhóm section.

- Trong mỗi thư mục: `index.md` / `README.md` đứng đầu, sau đó theo tên file. Thư mục ẩn và `node_modules` bị bỏ qua.
- Link tương đối tới file `.md` khác (kèm `#mục`) thành link giữa các trang; export ra lại thành đường dẫn file.
- Ảnh `/images/a.png` được tìm từ thư mục cha gần nhất có file đó.
- Import lại cập nhật đúng trang cũ trong notebook. Xoá hoặc đổi tên file `.md` không xoá trang cũ.

## MkDocs

Nếu thư mục được chọn có `mkdocs.yml`: `site_name` là tên bộ tài liệu, `docs_dir` là nơi chứa file, `nav` quyết định
thứ tự và tên trang. Section vẫn theo thư mục như trên; các mục gom nhóm trong `nav` không tạo section.

| Cú pháp | Trên OneNote | Export về |
|---|---|---|
| `!!! note "..."` và 11 loại khác | Khung màu có biểu tượng | Giữ nguyên |
| `??? tip "..."` | Đoạn thu gọn được | Giữ nguyên |
| `=== "Tab"` | Các tab xếp dọc (OneNote không có tab) | Giữ nguyên |
| ```` ```py title="..." linenums="1" hl_lines="2" ```` | Tên file, số dòng, tô dòng | Chỉ giữ `title` và code |
| `--8<-- "file"` (chỉ file trong dự án) | Chèn nội dung file | Thành nội dung thường |
| `[^1]` footnote | Số nhỏ, nội dung ở cuối trang | Thành chữ thường |
| Term + `:   nghĩa` | In đậm, nghĩa thụt vào | Giữ nguyên |
| `==đánh dấu==`, `++ctrl+c++`, `H~2~O`, `x^2^` | Giữ định dạng | Giữ nguyên |
| `![](a.png){ width="300" }`, căn lề bảng | Đúng cỡ, đúng lề | Cỡ ảnh mất, lề giữ |

Chưa hỗ trợ: Mermaid, công thức toán, grid, annotation trong code, icon `:material-...:`, macro của plugin.

## Markdown được hỗ trợ

Heading (H1 đầu file làm tiêu đề trang), đoạn văn, đậm, nghiêng, gạch, code trong dòng, link, link `#mục` trong trang,
list lồng nhau, task list, bảng, code block có tô màu, trích dẫn, đường kẻ. Ảnh PNG / JPG / GIF trên máy (đường dẫn tính từ file `.md`),
kể cả ảnh trong list, bảng, thẻ `<img>` và ảnh kiểu tham chiếu.

## Giới hạn

- Với section lưu trên ổ cục bộ, bấm link trong trang có thể hiện cảnh báo bảo mật của Office.
- Không đồng bộ hai chiều: sửa trên OneNote sẽ mất ở lần cập nhật sau, trừ khi export ra đúng file nguồn trước.
- Export không giữ được ngôn ngữ của code block, và định dạng phức tạp có thể bị giản lược.
- Link sang file `.md` chưa import chỉ hiện dạng chữ.
- Ảnh từ web hiện thành link; SVG và Mermaid không được vẽ.
- Trang cũ được nhận theo tên bộ tài liệu (tên thư mục gốc, hoặc `site_name` trong `mkdocs.yml`) và đường dẫn
  tương đối (`api/users.md`), nên máy nào import cũng cập nhật đúng trang. Các máy phải dùng cùng tên thư mục gốc
  (hoặc cùng `site_name`). Trang tạo bằng bản cũ cần import lại một lần từ máy đã tạo ra nó.
- Markdown lồng phức tạp (ngoài danh sách trên) có thể hiện dạng chữ thường.

## Phát triển

Test chạy được trên mọi hệ điều hành, dùng OneNote giả:

```bash
dotnet run --project tests/Tests.csproj     # chạy từ thư mục gốc
dotnet build tests/check/Check.csproj       # kiểm tra toàn bộ code theo C# 5
```
