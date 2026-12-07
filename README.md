# Tự động Content Facebook — Ủy thác XNK

Google Apps Script gắn vào Google Sheet "Hệ thống quản lý & điều phối content". Không cần server, chạy trên tài khoản Google của anh.

## Chức năng

| Trạng thái trong sheet | Script làm gì |
|---|---|
| `2. Cần Claude viết` | Claude viết Caption FB + Kịch bản 60s (phân cảnh + lời thoại) → chuyển `4. Chờ duyệt` |
| `5. Approved (Đã duyệt)` + Kênh có "FB"/"Facebook" + đã tới Ngày | Đăng lên Fanpage (kèm ảnh/video nếu cột Link Drive trỏ tới 1 file) → ghi Link bài, chuyển `6. Đã đăng` |
| Bình luận trên bài của Fanpage | Khớp từ khóa trong sheet `Kịch bản trả lời` → trả lời công khai + nhắn tin riêng (Messenger), ghi vào `Log trả lời` |

Bài chỉ được đăng sau khi người duyệt chuyển sang `5. Approved`. Mỗi lần chạy đăng tối đa 1 bài.

## Cài đặt (khoảng 10 phút)

1. **Dán code vào sheet:** mở Google Sheet → *Tiện ích mở rộng → Apps Script*. Xóa code mẫu, dán toàn bộ `apps-script/Code.gs`.
   Bật *Project Settings → Show "appsscript.json"*, rồi dán nội dung `apps-script/appsscript.json`. Bấm Lưu.
2. **Lấy Page Access Token:**
   - Vào https://developers.facebook.com → *Create App* (loại Business) → thêm sản phẩm *Facebook Login for Business*.
   - Mở *Graph API Explorer*, chọn app, chọn *Get Page Access Token*, rồi cấp các quyền:
     `pages_show_list`, `pages_read_engagement`, `pages_manage_posts`, `pages_manage_engagement`, `pages_read_user_content`, `pages_messaging`.
   - Đổi sang token dài hạn bằng *Access Token Debugger* → *Extend Access Token*, rồi lấy lại Page token từ `/me/accounts`. Token này không hết hạn.
   - Page ID: xem ở *Giới thiệu → Minh bạch trang* hoặc trong kết quả `/me/accounts`.
3. **Tải lại sheet.** Menu **🤖 Tự động FB** sẽ xuất hiện:
   - `1. Cài đặt` → nhập Page ID, Page Token, Anthropic API key. Key lấy ở https://console.anthropic.com và có thể bỏ qua nếu không dùng Claude viết bài.
   - `Kiểm tra kết nối Fanpage`
   - `2. Tạo sheet "Kịch bản trả lời"` → sửa từ khóa và câu trả lời, thay `[DÁN LINK]` bằng link file thật.
   - `Bật chạy tự động`: đăng bài mỗi giờ, trả lời bình luận mỗi 15 phút.

## Lưu ý

- Chỉ đăng được lên **Fanpage**. Facebook không cho đăng vào trang cá nhân hay nhóm bằng API.
- Nhắn tin riêng theo bình luận chỉ gửi được 1 tin, trong vòng 7 ngày kể từ lúc khách bình luận (quy định của Facebook).
- Nếu app Facebook còn ở chế độ *Development* thì chỉ hoạt động với admin của app. Muốn trả lời bình luận của khách thật cần chuyển app sang *Live*, có thể phải qua App Review cho `pages_messaging`.
- Bài đăng lỗi sẽ được đánh trạng thái `⚠️ Lỗi đăng`, lý do ghi ở cột Ghi chú. Sửa xong thì đổi lại về `5. Approved` để đăng lại.
- Script không comment dạo vào bài của người khác. Việc đó vi phạm chính sách Facebook và dễ làm Fanpage bị khóa.
