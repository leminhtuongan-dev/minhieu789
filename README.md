# Tự động Content Facebook — Ủy thác XNK

Google Apps Script gắn vào Google Sheet "Hệ thống quản lý & điều phối content". Không cần server, chạy trên tài khoản Google của anh.

## Chức năng

| Trạng thái trong sheet | Script làm gì |
|---|---|
| `2. Cần Claude viết` | Claude viết Caption FB + Kịch bản 60s theo **Prompt 2 trong tab `Mau_Prompt_Claude`** → ghi cột G, H, I → chuyển `3. Chờ quay/ảnh` |
| `5. Approved (Đã duyệt)` + Kênh có "FB"/"Facebook" + đã tới Ngày đăng dự kiến | Đăng lên Fanpage vào khung giờ vàng **11h30 / 19h30**, kèm media từ cột J (link file hoặc folder Drive: 1 video, 1 ảnh hoặc album tối đa 10 ảnh) → ghi Link bài vào cột K, chuyển `6. Đã đăng` |
| Bình luận trên bài của Fanpage | Khớp từ khóa trong tab `Kich_Ban_Tra_Loi` → trả lời công khai + nhắn tin riêng (Messenger), ghi vào tab `Log_Tra_Loi` |

Mỗi bài đăng xong (hoặc đăng lỗi), tool gửi email kèm link bài về email chủ sheet, hoặc các email nhập ở mục Cài đặt. Bài chỉ được đăng sau khi Leader chuyển sang `5. Approved`. Mỗi khung giờ đăng tối đa 1 bài. Muốn sửa prompt thì sửa trực tiếp ô Prompt 2 trong tab `Mau_Prompt_Claude` (giữ nguyên biến `{{Chủ_đề...}}` và `{{Nhóm...}}`). Ảnh trong folder nên đặt tên 01, 02... để giữ thứ tự album.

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
   - Tab `Kich_Ban_Tra_Loi` và `Log_Tra_Loi` đã được tạo sẵn trong sheet: sửa từ khóa và câu trả lời, thay `[DÁN LINK FILE]` bằng link file thật, bỏ tick cột Bật nếu muốn tắt một kịch bản.
   - `Bật chạy tự động`: đăng bài lúc khoảng 11h30 và 19h30, trả lời bình luận mỗi 15 phút.
4. **Tắt kịch bản Make.com** đang bắt trạng thái `2. Cần Claude viết` (nếu đang chạy), để Claude không viết một bài hai lần.

## Lưu ý

- Chỉ đăng được lên **Fanpage**. Facebook không cho đăng vào trang cá nhân hay nhóm bằng API.
- Nhắn tin riêng theo bình luận chỉ gửi được 1 tin, trong vòng 7 ngày kể từ lúc khách bình luận (quy định của Facebook).
- Nếu app Facebook còn ở chế độ *Development* thì chỉ hoạt động với admin của app. Muốn trả lời bình luận của khách thật cần chuyển app sang *Live*, có thể phải qua App Review cho `pages_messaging`.
- Bài đăng lỗi được trả về `4. Chờ duyệt`, lý do ghi ở cột L (bắt đầu bằng "LỖI ĐĂNG TỰ ĐỘNG"). Sửa xong thì Leader chuyển lại `5. Approved` để đăng ở khung giờ tiếp theo.
- Script không comment dạo vào bài của người khác. Việc đó vi phạm chính sách Facebook và dễ làm Fanpage bị khóa.
