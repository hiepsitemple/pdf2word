# PDF → Word (add-in cho Microsoft Word)

Chèn các trang PDF vào Word **dưới dạng ảnh**, tự **cắt lề trắng**, và **co giãn đúng theo căn lề** của trang Word hiện tại.

Chạy trên Word Windows, Mac và Word trên web (Word 2016 trở lên / Microsoft 365).

## Cách dùng

1. Đặt con trỏ trong Word tại nơi muốn chèn.
2. Tab **Home** → nút **PDF → Word** → bảng điều khiển hiện bên phải.
3. Chọn file PDF, nhập trang cần chèn (vd `1-3, 5, 8-`; để trống = tất cả).
4. Bấm **Xem thử** để kiểm tra cắt lề, rồi **Chèn vào Word**.

Các tùy chọn chính:
- **Tự động cắt lề**: bỏ phần trắng quanh nội dung; có thể chừa viền (mm) và bỏ nhiễu (bụi do scan).
- **Cắt cố định thêm**: dùng khi muốn bỏ số trang, đầu trang/chân trang (cắt theo mm từ mép giấy PDF).
- **Vừa chiều rộng vùng chữ**: ảnh rộng bằng vùng giữa hai lề của Word (và không cao quá vùng chữ). **Giữ cỡ gốc**: giữ kích thước thật trong PDF, chỉ thu nhỏ nếu vượt lề.
- **Mỗi trang PDF một trang Word mới**: chèn ngắt trang giữa các ảnh.
- Vùng chữ được đọc tự động từ khổ giấy + lề của phần (section) cuối cùng của tài liệu; nếu tài liệu có nhiều section khác lề, tick **Nhập vùng chữ thủ công**.

## Chia sẻ cho mọi người (cần làm 1 lần)

Add-in Word là một trang web nhỏ + file `manifest.xml`. Bạn đưa trang web lên một địa chỉ **HTTPS**, rồi chia sẻ `manifest.xml`.

### Bước 1 – Đưa lên GitHub Pages (miễn phí)
1. Tạo tài khoản GitHub, tạo repository **công khai** tên `pdf2word`.
2. Upload toàn bộ nội dung thư mục này (`taskpane.html`, `taskpane.js`, `core.js`, `taskpane.css`, thư mục `assets`, …).
3. Repository → **Settings → Pages** → Source: *Deploy from a branch*, nhánh `main`, thư mục `/ (root)`.
4. Sau ~1 phút địa chỉ sẽ là `https://TÊN-GITHUB.github.io/pdf2word/`.

### Bước 2 – Sửa manifest
Trong `manifest.xml`, thay cả 8 chỗ `https://YOUR-USERNAME.github.io/pdf2word` bằng địa chỉ thật ở trên.

### Bước 3 – Cài vào Word
- **Word trên web** (dễ nhất để thử): Insert → Add-ins → *More Add-ins* → *Upload My Add-in* → chọn `manifest.xml`.
- **Word Windows**: đặt `manifest.xml` vào một thư mục, chia sẻ thư mục đó trên mạng (Share), copy đường dẫn mạng `\\máy\thư-mục`. Word → File → Options → Trust Center → Trust Center Settings → **Trusted Add-in Catalogs** → thêm đường dẫn, tick *Show in Menu*. Khởi động lại Word → Insert → My Add-ins → **SHARED FOLDER** → chọn add-in.
- **Word Mac**: copy `manifest.xml` vào `~/Library/Containers/com.microsoft.Word/Data/Documents/wef` (tạo thư mục `wef` nếu chưa có), mở lại Word → Insert → Add-ins → My Add-ins.
- **Cả công ty / trường**: quản trị viên Microsoft 365 tải `manifest.xml` lên *Microsoft 365 admin center → Settings → Integrated apps → Upload custom apps* để triển khai cho mọi người.
- **Công khai cho mọi người**: gửi lên Microsoft AppSource (cần tài khoản Partner Center, có kiểm duyệt).

## Lưu ý
- Cần Internet khi mở bảng điều khiển (tải pdf.js từ `cdnjs.cloudflare.com` và Office.js). File PDF **không** được gửi đi đâu; mọi xử lý diễn ra ngay trong máy bạn.
- PDF có mật khẩu cần mở khóa trước.
- Ảnh là ảnh phẳng, không chọn/sao chép chữ được. Muốn nhẹ file hơn: chọn JPEG hoặc 150 dpi.
- Nếu đoạn chứa ảnh bị cắt xén, kiểm tra giãn dòng của đoạn không đặt là "Exactly" (Đúng bằng).
