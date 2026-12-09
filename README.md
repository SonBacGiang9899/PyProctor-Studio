# PyProctor Studio

Hệ thống **biên soạn đề thi và giám sát khảo thí trực tuyến thời gian thực** bằng Python
(Flask + Flask-SocketIO + SQLite). Chạy ngay trên máy giáo viên, thí sinh vào bằng điện thoại/máy tính
qua mã QR trong cùng mạng Wi-Fi/LAN (không cần Internet).

## 1. Cài đặt và chạy (VS Code / Terminal)

```bash
cd PyProctor_Studio
python -m venv .venv                 # (khuyến nghị) rồi kích hoạt:  .venv\Scripts\activate  (Windows)  |  source .venv/bin/activate  (macOS/Linux)
pip install -r requirements.txt
python app.py
```

Trình duyệt tự mở trang đăng nhập giáo viên: `http://127.0.0.1:5000/login`.
Windows: có thể bấm đúp `chay_windows.bat`.

> Lần đầu chạy, Windows hỏi quyền tường lửa → chọn **Private network** để điện thoại thí sinh truy cập được.

## 2. Tài khoản giáo viên (nhiều giáo viên dùng chung một hệ thống)

* Mỗi giáo viên **tự đăng ký** tại `/register` (họ tên, trường, tên đăng nhập, mật khẩu ≥ 8 ký tự) rồi đăng nhập tại `/login`.
* **Mỗi tài khoản là một kho dữ liệu riêng**: đề thi, câu hỏi, phòng thi, bảng điểm, nhật ký vi phạm của ai thì chỉ người đó thấy
  và thao tác được. Giáo viên khác cố truy cập (gõ thẳng đường dẫn, gọi API…) đều nhận «Không tìm thấy». Màn hình giám sát
  thời gian thực cũng chỉ mở được bởi chủ phòng thi.
* **Thí sinh không cần tài khoản** — vẫn vào thi bằng mã phòng/QR như trước.
* Trang **Tài khoản** (bấm tên ở góc phải): sửa thông tin, đổi mật khẩu.
* **Quên mật khẩu**: quản trị viên chạy trên máy chủ `python app.py --reset-password TEN_DANG_NHAP`.
* Muốn chỉ cho giáo viên của trường đăng ký: đặt `PYPROCTOR_REGISTER_CODE` (giáo viên phải nhập mã mời khi đăng ký).
* **Nâng cấp từ bản cũ (một giáo viên)**: CSDL cũ được tự động nâng cấp; các đề thi có sẵn sẽ thuộc về **tài khoản đầu tiên đăng ký**.

## 3. Quy trình sử dụng

1. **Tạo đề**: «Tạo đề mới» rồi thêm từng câu (kèm ảnh minh họa nếu cần), hoặc «Nhập đề từ Excel/CSV»
   (tải *file Excel mẫu* ngay trên trang; hệ thống báo lỗi theo từng dòng). Có **3 loại câu hỏi**:
   * **Trắc nghiệm 1 đáp án**: 2–6 phương án, chọn 1 đáp án đúng.
   * **Điền Đúng/Sai (nhiều ý)**: một đề bài kèm 2–6 ý (a, b, c, d…) là các lời giải/nhận định, trong đó có ý đúng và ý sai (gây nhiễu);
     thí sinh tự giải rồi chọn **Đúng hoặc Sai cho từng ý**. Chấm theo quy chế THPT: câu 4 ý được 10% / 25% / 50% / 100% điểm khi đúng
     1 / 2 / 3 / 4 ý; số ý khác 4 chấm theo tỷ lệ số ý đúng.
   * **Điền đáp án ngắn**: thí sinh tự gõ đáp án; chấp nhận nhiều cách viết, không phân biệt hoa/thường, số thập phân `1,5` = `1.5`.
   Đề **tự chia thành các phần theo loại câu**, luôn theo thứ tự cố định, mỗi phần đánh số lại **Câu 1, 2, 3…**:
   **Phần 1. Trắc nghiệm (chọn 1 đáp án đúng)** → **Phần 2. Lựa chọn đúng/sai** → **Phần 3. Tự luận**.
   Bạn nhập câu theo thứ tự nào cũng được; phần nào chưa có câu hỏi thì không hiện và các phần còn lại đánh số liên tục.
   Nút ↑ ↓ chỉ đổi thứ tự câu trong cùng một phần.
2. **Mở phòng thi**: đặt thời gian, đảo đề, số lần cảnh báo tối đa, cách xử lý khi vượt ngưỡng
   (đánh dấu nghiêm trọng / cưỡng chế thu bài), chế độ hiển thị kết quả, thang điểm, hẹn giờ mở, thời hạn được vào phòng.
3. **Thí sinh** quét mã QR (bấm vào QR để chiếu toàn màn hình) → nhập mã số, họ tên → bắt đầu làm bài.
4. **Giám sát** theo thời gian thực: tiến độ, thời gian còn lại, cảnh báo vi phạm (có âm báo + dòng nhấp nháy đỏ),
   nhắn riêng/cả phòng, cộng giờ, cưỡng chế thu bài, mở khóa thiết bị, đóng phòng.
5. **Báo cáo**: điểm trung bình/cao/thấp, phổ điểm, tỷ lệ đúng từng câu, nhật ký vi phạm; **xuất biên bản Excel** (3 sheet).

## 4. Chống gian lận (phía trình duyệt thí sinh)

Nhiều lớp phòng thủ chồng lên nhau. Mỗi hành vi bị ghi vào nhật ký, báo ngay cho giám thị (có âm báo) và **tính vào ngưỡng cảnh báo**:

| Hành vi | Cách phát hiện / xử lý |
|---|---|
| Chuyển tab, thu nhỏ, khóa màn hình | `visibilitychange`; nội dung bài **bị che ngay** cho đến khi thí sinh bấm xác nhận |
| Rời cửa sổ (mở ứng dụng khác, chia đôi màn hình, cửa sổ nổi) | sự kiện `blur`; che nội dung như trên |
| Thoát toàn màn hình | `fullscreenchange` |
| **Chụp màn hình** | phím PrintScreen, Alt+PrtSc, Win+Shift+S, Cmd+Shift+3/4/5/6; nội dung bị che **ngay khi giữ Win/Cmd + Shift** (trước khi bấm phím thứ ba) |
| In trang / lưu PDF | Ctrl+P và sự kiện in của trình duyệt |
| Mở DevTools | chặn F12, Ctrl+Shift+I/J/C, Cmd+Option+I; ngoài ra phát hiện DevTools đang mở bằng độ trễ lệnh `debugger` và che nội dung đến khi đóng |
| Sao chép / cắt / dán | chặn phím tắt và sự kiện; chuột phải, kéo thả, bôi đen đều bị khóa |

Các biện pháp bổ trợ:

* **Hình mờ định danh** (mã số · họ tên · mã phòng) phủ kín màn hình bài thi: ảnh chụp hay ảnh chụp bằng điện thoại đều truy ra người làm lộ đề; tự dựng lại nếu bị xóa/ẩn bằng DevTools.
* **Đảo đề (tùy chọn khi mở phòng)**: thứ tự câu hỏi **chỉ đảo trong từng phần** (các phần vẫn lần lượt Phần 1 → 2 → 3, câu của phần sau không bao giờ nhảy lên trước) và các phương án A–D của câu trắc nghiệm cũng đảo riêng cho từng thí sinh. Các ý a, b, c, d của câu Đúng/Sai **giữ nguyên thứ tự** vì các ý thường tham chiếu lẫn nhau.
* **Lọc nhiễu 1,5 giây** để gộp các tín hiệu liền kề thành 1 lần vi phạm; ghi cả **thời gian rời trang**.
* **Chống ngắt mạng để lách giám sát**: sự kiện vi phạm lưu trong trình duyệt và gửi bù khi có mạng (kể cả sau khi tải lại trang);
  máy chủ ghi chú «mất kết nối X giây» khi thí sinh nối lại sau hơn 20 giây.
* **Mở nhiều tab** cùng một bài: tab thứ hai bị chặn (không hiện đề) và giám thị nhận ghi chú. **Nhiều màn hình** (Chrome/Edge) cũng được ghi chú.
  Các ghi chú này **không tính** vào ngưỡng cảnh báo.
* Đồng hồ tính theo **giờ máy chủ**; hết giờ máy chủ tự thu bài kể cả khi thí sinh đã tắt trình duyệt.
* Mỗi thí sinh một token trên thiết bị: mất mạng/tải lại trang vẫn **làm tiếp đúng thiết bị đó**; thiết bị khác dùng cùng mã số bị chặn
  (giáo viên thấy cảnh báo và có nút «Mở khóa» khi cần chuyển thiết bị).
* Gửi qua WebSocket, tự chuyển sang HTTP dự phòng khi mất kết nối; chống ghi trùng bằng mã sự kiện.

**Giới hạn cần biết (trình duyệt web không làm được):** không chặn được chụp màn hình bằng *điện thoại khác/máy ảnh*, người ngồi cạnh,
máy ảo hay màn hình chia sẻ từ xa; trên điện thoại (Android/iPhone) trình duyệt **không báo được** việc bấm nút chụp màn hình
(vẫn có hình mờ truy vết); iPhone/Safari không có toàn màn hình nên bỏ qua điều kiện này. Với kỳ thi quan trọng hãy kết hợp giám thị
tại phòng, dùng máy tính thay vì điện thoại, và bật «Cưỡng chế thu bài khi vượt ngưỡng».

## 5. Bảo mật

* Khu vực giáo viên (`/teacher`, `/account`, `/api/teacher/...`) **bắt buộc đăng nhập**; dùng được từ bất kỳ máy nào trong mạng (hoặc Internet khi triển khai).
* Mật khẩu **không lưu dạng rõ**: băm PBKDF2-SHA256 (600.000 vòng, có muối ngẫu nhiên). Phiên đăng nhập hết hạn sau 12 giờ.
* **Chống dò mật khẩu**: sai 5 lần liên tiếp thì khóa thử đăng nhập tài khoản đó (từ máy đó) trong 10 phút; giới hạn cả số lần đăng ký mới.
* **Phân quyền theo chủ sở hữu** ở mọi API: đề, câu hỏi, phòng thi, bài làm, báo cáo, xuất Excel, mã QR, kênh Socket.IO giám sát.
* Mọi thao tác ghi của giáo viên có mã chống CSRF; dữ liệu do thí sinh nhập đều được escape (chống XSS) và làm sạch khi xuất Excel.
* Đáp án đúng **không bao giờ** được gửi xuống trình duyệt thí sinh trước khi cho phép xem kết quả.
* Khi triển khai Internet: đặt `PYPROCTOR_PUBLIC_URL` dạng `https://...` (cookie phiên sẽ tự bật cờ Secure) và nên đặt `PYPROCTOR_REGISTER_CODE`.
* Đề đã được dùng trong một phòng thi sẽ bị **khóa sửa** (để kết quả cũ luôn đúng) → dùng «Nhân bản» để chỉnh sửa cho lớp khác.

## 6. Biến môi trường (tùy chọn)

| Biến | Ý nghĩa |
|---|---|
| `PYPROCTOR_PORT` / `--port` | Cổng chạy (mặc định 5000, tự dò cổng trống kế tiếp) |
| `PYPROCTOR_HOST` / `--host` | Địa chỉ lắng nghe (mặc định `0.0.0.0`) |
| `PYPROCTOR_DATA` | Thư mục lưu CSDL `pyproctor.db`, ảnh, khóa phiên (mặc định `./data`) |
| `PYPROCTOR_REGISTER_CODE` | Mã mời đăng ký: nếu đặt, giáo viên phải nhập mã này khi tạo tài khoản |
| `PYPROCTOR_PUBLIC_URL` | Địa chỉ công khai khi triển khai Internet (dạng `https://...`) |

Chạy không mở trình duyệt: `python app.py --no-browser`.  Đặt lại mật khẩu giáo viên: `python app.py --reset-password TEN_DANG_NHAP`.

## 7. Cấu trúc

```
app.py                  toàn bộ máy chủ (tài khoản, CSDL, chấm điểm, API, Socket.IO, báo cáo, xuất Excel)
templates/              giao diện Jinja2 (đăng nhập/đăng ký, thí sinh, giáo viên, giám sát, báo cáo)
static/css/app.css      giao diện
static/js/student.js    cổng thí sinh + giám sát chống gian lận
static/js/monitor.js    màn hình giám sát thời gian thực
static/js/editor.js     soạn đề      static/js/teacher.js  kho đề + cấu hình phòng
static/js/socket.io.min.js  thư viện client (có sẵn để chạy khi không có Internet)
data/                   (tự tạo) pyproctor.db, uploads/, secret.key  (secret.key giữ bí mật!)
```

CSDL SQLite gồm 6 bảng: `Teachers`, `Exams` (có `teacher_id` = chủ sở hữu), `Questions`, `ExamSessions`, `Submissions`, `ViolationLogs`.
Sao lưu = chép thư mục `data/`.
