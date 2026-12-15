# Hướng dẫn Cài đặt Daily Paper Swipe (Google Sheet + OpenAlex + PWA)

## 0. Tổng quan kiến trúc

**Daily Paper Swipe** giúp bạn lướt bài báo khoa học mỗi ngày theo kiểu Tinder ngay trên điện thoại, lưu các bài chọn lọc vào Google Sheet mà không cần đăng ký email alert trên hàng chục trang tạp chí:

1. **Tab `Journal_List` (quản lý danh sách tạp chí):**
   - Muốn **tạm tắt / bỏ theo dõi** 1 tạp chí → bỏ tick ô checkbox ở cột **`Active` (`FALSE`)**.
   - Muốn **theo dõi thêm** 1 tạp chí bất kỳ → thêm 1 dòng mới, điền `Journal_Name` và tick **`TRUE`**. Khi bấm Scan lần tiếp theo, app sẽ **tự tra mã OpenAlex (`S...`) và điền vào cột C**.
   - Với các tạp chí đa ngành hoặc sản lượng lớn (*Nature*, *Science*, *PNAS*, *Computers in Human Behavior*...), bạn có thể điền **`Keyword_Filter`** (vd: `education OR "artificial intelligence"`) để lọc đúng chủ đề quan tâm.
2. **Tab `Block_List` (danh sách nguồn cần ẩn):**
   - Muốn chặn nguồn nào (kể cả khi lọt từ Google Scholar hoặc email Gmail), chỉ cần gõ tên nguồn vào 1 dòng mới trong `Block_List`.
3. **Tab `Queue_State` (con trỏ hàng đợi):**
   - Mặc định khi khởi tạo mới, con trỏ `last_completed_date` đặt ở ngày hôm qua (để lượt scan đầu tiên bắt đầu từ hôm nay), khung OpenAlex **`5 năm`** (có thể chỉnh `1–10` năm), và 3 chế độ nguồn trong phần **Cài đặt** của app:
     - `OpenAlex + Toàn bộ Gmail Paper` *(kéo OpenAlex + toàn bộ email có nhãn Gmail `Paper`)*
     - `OpenAlex + Chỉ Google Scholar` *(kéo OpenAlex + chỉ lấy alert từ `scholaralerts-noreply@google.com` trong nhãn `Paper`)*
     - `Chỉ OpenAlex — Không đụng Gmail` *(hoàn toàn không đọc hay xóa email Gmail)*
4. **Vai trò của Gemini API (`GEMINI_API_KEY`) & Xem full abstract:**
   - Gemini đọc abstract từ OpenAlex và nội dung email Gmail/Scholar để viết tóm tắt 1–2 câu tiếng Anh gọn đẹp trên thẻ. Nếu chưa gắn key hoặc key tạm hết hạn mức, app tự fallback lấy 2 câu đầu của abstract từ OpenAlex để bạn vẫn lướt bình thường.
   - Với những bài có sẵn abstract đầy đủ từ OpenAlex (và dài hơn phần tóm tắt), trên thẻ sẽ hiện thêm nút **`▸ Xem full abstract`** (hoặc bấm phím `A` trên máy tính) để mở rộng đọc nguyên văn ngay khi cần.

*(Lưu ý nguồn dữ liệu: Tính năng kéo bài tự động sử dụng dữ liệu thư mục từ OpenAlex — tham khảo điều khoản tại [https://help.openalex.org/](https://help.openalex.org/) và kiểm tra license của từng bài viết khi tái sử dụng.)*

---

## 1. Lấy 2 API Key miễn phí (~2 phút, không bắt buộc nhưng rất nên có)

1. **Gemini API Key (miễn phí):**
   - Vào [https://aistudio.google.com/apikey](https://aistudio.google.com/apikey) → **Create API key** → copy mã `AIza...`.
2. **OpenAlex API Key (miễn phí, rất nên lấy vì Google Apps Script dùng IP chia sẻ):**
   - Vào [https://openalex.org/settings/api](https://openalex.org/settings/api) đăng ký tài khoản miễn phí → lấy `OPENALEX_API_KEY` (gói free có riêng hạn mức hằng ngày, không bị chia sẻ giới hạn với người dùng Apps Script khác).

---

## 2. Cài Backend lên Google Sheet & Apps Script (3 phút)

1. Tạo một Google Sheet mới (hoặc mở Google Sheet bạn muốn lưu bài).
2. Trên thanh menu của Google Sheet, chọn **Extensions → Apps Script** (cách này gắn thẳng script vào Sheet nên không cần điền `SPREADSHEET_ID`; nếu tạo project rời tại [script.google.com](https://script.google.com) thì chỉ cần thêm `SPREADSHEET_ID` ở bước 4).
3. Xóa code mẫu trong `Code.gs`, copy toàn bộ nội dung file [`apps-script/Code.gs`](apps-script/Code.gs) dán vào rồi lưu (`Ctrl+S` / `Cmd+S`).
4. Chọn hàm **`setupSheets`** trên thanh công cụ rồi bấm **Run** một lần (và cấp quyền khi Google hỏi) để tự động tạo các tab `Daily_Papers`, `Journal_List`, `Block_List`, `Queue_State` và tab ẩn `Session_Draft`. *(Không đụng tới các tab khác nếu bạn dùng Sheet có sẵn.)*
5. Vào **Project Settings (⚙)** → kéo xuống **Script Properties** → thêm các dòng:
   - `APP_PIN` *(bắt buộc)*: tự đặt mã PIN bí mật của bạn (ví dụ `246810`).
   - `GEMINI_API_KEY` *(tuỳ chọn)*: dán mã `AIza...`.
   - `OPENALEX_API_KEY` *(tuỳ chọn, khuyên dùng)*: dán mã OpenAlex key vừa lấy.
   - `TIMEZONE` *(tuỳ chọn, mặc định `Asia/Tokyo`)*: ví dụ `Asia/Ho_Chi_Minh`.
   - `SPREADSHEET_ID` *(chỉ cần nếu tạo project Apps Script độc lập)*: ID của Google Sheet.
   *(Bấm **Save script properties**.)*
6. Bấm **Deploy → New deployment** → chọn type **Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
   - Bấm **Deploy → Authorize access** → chọn tài khoản Google → nếu hiện *"Google hasn't verified this app"*, bấm **Advanced → Go to ... (unsafe) → Allow**.
   - Copy **Web app URL** (đuôi `/exec`).
7. Quay lại tab `Journal_List` trên Google Sheet để nhập các tạp chí bạn muốn theo dõi (tick `TRUE` ở cột `Active`, điền tên tạp chí ở cột `Journal_Name`).

---

## 3. Dùng trên điện thoại (1 phút)

1. Mở thẳng link PWA công khai: **[https://vnqduy.github.io/daily-paper-swipe/](https://vnqduy.github.io/daily-paper-swipe/)** trên điện thoại (Chrome / Safari / Samsung Internet).  
   *(Web App URL và mã PIN chỉ lưu cục bộ trong `localStorage` trên trình duyệt của bạn, không gửi về GitHub. Nếu muốn tự host, bạn có thể fork repo hoặc kéo-thả thư mục `pwa/` lên Netlify Drop / Cloudflare Pages.)*
2. Bấm **⚙ Cài đặt**, nhập **Web App URL (`/exec`)** và **Mã PIN** → bấm **Lưu & Kiểm tra kết nối**.
3. Bấm menu trình duyệt → **Add to Home screen (Thêm vào màn hình chính)** để có icon **PaperSwipe** dùng như app thật.
4. Trong phần **⚙ Cài đặt**, bạn có thể đổi **Chế độ nguồn quét**, **Khung năm OpenAlex (`1–10`)**, hoặc đặt lại **Ngày gần nhất đã duyệt xong (`YYYY-MM-DD`)** rồi bấm **Cập nhật cấu hình lên Google Sheet**.

---

## 4. Trộn ngẫu nhiên, Lưu giữa chừng & Chống trùng

1. **Thẻ xuất hiện ngẫu nhiên, không bị gom theo từng tạp chí:**
   - Backend trộn ngẫu nhiên các nhóm tạp chí OpenAlex trước khi kéo, sau đó trộn toàn bộ thẻ (Fisher-Yates) và tách các bài cùng tạp chí không đứng cạnh nhau trước khi gắn mã `DDMM-XX`.
   - Trong màn hình quẹt có nút **`🔀 Trộn ngẫu nhiên`** để xáo lại ngay các thẻ còn lại.
2. **Tự động lưu trên máy + Nút `💾 Lưu giữa chừng` lên Cloud:**
   - **Mặc định trên máy hiện tại:** Mỗi lần quẹt (hoặc bấm **← Thoát**) đều tự lưu vào `localStorage`. Khi chưa lướt hết, qua ngày mới tiến độ vẫn giữ nguyên; hàng đợi chỉ cộng thêm ngày mới chứ không tự bỏ qua ngày cũ.
   - **Khóa nút Scan khi còn phiên dở:** Khi đang có phiên nháp (trên máy hoặc trên Cloud), nút **Scan ngày tiếp theo** sẽ tự khóa để tránh quét đè làm mất tiến độ đang lướt. Bạn bấm **Tiếp tục lướt** để làm nốt hoặc **Hủy phiên nháp này** nếu muốn quét lại.
   - **Nút `💾 Lưu giữa chừng`:**
     - **`☁ Lưu tạm lên Cloud & Thoát`**: Lưu toàn bộ trạng thái phiên đang lướt vào tab ẩn `Session_Draft` trên Google Sheet để đổi máy/trình duyệt khác vẫn mở tiếp được đúng chỗ đang dở.
     - **`📥 Ghi ngay X bài vào Sheet & Lưu tạm`**: Đẩy ngay các bài bạn vừa chọn lưu vào tab `Daily_Papers` đồng thời giữ nguyên tiến độ các thẻ chưa quẹt.
3. **Chống ghi trùng 2 lớp:**
   - Khi ghi vào `Daily_Papers` (dù ghi giữa chừng hay khi bấm **Hoàn tất ngày**), backend kiểm tra trùng theo **cả mã `paper_id` (cột A) lẫn tiêu đề chuẩn hoá (cột B)** — bỏ qua chữ hoa/thường và dấu câu, nên kể cả khi quét lại hoặc cùng một bài xuất hiện ở hai nguồn/ngày khác nhau cũng không bị ghi lặp dòng.

---

## 5. Cách cập nhật khi sửa code (giữ nguyên link Web App `/exec`)

1. **Cập nhật Apps Script (`Code.gs`):** Mở dự án Apps Script → dán đè `Code.gs` mới & lưu → bấm **Deploy → Manage deployments** → bấm biểu tượng cây bút (**Edit**) → mục *Version* chọn **New version** → bấm **Deploy** (link `/exec` giữ nguyên, không cần nhập lại trên điện thoại).
2. **Cập nhật giao diện (`pwa/`):** Nếu bạn dùng link GitHub Pages, chỉ cần reload lại trang; nếu tự host, deploy lại thư mục `pwa/`.
