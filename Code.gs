/**
 * RIYING LAOSHI E-LEARNING — Google Apps Script (Code.gs)
 * Tài khoản học viên (email + mật khẩu) và tiến trình học của từng người, lưu trên Google Sheets.
 *
 * CÀI ĐẶT (làm một lần)
 *  1. Tạo một Google Sheet mới → Tiện ích mở rộng → Apps Script → xóa mã có sẵn, dán toàn bộ file này vào Code.gs → Lưu.
 *  2. Chọn hàm "setup" trên thanh công cụ → Chạy → cấp quyền. Sheet sẽ có 2 trang tính: "Tài khoản" và "Tiến trình".
 *  3. Triển khai → Tùy chọn triển khai mới → Loại: Ứng dụng web
 *       Thực thi dưới danh nghĩa: Tôi   ·   Người có quyền truy cập: Bất kỳ ai   → Triển khai.
 *  4. Sao chép URL ứng dụng web (kết thúc bằng /exec) và dán vào index.html:   api: { url: "https://script.google.com/macros/s/…/exec" }
 *  4b. Bật gửi email báo chuyển khoản: chọn hàm "thuGuiMail" → Chạy → cấp quyền "Gửi email thay bạn". Hộp thư sẽ nhận một email thử.
 *  4c. Tự gửi email "Kích hoạt thành công" cho học viên khi tích ô "Kích hoạt": chọn hàm "batMailKichHoat" → Chạy → cấp quyền (làm 1 lần).
 *      Gửi lại thủ công: trong Google Sheet, chọn dòng học viên → menu "E-Learning" → "Gửi mail kích hoạt cho dòng đang chọn".
 *  5. Mỗi lần sửa file này: Triển khai → Quản lý các tùy chọn triển khai → Chỉnh sửa → Phiên bản: Phiên bản mới → Triển khai.
 *
 * BÁN KHÓA HỌC (trang tính "Tài khoản")
 *  - Người mua tự đăng ký trên trang → xuất hiện một dòng mới, ô "Kích hoạt" chưa tích. Lúc này họ chỉ học được bài học thử.
 *  - Nhận tiền xong: tích ô "Kích hoạt". Tùy chọn: "Gói" (tên hiển thị), "Số bài tối đa" (trống = toàn bộ; ghi "Sách 1", "Sách 2", "Sách 3", "Sách 4" hoặc "Sách 3+4" để bán riêng từng sách),
 *    "Hạn dùng" (ngày cụ thể) hoặc "Số ngày dùng" (ví dụ 90: tính từ lần vào học đầu tiên sau khi kích hoạt).
 *  - Bỏ tích "Kích hoạt" = khóa lại. Xóa cả dòng = xóa tài khoản.
 *  - Tài khoản giáo viên: tự đăng ký như học viên rồi gõ teacher vào cột "Vai trò" và tích "Kích hoạt".
 *  - Học viên quên mật khẩu: gõ một mật khẩu tạm vào cột "Đặt lại mật khẩu" rồi báo cho họ. Lần đăng nhập kế tiếp ô này tự xóa.
 *  - Không sửa hai cột "Mật khẩu (đã mã hóa)" và "Phiên đăng nhập".
 *
 * BÁN TÀI LIỆU (trang tai-lieu.html, trang tính "Đơn tài liệu")
 *  - Người mua bấm "Tôi đã chuyển khoản" → thêm một dòng vào "Đơn tài liệu" và cô nhận email báo đơn.
 *  - Thấy tiền về đúng số và đúng mã đơn: bấm nút "GỬI TÀI LIỆU" trong email đó (hoặc chọn dòng → menu E-Learning →
 *    "Gửi tài liệu cho đơn đang chọn"). Script mở quyền xem thư mục Drive cho email người mua và gửi mail kèm link.
 *  - Lần đầu: chạy hàm "thuQuyenDrive" một lần để cấp quyền Google Drive cho script.
 *  - Thêm/bớt tài liệu: sửa SHOP_PRODUCTS bên dưới (id phải trùng với trang tai-lieu.html).
 */

const SPREADSHEET_ID = ''; // Để trống nếu script được tạo từ chính Google Sheet (bước 1). Điền ID nếu script đứng riêng.
const TEACHER_EMAIL = 'nguyennhatanh30.11@gmail.com'; // Nhận email khi học viên bấm "Đã chuyển khoản".
const SITE_URL = 'https://riyingelearning.netlify.app/hoc.html';  // Link trang học (hoc.html), gửi kèm email kích hoạt.
const PRIZE_PAID_ONLY = false; // true = chỉ học viên đóng tiền được nhận thưởng hạng 1 (bỏ qua học viên lớp có "Gói" chứa chữ "lớp" hoặc "free")
const REMIND_AFTER_DAYS = 3;   // Học viên nghỉ từ ngần này ngày → gửi mail nhắc (mỗi em tối đa 1 mail/tuần, ngừng sau 3 lần nếu em vẫn không quay lại).
const REMIND_HOUR = 19;        // Giờ gửi mail nhắc mỗi ngày (giờ Việt Nam).
const STREAK_HOUR = 20;        // Giờ nhắc "giữ chuỗi ngày học" (học hôm qua, hôm nay chưa vào) – chỉ gửi khi chuỗi từ 3 ngày.
const TOTAL_LESSONS = 54;      // Tổng số bài của khóa (Sách 1–2: Bài 1 – 30, Sách 3: Bài 31 – 42, Sách 4: Bài 43 – 54).
const TEST_COUNT = 6;          // Số bài kiểm tra đang có (kt-1 … kt-6, sau mỗi 5 bài của Bài 1 – 30).
const REF_BONUS = '2 bài';     // Thưởng khi giới thiệu bạn: người giới thiệu và bạn mới (khi bạn đóng học phí lần đầu) đều được tặng.
const PRIZE_TEXT = '10.000đ';
// Ngày sale (giống payment.sale trong trang học): sáng 8h ngày sale gửi mail cho người đã đăng ký mà chưa đóng học phí.
const SALE_DOUBLE_DAYS = [1, 3, 6, 9, 10, 11, 12];   // ngày đôi 1.1, 3.3 … 12.12
const SALE_BLACK_FRIDAY = true;
const SALE_EXTRA = [{ name: 'Ưu đãi 20/11', from: '2026-11-17', to: '2026-11-20' }];
const SALE_DEALS = 'Trọn khóa 54 bài 429.000đ (thường 550.000đ) · Gói 30 bài 249.000đ (thường 300.000đ) · Gói 24 bài 199.000đ (thường 250.000đ) · Gói 15 bài 139.000đ (thường 150.000đ)';  // Phần thưởng hạng 1 mỗi bài kiểm tra trong tháng (nhắc trong mail).
const MAX_DEVICES = 2;     // Số thiết bị được đăng nhập cùng lúc cho một tài khoản. Đăng nhập thêm thì thiết bị cũ nhất bị đăng xuất.

const SHEETS = { accounts: 'Tài khoản', progress: 'Tiến trình' };

// Bán tài liệu: id (trùng trang tai-lieu.html) → tên + ID thư mục Google Drive chứa tài liệu.
const SHOP_SHEET = 'Đơn tài liệu';
const SHOP_COMBO = 'tron-bo';   // mua trọn bộ = mở tất cả thư mục bên dưới
const SHOP_PRODUCTS = {
  'nghe-1-11': { name: '10 đề nghe ôn tập Bài 1–11', folder: '1NIb8BKYVYZyqd_P1MMLfyEo1NnoIG99K' },
  'nghe-1-21': { name: '10 đề nghe ôn tập Bài 1–21', folder: '132xQNken-WEJYi8AGW4qg5yQ5eNxnJyF' },
  'on-1-12':   { name: 'Đề ôn Bài 1–12', folder: '15cQyk1ohrkGZ5YR7m6GiIipoHZ8e0BQI' },
  'on-6-11':   { name: 'Ôn tập từ vựng Bài 6–11 (4 tuần)', folder: '1TDC06yassOZ_ePw0QCkHV3M1Ncy_d5G3' },
  'on-16-20':  { name: 'Đề ôn Bài 16–20', folder: '1uIibylu6IPERFGrpmepsF4Kizv37FgRs' },
  'on-16-24':  { name: 'Ôn tập Bài 16–24: 4 tuần + 200 câu ngữ pháp', folder: '14gJEMBhz7nZ2Rai4x2bwr0RYFkaeFw4F' },
  'mo-16-21':  { name: 'Đề mở ôn tập Bài 16–21', folder: '1ZieQ2cu1eJP-TSB2QzB135f4YS98ALv8' },
  'btvn-20-24': { name: 'Bài tập về nhà Sách 2 Bài 20–24', folder: '1UAlBLuGn7ujup98pkzCHNJLG9XNpuWxf' },
  'btvn-trung-cap': { name: 'Bài tập về nhà Trung cấp (提高篇)', folder: '13biW0WlCdcIJ-y6x9YGkyY6jJoJZ2GPK' },
  'bt-sach1-9-14': { name: 'Bài tập theo bài Sách 1 Bài 9–14', folder: '1zinHIWUTXvrBNIUr0dyVUslti4mJcYH_' },
  'bt-sach2-22-29': { name: 'Bài tập theo bài Sách 2 Bài 22–29', folder: '1qmuMWH5NnOtuLEYqBJlZerfjDQx7adEN' }
};
const SHOP_SINGLE_PRICE = 20000;
// File lẻ: id "gói:số" → tên + các file Drive (đề + đáp án) được mở quyền xem.
const SHOP_SINGLES = {
  'nghe-1-11:1': { name: "Đề nghe số 1 · mp3 + phiếu + đáp án", files: ["1VoUwq2-Q5uK-NU7QJU_QOPMUYCAurymQ", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:2': { name: "Đề nghe số 2 · mp3 + phiếu + đáp án", files: ["1xV1KcVO87F-UhP9rZhA9DkfGul_c6qb4", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:3': { name: "Đề nghe số 3 · mp3 + phiếu + đáp án", files: ["1SBW0Ta0MdodmJPsF4T2k1WU64wS11O7M", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:4': { name: "Đề nghe số 4 · mp3 + phiếu + đáp án", files: ["1WLbLDyxmBVkCxSOP-OZUwni3qaXBIAen", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:5': { name: "Đề nghe số 5 · mp3 + phiếu + đáp án", files: ["1VEOE7x-sbYy_9-1ezUy2ZDdM3JJ6XmMa", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:6': { name: "Đề nghe số 6 · mp3 + phiếu + đáp án", files: ["11D_WjDPRmGf1PEK3vb1jY6VbjLgqTaz3", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:7': { name: "Đề nghe số 7 · mp3 + phiếu + đáp án", files: ["1xqdb2gP3bDDtRXk_mY2PWvuc__hOQ-mU", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:8': { name: "Đề nghe số 8 · mp3 + phiếu + đáp án", files: ["1lcTLW1IbGaSSwEaHKu6Uv8zGF6X76n2L", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:9': { name: "Đề nghe số 9 · mp3 + phiếu + đáp án", files: ["1qVEuRu2eG4kERP5gnfi6G71N2glO37Av", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-11:10': { name: "Đề nghe số 10 · mp3 + phiếu + đáp án", files: ["1JruHaelKsf1mWx3HmBBwpw3cEmOS65nX", "18XL7NhmQ7w7yrQkXyvr0y8GtV-v0RDRR", "1gd5eEPLizJgbqmkTCws9RhdUi6CxO-gX"] },
  'nghe-1-21:1': { name: "Đề nghe số 1 · mp3 + phiếu + đáp án", files: ["11D5zGeFEpZhMaEPK1-1LCosQL4cg2St0", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:2': { name: "Đề nghe số 2 · mp3 + phiếu + đáp án", files: ["1vl8MF1h_Irs3SV1g6DpTybMGhnXC9e5e", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:3': { name: "Đề nghe số 3 · mp3 + phiếu + đáp án", files: ["1wchDKdyUH_sZSx6iCk7YRsnqsFLoGQeX", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:4': { name: "Đề nghe số 4 · mp3 + phiếu + đáp án", files: ["1GAm-VO3jNb508OZFJ2INHcdxRyjW2o8D", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:5': { name: "Đề nghe số 5 · mp3 + phiếu + đáp án", files: ["1CAqjLedsNkv1sT8z5zCggE3t4vVvTOyw", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:6': { name: "Đề nghe số 6 · mp3 + phiếu + đáp án", files: ["110SP5o8C05YW5rZg4AZKa6qWuMSJCu5W", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:7': { name: "Đề nghe số 7 · mp3 + phiếu + đáp án", files: ["11shEU6B7dEJRJ2Iaok5LaKc01IZUrYZK", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:8': { name: "Đề nghe số 8 · mp3 + phiếu + đáp án", files: ["1EDrKNg3kG86W6dknpABrFx7ANbKuQGof", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:9': { name: "Đề nghe số 9 · mp3 + phiếu + đáp án", files: ["1R0gPRSIrHPf147c06Tx2WYehFTE-N5G_", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'nghe-1-21:10': { name: "Đề nghe số 10 · mp3 + phiếu + đáp án", files: ["1CSkCmcXpnop8BJm51xsmNQOlAo5t3LyQ", "1gJV8JMIs1H8SyXWcLGZ10dzq5PykqAZn", "1Ab5cxpxH9IR88QfvdIVO1Ar17KiJb5gE"] },
  'on-1-12:1': { name: "Đề ôn Bài 1–6", files: ["13YhB4F1_m-OngvSz7V79ptQhV8fU3w2Q", "1keYA2ngkE7LHDLKgII8JdDe9ELFwBZnM"] },
  'on-1-12:2': { name: "Đề ôn Bài 1–12", files: ["125Im750dKBDT--90uQpD2ClywY-H5v2g", "1keYA2ngkE7LHDLKgII8JdDe9ELFwBZnM"] },
  'on-1-12:3': { name: "Đề ôn Bài 1–10 (50 câu)", files: ["1BizCK4gNo6UWNtd3X1pVVbtn3SbdP-9e", "1INyZWkqEWSN-622AvCODwEI8GhVb3LDb"] },
  'on-1-12:4': { name: "Đề ôn Bài 1–10 (200 câu)", files: ["1rO1vRmCCW0oXD0doJFaqb7mN5rsTbC-O", "1Yvrs-FnlWgqjUlADHw_FCtp5HrLJ-Rgn"] },
  'on-6-11:1': { name: "Bài tập ôn tập Bài 6–11", files: ["10qrFpEBezEvHvX-rNDyJDaDtwjI9vrcs"] },
  'on-6-11:2': { name: "Ôn từ vựng Bài 6–11 · Tuần 1", files: ["1UNZjhH6PQDnSyvE7S7jUqZ3pRfmf9nr5", "1hD6kVpM-wrW-30ZlmX8CyxwK8qLG9tde"] },
  'on-6-11:3': { name: "Ôn từ vựng Bài 6–11 · Tuần 2", files: ["14pwOvmPE1tzDbBNgybKQ35RMw5f1f-Jj", "1hD6kVpM-wrW-30ZlmX8CyxwK8qLG9tde"] },
  'on-6-11:4': { name: "Ôn từ vựng Bài 6–11 · Tuần 3", files: ["1OMpLKmps9AmH8-IyfT9j3RkFaWaETxUP", "1hD6kVpM-wrW-30ZlmX8CyxwK8qLG9tde"] },
  'on-6-11:5': { name: "Ôn từ vựng Bài 6–11 · Tuần 4", files: ["1w16mI3Ae6F7CqGncFNH9FrpsIZOEtVGZ", "1hD6kVpM-wrW-30ZlmX8CyxwK8qLG9tde"] },
  'on-6-11:6': { name: "Đề ôn từ vựng Bài 6–11", files: ["1A0D6JRmpWy0Q17EyeMQnuoIGP8Fzs2CN", "1M9hShBSj2Fxa4g9bki56Z3Txu0nOoGxU"] },
  'on-16-20:1': { name: "Bài tập ôn Bài 16–20 (50 câu)", files: ["1L3o_wEnQZVAQxn-aV6FhiiPvUceanD_t", "1Jq6NBhAxgXhkbUxNlgdBlLKu36lvtDYb"] },
  'on-16-20:2': { name: "Đề ôn Bài 16–20 (100 câu)", files: ["1rjdxu7ZL2UGenhUGTO95TXaJ7ztow8HH", "1HXRhHtLPdJqXSRm8wlC2j5pgjayFHzVs"] },
  'on-16-20:3': { name: "Đề ôn Bài 16–20 (200 câu)", files: ["1IMnb2NOD3p3S_rai1A0cp8GEoAsZE9ng", "1C8bQIVh4MpT9R6YCZ802vTy-J51rIZXQ"] },
  'on-16-20:4': { name: "Đọc hiểu Bài 16–20 · Phần 1", files: ["1iy2rt3JFD4ocYh4vtzbzjTl0TAkv-iqN", "1P6AUj2WVQjbQ616CoapBbaWCr4-hMb2G"] },
  'on-16-20:5': { name: "Đọc hiểu Bài 16–20 · Phần 2", files: ["1E794VxpkJbJSKF3sjve3TBkT4Qlk37C-", "1P6AUj2WVQjbQ616CoapBbaWCr4-hMb2G"] },
  'on-16-24:1': { name: "Ôn tập Bài 16–24 · Tuần 1", files: ["1yOpON9Jn4u20HFhoKKPw95qfKGSD74qj", "1CNjce0Km5dF97_4ttTesHHYqUZGP_6fY"] },
  'on-16-24:2': { name: "Ôn tập Bài 16–24 · Tuần 2", files: ["1wnAzgqjlknrHn4LAg1q5l4jeCQU4aiBK", "1CNjce0Km5dF97_4ttTesHHYqUZGP_6fY"] },
  'on-16-24:3': { name: "Ôn tập Bài 16–24 · Tuần 3", files: ["1mcuZ6K78ZznPQIHoADpj8Ze59HhE58mY", "1CNjce0Km5dF97_4ttTesHHYqUZGP_6fY"] },
  'on-16-24:4': { name: "Ôn tập Bài 16–24 · Tuần 4", files: ["1fCA5qm4NSqIBSER6IbBfW7Jjij02wx2H", "1CNjce0Km5dF97_4ttTesHHYqUZGP_6fY"] },
  'on-16-24:5': { name: "Ngữ pháp Bài 16–24 (200 câu)", files: ["1outscAKgA6JyUQE05N3gzk7EeKobjK0L", "1lYZvwbL1UtiVs1N6TyViGsRojucr57Xz"] },
  'btvn-20-24:1': { name: "Bài tập Bài 20 · Bổ ngữ chỉ thời lượng", files: ["1X2yjalBa_NN_8_PHP3r36YJZyb6QPFMN"] },
  'btvn-20-24:2': { name: "Bài tập Bài 21 · 过 / 是……的 / 次 – 遍", files: ["151xE_ZypubEMTHVmFcYNv6DhxBORVZPD"] },
  'btvn-20-24:3': { name: "Bài tập Bài 23 – 24 · Bổ ngữ kết quả, đặt câu", files: ["1-B_esPjkt81l47kFMM9vz8NbyWFu0t6l"] },
  'btvn-20-24:4': { name: "Bài tập tổng hợp Bài 19 – 23 (50 câu)", files: ["1PWr_f4fCqeSjs61aHXdUiXbHeqZ_vJpH"] },
  'btvn-trung-cap:1': { name: "Trung cấp · Từ vựng tổng hợp", files: ["1qdMmsIXIVQCBIXFMumWHD0pQv3CzZ2jr"] },
  'btvn-trung-cap:2': { name: "Trung cấp · 虽然 / 尽管 / 即使 / 就是", files: ["1F9dX_BMiWYQlYdHXUzkrcVHrP3jWVR9f"] },
  'btvn-trung-cap:3': { name: "Trung cấp · Phân biệt từ gần nghĩa + đặt câu", files: ["1GiwvxeSb4VbXHbaYlwvA2K2gRT1ShXa9"] },
  'bt-sach1-9-14:1': { name: "Bài tập Bài 9 · Giới thiệu gia đình", files: ["1NUz6fuDvtLbEpoSZW5QsJYi8fVfXMUHK"] },
  'bt-sach1-9-14:2': { name: "Bài tập Bài 10 – 11 · Phương vị từ", files: ["1cNRN3mkMoes5peKc0zt8aQGwTcwlJCnU"] },
  'bt-sach1-9-14:3': { name: "Bài tập Bài 12 – 14 · Mua sắm", files: ["1JZxoDeLyP3mJRNdDVrSxPMAhnEM7tcTm"] },
  'bt-sach1-9-14:4': { name: "Ôn tập từ vựng Bài 1 – 13", files: ["1oHui1ADV3S4hh11tt13rzfyTliV5kc9g"] },
  'bt-sach2-22-29:1': { name: "Bài tập Bài 22 · 着 / 在, 的 – 地 – 得", files: ["1pte6PPV94Kf1Vjte_CtdVdkaRL-c8W34"] },
  'bt-sach2-22-29:2': { name: "Bài tập Bài 25 · Bổ ngữ khả năng", files: ["1rCo27TZzBjHvMEYbi102g-NmMQJEpKI6"] },
  'bt-sach2-22-29:3': { name: "Bài tập Bài 26 · Câu so sánh", files: ["1ZvdjWHC_3I3AGM4jU6TJZ7xwaK6Y1WWs"] },
  'bt-sach2-22-29:4': { name: "Bài tập Bài 27 · Câu chữ 把", files: ["12gABAoKVoXznPDgbKdgcnytfxRWauTXr"] },
  'bt-sach2-22-29:5': { name: "Bài tập Bài 29 · Câu chữ 被", files: ["10C0r-bt7dv14_jw1RfX84K_NPIh7BZRA"] }
};
const SHOP_HEADERS = ['Thời gian', 'Mã đơn', 'Họ tên', 'Email', 'Tài liệu', 'Số tiền', 'Đã gửi', 'Ngày gửi', 'Ghi chú'];
// Ô chọn thả xuống trong sheet "Tài khoản". Gói có chữ "theo học", "lớp", "học viên cũ", "miễn phí" = học miễn phí (học theo thứ tự).
const PLAN_OPTIONS = ['Đóng phí', 'Đang theo học', 'Học viên lớp', 'Học viên cũ', 'Miễn phí'];
const ROLE_OPTIONS = ['student', 'teacher'];
const HEADERS = {
  accounts: ['Email', 'Họ tên', 'Kích hoạt', 'Gói', 'Số bài tối đa', 'Hạn dùng', 'Số ngày dùng', 'Vai trò', 'Đặt lại mật khẩu', 'Ghi chú', 'Ngày đăng ký', 'Đăng nhập gần nhất', 'Mật khẩu (đã mã hóa)', 'Phiên đăng nhập', 'Giới thiệu bởi'],
  progress: ['Email', 'Dữ liệu', 'Cập nhật']
};
const COL = { email: 1, name: 2, active: 3, plan: 4, maxLessons: 5, expires: 6, days: 7, role: 8, reset: 9, note: 10, created: 11, lastLogin: 12, password: 13, sessions: 14, ref: 15 };
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

/* ------------------------------------------------------------------ */
/* Cài đặt ban đầu                                                      */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/* Email "Kích hoạt thành công" cho học viên                          */
/* ------------------------------------------------------------------ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('E-Learning')
    .addItem('Gửi mail kích hoạt cho dòng đang chọn', 'guiMailDongDangChon')
    .addItem('Gửi tài liệu cho đơn đang chọn (trang Đơn tài liệu)', 'guiTaiLieuDongDangChon')
    .addItem('Tạo ô chọn cho cột Gói và Vai trò', 'taoOChon')
    .addItem('Bật tự gửi mail khi tích "Kích hoạt"', 'batMailKichHoat')
    .addSeparator()
    .addItem('Xem ai đã nhận thưởng', 'xemNhanThuong')
    .addItem('Mở lại giải thưởng của một bài kiểm tra', 'moLaiGiaiThuong')
    .addSeparator()
    .addItem('Bật nhắc học tự động + báo cáo thứ Hai', 'batNhacHoc')
    .addItem('Gửi báo cáo tuần cho tôi ngay', 'baoCaoTuan')
    .addItem('Xem trước mail nhắc học (gửi cho tôi)', 'xemTruocMailNhac')
    .addItem('Xem trước mail báo sale (gửi cho tôi)', 'xemTruocMailSale')
    .addItem('Xem trước báo cáo tuần của học viên (gửi cho tôi)', 'xemTruocBaoCaoHocVien')
    .addItem('Xem trước mail giữ chuỗi ngày học (gửi cho tôi)', 'xemTruocMailChuoi')
    .addToUi();
}

// Chạy 1 lần: cài trình kích hoạt "khi sửa bảng tính" để tự gửi mail.
function batMailKichHoat() {
  const book = book_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'khiSuaBang') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('khiSuaBang').forSpreadsheet(book).onEdit().create();
  MailApp.getRemainingDailyQuota();   // xin luôn quyền gửi mail
  try { SpreadsheetApp.getUi().alert('Đã bật: tích ô "Kích hoạt" là học viên nhận email.'); } catch (err) { /* chạy từ trình soạn thảo */ }
}

// Tự chạy khi sửa sheet: ô "Kích hoạt" vừa được tích → gửi mail (mỗi lần kích hoạt chỉ gửi 1 mail).
function khiSuaBang(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEETS.accounts) return;
  const first = e.range.getColumn(), last = first + e.range.getNumColumns() - 1;
  if (COL.active < first || COL.active > last) return;
  const top = Math.max(2, e.range.getRow()), bottom = e.range.getRow() + e.range.getNumRows() - 1;
  if (bottom < top) return;
  Utilities.sleep(1500);   // chờ cô điền xong các ô khác cùng lúc (dán cả dòng)
  const rows = sheet.getRange(top, 1, bottom - top + 1, COL.sessions).getValues();
  const props = PropertiesService.getScriptProperties();
  rows.forEach(function (v, i) {
    const email = cleanEmail_(v[COL.email - 1]);
    if (!EMAIL_RE.test(email)) return;
    const ticked = v[COL.active - 1] === true;
    const mark = 'welcome:' + email;
    if (!ticked) { props.deleteProperty(mark); return; }   // bỏ tích → lần tích sau gửi lại
    if (props.getProperty(mark)) return;
    if (/^(teacher|giáo viên|giao vien|gv)$/i.test(String(v[COL.role - 1] || '').trim())) return;
    try {
      guiMailKichHoat_({ row: top + i, values: v });
      props.setProperty(mark, String(Date.now()));
    } catch (err) { /* hết hạn mức gửi mail trong ngày: bỏ qua */ }
  });
}

// Gửi lại thủ công cho các dòng đang chọn.
function guiMailDongDangChon() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  if (sheet.getName() !== SHEETS.accounts) { ui.alert('Mở trang tính "' + SHEETS.accounts + '" rồi chọn dòng học viên.'); return; }
  const range = sheet.getActiveRange();
  const top = Math.max(2, range.getRow()), bottom = range.getRow() + range.getNumRows() - 1;
  const rows = sheet.getRange(top, 1, Math.max(1, bottom - top + 1), COL.sessions).getValues();
  var sent = [];
  rows.forEach(function (v, i) {
    const email = cleanEmail_(v[COL.email - 1]);
    if (!EMAIL_RE.test(email)) return;
    guiMailKichHoat_({ row: top + i, values: v });
    PropertiesService.getScriptProperties().setProperty('welcome:' + email, String(Date.now()));
    sent.push(email);
  });
  ui.alert(sent.length ? 'Đã gửi mail kích hoạt cho:\n' + sent.join('\n') : 'Không có email hợp lệ trong vùng chọn.');
}

function guiMailKichHoat_(account) {
  const s = studentOf_(account);
  const range = lessonLimit_(account.values[COL.maxLessons - 1]);
  const lessons = !range ? 'Toàn bộ khóa học' : (typeof range === 'number' ? 'Bài 1 – ' + range : String(range));
  const term = s.expiresAt ? s.expiresAt.split('-').reverse().join('/') : 'Không giới hạn';
  const name = s.name || s.email;
  const lines = [
    ['Tài khoản', s.email],
    ['Gói', s.plan || '—'],
    ['Bài được học', lessons],
    ['Hạn dùng', term]
  ];
  const text = 'Chào ' + name + ',\n\nTài khoản E-Learning Riying Laoshi của bạn đã được kích hoạt.\n\n' +
    lines.map(function (l) { return l[0] + ': ' + l[1]; }).join('\n') +
    '\n\nVào học: ' + SITE_URL + '\nĐăng nhập bằng email và mật khẩu bạn đã đăng ký. Nếu trang vẫn báo chưa kích hoạt, hãy đăng xuất rồi đăng nhập lại.\n\nChúc bạn học vui!\nRiying Laoshi';
  const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const html = '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#1f2328">' +
    '<h2 style="color:#c8322b;margin:0 0 12px">Kích hoạt thành công 🎉</h2>' +
    '<p>Chào <b>' + esc(name) + '</b>,</p><p>Tài khoản E-Learning <b>Riying Laoshi</b> của bạn đã được kích hoạt.</p>' +
    '<table style="border-collapse:collapse;width:100%;margin:12px 0">' +
    lines.map(function (l) { return '<tr><td style="padding:8px;border-bottom:1px solid #e5e7eb;color:#6b7280">' + esc(l[0]) + '</td><td style="padding:8px;border-bottom:1px solid #e5e7eb;font-weight:bold">' + esc(l[1]) + '</td></tr>'; }).join('') +
    '</table>' +
    '<p style="text-align:center;margin:20px 0"><a href="' + SITE_URL + '" style="background:#c8322b;color:#fff;text-decoration:none;padding:12px 24px;border-radius:10px;font-weight:bold">Vào học ngay</a></p>' +
    '<p style="font-size:13px;color:#6b7280">Đăng nhập bằng email và mật khẩu bạn đã đăng ký. Nếu trang vẫn báo chưa kích hoạt, hãy đăng xuất rồi đăng nhập lại.</p>' +
    '<p>Chúc bạn học vui!<br>Riying Laoshi</p></div>';
  MailApp.sendEmail({ to: s.email, subject: 'Kích hoạt thành công – E-Learning Riying Laoshi', body: text, htmlBody: html, name: 'Riying Laoshi', replyTo: TEACHER_EMAIL });
}

// Menu: biến cột "Gói" và "Vai trò" thành ô chọn thả xuống (giá trị cũ khác danh sách vẫn giữ, chỉ hiện cảnh báo).
function taoOChon() {
  const sheet = sheet_('accounts');
  const rows = Math.max(sheet.getMaxRows ? sheet.getMaxRows() : 1000, 2) - 1;
  const rule = function (list) { return SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build(); };
  sheet.getRange(2, COL.plan, rows, 1).setDataValidation(rule(PLAN_OPTIONS));
  sheet.getRange(2, COL.role, rows, 1).setDataValidation(rule(ROLE_OPTIONS));
  try { SpreadsheetApp.getUi().alert('Đã tạo ô chọn cho cột "Gói" và "Vai trò".\n\nĐóng phí = học tự do · Đang theo học / Học viên lớp / Học viên cũ / Miễn phí = học theo thứ tự.'); } catch (err) { /* chạy từ trình soạn thảo */ }
}

function setup() {
  const accounts = sheet_('accounts');
  sheet_('progress');
  accounts.getRange('F2:F').setNumberFormat('dd/MM/yyyy');
  accounts.setColumnWidth(COL.email, 230);
  accounts.setColumnWidth(COL.name, 170);
}

/* ------------------------------------------------------------------ */
/* Cổng vào của ứng dụng web                                            */
/* ------------------------------------------------------------------ */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.giao) return giaoQuaLink_(p.giao, p.k);   // nút "GỬI TÀI LIỆU" trong email báo đơn
  return json_({ ok: true, service: 'riying-elearning', time: new Date().toISOString() });
}

function doPost(e) {
  var request;
  try {
    request = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, reason: 'bad-json' });
  }
  try {
    if (request.action === 'register') return json_(register_(request));
    if (request.action === 'login') return json_(login_(request));
    if (request.action === 'me') return json_(me_(request));
    if (request.action === 'save') return json_(save_(request));
    if (request.action === 'password') return json_(password_(request));
    if (request.action === 'notify') return json_(notify_(request));
    if (request.action === 'board') return json_(board_(request));
    if (request.action === 'prize') return json_(prize_(request));
    if (request.action === 'teacher') return json_(teacher_(request));
    if (request.action === 'order') return json_(order_(request));
    return json_({ ok: false, reason: 'unknown' });
  } catch (err) {
    return json_({ ok: false, reason: 'busy', error: String((err && err.message) || err) });
  }
}

/* ------------------------------------------------------------------ */
/* Đăng ký                                                              */
/* ------------------------------------------------------------------ */
function register_(request) {
  const name = String(request.name || '').trim().slice(0, 80);
  const email = cleanEmail_(request.email);
  const password = String(request.password || '');
  if (name.length < 2) return { ok: false, reason: 'name' };
  if (!EMAIL_RE.test(email) || email.length > 120) return { ok: false, reason: 'email' };
  if (password.length < 6 || password.length > 100) return { ok: false, reason: 'password' };

  // Chặn đăng ký hàng loạt: tối đa 60 tài khoản mới mỗi giờ.
  const cache = CacheService.getScriptCache();
  const made = Number(cache.get('register-count') || 0);
  if (made >= 60) return { ok: false, reason: 'busy' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, reason: 'busy' };
  try {
    if (findAccount_(email)) return { ok: false, reason: 'exists' };
    const sheet = sheet_('accounts');
    const row = sheet.getLastRow() + 1;
    const now = new Date();
    const referrer = findByRef_(request.ref, email);
    const values = [email, safeText_(name), false, '', '', '', '', '', '', '', now, now, makeHash_(password), '[]', referrer ? referrer.email : ''];
    if (referrer && !String(sheet.getRange(1, COL.ref).getValue() || '')) sheet.getRange(1, COL.ref).setValue(HEADERS.accounts[COL.ref - 1]).setFontWeight('bold');
    sheet.getRange(row, 1, 1, values.length).setValues([values]);
    sheet.getRange(row, COL.active).insertCheckboxes();
    cache.put('register-count', String(made + 1), 3600);
    const account = { row: row, values: values };
    const token = issueToken_(account);
    try {   // báo cô có người mới đăng ký (lỗi gửi mail không chặn việc đăng ký)
      MailApp.sendEmail({ to: TEACHER_EMAIL, replyTo: email, name: 'Riying E-Learning',
        subject: 'Đăng ký mới E-Learning: ' + safeText_(name),
        body: ['Có học viên vừa tạo tài khoản (chưa kích hoạt).', '', 'Họ tên: ' + safeText_(name), 'Email: ' + email,
          'Thời gian: ' + Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm'), 'Dòng trong sheet: ' + row,
          referrer ? 'Được giới thiệu bởi: ' + referrer.name + ' (' + referrer.email + ')' : '', '',
          'Khi học viên đóng tiền hoặc là học viên tại lớp: tích "Kích hoạt" ở dòng này.',
          SpreadsheetApp.getActiveSpreadsheet() ? SpreadsheetApp.getActiveSpreadsheet().getUrl() : ''].join('\n') });
    } catch (err) { /* hết hạn mức mail trong ngày: bỏ qua */ }
    return { ok: true, token: token, student: studentOf_(account), state: null };
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* Đăng nhập                                                            */
/* ------------------------------------------------------------------ */
function login_(request) {
  const email = cleanEmail_(request.email);
  const password = String(request.password || '');
  const cache = CacheService.getScriptCache();
  const failKey = 'fail:' + email;
  if (Number(cache.get(failKey) || 0) >= 8) return { ok: false, reason: 'locked' };   // sai 8 lần: khóa 10 phút

  {
    const account = findAccount_(email);
    var accepted = false;
    if (account && password) {
      const sheet = sheet_('accounts');
      const temporary = String(account.values[COL.reset - 1] || '');
      if (temporary && temporary === password) {
        // Giáo viên vừa đặt mật khẩu tạm: nhận mật khẩu này, xóa ô, đăng xuất các thiết bị cũ.
        sheet.getRange(account.row, COL.password).setValue(makeHash_(password));
        sheet.getRange(account.row, COL.reset).setValue('');
        account.values[COL.sessions - 1] = '[]';
        accepted = true;
      } else {
        accepted = verifyHash_(String(account.values[COL.password - 1] || ''), password);
      }
    }
    if (!accepted) {
      cache.put(failKey, String(Number(cache.get(failKey) || 0) + 1), 600);
      return { ok: false, reason: 'invalid' };
    }
    cache.remove(failKey);
    const token = issueToken_(account);
    sheet_('accounts').getRange(account.row, COL.lastLogin).setValue(new Date());
    return { ok: true, token: token, student: studentOf_(account), state: readState_(email) };
  }
}

/* ------------------------------------------------------------------ */
/* Phiên đang đăng nhập: thông tin tài khoản + tiến trình               */
/* ------------------------------------------------------------------ */
function me_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  return { ok: true, student: studentOf_(account), state: readState_(cleanEmail_(request.email)) };
}

function save_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  if (!request.state || typeof request.state !== 'object') return { ok: true };
  return writeState_(cleanEmail_(request.email), request.state, new Date()) ? { ok: true } : { ok: false, reason: 'busy' };
}

function password_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  const next = String(request.newPassword || '');
  if (!verifyHash_(String(account.values[COL.password - 1] || ''), String(request.oldPassword || ''))) return { ok: false, reason: 'invalid' };
  if (next.length < 6 || next.length > 100) return { ok: false, reason: 'password' };
  const sheet = sheet_('accounts');
  sheet.getRange(account.row, COL.password).setValue(makeHash_(next));
  // Giữ lại thiết bị đang dùng, đăng xuất các thiết bị khác.
  sheet.getRange(account.row, COL.sessions).setValue(JSON.stringify([{ h: sha256_(String(request.token)), t: new Date().getTime() }]));
  return { ok: true };
}

/* ------------------------------------------------------------------ */
/* Tài khoản                                                            */
/* ------------------------------------------------------------------ */
// Trả về { row, values } của tài khoản, hoặc null.
function findAccount_(email) {
  if (!email) return null;
  const sheet = sheet_('accounts');
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const rows = sheet.getRange(2, 1, last - 1, HEADERS.accounts.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (cleanEmail_(rows[i][0]) === email) return { row: i + 2, values: rows[i] };
  }
  return null;
}

// Kiểm tra email + mã phiên gửi kèm mỗi yêu cầu.
// Học viên bấm "Đã chuyển khoản": gửi email cho giáo viên và ghi vào cột "Ghi chú".
function notify_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  const email = cleanEmail_(request.email);
  const cache = CacheService.getScriptCache();

  const key = 'notify:' + email + ':' + String(request.kind || '');
  if (cache.get(key)) return { ok: true, repeated: true };   // mỗi loại yêu cầu báo tối đa 1 lần / 2 phút
  const v = account.values;
  const renew = request.kind === 'renew';
  const student = request.kind === 'student';   // học viên đang học tại lớp xin mở khóa miễn phí
  const when = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  const plan = String(request.plan || '').slice(0, 60);
  const cleanSpec = function (t) { t = String(t || '').trim().slice(0, 200); return /^(Bài\s*)?[\d,;\s\-–]*$/.test(t) ? t : ''; };
  const lessons = cleanSpec(request.lessons);   // bài học viên tự chọn, ví dụ "Bài 3-5, 12"
  const merged = cleanSpec(request.merged);     // gộp với bài đang có: dán thẳng vào cột "Số bài tối đa"
  const months = Math.max(0, Math.min(24, Math.round(Number(request.months) || 0)));
  var until = '';
  if (months) {   // hạn mới = hạn hiện tại (nếu còn) hoặc hôm nay, cộng thêm số tháng
    const current = toDate_(v[COL.expires - 1]);
    const base = new Date(Math.max(new Date().getTime(), current ? endOfDay_(current).getTime() : 0));
    const day = base.getDate(); base.setDate(1); base.setMonth(base.getMonth() + months); base.setDate(Math.min(day, new Date(base.getFullYear(), base.getMonth() + 1, 0).getDate()));
    until = Utilities.formatDate(base, Session.getScriptTimeZone(), 'dd/MM/yyyy');
  }
  const offer = String(request.offer || '').slice(0, 80);
  var refLine = '';
  const refEmail = cleanEmail_(v[COL.ref - 1]);
  if (refEmail && !student) {
    const by = findAccount_(refEmail);
    refLine = 'Được giới thiệu bởi: ' + (by ? String(by.values[COL.name - 1] || '') + ' (' + refEmail + ')' : refEmail) +
      ' → nếu đây là lần đóng học phí đầu tiên: tặng cả hai ' + REF_BONUS + ' (sửa ô "Số bài tối đa" của cả hai).';
  }
  const fullName = String(request.name || v[COL.name - 1] || '').trim().slice(0, 80);
  const className = String(request.className || '').trim().slice(0, 80);
  if (student && (!fullName || !className)) return { ok: false, reason: 'missing' };
  const subject = student
    ? 'Học viên lớp xin mở khóa: ' + fullName + ' – ' + className
    : (renew ? 'Gia hạn' : 'Kích hoạt') + ' E-Learning: ' + String(v[COL.name - 1] || email);
  const body = (student ? [
    'Học viên đang học tại lớp xin mở khóa miễn phí toàn bộ bài.',
    '',
    'Họ tên khai: ' + fullName,
    'Lớp đang học: ' + className,
    'Tên tài khoản: ' + String(v[COL.name - 1] || ''),
    'Email: ' + email,
    'Thời gian: ' + when,
    '',
    'Nếu đúng là học viên của lớp: vào sheet "Tài khoản", tích "Kích hoạt", để trống "Số bài tối đa" (mở toàn bộ), ghi "Gói" = Học viên lớp.'
  ] : [
    'Học viên báo đã chuyển khoản.',
    '',
    'Họ tên: ' + String(v[COL.name - 1] || ''),
    'Email: ' + email,
    'Yêu cầu: ' + (renew ? 'Gia hạn / mua thêm' : 'Kích hoạt') + (plan ? ' – ' + plan : ''),
    lessons ? 'Bài đã chọn: ' + lessons : '',
    months ? 'Gia hạn thêm: ' + months + ' tháng' : '',
    offer ? 'Ưu đãi: ' + offer : '',
    refLine,
    'Thời gian: ' + when,
    '',
    'Kiểm tra tài khoản ngân hàng, rồi vào sheet "Tài khoản" (dòng của học viên này), tích "Kích hoạt" nếu chưa tích.',
    'Ô "Gói" ghi: Đóng phí (học viên đóng phí được học tự do, không cần theo thứ tự; gói có chữ "lớp", "theo học", "học viên cũ", "miễn phí" thì phải học theo thứ tự).',
    merged && lessons ? 'Ô "Số bài tối đa" dán đúng dòng này:  ' + merged : '',
    until ? 'Ô "Hạn dùng" sửa thành:  ' + until : (renew ? '' : 'Ô "Hạn dùng": điền ngày hết hạn nếu gói có thời hạn (để trống = học không giới hạn).')
  ]).concat([
    SpreadsheetApp.getActiveSpreadsheet() ? SpreadsheetApp.getActiveSpreadsheet().getUrl() : ''
  ]).join('\n');
  MailApp.sendEmail({ to: TEACHER_EMAIL, subject: subject, body: body, replyTo: email, name: 'Riying E-Learning' });
  cache.put(key, '1', 120);
  try {
    const note = String(v[COL.note - 1] || '');
    sheet_('accounts').getRange(account.row, COL.note).setValue((note ? note + ' | ' : '') + (student ? 'HV lớp ' + className + ' (' + fullName + ') ' + when : 'Báo CK ' + when + (plan ? ' (' + plan + ')' : '') + (lessons ? ' ' + lessons : '') + (until ? ' → hạn ' + until : '')));
  } catch (err) { /* email đã gửi, ghi chú không bắt buộc */ }
  return { ok: true };
}

// Chạy hàm này một lần trong trình soạn thảo để cấp quyền gửi email.
function thuGuiMail() {
  MailApp.sendEmail(TEACHER_EMAIL, 'Thử gửi mail E-Learning', 'Đã bật gửi email báo chuyển khoản.');
}

function authorize_(request) {
  const token = String(request.token || '');
  if (!token) return null;
  const account = findAccount_(cleanEmail_(request.email));
  if (!account) return null;
  const hash = sha256_(token);
  const sessions = parseSessions_(account.values[COL.sessions - 1]);
  for (var i = 0; i < sessions.length; i++) {
    if (sessions[i].h === hash) return account;
  }
  return null;
}

// Thông tin gửi về trang: đã kích hoạt chưa, còn hạn không, học được mấy bài.
function studentOf_(account) {
  const v = account.values;
  const ticked = v[COL.active - 1] === true || /^(true|x|có|co|yes|1)$/i.test(String(v[COL.active - 1]).trim());
  var expires = toDate_(v[COL.expires - 1]);
  const daysRaw = Number(v[COL.days - 1]) || 0;
  const days = daysRaw > 0 && daysRaw <= 3650 ? Math.round(daysRaw) : 0;   // bỏ qua giá trị lạ (ví dụ gõ nhầm ngày vào cột này)
  if (ticked && !expires && days > 0) {
    // Gói tính theo số ngày: bắt đầu đếm từ lần vào học đầu tiên sau khi kích hoạt.
    expires = new Date();
    expires.setDate(expires.getDate() + days);
    sheet_('accounts').getRange(account.row, COL.expires).setValue(expires);
    v[COL.expires - 1] = expires;
  }
  const expired = !!expires && new Date().getTime() > endOfDay_(expires).getTime();
  return {
    email: cleanEmail_(v[COL.email - 1]),
    name: String(v[COL.name - 1] || '').replace(/^'/, ''),
    plan: String(v[COL.plan - 1] || ''),
    active: ticked && !expired,
    expired: ticked && expired,
    maxLessons: lessonLimit_(v[COL.maxLessons - 1]),
    expiresAt: expires ? Utilities.formatDate(expires, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '',
    ref: refCode_(v[COL.email - 1]),
    role: /^(teacher|giáo viên|giao vien|gv)$/i.test(String(v[COL.role - 1] || '').trim()) ? 'teacher' : 'student'
  };
}

// Cột "Số bài tối đa": để trống = toàn bộ; số N = Bài 1 đến N; "Sách 1" … "Sách 4", "Sách 1+2", "Sách 3+4"; hoặc khoảng "31-54".
function lessonLimit_(value) {
  if (value === '' || value == null) return 0;
  if (typeof value === 'number') return value > 0 ? value : 0;
  if (Object.prototype.toString.call(value) === '[object Date]') return (value.getMonth() + 1) + '-' + value.getDate();
  return String(value).trim().slice(0, 200);
}

// Cấp mã phiên mới cho thiết bị vừa đăng nhập; chỉ giữ MAX_DEVICES phiên mới nhất.
function issueToken_(account) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  var sessions = parseSessions_(account.values[COL.sessions - 1]);
  sessions.push({ h: sha256_(token), t: new Date().getTime() });
  sessions.sort(function (a, b) { return a.t - b.t; });
  sessions = sessions.slice(-Math.max(1, MAX_DEVICES));
  const text = JSON.stringify(sessions);
  sheet_('accounts').getRange(account.row, COL.sessions).setValue(text);
  account.values[COL.sessions - 1] = text;
  return token;
}

function parseSessions_(value) {
  try {
    const list = JSON.parse(String(value || '[]'));
    return Array.isArray(list) ? list.filter(function (s) { return s && s.h; }) : [];
  } catch (err) {
    return [];
  }
}

/* ------------------------------------------------------------------ */
/* Mật khẩu: chỉ lưu bản băm có muối, không lưu mật khẩu gốc            */
/* ------------------------------------------------------------------ */
function makeHash_(password) {
  const salt = Utilities.getUuid().replace(/-/g, '');
  return 'v1$' + salt + '$' + stretch_(salt, password);
}

function verifyHash_(stored, password) {
  const parts = String(stored).split('$');
  if (parts.length !== 3 || parts[0] !== 'v1' || !password) return false;
  return stretch_(parts[1], password) === parts[2];
}

function stretch_(salt, password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + password, Utilities.Charset.UTF_8);
  for (var i = 0; i < 300; i++) bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  return hex_(bytes);
}

function sha256_(text) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function hex_(bytes) {
  var out = '';
  for (var i = 0; i < bytes.length; i++) {
    const b = bytes[i] < 0 ? bytes[i] + 256 : bytes[i];
    out += (b < 16 ? '0' : '') + b.toString(16);
  }
  return out;
}

/* ------------------------------------------------------------------ */
/* Bảng xếp hạng: tóm tắt tiến trình của các học viên đã kích hoạt      */
/* (học viên chỉ thấy họ tên; giáo viên thấy thêm email để trao thưởng)  */
/* ------------------------------------------------------------------ */
function board_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  const me = cleanEmail_(request.email);
  const teacher = studentOf_(account).role === 'teacher';
  const cache = CacheService.getScriptCache();
  var rows = null;
  try { rows = JSON.parse(cache.get('board') || 'null'); } catch (err) { rows = null; }
  if (!rows) {
    rows = boardRows_();
    try { cache.put('board', JSON.stringify(rows), 60); } catch (err) { /* quá lớn để lưu tạm: bỏ qua */ }
  }
  const claims = readPrizes_();
  const prizes = {};
  Object.keys(claims).forEach(function (id) {
    const c = claims[id];
    prizes[id] = { name: c.name, me: c.email === me, at: c.at };
    if (teacher) { prizes[id].email = c.email; prizes[id].method = c.method; }
  });
  return {
    ok: true,
    prizes: prizes,
    rows: rows.map(function (r) {
      const out = { name: r.name, me: r.email === me, free: !!r.free, lessons: r.lessons, days: r.days, ml: r.ml || {}, md: r.md || {}, tests: r.tests, xpm: r.xpm || {}, cls: r.cls || '' };
      if (teacher) out.email = r.email;
      return out;
    })
  };
}

/* ---------- Thưởng hạng 1 mỗi bài kiểm tra ---------- */
// Điểm xếp hạng = (điểm quá trình + điểm kiểm tra × 2) / 3; bằng điểm: kiểm tra cao hơn, làm nhanh hơn, nộp sớm hơn.
function prizeTotal_(f) { return ((Number(f.p) || 0) + 2 * (Number(f.s) || 0)) / 3; }
// Tháng (giờ Việt Nam) của một mốc thời gian ISO: "2026-11".
function monthOf_(iso) {
  const t = Date.parse(String(iso || ''));
  return isNaN(t) ? '' : new Date(t + 7 * 3600000).toISOString().slice(0, 7);
}
// Mỗi tháng là một đợt đua: chỉ xếp những người làm bài lần đầu trong tháng đó.
function rankTest_(rows, id, month) {
  return rows.filter(function (r) { return !r.free && r.tests[id] && monthOf_(r.tests[id].at) === month; }).sort(function (a, b) {
    const x = a.tests[id], y = b.tests[id];
    return (prizeTotal_(y) - prizeTotal_(x)) || (y.s - x.s) || ((x.t || 9e9) - (y.t || 9e9)) || (x.at < y.at ? -1 : x.at > y.at ? 1 : 0);
  });
}
function readPrizes_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('prizes') || '{}') || {}; } catch (err) { return {}; }
}

// Học viên hạng 1 bấm "Nhận thưởng": chọn tiền mặt hoặc chuyển khoản (gửi kèm ảnh mã QR). Email gửi cho giáo viên.
function prize_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  const me = cleanEmail_(request.email);
  if (!studentOf_(account).active) return { ok: false, reason: 'inactive' };
  const id = String(request.test || '');
  const month = String(request.month || '');
  if (!/^\d{4}-\d{2}$/.test(month) || month >= monthOf_(new Date().toISOString())) return { ok: false, reason: 'open' };   // tháng chưa kết thúc
  const key = id + '@' + month;
  const method = request.method === 'bank' ? 'bank' : request.method === 'cash' ? 'cash' : '';
  if (!/^kt-\d{1,2}$/.test(id) || !method) return { ok: false, reason: 'unknown' };
  var image = null;
  if (method === 'bank') {
    const data = String(request.image || '');
    if (!/^[A-Za-z0-9+/=]+$/.test(data) || data.length < 200 || data.length > 2000000) return { ok: false, reason: 'image' };
    image = Utilities.newBlob(Utilities.base64Decode(data), 'image/jpeg', 'ma-qr-' + id + '.jpg');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, reason: 'busy' };
  try {
    const claims = readPrizes_();
    if (claims[key]) return { ok: false, reason: claims[key].email === me ? 'claimed-me' : 'claimed' };
    const ranked = rankTest_(boardRows_(), id, month);
    if (!ranked.length || ranked[0].email !== me) return { ok: false, reason: 'not-first' };
    const top = ranked[0];
    const f = top.tests[id];
    const fmt = function (x) { return String(Math.round(x * 10) / 10).replace('.', ','); };
    const title = 'Kiểm tra ' + id.replace('kt-', '') + ' – tháng ' + month.slice(5) + '/' + month.slice(0, 4);
    const how = method === 'bank' ? 'Chuyển khoản (mã QR đính kèm)' : 'Tiền mặt';
    const lines = [
      ['Học viên', top.name], ['Email', me], ['Bài', title],
      ['Điểm xếp hạng', fmt(prizeTotal_(f))], ['Điểm kiểm tra', fmt(f.s)], ['Điểm quá trình', fmt(Number(f.p) || 0)],
      ['Nhận thưởng', how]
    ];
    const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
    const mail = {
      to: TEACHER_EMAIL,
      subject: '[E-Learning] Nhận thưởng hạng 1 ' + title + ' – ' + top.name + ' – ' + (method === 'bank' ? 'Chuyển khoản' : 'Tiền mặt'),
      body: lines.map(function (l) { return l[0] + ': ' + l[1]; }).join('\n'),
      htmlBody: '<div style="font-family:Arial,sans-serif;max-width:480px">' +
        '<h3 style="margin:0 0 10px">🏆 Hạng 1 ' + esc(title) + ' nhận thưởng</h3><table style="border-collapse:collapse">' +
        lines.map(function (l) { return '<tr><td style="padding:6px 12px 6px 0;color:#6b7280">' + esc(l[0]) + '</td><td style="padding:6px 0;font-weight:bold">' + esc(l[1]) + '</td></tr>'; }).join('') +
        '</table>' + (image ? '<p><img src="cid:qr" style="max-width:320px;border:1px solid #e5e7eb;border-radius:8px"></p>' : '') + '</div>',
      name: 'E-Learning Riying Laoshi',
      replyTo: me
    };
    if (image) { mail.attachments = [image]; mail.inlineImages = { qr: image }; }
    MailApp.sendEmail(mail);
    claims[key] = { email: me, name: top.name, method: method, at: new Date().toISOString() };
    PropertiesService.getScriptProperties().setProperty('prizes', JSON.stringify(claims));
    const sheet = sheet_('accounts');
    const old = String(account.values[COL.note - 1] || '');
    sheet.getRange(account.row, COL.note).setValue((old ? old + '\n' : '') + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy') + ': hạng 1 ' + title + ', nhận thưởng ' + (method === 'bank' ? 'chuyển khoản' : 'tiền mặt'));
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

// Menu: xem danh sách đã nhận thưởng.
function xemNhanThuong() {
  const claims = readPrizes_();
  const ids = Object.keys(claims).sort();
  const text = ids.length ? ids.map(function (id) { const c = claims[id]; const [t, m] = id.split('@'); return t.toUpperCase() + ' tháng ' + String(m || '').split('-').reverse().join('/') + ': ' + c.name + ' (' + c.email + ') – ' + (c.method === 'bank' ? 'chuyển khoản' : 'tiền mặt'); }).join('\n') : 'Chưa có ai nhận thưởng.';
  SpreadsheetApp.getUi().alert(text);
}
// Menu: xóa người đã nhận thưởng của một bài để trao lại (ví dụ học viên gửi nhầm).
function moLaiGiaiThuong() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.prompt('Mở lại giải thưởng', 'Gõ số bài kiểm tra và tháng, ví dụ:  1 11/2026', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  const m = String(answer.getResponseText()).match(/(\d+)\D+(\d{1,2})\D+(\d{4})/);
  if (!m) { ui.alert('Gõ theo mẫu:  1 11/2026'); return; }
  const id = 'kt-' + Number(m[1]) + '@' + m[3] + '-' + ('0' + m[2]).slice(-2);
  const claims = readPrizes_();
  if (!claims[id]) { ui.alert('KT' + m[1] + ' tháng ' + m[2] + '/' + m[3] + ' chưa có ai nhận thưởng.'); return; }
  delete claims[id];
  PropertiesService.getScriptProperties().setProperty('prizes', JSON.stringify(claims));
  CacheService.getScriptCache().remove('board');
  ui.alert('Đã mở lại giải thưởng KT' + m[1] + ' tháng ' + m[2] + '/' + m[3] + '.');
}

function boardRows_() {
  const info = {};
  const accounts = sheet_('accounts');
  const last = accounts.getLastRow();
  if (last >= 2) {
    accounts.getRange(2, 1, last - 1, COL.note).getValues().forEach(function (v) {
      const email = cleanEmail_(v[COL.email - 1]);
      if (!email) return;
      const ticked = v[COL.active - 1] === true || /^(true|x|có|co|yes|1)$/i.test(String(v[COL.active - 1]).trim());
      const teacher = /^(teacher|giáo viên|giao vien|gv)$/i.test(String(v[COL.role - 1] || '').trim());
      if (!ticked || teacher || email === 'thu-tai@riying.vn') return;
      info[email] = String(v[COL.name - 1] || '').replace(/^'/, '').trim() || email.split('@')[0];
      info[email + ':cls'] = classOf_(v[COL.plan - 1], v[COL.note - 1]);
      if (PRIZE_PAID_ONLY && /lớp|lop|free|miễn phí/i.test(String(v[COL.plan - 1] || ''))) info[email + ':free'] = true;
    });
  }
  const rows = [];
  const progress = sheet_('progress');
  const lastP = progress.getLastRow();
  if (lastP < 2) return rows;
  progress.getRange(2, 1, lastP - 1, 2).getValues().forEach(function (v) {
    const email = cleanEmail_(v[0]);
    if (!info[email]) return;
    var state;
    try { state = JSON.parse(v[1]); } catch (err) { return; }
    if (!state || typeof state !== 'object') return;
    var lessons = 0;
    const ml = {}, md = {};   // theo tháng: số bài hoàn thành, số ngày học
    Object.keys(state.lessons || {}).forEach(function (id) {
      const l = state.lessons[id];
      if (!l || !l.done) return;
      lessons++;
      if (l.doneAt) { const m = monthOf_(l.doneAt); if (m) ml[m] = (ml[m] || 0) + 1; }
    });
    (state.days || []).forEach(function (d) { const m = String(d).slice(0, 7); if (/^\d{4}-\d{2}$/.test(m)) md[m] = (md[m] || 0) + 1; });
    const tests = {};
    Object.keys(state.tests || {}).forEach(function (id) {
      const f = state.tests[id] && state.tests[id].first;
      if (f && typeof f.s === 'number') tests[id] = { s: f.s, p: Number(f.p) || 0, t: Number(f.t) || 0, at: String(f.at || '') };
    });
    const xpm = {};   // điểm ôn (trò chơi, tự viết chữ) theo tháng
    const fx = (state.fun && state.fun.xpm) || {};
    Object.keys(fx).forEach(function (m) { if (/^\d{4}-\d{2}$/.test(m) && Number(fx[m]) > 0) xpm[m] = Math.min(100000, Math.round(Number(fx[m]))); });
    rows.push({ email: email, name: info[email], free: !!info[email + ':free'], lessons: lessons, days: (state.days || []).length, ml: ml, md: md, tests: tests, xpm: xpm, cls: info[email + ':cls'] || '' });
  });
  return rows;
}

/* ------------------------------------------------------------------ */
/* Tiến trình học của từng tài khoản                                    */
/* ------------------------------------------------------------------ */
function readState_(email) {
  const sheet = sheet_('progress');
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const rows = sheet.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (cleanEmail_(rows[i][0]) !== email) continue;
    try { return JSON.parse(rows[i][1]); } catch (err) { return null; }
  }
  return null;
}

function writeState_(email, state, now) {
  const text = JSON.stringify(state);
  if (text.length > 49000) return true; // giới hạn 50.000 ký tự của một ô
  const sheet = sheet_('progress');
  // Mỗi học viên một dòng riêng: ghi đè dòng của mình thì không cần chờ người khác.
  const row = stateRow_(sheet, email);
  if (row) {
    sheet.getRange(row, 2, 1, 2).setValues([[text, now]]);
    return true;
  }
  // Thêm dòng mới: khóa để hai người không ghi trùng một dòng.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return false;
  try {
    const again = stateRow_(sheet, email);
    const target = again || sheet.getLastRow() + 1;
    sheet.getRange(target, 1, 1, 3).setValues([[email, text, now]]);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

function stateRow_(sheet, email) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const emails = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < emails.length; i++) {
    if (cleanEmail_(emails[i][0]) === email) return i + 2;
  }
  return 0;
}

/* ------------------------------------------------------------------ */
/* Tiện ích                                                             */
/* ------------------------------------------------------------------ */
function book_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

// Lấy trang tính theo khóa; tự tạo kèm dòng tiêu đề nếu chưa có.
function sheet_(key) {
  const book = book_();
  var sheet = book.getSheetByName(SHEETS[key]);
  if (!sheet) sheet = book.insertSheet(SHEETS[key]);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS[key].length).setValues([HEADERS[key]]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function cleanEmail_(value) {
  return String(value == null ? '' : value).trim().toLowerCase();
}

// Chữ do người dùng nhập bắt đầu bằng = + - @ sẽ bị Sheets hiểu là công thức: thêm dấu nháy để vô hiệu hóa.
function safeText_(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

// Nhận ô ngày của Sheets, hoặc chữ dạng 2026-12-31 / 31/12/2026.
function toDate_(value) {
  if (value === '' || value == null) return null;
  // Ô ngày tháng của Google Sheet
  if (Object.prototype.toString.call(value) === '[object Date]') return isNaN(value.getTime()) ? null : value;
  // Số sê-ri ngày của bảng tính (ví dụ 46752)
  if (typeof value === 'number') return value > 20000 && value < 80000 ? new Date(Date.UTC(1899, 11, 30) + value * 86400000) : null;
  const text = String(value).trim();
  var m = text.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  if (m) return validDate_(Number(m[1]), Number(m[2]), Number(m[3]));
  m = text.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/);   // dd/mm/yyyy, dd-mm-yy, dd.mm.yyyy
  if (m) return validDate_(Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]), Number(m[2]), Number(m[1]));
  return null;
}

function validDate_(year, month, day) {
  if (year < 2020 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  const date = new Date(year, month - 1, day);
  return date.getMonth() === month - 1 ? date : null;
}

function endOfDay_(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate(), 23, 59, 59);
}

/* ------------------------------------------------------------------ */
/* Nhắc học viên quay lại + báo cáo tuần cho giáo viên                  */
/* ------------------------------------------------------------------ */
// Chạy 1 lần (menu E-Learning): mỗi tối gửi mail nhắc học viên nghỉ học, sáng thứ Hai gửi báo cáo tuần cho giáo viên.
function batNhacHoc() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const f = t.getHandlerFunction();
    if (f === 'nhacHocVien' || f === 'baoCaoTuan' || f === 'guiMailSale' || f === 'giuChuoiNgayHoc' || f === 'baoCaoHocVien') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('guiMailSale').timeBased().everyDays(1).atHour(8).inTimezone('Asia/Ho_Chi_Minh').create();
  ScriptApp.newTrigger('nhacHocVien').timeBased().everyDays(1).atHour(REMIND_HOUR).inTimezone('Asia/Ho_Chi_Minh').create();
  ScriptApp.newTrigger('baoCaoTuan').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).inTimezone('Asia/Ho_Chi_Minh').create();
  ScriptApp.newTrigger('giuChuoiNgayHoc').timeBased().everyDays(1).atHour(STREAK_HOUR).inTimezone('Asia/Ho_Chi_Minh').create();
  ScriptApp.newTrigger('baoCaoHocVien').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(18).inTimezone('Asia/Ho_Chi_Minh').create();
  MailApp.getRemainingDailyQuota();   // xin luôn quyền gửi mail
  try { SpreadsheetApp.getUi().alert('Đã bật: mỗi tối ' + REMIND_HOUR + 'h nhắc học viên nghỉ từ ' + REMIND_AFTER_DAYS + ' ngày; 8h sáng ngày sale gửi mail báo sale; sáng thứ Hai gửi báo cáo tuần cho bạn; ' + STREAK_HOUR + 'h tối nhắc giữ chuỗi ngày học; 18h Chủ nhật gửi báo cáo tuần cho từng học viên.'); } catch (err) { /* chạy từ trình soạn thảo */ }
}

// Ngày (giờ Việt Nam) dạng yyyy-MM-dd; số ngày giữa hai chuỗi ngày.
function ymd_(date) { return new Date(date.getTime() + 7 * 3600000).toISOString().slice(0, 10); }
function dayGap_(from, to) { return Math.round((Date.parse(to + 'T00:00:00Z') - Date.parse(from + 'T00:00:00Z')) / 86400000); }
function fmtDay_(day) { return day ? day.slice(8, 10) + '/' + day.slice(5, 7) : '—'; }

// Toàn bộ học viên đã kích hoạt kèm tiến trình, dùng cho mail nhắc và báo cáo.
function learners_() {
  const list = [];
  const byEmail = {};
  const accounts = sheet_('accounts');
  const last = accounts.getLastRow();
  if (last < 2) return list;
  const today = ymd_(new Date());
  accounts.getRange(2, 1, last - 1, COL.lastLogin).getValues().forEach(function (v) {
    const email = cleanEmail_(v[COL.email - 1]);
    if (!email || email === 'thu-tai@riying.vn' || byEmail[email]) return;
    const ticked = v[COL.active - 1] === true || /^(true|x|có|co|yes|1)$/i.test(String(v[COL.active - 1]).trim());
    if (!ticked || /^(teacher|giáo viên|giao vien|gv)$/i.test(String(v[COL.role - 1] || '').trim())) return;
    const expires = toDate_(v[COL.expires - 1]);
    const created = toDate_(v[COL.created - 1]);
    const login = toDate_(v[COL.lastLogin - 1]);
    const item = {
      email: email,
      name: String(v[COL.name - 1] || '').replace(/^'/, '').trim() || email.split('@')[0],
      plan: String(v[COL.plan - 1] || ''),
      note: String(v[COL.note - 1] || ''),
      expires: expires ? ymd_(expires) : '',
      created: created ? ymd_(created) : '',
      login: login ? ymd_(login) : '',
      state: null
    };
    item.expired = !!item.expires && item.expires < today;
    byEmail[email] = item;
    list.push(item);
  });
  const progress = sheet_('progress');
  const lastP = progress.getLastRow();
  if (lastP >= 2) {
    progress.getRange(2, 1, lastP - 1, 2).getValues().forEach(function (v) {
      const item = byEmail[cleanEmail_(v[0])];
      if (!item) return;
      try { item.state = JSON.parse(v[1]); } catch (err) { item.state = null; }
    });
  }
  list.forEach(function (item) {
    const st = item.state && typeof item.state === 'object' ? item.state : {};
    const lessons = st.lessons || {};
    item.done = {};
    item.doneCount = 0;
    item.doneAt = [];
    Object.keys(lessons).forEach(function (id) {
      const l = lessons[id];
      const n = Number((id.match(/^bai-(\d+)$/) || [])[1]);
      if (!n || !l || !l.done) return;
      item.done[n] = true;
      item.doneCount++;
      if (l.doneAt) item.doneAt.push(ymd_(new Date(l.doneAt)));
    });
    // Bài đang học dở: bài mở gần nhất (nếu đã xong thì bài chưa xong kế tiếp), không có thì bài đầu tiên chưa xong.
    item.next = 0;
    var from = Number((String(st.lastLesson || '').match(/^bai-(\d+)$/) || [])[1]) || 1;
    for (var n = from; n <= TOTAL_LESSONS; n++) { if (!item.done[n]) { item.next = n; break; } }
    if (!item.next) for (var n2 = 1; n2 < from; n2++) { if (!item.done[n2]) { item.next = n2; break; } }
    item.days = (st.days || []).filter(function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); }).sort();
    item.lastDay = item.days.length ? item.days[item.days.length - 1] : (item.login || item.created || '');
    item.tests = st.tests || {};
    // Bài kiểm tra đang chờ: đã xong đủ 5 bài của khối nhưng chưa làm.
    item.testDue = 0;
    for (var k = 1; k <= TEST_COUNT && k * 5 <= TOTAL_LESSONS; k++) {
      var all = true;
      for (var m = k * 5 - 4; m <= k * 5; m++) if (!item.done[m]) { all = false; break; }
      if (all && !(item.tests['kt-' + k] && item.tests['kt-' + k].first)) { item.testDue = k; break; }
    }
  });
  return list;
}

// Nội dung mail nhắc cho một học viên.
function remindMail_(p, today) {
  const away = p.lastDay ? dayGap_(p.lastDay, today) : 0;
  const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var goal, subject;
  if (p.testDue) {
    goal = 'Bạn đã học xong Bài ' + (p.testDue * 5 - 4) + ' – ' + (p.testDue * 5) + '. Vào làm Kiểm tra ' + p.testDue + ' nhé, hạng 1 trong tháng được thưởng ' + PRIZE_TEXT + '!';
    subject = p.name + ' ơi, Kiểm tra ' + p.testDue + ' đang chờ bạn 🏆';
  } else if (p.next) {
    const toTest = Math.ceil(p.next / 5) * 5 - p.next + 1;   // số bài còn lại tới bài kiểm tra kế tiếp
    goal = 'Bạn đang dừng ở Bài ' + p.next + '. ' + (toTest <= 1
      ? 'Xong bài này là tới Kiểm tra ' + Math.ceil(p.next / 5) + ' – hạng 1 trong tháng được thưởng ' + PRIZE_TEXT + '!'
      : 'Học thêm ' + toTest + ' bài nữa là tới Kiểm tra ' + Math.ceil(p.next / 5) + ' – hạng 1 trong tháng được thưởng ' + PRIZE_TEXT + '!');
    subject = p.name + ' ơi, Bài ' + p.next + ' đang chờ bạn 🌱';
  } else return null;
  const opener = !p.days.length ? 'Tài khoản của bạn đã sẵn sàng rồi, mình bắt đầu buổi học đầu tiên nhé!'
    : away >= 7 ? 'Đã ' + away + ' ngày rồi chưa thấy bạn vào học, cô nhớ bạn lắm!' : 'Mấy hôm nay chưa thấy bạn vào học, mình học tiếp một chút nhé!';
  const stats = 'Bạn đã học ' + p.doneCount + '/' + TOTAL_LESSONS + ' bài · ' + p.days.length + ' ngày học.';
  const tip = 'Chỉ cần 15 phút: xem video, đọc theo vài câu là bạn đã giữ được nhịp học rồi.';
  const text = 'Chào ' + p.name + ',\n\n' + opener + '\n\n' + goal + '\n' + stats + '\n' + tip + '\n\nVào học: ' + SITE_URL + '\n\nRiying Laoshi';
  const html = '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#1f2328">' +
    '<p>Chào <b>' + esc(p.name) + '</b>,</p><p>' + esc(opener) + '</p>' +
    '<p style="background:#fdebe6;border-radius:12px;padding:14px 16px;font-size:16px;color:#c8322b"><b>' + esc(goal) + '</b></p>' +
    '<p style="color:#6b7280;font-size:14px">' + esc(stats) + '<br>' + esc(tip) + '</p>' +
    '<p style="text-align:center;margin:22px 0"><a href="' + SITE_URL + '" style="background:#c8322b;color:#fff;text-decoration:none;padding:12px 26px;border-radius:10px;font-weight:bold">Học tiếp ngay</a></p>' +
    '<p>Riying Laoshi</p>' +
    '<p style="font-size:12px;color:#9ca3af">Bạn nhận mail này vì đã vài ngày chưa vào học. Trả lời mail này nếu muốn tạm ngừng nhận nhắc.</p></div>';
  return { subject: subject, body: text, htmlBody: html };
}

// Chạy mỗi tối (cài bằng batNhacHoc): gửi mail nhắc học viên nghỉ học.
function nhacHocVien() {
  const props = PropertiesService.getScriptProperties();
  const today = ymd_(new Date());
  var log = {};
  try { log = JSON.parse(props.getProperty('remind') || '{}') || {}; } catch (err) { log = {}; }
  var sent = 0;
  learners_().forEach(function (p) {
    if (p.expired || (!p.next && !p.testDue) || !p.lastDay) return;
    if (/ngừng nhắc|khong nhac|không nhắc/i.test(p.plan + ' ' + p.note)) return;
    if (dayGap_(p.lastDay, today) < REMIND_AFTER_DAYS) return;
    const rec = log[p.email] || {};
    if (rec.since !== p.lastDay) { rec.since = p.lastDay; rec.n = 0; }   // em đã quay lại học từ lần nhắc trước: đếm lại
    if (rec.n >= 3) return;                                              // nhắc 3 lần không quay lại: thôi
    if (rec.at && dayGap_(rec.at, today) < 7) return;                    // tối đa 1 mail mỗi tuần
    if (MailApp.getRemainingDailyQuota() <= 10) return;                  // chừa hạn mức cho mail đăng ký / chuyển khoản
    const mail = remindMail_(p, today);
    if (!mail) return;
    try {
      MailApp.sendEmail({ to: p.email, subject: mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi', replyTo: TEACHER_EMAIL });
      rec.at = today;
      rec.n = (rec.n || 0) + 1;
      log[p.email] = rec;
      sent++;
    } catch (err) { /* địa chỉ lỗi: bỏ qua */ }
  });
  props.setProperty('remind', JSON.stringify(log));
  return sent;
}

// Menu: gửi cho giáo viên 1 mail nhắc mẫu (của học viên đầu tiên đang nghỉ học) để xem trước.
function xemTruocMailNhac() {
  const today = ymd_(new Date());
  const list = learners_().filter(function (p) { return !p.expired && (p.next || p.testDue); });
  const p = list.filter(function (x) { return x.lastDay && dayGap_(x.lastDay, today) >= REMIND_AFTER_DAYS; })[0] || list[0];
  if (!p) { try { SpreadsheetApp.getUi().alert('Chưa có học viên nào để làm mẫu.'); } catch (err) {} return; }
  const mail = remindMail_(p, today);
  MailApp.sendEmail({ to: TEACHER_EMAIL, subject: '[Xem trước] ' + mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi' });
  try { SpreadsheetApp.getUi().alert('Đã gửi mail mẫu (của ' + p.name + ') vào hộp thư của bạn.'); } catch (err) { /* chạy từ trình soạn thảo */ }
}

// Sáng thứ Hai: báo cáo tuần cho giáo viên.
function baoCaoTuan() {
  const today = ymd_(new Date());
  const weekAgo = ymd_(new Date(Date.now() - 7 * 86400000));
  const list = learners_();
  const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const active = list.filter(function (p) { return !p.expired; });
  const week = active.map(function (p) {
    return {
      p: p,
      days: p.days.filter(function (d) { return d > weekAgo && d <= today; }).length,
      lessons: p.doneAt.filter(function (d) { return d > weekAgo && d <= today; }).length
    };
  });
  const top = week.filter(function (w) { return w.days || w.lessons; })
    .sort(function (a, b) { return (b.lessons - a.lessons) || (b.days - a.days); }).slice(0, 10);
  const away = active.filter(function (p) { return p.days.length && (p.next || p.testDue) && p.lastDay && dayGap_(p.lastDay, today) >= 5; })
    .sort(function (a, b) { return a.lastDay < b.lastDay ? -1 : 1; }).slice(0, 40);
  const never = active.filter(function (p) { return !p.days.length; });
  const expiring = list.filter(function (p) { return p.expires && dayGap_(today, p.expires) >= -7 && dayGap_(today, p.expires) <= 7; })
    .sort(function (a, b) { return a.expires < b.expires ? -1 : 1; });
  const tests = [];
  list.forEach(function (p) {
    Object.keys(p.tests).forEach(function (id) {
      const f = p.tests[id] && p.tests[id].first;
      if (f && f.at && ymd_(new Date(f.at)) > weekAgo) tests.push({ name: p.name, id: id, s: f.s });
    });
  });
  const where = function (p) { return p.testDue ? 'chờ Kiểm tra ' + p.testDue : (p.next ? 'Bài ' + p.next : 'xong khóa'); };
  const sections = [
    ['🔥 Học chăm tuần qua — khen trong nhóm lớp', top.map(function (w) { return [w.p.name, w.lessons + ' bài · ' + w.days + ' ngày']; })],
    ['💤 Nghỉ từ 5 ngày — nên nhắn Zalo riêng', away.map(function (p) { return [p.name, 'nghỉ ' + dayGap_(p.lastDay, today) + ' ngày · ' + where(p)]; })],
    ['🆕 Đã kích hoạt nhưng chưa học buổi nào', never.map(function (p) { return [p.name, p.email]; })],
    ['⏳ Sắp hết hạn / vừa hết hạn (±7 ngày)', expiring.map(function (p) { return [p.name, 'hạn ' + fmtDay_(p.expires) + ' · ' + p.doneCount + ' bài']; })],
    ['📝 Bài kiểm tra tuần qua', tests.map(function (t) { return [t.name, t.id.replace('kt-', 'Kiểm tra ') + ': ' + t.s + ' điểm']; })]
  ];
  const head = 'Tuần ' + fmtDay_(ymd_(new Date(Date.now() - 6 * 86400000))) + ' – ' + fmtDay_(today) + ': ' + active.length + ' học viên đang học, ' +
    week.filter(function (w) { return w.days; }).length + ' em có vào học.';
  const text = head + '\n\n' + sections.map(function (s) {
    return s[0] + '\n' + (s[1].length ? s[1].map(function (r) { return '- ' + r[0] + ': ' + r[1]; }).join('\n') : '(không có)');
  }).join('\n\n');
  const html = '<div style="font-family:Arial,sans-serif;max-width:560px;margin:auto;color:#1f2328">' +
    '<h2 style="color:#c8322b;margin:0 0 6px">Báo cáo tuần E-Learning</h2><p style="color:#6b7280;margin:0 0 16px">' + esc(head) + '</p>' +
    sections.map(function (s) {
      return '<h3 style="margin:18px 0 6px;font-size:15px">' + esc(s[0]) + ' <span style="color:#9ca3af;font-weight:normal">(' + s[1].length + ')</span></h3>' +
        (s[1].length ? '<table style="border-collapse:collapse;width:100%">' + s[1].map(function (r) {
          return '<tr><td style="padding:6px 8px;border-bottom:1px solid #eee">' + esc(r[0]) + '</td><td style="padding:6px 8px;border-bottom:1px solid #eee;color:#6b7280;text-align:right">' + esc(r[1]) + '</td></tr>';
        }).join('') + '</table>' : '<p style="color:#9ca3af;margin:0">Không có</p>');
    }).join('') +
    '<p style="margin-top:20px"><a href="' + SITE_URL + '">Mở trang học</a></p></div>';
  MailApp.sendEmail({ to: TEACHER_EMAIL, subject: 'Báo cáo tuần E-Learning · ' + fmtDay_(today), body: text, htmlBody: html, name: 'Riying E-Learning' });
  try { SpreadsheetApp.getUi().alert('Đã gửi báo cáo tuần vào hộp thư của bạn.'); } catch (err) { /* chạy theo lịch */ }
}

/* ---------- Giới thiệu bạn ---------- */
// Mã giới thiệu của một email: 6 ký tự, cố định, không lộ email.
function refCode_(email) {
  email = cleanEmail_(email);
  return email ? sha256_('ref|' + email).slice(0, 6).toUpperCase() : '';
}
// Tìm người giới thiệu theo mã (không tính chính mình).
function findByRef_(code, self) {
  code = String(code || '').trim().toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(code)) return null;
  const sheet = sheet_('accounts');
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const rows = sheet.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    const email = cleanEmail_(rows[i][0]);
    if (email && email !== self && refCode_(email) === code) return { email: email, name: String(rows[i][1] || '').replace(/^'/, '') };
  }
  return null;
}

/* ---------- Ngày sale ---------- */
// Đợt sale của một ngày yyyy-MM-dd (giờ Việt Nam), hoặc null.
function saleOn_(day) {
  const y = Number(day.slice(0, 4)), m = Number(day.slice(5, 7)), d = Number(day.slice(8, 10));
  if (SALE_DOUBLE_DAYS.indexOf(m) >= 0 && d === m) return { name: 'Sale ' + m + '.' + m, from: day, to: day };
  if (SALE_BLACK_FRIDAY && m === 11) {
    const first = new Date(Date.UTC(y, 10, 1)).getUTCDay();
    if (d === 1 + ((5 - first + 7) % 7) + 21) return { name: 'Black Friday', from: day, to: day };
  }
  for (var i = 0; i < SALE_EXTRA.length; i++) {
    const x = SALE_EXTRA[i];
    if ((!x.from || day >= x.from) && day <= x.to) return { name: x.name, from: x.from || day, to: x.to };
  }
  return null;
}
function saleMail_(name, sale) {
  const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const until = sale.to.slice(8, 10) + '/' + sale.to.slice(5, 7);
  const subject = '🔥 ' + sale.name + ': Trọn khóa 54 bài tiếng Trung chỉ 429.000đ';
  const lines = ['Chào ' + name + ',', '', sale.name + ': giá học phí đặc biệt E-Learning Riying Laoshi, chỉ đến hết ngày ' + until + ':', SALE_DEALS,
    '', 'Đăng nhập, bấm "Kích hoạt tài khoản" → "Đóng học phí" là thấy giá sale.', 'Vào học: ' + SITE_URL, '', 'Riying Laoshi'];
  const html = '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#1f2328">' +
    '<p>Chào <b>' + esc(name) + '</b>,</p>' +
    '<div style="background:linear-gradient(90deg,#e11d48,#f97316);color:#fff;border-radius:14px;padding:16px 18px;margin:12px 0">' +
    '<div style="font-size:20px;font-weight:bold">' + esc(sale.name) + '</div><div style="opacity:.9">Chỉ đến hết ngày ' + until + '</div></div>' +
    '<p style="font-size:16px"><b>Trọn khóa 54 bài 429.000đ</b> <s style="color:#9ca3af">550.000đ</s><br><b>Gói 30 bài 249.000đ</b> <s style="color:#9ca3af">300.000đ</s><br><b>Gói 24 bài 199.000đ</b> <s style="color:#9ca3af">250.000đ</s><br><b>Gói 15 bài 139.000đ</b> <s style="color:#9ca3af">150.000đ</s></p>' +
    '<p style="color:#6b7280;font-size:14px">Đăng nhập, bấm <b>Kích hoạt tài khoản → Đóng học phí</b> là thấy giá sale.</p>' +
    '<p style="text-align:center;margin:22px 0"><a href="' + SITE_URL + '" style="background:#e11d48;color:#fff;text-decoration:none;padding:12px 26px;border-radius:10px;font-weight:bold">Xem ưu đãi</a></p>' +
    '<p>Riying Laoshi</p><p style="font-size:12px;color:#9ca3af">Trả lời mail này nếu không muốn nhận tin ưu đãi.</p></div>';
  return { subject: subject, body: lines.join('\n'), htmlBody: html };
}
// Chạy 8h sáng mỗi ngày (cài bằng batNhacHoc): ngày sale thì báo cho người đã đăng ký mà chưa đóng học phí (mỗi người 1 mail mỗi đợt).
function guiMailSale() {
  const sale = saleOn_(ymd_(new Date()));
  if (!sale) return 0;
  const props = PropertiesService.getScriptProperties();
  const key = 'sale:' + sale.name + ':' + sale.from;
  var sent = {};
  try { sent = JSON.parse(props.getProperty(key) || '{}') || {}; } catch (err) { sent = {}; }
  const sheet = sheet_('accounts');
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  var n = 0;
  sheet.getRange(2, 1, last - 1, COL.created).getValues().forEach(function (v) {
    const email = cleanEmail_(v[COL.email - 1]);
    if (!email || sent[email] || email === 'thu-tai@riying.vn') return;
    const ticked = v[COL.active - 1] === true || /^(true|x|có|co|yes|1)$/i.test(String(v[COL.active - 1]).trim());
    if (ticked || /^(teacher|giáo viên|giao vien|gv)$/i.test(String(v[COL.role - 1] || '').trim())) return;
    if (/ngừng nhắc|không nhắc|khong nhac/i.test(String(v[COL.plan - 1] || '') + ' ' + String(v[COL.note - 1] || ''))) return;
    if (MailApp.getRemainingDailyQuota() <= 10) return;
    const mail = saleMail_(String(v[COL.name - 1] || '').replace(/^'/, '').trim() || email.split('@')[0], sale);
    try {
      MailApp.sendEmail({ to: email, subject: mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi', replyTo: TEACHER_EMAIL });
      sent[email] = 1;
      n++;
    } catch (err) { /* địa chỉ lỗi: bỏ qua */ }
  });
  props.setProperty(key, JSON.stringify(sent));
  return n;
}
function xemTruocMailSale() {
  const today = ymd_(new Date());
  const sale = saleOn_(today) || { name: 'Sale 12.12', from: today, to: today };
  const mail = saleMail_('Bạn', sale);
  MailApp.sendEmail({ to: TEACHER_EMAIL, subject: '[Xem trước] ' + mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi' });
  try { SpreadsheetApp.getUi().alert('Đã gửi mail sale mẫu vào hộp thư của bạn.'); } catch (err) { /* chạy từ trình soạn thảo */ }
}


/* ------------------------------------------------------------------ */
/* Lớp học: lấy từ cột "Gói" (ví dụ "Lớp 18h online") hoặc "Ghi chú" ("Lớp: 20h") */
/* ------------------------------------------------------------------ */
function classOf_(plan, note) {
  const text = String(plan || '') + '\n' + String(note || '');
  const m = text.match(/l[ớo]p\s*[:\-]?\s*([^\n,;|()]{1,30})/i);
  if (!m) return '';
  const name = m[1].trim().replace(/\s+/g, ' ');
  return name ? 'Lớp ' + name : '';
}

/* ------------------------------------------------------------------ */
/* Bảng theo dõi cho giáo viên (trên trang học, tài khoản giáo viên)    */
/* ------------------------------------------------------------------ */
function streakOf_(days, today) {
  const set = {};
  days.forEach(function (d) { set[d] = true; });
  var cur = today;
  if (!set[cur]) cur = ymd_(new Date(Date.parse(today + 'T12:00:00Z') - 86400000));
  var n = 0;
  while (set[cur]) { n++; cur = ymd_(new Date(Date.parse(cur + 'T12:00:00Z') - 86400000)); }
  return n;
}
function levelOf_(st, doneCount) {
  const fun = (st && st.fun) || {};
  var tests = 0;
  Object.keys(st.tests || {}).forEach(function (id) { tests += Math.round((Number(st.tests[id] && st.tests[id].best) || 0) * 10); });
  const xp = (Number(fun.xp) || 0) + doneCount * 50 + tests;
  const steps = [0, 100, 250, 500, 800, 1200, 1700, 2300, 3000, 4000];
  var n = 1;
  steps.forEach(function (s, i) { if (xp >= s) n = i + 1; });
  return { n: n, xp: xp };
}
function teacher_(request) {
  const account = authorize_(request);
  if (!account) return { ok: false, reason: 'session' };
  if (studentOf_(account).role !== 'teacher') return { ok: false, reason: 'forbidden' };
  const today = ymd_(new Date());
  const month = today.slice(0, 7);
  const miss = {};
  const rows = learners_().map(function (p) {
    const st = p.state && typeof p.state === 'object' ? p.state : {};
    const scores = [];
    Object.keys(st.lessons || {}).forEach(function (id) {
      const sp = (st.lessons[id] && st.lessons[id].speaking) || {};
      Object.keys(sp).forEach(function (k) { if (sp[k] && typeof sp[k].score === 'number') scores.push(sp[k].score); });
    });
    const m = (st.fun && st.fun.miss && typeof st.fun.miss === 'object') ? st.fun.miss : {};
    Object.keys(m).forEach(function (key) { if (/^\d{1,2}[clrvpws]\d{1,3}$/.test(key)) miss[key] = (miss[key] || 0) + 1; });
    const lv = levelOf_(st, p.doneCount);
    const fun = st.fun || {};
    return {
      name: p.name, email: p.email, plan: p.plan, cls: classOf_(p.plan, p.note), expires: p.expires, expired: p.expired,
      done: p.doneCount, next: p.next, testDue: p.testDue, days: p.days.length, lastDay: p.lastDay,
      away: p.lastDay ? dayGap_(p.lastDay, today) : null, streak: streakOf_(p.days, today),
      speak: scores.length ? Math.round(scores.reduce(function (a, b) { return a + b; }, 0) / scores.length) : null,
      level: lv.n, xpMonth: Number(fun.xpm && fun.xpm[month]) || 0,
      openMiss: Object.keys(m).filter(function (k) { return Number(m[k]) > 0; }).length
    };
  });
  return { ok: true, rows: rows, miss: miss, today: today };
}

/* ------------------------------------------------------------------ */
/* Nhắc giữ chuỗi ngày học (tối, học viên học hôm qua mà hôm nay chưa vào) */
/* ------------------------------------------------------------------ */
function streakMail_(p, n) {
  const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const subject = '🔥 ' + p.name + ' ơi, giữ chuỗi ' + n + ' ngày học nhé!';
  const line = 'Bạn đã học ' + n + ' ngày liên tiếp rồi. Hôm nay chưa thấy bạn vào học, chỉ cần 5 phút (ôn vài từ, chơi một trò ôn tập) là giữ được chuỗi!';
  const text = 'Chào ' + p.name + ',\n\n' + line + '\n\nVào học: ' + SITE_URL + '\n\nBánh Bao & Riying Laoshi';
  const html = '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#2b1d18">' +
    '<p>Chào <b>' + esc(p.name) + '</b>,</p>' +
    '<p style="text-align:center;font-size:44px;margin:10px 0">🔥 ' + n + '</p>' +
    '<p style="background:#fdebe6;border-radius:12px;padding:14px 16px;font-size:16px;color:#c8322b"><b>' + esc(line) + '</b></p>' +
    '<p style="text-align:center;margin:22px 0"><a href="' + SITE_URL + '" style="background:#c8322b;color:#fff;text-decoration:none;padding:12px 26px;border-radius:10px;font-weight:bold">Giữ chuỗi ngay</a></p>' +
    '<p>Bánh Bao & Riying Laoshi</p><p style="font-size:12px;color:#a8958b">Trả lời mail này nếu muốn tạm ngừng nhận nhắc.</p></div>';
  return { subject: subject, body: text, htmlBody: html };
}
function giuChuoiNgayHoc() {
  const today = ymd_(new Date());
  const yesterday = ymd_(new Date(Date.now() - 86400000));
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('streakSent') === today) return 0;
  var sent = 0;
  learners_().forEach(function (p) {
    if (p.expired || p.lastDay !== yesterday) return;
    if (/ngừng nhắc|khong nhac|không nhắc/i.test(p.plan + ' ' + p.note)) return;
    const n = streakOf_(p.days, yesterday);
    if (n < 3) return;
    if (MailApp.getRemainingDailyQuota() <= 15) return;
    const mail = streakMail_(p, n);
    try { MailApp.sendEmail({ to: p.email, subject: mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi', replyTo: TEACHER_EMAIL }); sent++; } catch (err) { /* bỏ qua */ }
  });
  props.setProperty('streakSent', today);
  return sent;
}
function xemTruocMailChuoi() {
  const p = learners_().filter(function (x) { return x.days.length; })[0];
  if (!p) { try { SpreadsheetApp.getUi().alert('Chưa có học viên nào để làm mẫu.'); } catch (err) {} return; }
  const mail = streakMail_(p, Math.max(3, streakOf_(p.days, ymd_(new Date()))));
  MailApp.sendEmail({ to: TEACHER_EMAIL, subject: '[Xem trước] ' + mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi' });
  try { SpreadsheetApp.getUi().alert('Đã gửi mail mẫu (của ' + p.name + ') vào hộp thư của bạn.'); } catch (err) {}
}

/* ------------------------------------------------------------------ */
/* Báo cáo tuần cho từng học viên (Chủ nhật 18h)                        */
/* ------------------------------------------------------------------ */
const BADGE_NAMES = { first: '🎓 Bài đầu tiên', l10: '📗 Chăm chỉ', l30: '📚 Mọt sách', book: '🏅 Xong một cuốn', s3: '🔥 Khởi động', s7: '🔥 Một tuần bền bỉ',
  s30: '🌟 Tháng không nghỉ', w20: '✍️ Nét chữ đầu tiên', w100: '🖌️ Thư pháp nhí', sp90: '🎤 Giọng chuẩn', t10: '💯 Điểm 10', g1: '🎮 Thích chơi',
  g200: '⚡ Phản xạ nhanh', lixi: '🧧 Lộc đầu năm', rp3: '🎭 Diễn viên nhí', srs100: '🧠 Trí nhớ vàng', q7: '📦 Thợ săn rương' };
const LEVEL_NAMES = ['Bánh bao nhỏ', 'Bánh bao mới hấp', 'Bánh bao nóng hổi', 'Bánh bao nhân thịt', 'Bánh bao trứng muối', 'Bánh bao xá xíu', 'Bánh bao hoàng kim', 'Bánh bao ngọc bích', 'Bánh bao kim cương', 'Bánh bao thần tốc'];
function weekMail_(p, today) {
  const weekAgo = ymd_(new Date(Date.parse(today + 'T12:00:00Z') - 7 * 86400000));
  const st = p.state && typeof p.state === 'object' ? p.state : {};
  const fun = st.fun || {};
  const days = p.days.filter(function (d) { return d > weekAgo && d <= today; }).length;
  if (!days) return null;
  const lessons = p.doneAt.filter(function (d) { return d > weekAgo && d <= today; }).length;
  const lv = levelOf_(st, p.doneCount);
  const badges = Object.keys(fun.badges || {}).filter(function (id) { return String(fun.badges[id]).slice(0, 10) > weekAgo && BADGE_NAMES[id]; }).map(function (id) { return BADGE_NAMES[id]; });
  const fm = (fun.miss && typeof fun.miss === 'object') ? fun.miss : {};
  const openMiss = Object.keys(fm).filter(function (k) { return Number(fm[k]) > 0; }).length;
  const esc = function (t) { return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const goal = p.testDue ? 'Làm Kiểm tra ' + p.testDue + ' (hạng 1 tháng được thưởng ' + PRIZE_TEXT + ')' : p.next ? 'Học xong Bài ' + p.next : 'Ôn lại sổ từ mỗi ngày';
  const stats = [['📅 Ngày học tuần này', days + '/7'], ['📘 Bài hoàn thành', lessons + ' bài (tổng ' + p.doneCount + '/' + TOTAL_LESSONS + ')'], ['🔥 Chuỗi ngày học', streakOf_(p.days, today) + ' ngày'],
    ['⭐ Cấp độ', 'Cấp ' + lv.n + ' · ' + LEVEL_NAMES[lv.n - 1] + ' (' + lv.xp + ' điểm)']];
  if (openMiss) stats.push(['📕 Sổ lỗi sai', openMiss + ' câu chờ làm lại']);
  const text = 'Chào ' + p.name + ',\n\nTuần này bạn đã học như sau:\n' + stats.map(function (s) { return '- ' + s[0] + ': ' + s[1]; }).join('\n') +
    (badges.length ? '\n- Huy hiệu mới: ' + badges.join(', ') : '') + '\n\nMục tiêu tuần tới: ' + goal + '\n\n' + SITE_URL + '\n\nBánh Bao & Riying Laoshi';
  const html = '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#2b1d18">' +
    '<h2 style="color:#c8322b;margin:0 0 4px">Báo cáo tuần của ' + esc(p.name) + '</h2><p style="color:#6e5b52;margin:0 0 14px">Tuần ' + fmtDay_(ymd_(new Date(Date.parse(today + 'T12:00:00Z') - 6 * 86400000))) + ' – ' + fmtDay_(today) + '</p>' +
    '<table style="border-collapse:collapse;width:100%">' + stats.map(function (s) { return '<tr><td style="padding:8px;border-bottom:1px solid #eee1cf">' + esc(s[0]) + '</td><td style="padding:8px;border-bottom:1px solid #eee1cf;text-align:right;font-weight:bold">' + esc(s[1]) + '</td></tr>'; }).join('') + '</table>' +
    (badges.length ? '<p style="background:#fff6e0;border-radius:12px;padding:12px 14px">🏅 Huy hiệu mới: <b>' + esc(badges.join(', ')) + '</b></p>' : '') +
    '<p style="background:#fdebe6;border-radius:12px;padding:14px 16px;color:#c8322b"><b>Mục tiêu tuần tới: ' + esc(goal) + '</b></p>' +
    '<p style="text-align:center;margin:22px 0"><a href="' + SITE_URL + '" style="background:#c8322b;color:#fff;text-decoration:none;padding:12px 26px;border-radius:10px;font-weight:bold">Vào học</a></p>' +
    '<p>Bánh Bao & Riying Laoshi</p><p style="font-size:12px;color:#a8958b">Trả lời mail này nếu muốn ngừng nhận báo cáo tuần.</p></div>';
  return { subject: '📊 ' + p.name + ' ơi, đây là tuần học của bạn', body: text, htmlBody: html };
}
function baoCaoHocVien() {
  const today = ymd_(new Date());
  var sent = 0;
  learners_().forEach(function (p) {
    if (p.expired || /ngừng nhắc|khong nhac|không nhắc|ngừng báo cáo/i.test(p.plan + ' ' + p.note)) return;
    if (MailApp.getRemainingDailyQuota() <= 15) return;
    const mail = weekMail_(p, today);
    if (!mail) return;
    try { MailApp.sendEmail({ to: p.email, subject: mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi', replyTo: TEACHER_EMAIL }); sent++; } catch (err) { /* bỏ qua */ }
  });
  return sent;
}
function xemTruocBaoCaoHocVien() {
  const today = ymd_(new Date());
  var mail = null, who = '';
  learners_().some(function (p) { mail = weekMail_(p, today); who = p.name; return !!mail; });
  if (!mail) { try { SpreadsheetApp.getUi().alert('Tuần này chưa có học viên nào vào học để làm mẫu.'); } catch (err) {} return; }
  MailApp.sendEmail({ to: TEACHER_EMAIL, subject: '[Xem trước] ' + mail.subject, body: mail.body, htmlBody: mail.htmlBody, name: 'Riying Laoshi' });
  try { SpreadsheetApp.getUi().alert('Đã gửi báo cáo mẫu (của ' + who + ') vào hộp thư của bạn.'); } catch (err) {}
}


/* ------------------------------------------------------------------ */
/* Bán tài liệu (trang tai-lieu.html)                                   */
/* ------------------------------------------------------------------ */
function shopSheet_() {
  const book = book_();
  var sheet = book.getSheetByName(SHOP_SHEET);
  if (!sheet) {
    sheet = book.insertSheet(SHOP_SHEET);
    sheet.getRange(1, 1, 1, SHOP_HEADERS.length).setValues([SHOP_HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function shopSecret_() {
  const props = PropertiesService.getScriptProperties();
  var secret = props.getProperty('SHOP_SECRET');
  if (!secret) { secret = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SHOP_SECRET', secret); }
  return secret;
}

function shopSign_(code) {
  const raw = Utilities.computeHmacSha256Signature(code, shopSecret_());
  return Utilities.base64EncodeWebSafe(raw).replace(/=+$/, '').slice(0, 24);
}

function shopItemIds_(text) {
  const ids = String(text || '').split(',').map(function (t) { return t.trim(); }).filter(String);
  if (ids.indexOf(SHOP_COMBO) >= 0) return Object.keys(SHOP_PRODUCTS);
  return ids.filter(function (id) { return SHOP_PRODUCTS[id] || SHOP_SINGLES[id]; });
}

function shopItemName_(id) {
  if (id === SHOP_COMBO) return 'Trọn bộ tài liệu';
  if (SHOP_PRODUCTS[id]) return SHOP_PRODUCTS[id].name;
  const pack = SHOP_PRODUCTS[String(id).split(':')[0]];
  return (pack ? pack.name + ' · ' : '') + SHOP_SINGLES[id].name + ' (file lẻ)';
}

// Người mua bấm "Tôi đã chuyển khoản" trên trang tai-lieu.html.
function order_(request) {
  const code = String(request.code || '').trim().toUpperCase();
  const name = String(request.name || '').trim().slice(0, 80);
  const email = cleanEmail_(request.email);
  const total = Math.max(0, Math.round(Number(request.total) || 0));
  const items = (Array.isArray(request.items) ? request.items : []).map(String)
    .filter(function (id) { return id === SHOP_COMBO || SHOP_PRODUCTS[id] || SHOP_SINGLES[id]; });
  if (!/^TL[A-Z0-9]{6}$/.test(code)) return { ok: false, reason: 'code' };
  if (!name) return { ok: false, reason: 'name' };
  if (!EMAIL_RE.test(email)) return { ok: false, reason: 'email' };
  if (!items.length || !total) return { ok: false, reason: 'items' };

  const cache = CacheService.getScriptCache();
  if (cache.get('order:' + code)) return { ok: true, repeated: true };
  if (cache.get('order-mail:' + email)) return { ok: false, reason: 'wait' };   // chống bấm liên tục

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = shopSheet_();
    const last = sheet.getLastRow();
    if (last > 1) {
      const codes = sheet.getRange(2, 2, last - 1, 1).getValues().map(function (r) { return String(r[0]); });
      if (codes.indexOf(code) >= 0) return { ok: true, repeated: true };
    }
    const names = items.map(shopItemName_);
    sheet.appendRow([new Date(), code, name, email, items.join(', '), total, false, '', '']);
    sheet.getRange(sheet.getLastRow(), 7).insertCheckboxes();
    cache.put('order:' + code, '1', 21600);
    cache.put('order-mail:' + email, '1', 60);

    const link = ScriptApp.getService().getUrl() + '?giao=' + encodeURIComponent(code) + '&k=' + shopSign_(code);
    const lines = [
      'Đơn tài liệu mới: ' + code,
      'Họ tên: ' + name,
      'Email nhận: ' + email,
      'Tài liệu: ' + names.join('; '),
      'Số tiền: ' + total.toLocaleString('vi-VN') + 'đ (nội dung chuyển khoản: ' + code + ')',
      '',
      'Kiểm tra tài khoản ngân hàng. Khi thấy tiền về đúng số tiền và đúng mã đơn, bấm link dưới để gửi tài liệu:',
      link,
      '',
      'Chưa thấy tiền thì đừng bấm. Có thể gửi sau ở Google Sheet: trang "' + SHOP_SHEET + '" → chọn dòng → menu E-Learning → Gửi tài liệu cho đơn đang chọn.'
    ];
    const html = lines.slice(0, 5).map(htmlEsc_).join('<br>') +
      '<p>Khi thấy tiền về <b>đúng ' + total.toLocaleString('vi-VN') + 'đ</b> và đúng nội dung <b>' + code + '</b>:</p>' +
      '<p><a href="' + link + '" style="display:inline-block;background:#c8322b;color:#fff;padding:12px 20px;border-radius:10px;text-decoration:none;font-weight:bold">GỬI TÀI LIỆU</a></p>' +
      '<p style="color:#6e5b52">Chưa thấy tiền thì đừng bấm. Có thể gửi sau trong Google Sheet: trang "' + SHOP_SHEET + '" → chọn dòng → menu E-Learning → Gửi tài liệu cho đơn đang chọn.</p>';
    MailApp.sendEmail({ to: TEACHER_EMAIL, subject: 'Đơn tài liệu ' + code + ' – ' + total.toLocaleString('vi-VN') + 'đ – ' + name, body: lines.join('\n'), htmlBody: html, replyTo: email });
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

function htmlEsc_(t) {
  return String(t).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; });
}

// Mở quyền xem thư mục cho người mua + gửi mail. Trả về thông báo cho cô.
function giaoTaiLieu_(row) {
  const sheet = shopSheet_();
  const v = sheet.getRange(row, 1, 1, SHOP_HEADERS.length).getValues()[0];
  const code = String(v[1]), name = String(v[2] || ''), email = cleanEmail_(v[3]);
  if (!EMAIL_RE.test(email)) return { ok: false, msg: 'Dòng ' + row + ': email không đúng.' };
  const ids = shopItemIds_(v[4]);
  if (!ids.length) return { ok: false, msg: 'Đơn ' + code + ': không có tài liệu nào hợp lệ.' };
  const done = [], failed = [], opened = {};
  ids.forEach(function (id) {
    const name = shopItemName_(id);
    try {
      if (SHOP_PRODUCTS[id]) {
        const folder = DriveApp.getFolderById(SHOP_PRODUCTS[id].folder);
        folder.addViewer(email);
        done.push({ name: name, links: [{ url: folder.getUrl() }] });
      } else {   // file lẻ: mở quyền từng file (đề + đáp án)
        const links = SHOP_SINGLES[id].files.map(function (fid) {
          const file = DriveApp.getFileById(fid);
          if (!opened[fid]) { file.addViewer(email); opened[fid] = true; }
          return { url: file.getUrl(), title: file.getName() };
        });
        done.push({ name: name, links: links });
      }
    } catch (err) {
      failed.push(name + ' (' + String((err && err.message) || err).slice(0, 120) + ')');
    }
  });
  if (done.length) {
    const html = '<p>Chào ' + htmlEsc_(name) + ',</p><p>Cô đã nhận chuyển khoản đơn <b>' + htmlEsc_(code) + '</b>. Tài liệu của em ở Google Drive dưới đây (đăng nhập bằng ' + htmlEsc_(email) + ' để mở):</p><ul>' +
      done.map(function (d) {
        if (d.links.length === 1 && !d.links[0].title) return '<li><a href="' + d.links[0].url + '">' + htmlEsc_(d.name) + '</a></li>';
        return '<li>' + htmlEsc_(d.name) + ': ' + d.links.map(function (l) { return '<a href="' + l.url + '">' + htmlEsc_(l.title) + '</a>'; }).join(', ') + '</li>';
      }).join('') +
      '</ul><p>File PDF in khổ A4. Đề nghe có file mp3 trong cùng thư mục. Em vui lòng không chia sẻ hay bán lại tài liệu.</p><p>Chúc em học tốt!<br>Cô Nguyễn Nhật Anh – Riying Laoshi</p>';
    const text = 'Chào ' + name + ',\nCô đã nhận chuyển khoản đơn ' + code + '. Tài liệu (đăng nhập bằng ' + email + ' để mở):\n' +
      done.map(function (d) { return '- ' + d.name + ': ' + d.links.map(function (l) { return l.url; }).join('  '); }).join('\n') + '\n\nCô Nguyễn Nhật Anh – Riying Laoshi';
    MailApp.sendEmail({ to: email, subject: 'Tài liệu Riying Laoshi – đơn ' + code, body: text, htmlBody: html, replyTo: TEACHER_EMAIL });
    sheet.getRange(row, 7, 1, 2).setValues([[failed.length === 0, new Date()]]);
  }
  if (failed.length) sheet.getRange(row, 9).setValue('Lỗi: ' + failed.join('; ').slice(0, 400));
  return {
    ok: failed.length === 0,
    msg: 'Đơn ' + code + ' (' + email + '): đã mở ' + done.length + '/' + ids.length + ' mục tài liệu và gửi mail.' +
      (failed.length ? ' Chưa mở được: ' + failed.join('; ') + '. Email không phải tài khoản Google thì cần nhờ người mua gửi email Gmail.' : '')
  };
}

function shopRowOf_(code) {
  const sheet = shopSheet_(), last = sheet.getLastRow();
  if (last < 2) return 0;
  const codes = sheet.getRange(2, 2, last - 1, 1).getValues();
  for (var i = codes.length - 1; i >= 0; i--) if (String(codes[i][0]).toUpperCase() === code) return i + 2;
  return 0;
}

// Nút "GỬI TÀI LIỆU" trong email báo đơn (chỉ ai có link có chữ ký đúng mới dùng được).
function giaoQuaLink_(codeParam, sig) {
  const code = String(codeParam || '').trim().toUpperCase();
  var msg;
  if (!/^TL[A-Z0-9]{6}$/.test(code) || String(sig || '') !== shopSign_(code)) {
    msg = 'Link không hợp lệ.';
  } else {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const row = shopRowOf_(code);
      if (!row) msg = 'Không tìm thấy đơn ' + code + '.';
      else if (shopSheet_().getRange(row, 7).getValue() === true) msg = 'Đơn ' + code + ' đã gửi tài liệu trước đó rồi.';
      else msg = giaoTaiLieu_(row).msg;
    } finally {
      lock.releaseLock();
    }
  }
  return HtmlService.createHtmlOutput('<meta name="viewport" content="width=device-width,initial-scale=1"><div style="font-family:system-ui,Arial;max-width:520px;margin:40px auto;padding:0 20px;font-size:17px;line-height:1.6"><h2 style="color:#c8322b">Riying Laoshi · Bán tài liệu</h2><p>' + htmlEsc_(msg) + '</p></div>').setTitle('Gửi tài liệu');
}

// Menu: gửi tài liệu cho các dòng đang chọn trong trang "Đơn tài liệu".
function guiTaiLieuDongDangChon() {
  const ui = SpreadsheetApp.getUi();
  const sheet = SpreadsheetApp.getActiveSheet();
  if (sheet.getName() !== SHOP_SHEET) { ui.alert('Mở trang "' + SHOP_SHEET + '" và chọn dòng đơn cần gửi.'); return; }
  const range = sheet.getActiveRange();
  const out = [];
  for (var r = Math.max(2, range.getRow()); r <= range.getLastRow(); r++) out.push(giaoTaiLieu_(r).msg);
  ui.alert(out.join('\n') || 'Chưa chọn dòng nào.');
}

// Chạy 1 lần để cấp quyền Google Drive (mở quyền xem thư mục cho người mua) và tạo trang "Đơn tài liệu".
function thuQuyenDrive() {
  shopSheet_();
  const names = Object.keys(SHOP_PRODUCTS).map(function (id) { return DriveApp.getFolderById(SHOP_PRODUCTS[id].folder).getName(); });
  Logger.log('Đã đọc được ' + names.length + ' thư mục: ' + names.join(' | '));
  try { SpreadsheetApp.getUi().alert('Đã cấp quyền Drive. Đọc được ' + names.length + ' thư mục tài liệu.'); } catch (err) { /* chạy từ trình soạn thảo */ }
}
