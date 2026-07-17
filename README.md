# 🚀 Tool Crawl Muaban.net

## ⚙️ Yêu cầu hệ thống

- Đã cài **[Node.js](https://nodejs.org/)** (nên dùng bản LTS)
- Hệ điều hành: Windows 10/11 hoặc macOS
- Kết nối mạng ổn định lần đầu chạy

## 📁 Bước 1: Giải nén
Giải nén file `.zip` ra một thư mục bất kỳ, ví dụ Desktop hoặc Documents.

---

## 🖱️ Bước 2: Chạy lần đầu
Chạy file `run.bat` (Windows) hoặc terminal `node index.js` (macOS).

> ✅ Lần đầu chạy sẽ:
> - Tự động cài Node packages
> - Sau đó chạy tool (chạy nền, không hiện browser)

---

## 💻 Bước 3: Lần sau chỉ cần chạy
Sau khi đã cài xong, những lần sau chỉ cần mở lại file `run.bat` hoặc chạy `node index.js`.

---

## 💻 Bước 4: Mở file Excel
Sau khi chạy xong sẽ có file `nhatot.xlsx` được xuất ra.

---

## 🔧 Cách đổi link để quét
Mở file `urls.js` bằng notepad rồi thay đổi URL trong đó.

---

## 📋 Điều kiện lọc tin

### Lọc trên trang danh sách:
- **Ngày đăng**: Chỉ lấy bài hôm nay hoặc hôm qua
- **Quận/Huyện Hà Nội**: Cầu Giấy, Đống Đa, Ba Đình, Bắc Từ Liêm, Nam Từ Liêm, Tây Hồ, Hoàng Mai, Hai Bà Trưng, Thanh Xuân, Hà Đông, Hoàn Kiếm

### Lọc khi vào chi tiết bài viết:
- **Bỏ qua bài có "Khách hàng thân thiết"**: Nếu tác giả có badge này → bỏ
- **Không có "Trang cá nhân"**: Lấy bài
- **Có "Trang cá nhân"**: Click vào xem, nếu người đó đăng ≤ 3 bài thì lấy, > 3 bài thì bỏ

---
