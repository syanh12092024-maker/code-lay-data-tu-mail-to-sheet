# 📧 GetYourGuide Booking Email → Google Sheet

Tự động trích xuất thông tin booking từ email GetYourGuide và nhập vào Google Sheet.

## ✨ Tính năng

- 🔄 **Tự động quét** email mới từ GetYourGuide mỗi 1 phút
- 📊 **Trích xuất**: Ngày đi, Tên tour, Tên khách, SĐT, Email, Điểm đón, Giá, Reference, Số khách
- 🚫 **Chống trùng** dựa trên Reference number
- 🏷️ **Gắn label** `GYG-Processed` cho email đã xử lý
- 📜 **Backfill** email cũ khi cần
- 📧 **Menu** tùy chỉnh ngay trong Google Sheet

## 📋 Cấu trúc Sheet

| Cột | Nội dung | Ví dụ |
|-----|----------|-------|
| A | Ngày đi | May 16, 2026 12:30 PM |
| B | Tên tour | Hanoi: Highlights, Secret Spots & Train St by Military Jeep |
| C | Tên khách | Tim Lyons |
| D | SĐT | +61412083529 |
| E | Email | customer-xxx@reply.getyourguide.com |
| F | Điểm đón | (từ email) |
| G | Giá | (từ email) |
| H | Reference | GYG6H8BB8GXK |
| I | Số khách | 2 x Adults |
| J | Ngày nhận mail | 03/05/2026 12:43 |
| K | Trạng thái | Mới |

## 🚀 Hướng dẫn cài đặt

### Bước 1: Tạo Google Sheet
1. Vào [Google Sheets](https://sheets.google.com) → Tạo bảng tính mới

### Bước 2: Mở Apps Script
1. Trong Google Sheet, vào menu **Tiện ích → Apps Script**

### Bước 3: Paste code
1. Xóa code mặc định (`function myFunction(){}`)
2. Copy toàn bộ nội dung file `Code.gs` và paste vào
3. Nhấn **Ctrl+S** để lưu

### Bước 4: Chạy Setup
1. Chọn hàm `setup` trong dropdown
2. Nhấn **▶ Run**
3. Cấp quyền khi được hỏi:
   - Click **"Review permissions"**
   - Chọn tài khoản Gmail của bạn
   - Click **"Advanced"** → **"Go to project (unsafe)"**
   - Click **"Allow"**

### ✅ Xong!
Script sẽ tự động quét email mới mỗi 1 phút và nhập vào Sheet.

## 📧 Menu tùy chỉnh

Sau khi setup, mỗi lần mở Sheet sẽ có menu **📧 GetYourGuide**:

| Menu | Chức năng |
|------|-----------|
| 🚀 Setup | Chạy setup lần đầu |
| 🔄 Xử lý email mới | Quét & nhập email booking mới |
| 📜 Backfill email cũ | Xử lý lại tất cả email cũ |
| ⏰ Bật trigger tự động | Bật quét mỗi 1 phút |
| ⏹️ Tắt trigger tự động | Tắt quét tự động |
| 📊 Thống kê | Xem thống kê booking |

## 🔧 Debug

- Chạy `testParseLatestEmail` để xem kết quả parse email mới nhất
- Chạy `debugLatestEmailHtml` để xem raw HTML email (ghi vào sheet "Debug")
- Xem log tại **Apps Script → Executions**

## 📝 License

MIT
