# HỒ SƠ TÌNH HUỐNG GỐC — ĐỀ 2: CHUỖI ĐIỆN MÁY ÁNH KIM

> **Nguồn trích xuất nguyên văn 100%:** `Bo_de_tai_tinh_huong_Kien_truc_doanh_nghiep.pdf` (Trang 8–9) — Học phần: *Kiến trúc doanh nghiệp* — Giảng viên biên soạn: **TS. Trịnh Công Duy**.  
> **Quy tắc dự án:** Đây là nguồn sự thật gốc (Single Source of Truth) về số liệu và sự kiện doanh nghiệp. **Tuyệt đối không sửa đổi số liệu gốc**; mọi chi tiết hồ sơ không nêu phải được gắn nhãn `[GIẢ ĐỊNH - ASM-xx]` và ghi nhận vào `01_Shared_Memory/Assumptions_Register.md`.

---

## ĐỀ 2: Chuỗi điện máy Ánh Kim

**Nhóm số:** ……… **Thành viên:** ……………………………………………………

### 1. Tổng quan
Chuỗi bán lẻ điện máy, điện thoại với **135 cửa hàng**, doanh thu khoảng **9.000 tỷ đồng/năm**, **3.800 nhân viên**. Phát triển từ **40 cửa hàng miền Nam**, sau đó mua lại hai chuỗi nhỏ ở **miền Bắc (2022, 55 cửa hàng)** và **miền Trung (2024, 40 cửa hàng)**. Ba miền hiện vẫn vận hành như ba công ty.

### 2. Chiến lược
Mở thêm **60 cửa hàng trong 3 năm** theo một **mô hình cửa hàng chuẩn**; cạnh tranh bằng **giá** và **giao hàng trong 2 giờ**. Ban giám đốc muốn **“mở cửa hàng mới trong 30 ngày”**, hiện mất khoảng **90 ngày**.

### 3. Tổ chức và điều hành IT
- **Không có CIO**; phòng IT **25 người** trực thuộc **Kế toán trưởng**, chủ yếu hỗ trợ máy tính và mạng.
- Mỗi **giám đốc miền** tự quyết định mua phần mềm **dưới 500 triệu đồng**.
- **Không có phương pháp quản lý dự án chung**; dự án do nhà cung cấp tự quản lý.

### 4. Danh mục hệ thống chính

| Hệ thống | Phạm vi | Ghi chú |
| :--- | :--- | :--- |
| Phần mềm bán hàng (POS) X | Miền Nam | Tự viết từ 2015 |
| POS Y | Miền Bắc | Giữ nguyên sau mua lại |
| POS Z (đám mây) | Miền Trung | Giữ nguyên sau mua lại |
| Phần mềm kế toán | Toàn công ty | Số liệu ba miền gộp bằng Excel cuối tháng |
| Quản lý kho | Mỗi miền một file Excel dùng chung | Mã hàng ba miền khác nhau |
| Website + app bán hàng | Toàn công ty | Chỉ hiển thị tồn kho miền Nam |

### 5. Ngân sách và dự án
Chi IT khoảng **0,3% doanh thu**. Phòng Marketing đang thử nghiệm **hệ thống AI gợi ý sản phẩm trên app**, dùng dữ liệu miền Nam. Tổng Giám đốc cân nhắc **mua một hệ ERP bán lẻ trọn gói cho cả ba miền**.

### 6. Trích đoạn phỏng vấn (giả định)
- **Giám đốc miền Bắc:** *“Quy trình đổi trả của chúng tôi tốt hơn miền Nam, sao phải theo họ?”*
- **Trưởng phòng IT:** *“Mỗi lần mở cửa hàng, tôi phải cài đặt thủ công gần một tuần.”*
- **Khách hàng (khảo sát):** *“App báo hết hàng, đến cửa hàng Hà Nội thì vẫn còn.”*

### 7. Số liệu hoạt động năm 2025 (giả định)

| Chỉ tiêu | Giá trị |
| :--- | :--- |
| Doanh thu theo miền | Nam 5.100 · Bắc 2.600 · Trung 1.300 tỷ đồng |
| Mã hàng thực tế / mã trong 3 hệ thống | 18.000 / khoảng 41.000 |
| Giá trị tồn kho / vòng quay tồn kho | 1.450 tỷ đồng / 6,2 lần/năm (đối thủ: 9) |
| Số đơn mỗi năm / tỷ lệ đơn trực tuyến | 1,9 triệu / 14% |
| Đơn trực tuyến bị hủy vì báo sai tồn kho | 11% |
| Tỷ lệ giao đúng cam kết 2 giờ | 58% |
| Chi IT / nhân sự IT | 27 tỷ đồng / 25 người |
| Thời gian mở cửa hàng mới / phần dành cho IT | 90 ngày / 21 ngày |

### 8. Quy trình trọng tâm
Khi khách đặt hàng trên app, nhân viên gọi điện kiểm tra kho từng cửa hàng, rồi lập phiếu chuyển kho bằng giấy; trung bình mất **47 phút** để xác nhận một đơn. Mở cửa hàng mới gồm **12 đầu việc của 4 phòng ban**, không có danh mục kiểm tra chung.

### 9. Yêu cầu kiến trúc đặc thù
1. **Sơ bộ:** nguyên tắc *“một mã hàng, một số tồn kho trên toàn quốc”*; điều chỉnh ADM cho doanh nghiệp chưa có CIO.
2. **Pha B:** thiết kế *“mô hình cửa hàng chuẩn”* (bán hàng, đổi trả, nhập hàng, chuyển kho) trên cơ sở so sánh quy trình 3 miền.
3. **Pha C:** danh mục hàng hóa dùng chung, kế hoạch ánh xạ **41.000 mã về 18.000 mã**; kiến trúc tồn kho theo thời gian thực cho app.
4. **Pha D:** *“gói cài đặt cửa hàng”* tiêu chuẩn (POS, mạng, thiết bị, tài khoản) để mở cửa hàng trong **30 ngày**.
5. **Pha E–F:** lập luận nên thống nhất POS và danh mục hàng trước hay mua ERP trước; lộ trình hợp nhất 3 miền.
6. **Pha G:** cơ cấu điều hành IT tối thiểu: người chịu trách nhiệm kiến trúc, ngưỡng phê duyệt mua phần mềm, phương pháp dự án chung.

### 10. Câu hỏi riêng (Bắt buộc trả lời)
1. Nên chuẩn hóa quy trình cửa hàng theo miền nào, hay thiết kế mới? Làm sao để các giám đốc miền chấp nhận?
2. Mua ngay ERP trọn gói cho cả ba miền có phải là bước đi đúng? Nếu chưa, nên làm gì trước?
