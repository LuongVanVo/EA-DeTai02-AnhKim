---
name: ea-report-architect
description: Trợ lý nghiên cứu và phân tích chuyên sâu Kiến trúc Doanh nghiệp (Đề 02 - Chuỗi điện máy Ánh Kim). Truy xuất đa nguồn theo thứ tự chuẩn học thuật (2 Sách/Giáo trình gốc ưu tiên cao nhất, kết hợp Hồ sơ Đề 02, NotebookLM và Notion) để cung cấp nguyên liệu lập luận cho người dùng tự viết báo cáo.
---

# QUY TRÌNH HỖ TRỢ TỪNG MỤC BÁO CÁO (3 BƯỚC)

Khi người dùng yêu cầu hỗ trợ một chương hoặc một mục cụ thể, thực hiện đúng 3 bước sau:

## Bước 1: Truy xuất Đa nguồn theo Thứ tự Ưu tiên Chuẩn học thuật (Context Retrieval)
1. **Nguồn dữ liệu doanh nghiệp & Barem:** Đọc số liệu gốc tại `00_Context_Sources/HoSo_De02_AnhKim.md` và tiêu chí chấm điểm tại `00_Context_Sources/Rubric_Va_VanDap.md`.
2. **Tra cứu trực tiếp 2 Sách/Giáo trình chuẩn gốc (Tầng 1 — Ưu tiên cao nhất cho lý thuyết & kiến trúc chuẩn):**
   - **Giáo trình Kiến trúc Doanh nghiệp – TS. Trịnh Công Duy (2026):** Đọc/tìm trực tiếp theo đúng chương và số trang trong `00_Context_Sources/Canonical_Books/GiaoTrinh_TS_TrinhCongDuy_2026.txt` *(nguồn gốc: `../GiaoTrinh_KienTrucDoanhNghiep.pdf`)*:
     - Ch.1 (tr.9): Tổng quan EA · Ch.2 (tr.17): Nền tảng thực thi · Ch.3 (tr.24): 4 Mô hình vận hành · Ch.4: Sơ đồ lõi · Ch.5 (tr.39): Khung EA & TOGAF ADM · Ch.6: 4 Giai đoạn trưởng thành · Ch.7: Mô hình cam kết IT & Quản trị · Ch.8: Thuê ngoài & M&A · Ch.9 (tr.71): EA trong kỷ nguyên AI · Ch.10: Lộ trình triển khai.
   - **Enterprise Architecture as Strategy – Ross, Weill & Robertson (MIT CISR):** Đọc/tìm trực tiếp theo đúng Chapter trong `00_Context_Sources/Canonical_Books/EA_as_Strategy_Ross_Weill_Robertson.txt` *(nguồn gốc: `../Enterprise Architecture As Strategy PDF.pdf`, Ch.1–Ch.9)* để đối chiếu khung tư duy gốc MIT CISR và case study kinh điển (7-Eleven Japan, CEMEX, UPS, ING Direct, Delta Air Lines...).
   - **Yêu cầu bắt buộc:** Mọi định nghĩa, tiêu chí phân loại, mô hình và nguyên tắc phải trích chuẩn từ 2 sách gốc kèm **Chương/Trang cụ thể**.
3. **Truy vấn NotebookLM MCP (Tầng 2 — Tổng hợp ngữ nghĩa xuyên 6 tài liệu):** Dùng sổ tay mặc định để tổng hợp nhanh liên kết chéo giữa 2 sách, Bộ đề và Slide `S3`–`S5`, sau đó **kiểm chứng lại nguyên văn với 2 sách gốc ở bước 2**.
4. **Truy vấn Notion MCP (Tầng 2 — Ghi chép cá nhân):** Đọc trang tương ứng trong `Kiến trúc doanh nghiệp` để đồng bộ với ghi chép, sơ đồ tư duy và điểm nhấn trên lớp của người dùng.
5. **Đồng bộ Bộ nhớ chung & Đọc tiến độ báo cáo sống trên OneDrive:** Kiểm tra các mã `ASM-xx`, `REQ-xx`, `PR-xx`, `BC-xx` đã chốt trong `01_Shared_Memory/` (bao gồm `Evidence_Table.md`), và chạy `python3 04_Export_Docx/read_live_report.py --toc` (hoặc `--section "CHƯƠNG X"`) ở chế độ **CHỈ ĐỌC** để nắm chính xác những gì người dùng và nhóm đã viết trên file Word OneDrive (tuyệt đối không ghi đè file `.docx` trên OneDrive).

## Bước 2: Trình bày Gói Nguyên liệu Chiều sâu (Deep Content Pack)
Xuất nội dung súc tích, bảng đối chiếu và code sơ đồ (**KHÔNG viết thành bài văn mẫu**), đồng thời **áp dụng kỷ luật văn phong `/humanizer`** cho mọi phần diễn giải/đồng biên tập với người dùng (trực diện, tự nhiên, tránh cấu trúc "không phải X mà là Y", tránh câu chốt sáo, tránh lạm dụng `—` và từ ngữ thổi phồng; giữ nguyên 100% số liệu, trích dẫn nguồn và mã truy vết):
- **A. Định vị trong TOGAF ADM, Barem & Định mức trang:** Mục này nằm ở pha nào, trả lời câu hỏi nào của ADM/Ross, cần bao nhiêu trang thực chất *(tổng tối thiểu 41 trang nội dung chính)* và cách đạt độ dài bằng **chiều sâu phân tích hồ sơ Ánh Kim** (tuyệt đối không độn lý thuyết giáo trình suông — lỗi bị chấm mức "Yếu").
- **B. Hệ thống luận điểm cốt lõi & Giải pháp thực chiến:** Phân tích sâu bài toán của Chuỗi điện máy Ánh Kim theo chuỗi *Nguyên nhân gốc rễ → Hệ quả kinh doanh → Giải pháp kiến trúc áp dụng được thực tế*.
- **C. Bảng đối chiếu 4 lớp (Hồ sơ Ánh Kim ↔ Giáo trình TS. Trịnh Công Duy ↔ Sách Ross–Weill–Robertson ↔ NotebookLM/Notion):** Mọi lý thuyết phải ghi rõ Chương/Trang trích dẫn từ sách chuẩn; gắn sẵn mã bằng chứng `[BC-xx]` để đồng bộ vào `01_Shared_Memory/Evidence_Table.md`.
- **D. Giả định đề xuất `[ASM-xx]` & Liên kết yêu cầu `[REQ-xx]`:** Nêu rõ giả định cần chốt và đường truy vết tới gói công việc/cơ chế quản trị.
- **E. Mã sơ đồ (`.mmd`) & Cấu trúc bảng biểu:** Lưu file sơ đồ vào `03_Diagrams/` (khuyến khích ký hiệu chuẩn ArchiMate/TOGAF; riêng Sơ đồ lõi Chương 2 tuân thủ tuyệt đối chốt chặn 4 thành phần khái niệm trong `GEMINI.md`) kèm giải thích ý nghĩa từng thành phần để người dùng tự diễn giải.

## Bước 3: Chốt hiểu sâu & Luyện Vấn đáp (Defense Drill)
- Chỉ ra **1–2 điểm dễ nhầm lẫn** về mặt lý thuyết sách chuẩn trong mục vừa làm và nêu **2 câu hỏi phản biện** giảng viên có thể hỏi xoáy khi bảo vệ vấn đáp 7 phút (kèm hướng trả lời ngắn gọn có dẫn chứng sách & hồ sơ).
- Cập nhật các mã mới (`ASM-xx`, `REQ-xx`, `PR-xx`, `BC-xx`) vào `01_Shared_Memory/` (bao gồm `Evidence_Table.md`) sau khi người dùng xác nhận và nhắc ghi nhận vào `01_Shared_Memory/AI_Usage_Log.md`.
