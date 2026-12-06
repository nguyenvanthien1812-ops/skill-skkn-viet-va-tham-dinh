# 🏛️ BỘ CÔNG CỤ & SKILL THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM (65 TIÊU CHÍ – CHUẨN 2026 v4.0)

Bộ công cụ kết hợp **Động cơ Pháp y Tài liệu, OCR Thị giác Ảnh & Kiểm toán Số liệu Offline bằng Python** với **Chuyên gia Phản biện AI trên Antigravity**, cập nhật đầy đủ hệ thống pháp lý hiệu lực đến cuối **2026** (`Nghị định 13/2012/NĐ-CP`, `Thông tư 18/2013/TT-BKHCN`, `Luật KHCN & ĐMST 93/2025/QH15`, `Nghị định 268/2025/NĐ-CP`, `Luật BVDLCN 91/2025/QH15`, `Nghị định 368/2026/NĐ-CP`, `Thông tư 25/2026/TT-BNV`, `Thông tư 67/2026/TT-BGDĐT`, `Thông tư 22/2019/TT-BGDĐT`, `Quyết định 2557/QĐ-BKHCN` và mô hình Chính quyền địa phương 2 cấp).

---

## 🚀 Cách 1: Chạy 1-Click ngoài màn hình (`THAM_DINH_SKKN.bat`)

1. Nhấp đúp vào tệp **`THAM_DINH_SKKN.bat`** tại thư mục gốc `d:\skill-quan-trong\`.
2. Chọn 1 trong 5 tác vụ:
   - `[1]` Thẩm định chi tiết **01 tệp** SKKN / Biện pháp (`.docx`, `.pdf` hoặc **PDF scan ảnh qua RapidOCR**)
   - `[2]` **Chấm hàng loạt cả THƯ MỤC** cho Hội đồng + **Ma trận trùng lặp chéo $N \times N$**
   - `[3]` **Máy tính Thống kê Thực nghiệm** ($\bar{X}$, $S$, $t$-test, $SMD$) cho SKKN cấp Tỉnh / NCKHSPƯD
   - `[4]` **Chuyển Công văn / Phiếu chấm riêng của Sở (`.docx`/`.pdf`)** sang biểu điểm JSON tự động
   - `[5]` Mở thư mục **3 Phôi mẫu SKKN & Đơn chuẩn 2026** (`templates/`)
3. Chọn chế độ xét (`Xã/Sở Chấm mù`, `Cấp cơ sở`, `GVDG TT 22/2019`, `Đa ngành`, hoặc `Cấp Tỉnh/Sở Loại A`) — có thể đính kèm thêm Phiếu chấm riêng của Sở (`.docx`/`.json`) ngay ở bước 3.
4. Nhận trọn bộ báo cáo đầu ra:
   - `Bien_ban_Tham_dinh_SKKN_<TenFile>.docx` (Biên bản & Phiếu chấm chuẩn Hội đồng)
   - `Dashboard_Tham_dinh_SKKN_<TenFile>.xlsx` (5 Sheet phân tích chi tiết)
   - `<TenFile>_CHU_THICH_COMMENT.docx` (**Bong bóng Comment nhận xét trực tiếp** tại từng đoạn/bảng lỗi, bảo toàn 100% MathType OLE)
   - `<TenFile>_CLEANED_FIXED.docx` (Auto-Fix chọn lọc: tẩy XML AI, tách run `**in đậm**` chính xác, dựng bảng Markdown, tô vàng `[Placeholder]`, cập nhật luật 2026, ẩn danh chấm mù và chuẩn hóa công thức sang **MathType OLE `Equation.DSMT4`**)
   - Khi chạy chấm hàng loạt (`--folder`): thêm `Bang_Tong_Hop_Hoi_Dong.xlsx` (Bảng xếp hạng + Ma trận trùng chéo $N \times N$ + Thống kê) và `Bien_ban_Tong_Hop_Hoi_Dong.docx`.

---

## 🤖 Cách 2: Thẩm định Chuyên sâu 2 Tầng ngay trên khung chat Antigravity

- **Thẩm định khớp Công văn / Phiếu chấm địa phương (hỗ trợ cả `.doc` cũ và PDF scan):**
  > *"Thẩm định file SKKN `\"D:\...\SKKN.docx\"` theo đúng quy định và biểu điểm trong `\"D:\...\Cong_van.pdf\"` và `\"D:\...\Phieu_cham.docx\"` (hoặc theo chuẩn `khanh_hoa_2026`). Xuất Biên bản Word, Dashboard Excel và bản Word có Comment nhận xét trực tiếp."*
- **Thẩm định Chấm mù cấp Sở & Tra cứu DOI trực tuyến:**
  > *"Thẩm định file SKKN `\"D:\...\SKKN.docx\"` ở chế độ chấm mù cấp Sở năm học 2026–2027, kiểm tra dấu đỏ/mặt học sinh trên ảnh, quét dấu vết AI và tra cứu xác minh tài liệu tham khảo online."*
- **Chấm hàng loạt Hội đồng + Ma trận trùng lặp chéo ($N \times N$):**
  > *"Chấm hàng loạt toàn bộ SKKN trong thư mục `\"D:\Hoi_dong_SKKN_2026\"` theo phiếu chấm `\"D:\...\Phieu_cham.docx\"`."*
- **Auto-Fix sạch dấu vết AI & Tư vấn nâng cấp Loại A (bảo toàn 100% MathType OLE):**
  > *"Rà soát toàn diện file `\"D:\...\SKKN.docx\"`, chỉ rõ lỗi đỏ/dấu vết AI, tự động làm sạch kỹ thuật bảo toàn 100% MathType OLE và hướng dẫn nâng cấp lên Loại A."*

---

## 📊 Tóm tắt 8 Nhóm – 65 Tiêu chí Vàng v4.0 (`A01` – `H06`)

| Nhóm | Nội dung kiểm định trọng tâm | Số tiêu chí |
|---|---|---|
| **A** | Pháp lý Sơ khảo, Bảo mật Chấm mù (Văn bản/Bảng/Metadata/OCR ảnh & Dấu đỏ), Đồng tác giả & Bảo vệ Dữ liệu/Mặt HS (`91/2025/QH15`) | 8 (`A01–A08`) |
| **B** | Thể thức A4, Times New Roman, Đề mục không nhảy bậc, Bảng biểu & MathType OLE (`Equation.DSMT4`) | 7 (`B01–B07`) |
| **C** | Trục Xương sống Logic, Cân đối Dung lượng & Số lượng biện pháp (`3–5` biện pháp) | 7 (`C01–C07`) |
| **D** | Tính Mới & Sáng tạo theo Điều 4 NĐ 13/2012 (Quy trình từng bước, Phân hóa) | 6 (`D01–D06`) |
| **E** | Chuẩn GDPT 2018, Danh pháp IUPAC, Thời lượng tiết, Luật 2025–2026 & Chính quyền 2 cấp | 7 (`E01–E07`) |
| **F** | Kiểm toán Toán học Bảng (`.docx` & `.pdf`), GRIM test, Delta % Trước–Sau, Đối chứng, Kiểm toán $t$-test/$SMD$ & Link sống | 9 (`F01–F09`) |
| **G** | Pháp y 7 nhóm Ký hiệu AI, Mã nền XML, Mỏ neo phân nhánh, Đối chiếu TLTK (offline & Crossref/OpenAlex), Trùng chéo Hội đồng & Khớp khối lớp | 15 (`G01–G15`) |
| **H** | Khả năng Nhân rộng, Kiến nghị đúng tuyến Chính quyền 2 cấp & Câu hỏi Vấn đáp Hội đồng | 6 (`H01–H06`) |

---

## 🔐 Bản Quyền Theo Mã Máy & Tự Động Cập Nhật Qua GitHub Public

- **Kho cập nhật chính thức (Public):** https://github.com/nguyenvanthien1812-ops/skill-skkn-viet-va-tham-dinh
- **Kích hoạt lần đầu (3 bước):** Chạy `CAI_DAT_TU_DONG.bat` -> chạy `LAY_MA_MAY.bat` lấy mã máy gửi Tác giả -> chạy `KICH_HOAT_BAN_QUYEN.bat` dán Key -> chạy `NAP_TAT_CA_VAO_ANTIGRAVITY.bat`.
- **Cập nhật về sau (1-Click hoặc 1 câu nói):** Nhấp đúp **`CAP_NHAT_TU_DONG.bat`** hoặc nhắn ngay trong Antigravity: **`"Cập nhật cho tôi tính năng từ repo https://github.com/nguyenvanthien1812-ops/skill-skkn-viet-va-tham-dinh"`** (tự tải bản mới, giữ nguyên `license.key` và tự đồng bộ lại; vẫn khóa RSA chặt chẽ theo mã máy).
