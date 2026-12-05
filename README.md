# Bộ Skill Viết & Thẩm Định Sáng Kiến Kinh Nghiệm (Chuẩn 2026 – Đa Sở Địa Phương)

Kho mã nguồn riêng tư (Private) gộp đồng bộ 2 bộ skill kèm tài liệu hướng dẫn và trọn bộ câu lệnh sử dụng dành cho giáo viên:

1. **`.agents/skills/viet-sang-kien-kinh-nghiem/`** — Chuyên gia viết Sáng kiến kinh nghiệm (SKKN) & Báo cáo Biện pháp Giáo viên dạy giỏi đạt Loại A / Xuất sắc:
   - Văn phong tự nhiên 100% như giáo viên đứng lớp thật viết (`0% mùi AI`, cài đủ 4 mỏ neo thực chứng SGK/đạo cụ/lỗi sai/vết xước thử nghiệm).
   - Tự động khớp chuẩn mọi Sở GD&ĐT / UBND Xã-Phường qua cờ `--guide-doc` (đọc cả file `.docx`, `.doc` cũ và PDF scan OCR) + preset sẵn có `khanh_hoa_2026` (Bìa chính 5 mục + Bìa phụ + Mẫu 04 đầu quyển `30–10–20–30–10` + Đề cương 7 dòng + 7 mục `A. MỞ ĐẦU` + 4 Chương + giãn dòng đơn `6pt` + bộ Mẫu 05–06–07).
   - 100% công thức Toán/Lý/Hóa/KHTN xuất ra dạng **MathType OLE (`Equation.DSMT4`)** qua Local Engine Offline, Mục lục tự động đồng bộ lại số trang PDF **sau** bước MathType OLE, Sổ điểm Excel sống khớp kiểm định GRIM, `t-test` (`p < 0,05`), `SMD` và bộ 5 hồ sơ pháp lý kèm QR.

2. **`.agents/skills/tham-dinh-sang-kien-kinh-nghiem/`** — Chuyên gia Thẩm định & Pháp y SKKN **65 Tiêu chí Vàng v4.0 (`A01–H06`)**:
   - Cập nhật đầy đủ khung pháp lý hiệu lực đến cuối 2026 (`Luật KH,CN&ĐMST 93/2025/QH15`, `Nghị định 268/2025/NĐ-CP`, `Nghị định 13/2012/NĐ-CP`, `Thông tư 18/2013/TT-BKHCN`, `Nghị định 368/2026/NĐ-CP`, `Thông tư 25/2026/TT-BNV`, `Thông tư 67/2026/TT-BGDĐT`, `Luật BVDLCN 91/2025/QH15`, `Quyết định 2557/QĐ-BKHCN`, `Thông tư 02/2025/TT-BGDĐT`, `Quyết định 3439/QĐ-BGDĐT`, Chính quyền 2 cấp).
   - Hỗ trợ đọc `.docx`, `.doc` cũ và PDF scan OCR (`RapidOCR`), OpenCV quét dấu đỏ/mặt học sinh trên ảnh minh chứng, kiểm toán toán học bảng số liệu GRIM/`t-test`/`SMD`, đối chiếu TLTK & tra cứu DOI thật qua Crossref/OpenAlex, bắt lỗi lệch khối lớp & mã lớp cụ thể (`G15`), chấm hàng loạt Hội đồng + Ma trận trùng lặp chéo (`N x N`), xuất Biên bản Word + Dashboard 5-Sheet Excel + bản Comment trực tiếp + Auto-Fix bảo toàn 100% MathType OLE.

---

## Tài liệu hướng dẫn & Khởi chạy nhanh

- **File Word hướng dẫn đầy đủ cho giáo viên:** [`HUONG_DAN_SU_DUNG_SKILL_VIET_VA_THAM_DINH_SKKN_2026.docx`](./HUONG_DAN_SU_DUNG_SKILL_VIET_VA_THAM_DINH_SKKN_2026.docx)
- **Tài liệu chi tiết từng skill:** [`README_VIET_SKKN.md`](./README_VIET_SKKN.md) | [`README_THAM_DINH_SKKN.md`](./README_THAM_DINH_SKKN.md)
- **Chạy 1-Click ngoài màn hình Windows:** [`VIET_SKKN.bat`](./VIET_SKKN.bat) | [`THAM_DINH_SKKN.bat`](./THAM_DINH_SKKN.bat)

---

## Tổng hợp câu lệnh cho giáo viên trong Antigravity

### A. Lệnh Viết SKKN
- **Mở đầu siêu ngắn:** `"Tôi muốn viết sáng kiến kinh nghiệm"`
- **Khớp chuẩn Công văn / Phiếu chấm mọi địa phương:**
  > *"Viết cho tôi SKKN môn [Toán 8 – KNTT], đề tài [...], thực nghiệm lớp [8A1 – 40 HS], đối chứng [8A2 – 40 HS] tại [Trường ..., Xã/Phường ..., Tỉnh ...], tác giả [...], chức danh [...]. Làm đúng 100% theo quy định trong 2 file hướng dẫn: `"D:\...\Cong_van.pdf"` và `"D:\...\Phieu_cham.docx"`."*
- **Chuẩn Khánh Hòa / Vạn Ninh 2026 (`khanh_hoa_2026`):**
  > *"Viết cho tôi SKKN theo chuẩn khanh_hoa_2026 (dàn ý 1395 Chính quyền 2 cấp, giãn dòng đơn 6pt, đủ Bìa chính + Bìa phụ + Mẫu 04 + Mẫu 05-06-07, thang Phụ lục 3 2026) môn [...], đề tài [...], lớp thực nghiệm [...], đối chứng [...], tác giả [...]."*

### B. Lệnh Thẩm định & Nâng cấp SKKN
- **Thẩm định theo Công văn / Phiếu chấm Sở hoặc UBND Xã:**
  > *"Thẩm định file SKKN `"D:\...\SKKN.docx"` theo đúng quy định và biểu điểm trong `"D:\...\Cong_van.pdf"` và `"D:\...\Phieu_cham.docx"`. Xuất Biên bản Word, Dashboard Excel và bản Word Comment."*
- **Thẩm định Chấm mù cấp Sở + Quét ảnh + Tra DOI online:**
  > *"Thẩm định file SKKN `"D:\...\SKKN.docx"` ở chế độ chấm mù cấp Sở năm học 2026–2027, kiểm tra dấu đỏ/mặt học sinh trên ảnh, quét dấu vết AI và tra cứu TLTK online."*
- **Chấm hàng loạt Hội đồng + Ma trận trùng chéo:**
  > *"Chấm hàng loạt toàn bộ SKKN trong thư mục `"D:\Hoi_dong_SKKN_2026"` theo phiếu chấm `"D:\...\Phieu_cham.docx"`."*
- **Auto-Fix sạch AI & Nâng cấp Loại A (bảo toàn 100% MathType OLE):**
  > *"Rà soát toàn diện file `"D:\...\SKKN.docx"`, chỉ rõ lỗi đỏ/AI, tự động làm sạch kỹ thuật bảo toàn 100% MathType OLE và hướng dẫn nâng cấp lên Loại A."*
