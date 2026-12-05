# Từ Điển Dấu Hiệu AI, Pháp Y XML & Kỹ Thuật "Thực Chứng Hóa" SKKN

Tài liệu tham chiếu chuyên sâu dùng để nhận diện văn bản do AI sinh tự động trong SKKN và hướng dẫn tác giả chuyển hóa thành sáng kiến thực chất có chiều sâu sư phạm.

---

## 1. Bảng Dấu vết Ký hiệu & Mã nền XML của các Công cụ AI Phổ biến

| Nhóm dấu vết | Mẫu nhận diện cụ thể | Nguồn phát sinh điển hình |
|---|---|---|
| **Markdown thô** | `**text**`, `__text__`, `### Tiêu đề`, `---`, `` `code` ``, bảng `\| A \| B \|` | Copy dạng văn bản thuần từ ChatGPT, Claude, DeepSeek, Gemini |
| **LaTeX / Toán thô** | `\(...\)`, `\[...\]`, `$$...$$`, `\frac{}{}`, `\sqrt{}`, `\rightarrow`, `->`, `=>` | AI xuất công thức Toán/Lý/Hóa chưa chuyển sang MathType OLE |
| **Emoji trang trí** | `📌`, `💡`, `✅`, `❌`, `🎯`, `🚀`, `📊`, `🔍`, `👉`, `📝`, `✨`, `🌟`, `⚠️`, `🔹`, `🔸`, `➤` | Prompt *"viết chi tiết, sinh động"* trên ChatGPT / Gemini |
| **Trích dẫn AI** | `【4:0†file.docx】`, `【1†source】`, `?utm_source=chatgpt.com`, `[1][2]` mồ côi | ChatGPT File Search, ChatGPT Web Search, Perplexity, Copilot |
| **Placeholder sót** | `[Tên trường]`, `[Lớp]`, `[Năm học]`, `[Điền số liệu...]`, `[Chèn hình ảnh...]` | AI tạo khung mẫu, người nộp quên điền trước khi in |
| **Thoại Chatbot** | *"Dưới đây là..."*, *"Chắc chắn rồi!"*, *"Hy vọng nội dung trên giúp ích..."*, *"Bạn có muốn tôi..."* | Copy thừa dòng mở đầu/kết thúc của cửa sổ chat |
| **Unicode & Dấu câu** | Em-dash dính chữ `từ—từ` (`U+2014`), Zero-Width (`U+200B`, `U+200C`, `U+200D`, `U+FEFF`, `U+202F`) | Thói quen dấu câu tiếng Anh của LLM & clipboard trình duyệt |
| **Mã màu & Font XML** | Màu chữ `#0D0D0D`, `#1F1F1F`, `#374151`, `#202124`; nền `#F7F7F8`, `#ECECEC`, `#F0F4F9`; font `Segoe UI`, `Inter`, `Roboto`, `Segoe UI Emoji` | Ctrl+C / Ctrl+V trực tiếp từ giao diện nền sáng của ChatGPT, Gemini, Claude vào Word |

---

## 2. Danh mục Cụm từ "Cửa miệng" (Boilerplate Clichés) của LLM Tiếng Việt trong SKKN

Khi mật độ các cụm từ dưới đây vượt quá `4–5 lần / 1.000 từ` kèm theo thiếu ví dụ lớp học thực tế, nguy cơ văn bản do AI viết thay là rất cao:

1. **Mở đầu vĩ mô sáo rỗng:**
   - *"Trong bối cảnh đổi mới căn bản, toàn diện giáo dục và đào tạo hiện nay..."*
   - *"Trong kỷ nguyên số / thời đại cách mạng công nghiệp 4.0 bùng nổ..."*
   - *"Không thể phủ nhận rằng..."*, *"Đóng vai trò vô cùng then chốt / cốt lõi..."*
2. **Liên từ nối câu máy móc lặp dày đặc:**
   - *"Không chỉ... mà còn..."* (lặp lại ở hầu hết các đoạn đánh giá ý nghĩa)
   - *"Hơn nữa,"*, *"Thêm vào đó,"*, *"Mặt khác,"*, *"Bên cạnh đó,"*, *"Tóm lại,"*, *"Nhìn chung,"*
3. **Từ ngữ tán dương cường điệu:**
   - *"Chìa khóa vàng"*, *"Bước đột phá mạnh mẽ"*, *"Mở ra một chân trời mới"*, *"Tối ưu hóa trải nghiệm học tập"*, *"Đánh thức tiềm năng ẩn giấu"*, *"Lan tỏa nguồn cảm hứng bất tận"*.
4. **Giải pháp dạng khẩu hiệu (thiếu quy trình thao tác):**
   - *"Giáo viên cần phải tích cực..."*, *"Nhà trường nên chú trọng tăng cường..."*, *"Khuyến khích học sinh chủ động khám phá..."* (nhưng không viết giáo viên làm bước 1, bước 2, bước 3 như thế nào).

---

## 3. Kỹ thuật "Thực Chứng Hóa" (Hướng dẫn Tác giả Nâng cấp Bài bị Nghi vấn AI)

Khi thẩm định và tư vấn sửa bài cho giáo viên, áp dụng công thức **4 Thay Thế Vàng**:
1. **Thay Khẩu hiệu bằng Quy trình Thao tác 4 bước:** Xóa các câu *"Giáo viên cần..."*, viết thành: *Bước 1 (Chuẩn bị học liệu gì) → Bước 2 (Giao nhiệm vụ trên lớp ra sao, mấy phút) → Bước 3 (Học sinh thường vấp lỗi gì & cách GV gỡ rối) → Bước 4 (Sản phẩm thu được)*.
2. **Cắm "Mỏ neo SGK & Lớp học thật":** Gắn mỗi biện pháp với ít nhất **01 bài học cụ thể** (ghi rõ Bài mấy, Trang mấy, SGK Kết nối tri thức / Cánh diều / Chân trời sáng tạo) và **01 lỗi sai thực tế** từng gặp ở học sinh lớp mình dạy.
3. **Bổ sung "Vết xước Thử nghiệm":** Nêu thật 1 khó khăn ở tuần đầu áp dụng (ví dụ: học sinh ồn, thiếu thời gian cháy giáo án 5 phút, nhóm yếu ỷ lại nhóm giỏi) và cách tác giả tinh chỉnh lại ở tuần thứ 3.
4. **Chuẩn hóa Minh chứng & Số liệu:** Thay bảng số liệu tròn chẵn giả tạo bằng kết quả thống kê từ bài kiểm tra thực tế (tính đúng `SL / N * 100%` làm tròn 1 chữ số thập phân), đính kèm đề kiểm tra và ảnh chụp bài làm thật đã che tên trường nếu nộp chấm mù.
