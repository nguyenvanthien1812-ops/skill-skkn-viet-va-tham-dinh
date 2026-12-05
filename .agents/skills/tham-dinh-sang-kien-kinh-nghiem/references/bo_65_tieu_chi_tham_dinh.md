# Bộ 65 Tiêu Chí Vàng Chuẩn Hóa Thẩm Định Sáng Kiến Kinh Nghiệm v4.0 (`A01` – `H06`)

Tài liệu chi tiết 65 tiêu chí kiểm tra dành cho bộ công cụ Python + Chuyên gia AI phản biện (phiên bản v4.0), cập nhật chính quyền địa phương 2 cấp, Luật `91/2025/QH15`, Luật `93/2025/QH15`, hỗ trợ OCR PDF scan ảnh (`RapidOCR`), nhận diện dấu đỏ & khuôn mặt học sinh trên ảnh (`OpenCV`), tự động chuyển đổi Phiếu chấm Sở `.docx`/`.pdf` (`--rubric-doc`), kiểm toán thống kê $t$-test / $SMD$, đối chiếu chéo TLTK (cả online qua Crossref/OpenAlex), ghi chú Comment trực tiếp vào Word và chấm hàng loạt Hội đồng kèm Ma trận trùng lặp chéo.

---

## Nhóm A: Pháp lý Sơ khảo, Quy chế Chấm mù & Bảo vệ Dữ liệu (`A01` – `A08`)
- **`A01` – Chấm mù / Rọc phách (Blind Review):**
  - Chế độ `cap_xa_so` (chấm kín): Không được lộ Họ tên tác giả, Tên trường cụ thể, Xã/Phường, SĐT/Email cá nhân trong văn bản chính, **ô bảng biểu**, Header/Footer, **chữ trong ảnh nhúng/PDF scan (OCR)**, **dấu đỏ xác nhận cơ quan trên ảnh/trang scan**, và thuộc tính XML `core.xml` / `app.xml` (`dc:creator`, `cp:lastModifiedBy`, `ep:Company`, `ep:Manager`).
  - Chế độ `cap_co_so` / `don_phu_luc_1`: Phải khai báo đầy đủ họ tên, đơn vị, chức vụ, ngày sinh, tỷ lệ đóng góp.
- **`A02` – Quy chế Đồng tác giả & Tỷ lệ đóng góp:** Tổng tỷ lệ đóng góp = `100%`; cá nhân dùng xét thi đua nên đạt tối thiểu `20%–25%`; không ghi đồng tác giả cho người chỉ hỗ trợ hành chính/đánh máy; trên 3 tác giả cần có giải trình phần việc.
- **`A03` – Giới hạn Số trang & Chống lách trang:** Dung lượng phần nội dung chính nằm trong ngưỡng chuẩn (`12–35` trang cho SKKN phổ thông, `15–35` trang cho SKKN cấp Tỉnh, `6–18` trang cho Biện pháp GVDG); không ép cỡ chữ `< 13pt` hoặc giãn dòng `< 1.1` để nhồi chữ.
- **`A04` – Dấu vết Tái chế Bài năm cũ:** Không để sót các mốc năm học cũ lệch quá chu kỳ nghiên cứu, không để sót tên địa phương/trường khác hoặc tên môn học khác do sao chép.
- **`A05` – Thời hiệu & Ngày áp dụng lần đầu:** Có nêu rõ thời gian bắt đầu áp dụng thử / áp dụng chính thức hợp lý trước ngày nộp đơn xét công nhận.
- **`A06` – Điều kiện Loại trừ Pháp lý:** Không vi phạm Khoản 2 Điều 3 NĐ 13/2012; với Biện pháp GVDG phải có cam kết/xác nhận chưa dùng xét khen thưởng cá nhân trước đó.
- **`A07` – Đầy đủ Cấu trúc Hồ sơ Bắt buộc:** Có đủ Mở đầu/Đặt vấn đề, Giải quyết vấn đề (Lý luận – Thực trạng – Giải pháp – Hiệu quả), Kết luận & Kiến nghị, Tài liệu tham khảo (và Mục lục đối với SKKN).
- **`A08` – Bảo vệ Dữ liệu Cá nhân & Hình ảnh Học sinh (`Luật 91/2025/QH15`):** Không công khai họ tên thật + ngày sinh + SĐT phụ huynh + xếp loại Chưa đạt/yếu/kỷ luật của từng học sinh khi chưa mã hóa (cả trong bảng Word lẫn ảnh chụp màn hình bảng điểm); ảnh chụp cận mặt trẻ em từ đủ 7 tuổi trở lên phát hiện rõ nét trên ảnh cần làm mờ mặt hoặc ghi chú đã có sự đồng ý của phụ huynh/học sinh.

---

## Nhóm B: Thể thức Văn bản, Bảng biểu & Công thức MathType OLE (`B01` – `B07`)
- **`B01` – Khổ giấy & Lề trang:** Khổ A4 (`210 x 297 mm`), Lề trái `2.7–3.6 cm`, Lề phải `1.4–2.3 cm`, Lề trên `1.8–2.6 cm`, Lề dưới `1.8–2.6 cm`.
- **`B02` – Phông chữ, Cỡ chữ & Giãn dòng:** Phông `Times New Roman`, cỡ chữ nội dung `13–14pt` thống nhất (≥ 85% văn bản), căn đều 2 bên (`Justify`), giãn dòng `1.15–1.5`.
- **`B03` – Đánh số trang & Phân cấp Đề mục không nhảy bậc:** Có đánh số trang ở Footer/Header, hệ thống đề mục (`1. -> 2. -> 3.`, `Biện pháp 1 -> Biện pháp 2...`) đánh số liên tục không nhảy cóc hoặc trùng lặp.
- **`B04` – Chính tả & Quy tắc Dấu câu:** Không đúp khoảng trắng liên tiếp, không có khoảng trắng trước dấu `, . ; : ! ?`, có khoảng trắng sau dấu câu.
- **`B05` – Kỹ thuật Bảng biểu & Hình ảnh:** Bảng không vượt quá chiều rộng vùng in (`~16.0 cm`), có đánh tên Bảng/Hình rõ ràng, ảnh không bị vỡ nét.
- **`B06` – Công thức Khoa học MathType OLE (`Equation.DSMT4`):** Với các đề tài Toán, Vật lý, Hóa học, Sinh học, KHTN: công thức phải được nhúng dạng `Equation.DSMT4`, không để công thức LaTeX thô hoặc gõ chay `x^2`, không dán ảnh công thức vỡ nét.
- **`B07` – Danh mục Tài liệu tham khảo:** Có danh mục TLTK cụ thể (tác giả, năm, tên tài liệu, đơn vị phát hành), không ghi chung chung *"Sưu tầm trên Internet"*.

---

## Nhóm C: Trục Xương sống Logic & Cân đối Cấu trúc (`C01` – `C07`)
- **`C01` – Độ chuẩn xác Tên đề tài:** Thể hiện rõ hành động tác động, đối tượng và phạm vi; độ dài hợp lý (`12–38` chữ), không quá vĩ mô mơ hồ.
- **`C02` – Độ khớp Tên đề tài ↔ Giải pháp:** Hệ thống giải pháp bám sát và giải quyết trọn vẹn cam kết ở tên đề tài.
- **`C03` – Độ khớp Nguyên nhân Thực trạng ↔ Giải pháp:** Mỗi hạn chế/nguyên nhân cốt lõi nêu ở Thực trạng đều có biện pháp tháo gỡ tương ứng.
- **`C04` – Nhất quán Số lượng & Tên Biện pháp:** Danh mục giải pháp nêu ở Mở đầu/Mục lục khớp với phần triển khai chi tiết và phần tổng kết.
- **`C05` – Tỷ lệ Cân đối Dung lượng Vàng:** *Cơ sở lý luận* không vượt quá trần (`25%` hoặc `20%` cấp tỉnh); phần *Giải pháp + Thực nghiệm/Hiệu quả* phải đạt tối thiểu ngưỡng (`55%–65%`) tổng dung lượng.
- **`C06` – Chất lượng Đặt vấn đề & Kết luận:** Đặt vấn đề chỉ rõ mâu thuẫn thực tiễn; Kết luận cô đọng giá trị mới, không sao chép nguyên văn phần Đặt vấn đề.
- **`C07` – Độ cân xứng Số lượng & Độ sâu Biện pháp:** Số lượng biện pháp chuẩn `3–5` biện pháp có chiều sâu; tránh dàn trải `≥ 7` biện pháp mỏng hoặc chỉ có `1` biện pháp đơn độc (trừ sáng kiến kỹ thuật đặc thù).

---

## Nhóm D: Tính Mới & Tính Sáng tạo (`D01` – `D06` — Trọng tâm 30 điểm)
- **`D01` – Chỉ rõ Điểm mới / Cải tiến cốt lõi:** Có tiểu mục hoặc lập luận tường minh chỉ ra điểm khác biệt của giải pháp mới so với cách làm cũ.
- **`D02` – Không biến Quy chế bắt buộc thành Sáng kiến:** Giải pháp vượt lên trên nhiệm vụ chuyên môn đương nhiên phải làm theo quy định của Bộ/Sở.
- **`D03` – Độ độc đáo so với Giải pháp đại trà:** Có cách tiếp cận mới, cải tiến thực chất chứ không chỉ liệt kê các trò chơi/kỹ thuật dạy học cơ bản đã phổ biến.
- **`D04` – Quy trình Thao tác hóa từng bước:** Mỗi biện pháp có đủ *Mục tiêu → Cách thực hiện từng bước → Ví dụ minh họa cụ thể → Lưu ý*, giúp đồng nghiệp áp dụng lại được.
- **`D05` – Chiều sâu Phân hóa đối tượng:** Có phương án hỗ trợ học sinh yếu/chậm tiến, phát huy học sinh khá giỏi hoặc xử lý tình huống phát sinh tại lớp.
- **`D06` – Sản phẩm / Công cụ Sáng tạo định danh:** Tạo ra bộ công cụ, học liệu, mô hình, quy trình đặt tên, phần mềm hoặc bộ tiêu chí (Rubric) cụ thể.

---

## Nhóm E: Chuẩn Chương trình GDPT 2018, Pháp lý 2026 & Chuyên môn (`E01` – `E07`)
- **`E01` – Chuẩn Danh mục Đánh giá Học sinh / Trẻ Mầm non:** Đúng chuẩn Thông tư `22/2021/TT-BGDĐT` (*Tốt – Khá – Đạt – Chưa đạt*), Thông tư `27/2020/TT-BGDĐT` (*Hoàn thành tốt – Hoàn thành – Chưa hoàn thành*) hoặc đánh giá theo 5 lĩnh vực phát triển Mầm non; không dùng *"Học lực Giỏi – Trung bình – Yếu – Kém"* cũ.
- **`E02` – Chuẩn Thuật ngữ Chương trình GDPT 2018:** Dùng đúng *"Yêu cầu cần đạt"*, *"Kế hoạch bài dạy"* (CV 5512/2345), *"Phẩm chất & Năng lực"*; không dùng *"Chuẩn kiến thức kỹ năng"* cũ.
- **`E03` – Hiệu lực Văn bản Pháp lý Trích dẫn:** Không viện dẫn văn bản đã hết hiệu lực (Luật KH&CN `2013`, NĐ `98/2023`, NĐ `152/2025`, TT `29/2023/TT-BGDĐT`, TT `07/2026/TT-BGDĐT`, TT `01/2024/TT-BNV`, TT `26/2020/TT-BGDĐT`). Hỗ trợ `Auto-Fix` cập nhật tự động khi giáo viên chọn.
- **`E04` – Chuẩn Tích hợp Năng lực Số & AI:** Nếu đề tài ứng dụng CNTT/Số/AI, bám sát Thông tư `02/2025/TT-BGDĐT` và Quyết định `3439/QĐ-BGDĐT`.
- **`E05` – Tính Chính xác Khoa học & Danh pháp Bộ môn:** Không có lỗi kiến thức chuyên môn, đáp án; môn Hóa/KHTN sử dụng đúng danh pháp IUPAC theo CT GDPT 2018 (không dùng tên cũ *axit sunfuric, natri hiđroxit...*).
- **`E06` – Tính Phù hợp Tâm sinh lý & Thời lượng Tiết học:** Phù hợp đặc điểm nhận thức lứa tuổi; tổng thời gian các hoạt động trong 1 tiết minh họa không vượt trần cấp học (Tiểu học `≤ 40p`, THCS/THPT `≤ 50p`, Mầm non `≤ 35p`).
- **`E07` – Tuân thủ Cơ quan Quản lý theo Chính quyền Địa phương 2 Cấp:** Không ghi cơ quan đã giải thể (*Phòng GD&ĐT*, *UBND huyện/quận/thị xã*) ở bìa, lời cảm ơn, kiến nghị hoặc chữ ký; cập nhật đúng tuyến *Trường $\rightarrow$ UBND xã/phường (Phòng Văn hóa – Xã hội) $\rightarrow$ Sở GD&ĐT / UBND tỉnh*.

---

## Nhóm F: Thực nghiệm, Kiểm toán Số liệu & Minh chứng (`F01` – `F09` — Trọng tâm 35 điểm)
- **`F01` – Khảo sát Thực trạng Đầu vào:** Có bảng số liệu khảo sát đầu vào kèm mô tả thời điểm, đối tượng, công cụ khảo sát (hỗ trợ bóc tách bảng cả trong `.docx` lẫn `.pdf`).
- **`F02` – Kiểm toán Toán học Bảng Thống kê:** Mọi bảng số liệu đảm bảo `Tổng thành phần = Tổng N`, `SL / N * 100 = %` và `Tổng % = 100%` (sai số làm tròn `≤ 0.65%` / `0.35%`).
- **`F03` – Nhất quán Sĩ số (`N`) xuyên suốt:** Sĩ số khách thể nghiên cứu khớp nhau giữa phần giới thiệu đối tượng, bảng khảo sát đầu năm và bảng kết quả sau thực nghiệm.
- **`F04` – Độ chân thực của Biến thiên Số liệu (`GRIM & Delta %`):** Số liệu vượt qua kiểm định GRIM, không tròn chẵn chục đồng loạt, không tụt giảm ngược chiều sau áp dụng và không tăng nhảy vọt phi lý (`≥ 55%` trong khi Chưa đạt về `0%`).
- **`F05` – Thiết kế Nhóm Đối chứng:** Có đối chiếu giữa Lớp Thực nghiệm và Lớp Đối chứng tương đương đầu vào (hoặc đối chứng đa giai đoạn chặt chẽ).
- **`F06` – Đa chiều Thang đo Hiệu quả:** Đo lường cả kết quả học tập định lượng lẫn thái độ, sự hứng thú hoặc sản phẩm năng lực.
- **`F07` – Độ đầy đủ Phụ lục Minh chứng & Link "Sống":** Có phụ lục minh họa thực tế; các đường link/QR đính kèm hoạt động tốt, không chết link (`404`) hay khóa quyền xem (`403/Login required`).
- **`F08` – Xác nhận Hiệu quả Áp dụng thực tế:** Có phần đánh giá lợi ích và xác nhận áp dụng hiệu quả tại đơn vị theo Phụ lục I TT 18/2013 & Điều 9 TT 25/2026/TT-BNV.
- **`F09` – Độ sâu & Kiểm toán Thống kê Thực nghiệm Nâng cao ($\bar{X}$, $S$, $t$-test, $SMD$):** Đối với chế độ `skkn_cap_tinh`, yêu cầu hiện diện Điểm trung bình cộng ($\bar{X}$), Độ lệch chuẩn ($S$), kiểm định $t$-test ($p < 0.05$) và Mức độ ảnh hưởng ($SMD$); đồng thời kiểm toán lại tính hợp lệ toán học của các chỉ số $\bar{X}$, $S$, $p$ công bố trong bài / tính hộ từ bảng điểm.

---

## Nhóm G: Pháp y Ký hiệu AI, Stylometry & Liêm chính Học thuật (`G01` – `G15`)
- **`G01` – Ký hiệu Markdown thô:** Không sót `**`, `*`, `###`, `---`, `>`, `` ` ``, bảng thô `|...|` (hỗ trợ Auto-Fix tách run in đậm chính xác và chuyển bảng `|...|` thành bảng Word thật).
- **`G02` – Ký hiệu LaTeX / Toán thô Chatbot:** Không sót `\(...\)`, `\[...\]`, `$...$`, `$$...$$`, `\frac`, `\sqrt`, `->`, `=>`.
- **`G03` – Emoji & Icon Trang trí Chatbot:** Không chứa biểu tượng cảm xúc/icon trang trí (`📌`, `💡`, `✅`, `❌`, `🎯`, `🚀`, `📊`, `👉`, `✨`, `🔹`...).
- **`G04` – Ký hiệu Trích dẫn Nguồn AI:** Không dính `【...†...】`, `?utm_source=chatgpt.com` hoặc chú thích `[1][2]` mồ côi.
- **`G05` – Khung Điền khuyết Placeholder & Thoại AI:** Không sót `[Tên trường]`, `[Điền số liệu...]`, `[Chèn ảnh...]` hoặc câu mở/kết của chatbot (*"Dưới đây là..."*, *"Hy vọng giúp ích..."*).
- **`G06` – Dấu câu Ngoại lai & Unicode Ẩn:** Không lạm dụng Em-dash `—` sát chữ kiểu tiếng Anh; không chứa ký tự ẩn Zero-Width (`U+200B`, `U+200C`, `U+200D`, `U+FEFF`, `U+202F`).
- **`G07` – Pháp y Mã nền XML Web Paste:** Không dính màu chữ xám giao diện web AI (`#0D0D0D`, `#1F1F1F`, `#374151`, `#202124`), nền xám `w:shd` (`#F7F7F8`, `#ECECEC`, `#F0F4F9`) hoặc font UI ngoại lai (`Segoe UI`, `Inter`, `Roboto`, `Segoe UI Emoji`).
- **`G08` – Độ biến thiên Nhịp câu (`Burstiness`):** Nhịp điệu câu văn tự nhiên (`CV ≥ 0.27`), không đều tăm tắp máy móc xuyên suốt hàng chục đoạn.
- **`G09` – Mật độ Cụm từ Sáo rỗng LLM:** Tần suất các cụm sáo rỗng kiểu chatbot nằm dưới ngưỡng cảnh báo (`< 4.0 lần / 1.000 từ`).
- **`G10` – Cấu trúc Liệt kê Đối xứng Máy móc:** Không lặp công thức `In đậm nhãn ngắn + dấu hai chấm + 1-2 câu chung chung` đồng loạt ở mọi tiểu mục.
- **`G11` – Mỏ neo Thực địa & Vết xước Thử nghiệm (Phân nhánh theo Đối tượng):** Tự động phân nhánh theo *Phổ thông bộ môn* (tên bài học SGK), *Mầm non* (chủ đề, 5 lĩnh vực, hoạt động góc/ngoài trời, độ tuổi trẻ) hoặc *Quản lý – Chủ nhiệm* (sinh hoạt chuyên môn, lớp chủ nhiệm, phối hợp PHHS) kèm vướng mắc thực tế khi thử nghiệm.
- **`G12` – Chống Ảo giác & Đối chiếu Chéo Tài liệu tham khảo:** Tài liệu, sách báo, thông tư trích dẫn có thật; không bịa năm xuất bản tương lai (`> 2026`), không ghép sai loại văn bản với cơ quan ban hành (`Thông tư .../NĐ-CP`), và đối chiếu chéo trích dẫn trong bài (`[n]`, `(Tác giả, 202x)`) khớp với Danh mục TLTK.
- **`G13` – Kiểm soát Trùng lặp Kho cũ & Trùng lặp Chéo Hội đồng:** Tỷ lệ tương đồng 5-gram với kho SKKN mẫu hoặc giữa các bài nộp trong cùng đợt xét (`--folder`) dưới ngưỡng `25%`; tuân thủ liêm chính khoa học theo QĐ `2557/QĐ-BKHCN`.
- **`G14` – Thuần Việt & Chuẩn Văn phong Sư phạm:** Không mắc lỗi văn phong dịch máy gượng gạo từ tiếng Anh.
- **`G15` – Độ khớp Khối lớp Tên đề tài ↔ Thân bài & Minh bạch AI (`QĐ 2557/QĐ-BKHCN`):** Không mắc lỗi "râu ông nọ cắm cằm bà kia" (tên đề tài ghi một lớp/độ tuổi nhưng thân bài lại phân tích lớp/độ tuổi khác); có khai báo minh bạch khi dùng công cụ hỗ trợ (nếu rủi ro AI cao).

---

## Nhóm H: Khả năng Nhân rộng, Kiến nghị & Bảo vệ Hội đồng (`H01` – `H06`)
- **`H01` – Tính Khả thi Kinh tế – Kỹ thuật:** Chi phí và thời gian chuẩn bị hợp lý, áp dụng được rộng rãi ở điều kiện trường học bình thường.
- **`H02` – Phạm vi Lan tỏa & Chuyển giao:** Quy trình đóng gói rõ ràng để đồng nghiệp khác trường/khác khối lớp vận dụng được.
- **`H03` – Đánh giá Lợi ích Kinh tế – Xã hội:** Phân tích thuyết phục lợi ích thiết thực thu được so với giải pháp cũ.
- **`H04` – Bài học Kinh nghiệm Sâu sắc:** Đúc kết thiết thực từ thực tiễn triển khai giải pháp.
- **`H05` – Kiến nghị Đúng thẩm quyền Chính quyền 2 Cấp & Thực chất:** Phân cấp rõ (Tổ CM / BGH / UBND Xã-Phường / Sở GD&ĐT), tập trung vào giải pháp chuyên môn thay vì xin xỏ kinh phí/mua sắm sáo rỗng.
- **`H06` – Sẵn sàng Giải trình Vấn đáp Hội đồng:** Sinh bộ `5–7` câu hỏi chất vấn chuyên sâu từ chính điểm yếu/số liệu trong bài để thẩm tra tác giả hoặc luyện bảo vệ.
