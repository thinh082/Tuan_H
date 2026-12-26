# Kịch bản đọc slide: cyber_resilience_ban_moi.pptx

Phần **Đọc** là chữ trên slide, giữ nguyên câu chữ (không đọc dấu "+").
Phần **Chuyển ý** là câu nói thêm để nối sang slide tiếp theo.

---

## Slide 1: Bìa

**Nói:**
Em chào thầy và các bạn. Em là Nguyễn Hoàng Tuấn, MSSV 1150070049, môn An toàn hệ thống thông tin, giảng viên hướng dẫn là thầy Phạm Trọng Huynh. Hôm nay em trình bày bài báo "From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity" của tác giả Ryan Hilger, đăng năm 2026.

**Chuyển ý:**
Trước hết, em xin tóm tắt bài báo muốn nói điều gì.

---

## Slide 2: Bài báo muốn nói điều gì?

**Đọc:**
Sự cố mạng ngày nay không dừng ở một máy mà lan sang cả tổ chức, khách hàng và đối tác.
Ví dụ: SolarWinds (2020), Colonial Pipeline (2021), Storm-0558 (2023), XZ Utils (2024).
An ninh mạng lo ngăn chặn và bảo vệ. Khả năng chống chịu lo giữ chức năng quan trọng khi sự cố đã xảy ra.
Tác giả đề xuất Cyber Resilience Cube: ba chiều, mỗi chiều bốn mức, ghép thành 64 ô để tìm chỗ còn thiếu.

**Chuyển ý:**
Từ việc sự cố không thể tránh hoàn toàn, tác giả cho rằng phải nhìn khả năng chống chịu một cách đầy đủ hơn. Vì vậy tác giả đưa ra mô hình Cube, xem xét vấn đề theo ba chiều. Chiều thứ nhất trả lời câu hỏi: khi nào cần năng lực này?

---

## Slide 3: Chiều thứ nhất: Giai đoạn

**Đọc:**
Khi nào cần năng lực này?
Chuẩn bị: Lường trước và chuẩn bị trước khi có sự cố.
Chống chịu: Đứng vững, giữ chức năng quan trọng khi bị tấn công.
Phục hồi: Đưa hoạt động trở lại bình thường nhanh và hiệu quả.
Thích nghi: Rút kinh nghiệm và thay đổi để giảm rủi ro về sau.

**Chuyển ý:**
Biết khi nào cần năng lực rồi, chiều thứ hai là quy mô, tức là đang xét ở phạm vi nào: từ một thành phần, một hệ thống, cả tổ chức, cho tới hệ sinh thái gồm đối tác, nhà cung cấp và người dùng. Chiều thứ ba trả lời câu hỏi: cần loại năng lực gì?

> Ghi chú: slide Quy mô đã bị bỏ khỏi file, nên chiều thứ hai được nói miệng ở đây. Nếu thêm lại slide Quy mô thì bỏ câu này.

---

## Slide 4: Chiều thứ ba: Lĩnh vực năng lực

**Đọc:**
Cần loại năng lực gì?
Kỹ thuật: Biện pháp bảo mật, hạ tầng dự phòng.
Con người: Kỹ năng, đào tạo, ra quyết định khi bị áp lực.
Tổ chức: Quản trị, ngân sách, kế hoạch duy trì hoạt động.
Xã hội và thể chế: Sự tin cậy, quy định và chuẩn mực giữa các bên.

**Chuyển ý:**
Ghép ba chiều này lại, mỗi sự cố có thể được đặt vào những ô cụ thể của Cube. Tác giả đã thử làm điều đó với hai sự cố.

---

## Slide 5: Tác giả áp dụng Cube vào hai sự cố

**Đọc:**
Theo tác giả, trang 6. Mỗi ô ghi theo thứ tự giai đoạn, quy mô, lĩnh vực.

Storm-0558 (2023)
Chống chịu, thành phần, kỹ thuật: hạ tầng xác thực then chốt bị hỏng.
Phục hồi, tổ chức, con người: phối hợp với Microsoft để thay thông tin xác thực.
Thích nghi, hệ sinh thái, xã hội và thể chế: đòi hỏi nhà cung cấp minh bạch hơn.

XZ Utils (2024)
Chuẩn bị, hệ sinh thái, kỹ thuật: thiếu kiểm tra các thư viện phụ thuộc.
Chống chịu, hệ thống, con người: phát hiện nhờ một người tình cờ để ý khi gỡ lỗi.
Thích nghi, tổ chức, tổ chức: nhiều cơ quan rà soát cách quản lý mã nguồn mở.

**Chuyển ý:**
Qua hai ví dụ, Cube cho thấy chỗ nào đã làm và chỗ nào còn thiếu. Nhưng bài báo cũng có giới hạn, và đó là điểm em muốn nói tiếp.

---

## Slide 6: Bài báo dừng lại ở đâu?

**Đọc:**
Điều tác giả đã làm và chưa làm.
Đã có: Một khung ba chiều để chia khả năng chống chịu thành 64 ô, cùng vài câu hỏi mẫu và ví dụ cách ưu tiên.
Chưa có: Tác giả nói rõ bài báo không đưa ra tiêu chí đánh giá cho từng ô trong 64 ô, và một chuẩn chung cũng khó hợp với mọi tổ chức.
Tác giả gợi ý: Hướng nghiên cứu tiếp theo gồm xây dựng chỉ số đo cho các ô quan trọng, và làm công cụ hỗ trợ ra quyết định dựa trên Cube.

**Chuyển ý:**
Chính gợi ý cuối cùng của tác giả là chỗ em chọn để phát triển cho cuối kỳ, kết hợp với môn Hệ hỗ trợ ra quyết định.

---

## Slide 7: Hướng cuối kỳ: Cube kết hợp Hệ hỗ trợ ra quyết định

**Đọc:**
Phần này do em đề xuất, chưa có trong bài báo.
Cube giúp thấy năng lực nào còn thiếu. Hệ hỗ trợ ra quyết định giúp trả lời câu hỏi tiếp theo: trong những việc còn thiếu, việc nào nên làm trước?
Bước 1, Bộ câu hỏi: Mỗi câu hỏi được gắn sẵn với một ô của Cube.
Bước 2, Người dùng trả lời: Chọn đáp án phù hợp với tình hình đơn vị mình.
Bước 3, Đánh giá: Xem mỗi ô đang thiếu nhiều hay ít, và quan trọng đến mức nào.
Bước 4, Xếp hạng và gợi ý: Sắp các việc theo thứ tự nên làm, kèm hướng xử lý.

**Chuyển ý:**
Để dễ hình dung, em lấy ví dụ với một câu hỏi cụ thể.

---

## Slide 8: Ví dụ: từ một câu hỏi đến một gợi ý

**Đọc:**
Ô đang xét: giai đoạn Phục hồi, quy mô Hệ thống, lĩnh vực Kỹ thuật.
Câu hỏi: Đơn vị đã từng thử khôi phục hệ thống từ bản sao lưu hay chưa?
Người dùng chọn: Chưa từng thử. Hệ thống ghi nhận đây là một chỗ còn thiếu.
Gợi ý: Lập quy trình khôi phục và tổ chức diễn tập khôi phục định kỳ.

**Chuyển ý:**
Đó là với một câu hỏi. Khi trả lời cả bộ câu hỏi, sẽ có nhiều chỗ thiếu cùng lúc, và câu hỏi đặt ra là làm việc nào trước.

---

## Slide 9: Khi có nhiều việc, làm việc nào trước?

**Đọc:**
Ví dụ minh họa với tình huống giả định. Ô ghi theo thứ tự giai đoạn, quy mô, lĩnh vực.
Thứ 1: Diễn tập khôi phục từ bản sao lưu. Ô Phục hồi, hệ thống, kỹ thuật. Mức thiếu nhiều, mức quan trọng rất cao.
Thứ 2: Thống nhất với nhà cung cấp cách báo tin khi có sự cố. Ô Chống chịu, hệ sinh thái, xã hội và thể chế. Mức thiếu nhiều, mức quan trọng cao.
Thứ 3: Tập huấn nhân viên nhận diện thư lừa đảo. Ô Chuẩn bị, tổ chức, con người. Mức thiếu vừa, mức quan trọng cao.
Thứ 4: Họp rút kinh nghiệm sau mỗi sự cố. Ô Thích nghi, tổ chức, tổ chức. Mức thiếu ít, mức quan trọng vừa.

**Kết:**
Việc nào vừa thiếu nhiều vừa quan trọng thì được làm trước. Cách tính cụ thể em sẽ xây dựng và kiểm thử ở cuối kỳ. Phần trình bày của em đến đây là hết, em cảm ơn thầy và các bạn đã lắng nghe.
