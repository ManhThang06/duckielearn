---
name: duckielearn
description: >-
  Tạo khung kiến thức học nhanh thực chiến (1–2 tuần hoặc ngắn hơn) dưới dạng
  thư mục gồm sơ đồ tổng quan PNG, file DOCX định dạng đẹp và file PDF. Kích
  hoạt khi người dùng muốn học nhanh một công nghệ, kỹ năng hoặc lĩnh vực mới
  (ví dụ: "tôi muốn học AWS", "tạo khung kiến thức Kubernetes", "giúp tôi học
  CNN", "lập lộ trình học Git").
---

# DuckieLearn — Tạo Khung Kiến Thức Học Nhanh (DOCX + PDF)

Mục tiêu của skill này là giúp người học nhìn rõ **bức tranh tổng thể** và **học song hành với thực hành** để sử dụng được một kiến thức trong 1–2 tuần (hoặc nhanh hơn với chủ đề dễ), thay vì đọc tuần tự kiểu sách giáo khoa.

## Quy tắc cốt lõi

1. **Hỏi làm rõ trước khi tạo tài liệu**: Không vội sinh khung chung chung khi chủ đề quá rộng hoặc chưa rõ nền tảng và quỹ thời gian của người học.
2. **Không viết sách giáo khoa**: Không đổ lý thuyết dài dòng vào tài liệu. Chỉ nêu **tên kiến thức + vai trò ngắn + cách học hiệu quả + giải thích bình dân cho người ngoài ngành + nguồn học chọn lọc** đã kiểm chứng.
3. **Học đi đôi với làm & có tầm nhìn dài hạn**: Mỗi phần đều có **ví dụ thực tế** và **bài tập nhỏ** có tiêu chí hoàn thành; cuối tài liệu có **bài tập lớn (Final Capstone)** chia mốc làm song hành theo từng phần và mục **Hướng đi tiếp theo** gợi ý đường mở rộng hoặc đi chuyên sâu tới trình độ Master dựa trên thông tin từ các prompt ban đầu.
4. **Ngôn ngữ tự khớp**: Xuất nội dung tài liệu theo đúng ngôn ngữ người học dùng (mặc định tiếng Việt nếu prompt tiếng Việt, tiếng Anh nếu prompt tiếng Anh).

---

## Bước 1: Làm rõ phạm vi & hồ sơ người học (Bắt buộc)

Trước khi nghiên cứu và tạo file, đánh giá yêu cầu của người học:

- **Nếu chủ đề quá rộng** (ví dụ: *AI*, *AWS*, *Cloud*, *DevOps*, *Version Control*, *Backend*, *Data Science*, *Bảo mật*...): Đề xuất **3–5 ngách hẹp thực tế** (kèm đầu ra đặc trưng của từng ngách) để người học chọn đúng hướng cần dùng ngay.
- **Gộp toàn bộ câu hỏi làm rõ vào MỘT lượt hỏi ngắn gọn** (dùng công cụ hỏi trắc nghiệm nếu nền tảng hỗ trợ, hoặc danh sách đánh số rõ ràng), gồm các mục còn thiếu:
  1. **Ngách hẹp & mục tiêu đầu ra**: Muốn làm được việc cụ thể gì sau khi học xong?
  2. **Kiến thức nền tảng liên quan**: Đã biết các môn/công cụ tiền đề nào? (Ví dụ: học Kubernetes → hỏi Linux/Docker/YAML; học CNN → hỏi Python/PyTorch/đại số tuyến tính; học AWS → hỏi Networking/HTTP/CLI).
  3. **Quỹ thời gian khả thi**: Học trong bao nhiêu ngày (ví dụ 3 ngày, 7 ngày, 14 ngày) và mỗi ngày dành được khoảng bao nhiêu giờ?
  4. **Tài nguyên & ngôn ngữ ưu tiên**: Tài liệu xuất tiếng Việt hay tiếng Anh; có đọc được docs/video tiếng Anh không?
  5. **Điều kiện thực hành** (chỉ hỏi nếu chủ đề cần): Ví dụ máy có GPU hay dùng Colab, có thẻ tạo AWS Free Tier hay ưu tiên giả lập local.

> Nếu người dùng đã cung cấp đầy đủ các thông tin trên ngay trong prompt đầu tiên, bỏ qua bước hỏi và đi thẳng sang Bước 2 (chỉ tóm tắt ngắn gọn giả định đang áp dụng). Trong mọi trường hợp, ghi nhớ bối cảnh từ các prompt ban đầu (người học khởi điểm từ **ngành rộng** hay **ngách hẹp**, nền tảng, mục tiêu dài hạn) để cá nhân hóa mục **Hướng đi tiếp theo** ở Bước 2.

---

## Bước 2: Nghiên cứu web & tổng hợp khung kiến thức

Sau khi người học xác nhận phạm vi:

1. **Tra cứu internet** (bằng công cụ web search sẵn có của agent) kết hợp hiểu biết nền tảng để:
   - Xác định phiên bản, công cụ và best practices hiện hành (tránh tài liệu lỗi thời).
   - Thu thập **URL tài liệu chính thức & nguồn học chất lượng cao** (official docs, interactive labs, cheatsheets, bài hướng dẫn thực chiến). Mọi URL đưa vào tài liệu phải có thật, không tự bịa link.
2. **Thiết kế khung kiến thức theo nguyên tắc 80/20**:
   - Đọc [references/schema.md](./references/schema.md) để nắm đúng cấu trúc JSON và tiêu chuẩn số lượng mục.
   - Khái quát hóa bức tranh toàn cảnh trước (tại sao kiến thức này tồn tại, gồm các mảnh ghép nào liên kết với nhau).
   - Chia thành **3–5 phần (modules)** hợp lý theo tiến độ thời gian của người học (chủ đề dễ có thể 2–3 phần).
   - Mỗi phần bao gồm:
     - **Danh sách khái niệm cốt lõi (4 cột)**:
       1. **Kiến thức cốt lõi**: Tên kiến thức + vai trò 1 câu.
       2. **Cách học hiệu quả**: Tập trung gì, học theo thứ tự nào, bỏ qua gì.
       3. **Giải thích kiến thức** *(nằm giữa cột Cách học và Nguồn học — viết cho người ngoài ngành hoặc người ở lĩnh vực liên quan nhưng không chuyên sâu)*: Giải thích rõ các thuật ngữ xuất hiện ở 2 cột đầu bằng ngôn ngữ đời thường, lý giải vì sao lại đề xuất cách học đó, kèm 1 ví dụ so sánh (analogy) gần gũi với cuộc sống hằng ngày.
       4. **Nguồn học chọn lọc**: 1–3 nguồn học có link thật và ghi chú nên đọc phần nào.
     - **Ví dụ minh họa thực tế**: Kịch bản/lệnh/luồng dữ liệu cụ thể gắn với kiến thức của phần đó.
     - **Bài tập nhỏ (2–3 bài)**: Thực hành ngắn, độc lập, có `done_criteria` rõ ràng.
   - **Bài tập lớn cuối khóa (Final Capstone)**: Một dự án thực tế nối toàn bộ các phần lại với nhau, có **lộ trình làm song hành** (học xong Phần 1 làm bước 1 của dự án, học xong Phần 2 ghép tiếp...) và **checklist nghiệm thu**.
   - **Mục "Nên tạm bỏ qua" (`out_of_scope`)**: Liệt kê các kiến thức nâng cao chưa cần đụng tới trong 1–2 tuần đầu để tránh sa đà.
   - **Mục "Hướng đi tiếp theo" (`next_steps`)**: Cá nhân hóa dựa trực tiếp trên thông tin từ các prompt ban đầu (chủ đề/ngành gốc ban đầu, ngách đã chốt, nền tảng và mục tiêu của người học) để dẫn đường từ mức thực chiến lên trình độ **Master**:
     - `context`: 1–2 câu nối lại bối cảnh từ prompt ban đầu với chặng đường sau khóa học ngắn này.
     - **Đi chuyên sâu (`deep_dive` — ưu tiên khi người học theo ngách hẹp hoặc muốn đào sâu ngách hiện tại)**: 2–3 hướng nâng cao đào sâu vào kiến trúc, tối ưu, edge cases và năng lực production của chính ngách đang học.
     - **Mở rộng (`broaden` — ưu tiên khi prompt ban đầu xuất phát từ ngành rộng hoặc người học cần ghép bức tranh toàn ngành)**: 2–3 mảng/ngách liền kề nên học tiếp (nối trực tiếp lại các nhánh khác của ngành rộng đã trao đổi ở Bước 1 hoặc hệ sinh thái bao quanh ngách hiện tại).
     - Mỗi hướng đi nêu rõ lý do phù hợp, các trọng tâm nên học tiếp và 1–2 nguồn học có URL thật; kết lại bằng `mastery_advice` (lời khuyên thực chiến để đạt trình độ Master).

---

## Bước 3: Tạo thư mục, sinh sơ đồ PNG, file DOCX và xuất PDF

1. Tạo thư mục đầu ra tại thư mục làm việc hiện tại với **phần tên kiến thức VIẾT HOA**, giữ nguyên phần thời lượng viết thường: `./<TEN-KIEN-THUC-VIET-HOA>-<thoi-luong>/` (ví dụ: `./NHAP-MON-HOC-MAY-14-ngay/`, `./KUBERNETES-10-ngay/`, `./AWS-WEB-DEPLOY-7-ngay/`; nếu không có thời lượng thì viết hoa tên kiến thức như `./GIT-CO-BAN/`).
2. Lưu dữ liệu khung kiến thức vào `./<TEN-THU-MUC>/guide_data.json` (UTF-8, đúng schema trong [references/schema.md](./references/schema.md)).
3. Kiểm tra môi trường Python (cần `python-docx` và `Pillow`). Nếu thiếu, cài đặt từ [scripts/requirements.txt](./scripts/requirements.txt):

```bash
python -m pip install -r <skill_dir>/scripts/requirements.txt
```

4. Chạy script [scripts/build_guide.py](./scripts/build_guide.py):

```bash
python <skill_dir>/scripts/build_guide.py --input ./<TEN-THU-MUC>/guide_data.json --out-dir ./<TEN-THU-MUC> --slug <topic-slug>
```

Script sẽ tự động thực hiện trọn gói:
- Vẽ sơ đồ tổng quan `./<TEN-THU-MUC>/roadmap.png` (độ phân giải cao, tự chọn font TrueType hỗ trợ đầy đủ dấu tiếng Việt).
- Tạo `./<TEN-THU-MUC>/<topic-slug>.docx` (bố cục hiện đại căn thẳng lề, bảng 4 cột tự lặp tiêu đề khi sang trang, link bấm được, hộp callout phân màu cho Ví dụ / Bài tập / Capstone / Hướng đi tiếp theo, nhúng `roadmap.png` tự căn vừa trang A4, số trang ở footer).
- Chuyển đổi `.docx` → `./<TEN-THU-MUC>/<topic-slug>.pdf` bằng Microsoft Word (Windows/macOS) hoặc LibreOffice headless (`soffice`).
- Chạy kiểm tra tự động (PNG hợp lệ, DOCX có ảnh nhúng và cấu trúc bảng, PDF có header `%PDF-` và số trang hợp lệ) rồi in báo cáo JSON ra stdout.

> Nếu máy người dùng chưa cài cả Microsoft Word lẫn LibreOffice, script vẫn giữ nguyên file `.docx` hợp lệ và báo lỗi rõ ràng ở bước xuất PDF. Khi đó hãy chạy lại với `--docx-only` nếu cần kiểm chứng DOCX, đồng thời hướng dẫn người dùng cài LibreOffice (hoặc mở DOCX bằng Word/Google Docs để lưu PDF).

---

## Bước 4: Kiểm tra chất lượng & bàn giao

Trước khi trả lời người học:

1. Đọc JSON báo cáo từ `build_guide.py` để xác nhận đủ 3 tệp (`roadmap.png`, `.docx`, `.pdf`), có font TrueType hợp lệ và ảnh đã nhúng thành công.
2. Nếu agent có khả năng xem ảnh, mở nhanh `./<topic-slug>/roadmap.png` để kiểm tra bằng mắt: chữ tiếng Việt hiển thị rõ dấu, không bị cắt chữ hay chồng đè.
3. Gửi người học tóm tắt ngắn gọn:
   - Đường dẫn thư mục và các file đã tạo (`<topic-slug>.pdf`, `<topic-slug>.docx`, `roadmap.png`).
   - Tóm lược lộ trình các phần, dự án cuối khóa và gợi ý hướng đi tiếp theo (mở rộng / chuyên sâu).
   - Gợi ý bước đầu tiên nên làm ngay hôm nay (Ngày 1).
