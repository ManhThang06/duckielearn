# DuckieLearn

**DuckieLearn** là bộ skill/plugin cho AI coding agent giúp người học nắm bắt và **ứng dụng được một kiến thức mới trong 1–2 tuần** (hoặc nhanh hơn với chủ đề nhẹ) theo tư duy **bức tranh tổng thể + thực hành song hành**, thay vì học tuần tự như sách giáo khoa.

Khi người học đưa yêu cầu (ví dụ: *"Tôi muốn học AWS"*, *"Tạo khung kiến thức Kubernetes"*, *"Giúp tôi học CNN"*), agent sẽ:

1. **Làm rõ phạm vi & hồ sơ người học**: Nếu chủ đề rộng (AI, AWS, Version Control...), chủ động gợi ý ngách hẹp, đồng thời hỏi nền tảng hiện có, quỹ thời gian khả thi và mục tiêu đầu ra.
2. **Tổng hợp kiến thức theo nguyên tắc 80/20**: Kết hợp tra cứu internet + kiến thức nền để xây khung kiến thức gọn sắc — **không viết sách giáo khoa**, chỉ nêu tên kiến thức, vai trò, cách học hiệu quả và nguồn học chọn lọc có link thật.
3. **Thiết kế thực hành song hành & hướng đi lên Master**: Mỗi phần đều có ví dụ thực tế + bài tập nhỏ (kèm tiêu chí hoàn thành), 1 bài tập lớn cuối khóa (Final Capstone) gắn mốc làm dần theo từng phần, và mục **Hướng đi tiếp theo** đề xuất nhánh **đi chuyên sâu** (ngách hẹp) hoặc **mở rộng** (ngành rộng) bám sát prompt ban đầu để người học tiến tới trình độ Master.
4. **Xuất bộ tài liệu hoàn chỉnh trong thư mục riêng**:
   - `roadmap.png`: Sơ đồ khung kiến thức & lộ trình trực quan (tự chọn font Unicode chuẩn tiếng Việt).
   - `<topic-slug>.docx`: Tài liệu Word định dạng sạch đẹp, hộp callout phân màu, bảng lặp tiêu đề, link bấm được, nhúng sơ đồ.
   - `<topic-slug>.pdf`: Tự động xuất từ `.docx` qua Microsoft Word hoặc LibreOffice, giữ nguyên bố cục và font.

---

## Cài đặt

### 1. Yêu cầu môi trường (để sinh DOCX & PDF)

- **Python 3.10+** và 2 thư viện nhẹ:

```bash
pip install -r skills/duckielearn/scripts/requirements.txt
```

- **Để tự động xuất PDF**: Máy cần có sẵn **Microsoft Word** (Windows / macOS) **hoặc** **LibreOffice** (`soffice`, hỗ trợ Windows / macOS / Linux).

### 2. Cài vào AI Agent

- **Antigravity (Plugin)**:
  Sao chép (hoặc `git clone`) repo này vào `~/.gemini/config/plugins/duckielearn` (Windows: `%USERPROFILE%\.gemini\config\plugins\duckielearn`) hoặc vào `.agents/plugins/duckielearn` trong workspace.

- **Đa nền tảng (Claude Code, Cursor, Codex, Antigravity qua `skills`)**:
  ```bash
  npx skills add ManhThang06/duckielearn
  ```
  Hoặc sao chép trực tiếp thư mục `skills/duckielearn/` vào thư mục skills của agent bạn dùng (ví dụ `.agents/skills/duckielearn/` hoặc `.claude/skills/duckielearn/`).

---

## Cách sử dụng

Chỉ cần nhắn tự nhiên với agent:

- *"Tôi muốn học Kubernetes trong 10 ngày"*
- *"Tạo khung kiến thức AWS cho backend developer"*
- *"Tôi muốn học về AI"* *(agent sẽ hỏi để chốt ngách hẹp, nền tảng và thời gian học trước khi tạo tài liệu)*

Sau khi trả lời các câu hỏi làm rõ, agent sẽ tạo thư mục `./<TEN-KIEN-THUC>-<thoi-luong>/` (ví dụ `./NHAP-MON-HOC-MAY-14-ngay/`) chứa `roadmap.png`, `<topic-slug>.docx`, `<topic-slug>.pdf` và `guide_data.json`. Bảng khung kiến thức gồm 4 cột trực quan: **Kiến thức cốt lõi**, **Cách học hiệu quả**, **Giải thích kiến thức** (dễ hiểu cho người ngoài ngành, kèm ví dụ đời sống) và **Nguồn học chọn lọc**, khép lại bằng mục **Hướng đi tiếp theo** gợi ý lộ trình chuyên sâu hoặc mở rộng để làm chủ lĩnh vực.

---

## Cấu trúc dự án

```text
duckielearn/
├── plugin.json                         # Manifest plugin cho Antigravity
├── README.md
└── skills/
    └── duckielearn/
        ├── SKILL.md                    # Quy trình & chỉ dẫn chính cho agent
        ├── references/
        │   └── schema.md               # Cấu trúc JSON & tiêu chuẩn nội dung
        └── scripts/
            ├── build_guide.py          # Sinh roadmap.png + DOCX + PDF + kiểm tra tự động
            ├── requirements.txt        # python-docx, Pillow
            └── test_build_guide.py     # Kiểm thử tự động đầu ra tiếng Việt
```

---

## Tự kiểm thử script

```bash
python skills/duckielearn/scripts/test_build_guide.py
```
