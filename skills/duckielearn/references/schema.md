# Schema dữ liệu `guide_data.json` & Tiêu chuẩn nội dung

Script [build_guide.py](../scripts/build_guide.py) đọc 1 file JSON UTF-8 theo cấu trúc dưới đây để sinh `roadmap.png`, `<slug>.docx` và `<slug>.pdf`.

## 1. Cấu trúc JSON

```json
{
  "language": "vi",
  "slug": "kubernetes-thuc-chien-10-ngay",
  "title": "Tên khung kiến thức ngắn gọn, rõ mục tiêu",
  "subtitle": "1 câu mô tả cách tiếp cận học tổng quan + thực hành",
  "niche": "Ngách hẹp đã thống nhất với người học",
  "duration": "Ví dụ: 10 ngày (2 giờ/ngày)",
  "learner_background": "Tóm tắt nền tảng hiện có của người học",
  "target_outcome": "Sản phẩm hoặc năng lực cụ thể đạt được sau khóa học",
  "overview": [
    "Đoạn 1: Khái quát hóa chủ đề là gì, giải quyết bài toán gì trong thực tế và bức tranh tổng thể gồm mấy khối chính.",
    "Đoạn 2: Chiến lược học nhanh 80/20 trong quỹ thời gian của người học."
  ],
  "study_plan": [
    {
      "day": "Ngày 1–3",
      "focus": "Phần 1: ...",
      "deliverable": "Mốc đầu ra cụ thể kiểm chứng được"
    }
  ],
  "modules": [
    {
      "title": "Tên phần ngắn gọn (2–6 từ)",
      "duration": "Ngày 1–3",
      "goal": "1 câu mục tiêu đầu ra của riêng phần này",
      "concepts": [
        {
          "name": "Tên kiến thức / khái niệm",
          "why": "1 câu: nó đóng vai trò gì trong bức tranh chung",
          "how_to_learn": "Cách học nhanh: tập trung điểm nào, học theo thứ tự nào, tránh sa đà vào đâu",
          "explanation": {
            "terms": "Giải thích các thuật ngữ xuất hiện ở cột Kiến thức & Cách học bằng ngôn ngữ bình dân cho người ngoài ngành.",
            "why_this_way": "Lý giải vì sao nên học theo cách/thứ tự đề xuất ở cột Cách học hiệu quả.",
            "analogy": "Ví dụ so sánh với một tình huống quen thuộc trong cuộc sống hằng ngày."
          },
          "resources": [
            {
              "title": "Tên tài nguyên ngắn gọn",
              "url": "https://... (link thật đã kiểm chứng)",
              "note": "Ghi rõ học phần/chương nào"
            }
          ]
        }
      ],
      "examples": [
        {
          "title": "Tên tình huống / ví dụ thực tế",
          "detail": "Mô tả ngắn gọn, cụ thể (kèm lệnh/luồng/kịch bản) để người học hình dung ứng dụng ngay."
        }
      ],
      "mini_exercises": [
        {
          "title": "Tên bài tập nhỏ",
          "task": "Yêu cầu thực hành cụ thể gắn trực tiếp với các kiến thức trong phần này.",
          "done_criteria": "Dấu hiệu kiểm chứng đã làm đúng (output/hành vi cụ thể)."
        }
      ]
    }
  ],
  "capstone": {
    "title": "Tên dự án bài tập lớn cuối khóa",
    "summary": "Bối cảnh thực tế và mục tiêu tổng hợp toàn bộ các phần đã học.",
    "requirements": [
      "Yêu cầu chức năng/kỹ thuật 1",
      "Yêu cầu chức năng/kỹ thuật 2"
    ],
    "milestones": [
      "Sau Phần 1: làm được phần nào của dự án",
      "Sau Phần 2: ghép thêm phần nào..."
    ],
    "checklist": [
      "Tiêu chí nghiệm thu cụ thể 1",
      "Tiêu chí nghiệm thu cụ thể 2"
    ],
    "stretch_goals": [
      "Ý tưởng mở rộng nếu còn thời gian"
    ]
  },
  "out_of_scope": [
    "Chủ đề nâng cao nên tạm bỏ qua trong 1–2 tuần đầu + lý do ngắn gọn"
  ],
  "next_steps": {
    "context": "1–2 câu kết nối bối cảnh từ các prompt ban đầu (ngành rộng hay ngách hẹp, nền tảng, mục tiêu) với chặng đường tiến tới trình độ Master sau khóa học ngắn.",
    "deep_dive": [
      {
        "title": "Hướng đi chuyên sâu 1 (đào sâu chính ngách đang học)",
        "why": "Lý do hướng này giúp nâng trình từ làm được lên Master, gắn với mục tiêu ban đầu",
        "topics": [
          "Kiến thức/kỹ thuật chuyên sâu 1",
          "Kiến thức/kỹ thuật chuyên sâu 2"
        ],
        "resources": [
          {
            "title": "Tên tài nguyên ngắn gọn",
            "url": "https://... (link thật đã kiểm chứng)",
            "note": "Nên đọc/thực hành phần nào"
          }
        ]
      }
    ],
    "broaden": [
      {
        "title": "Hướng mở rộng 1 (mở sang mảng/ngách liền kề trong ngành rộng)",
        "why": "Kết nối lại với ngành rộng từ prompt ban đầu hoặc hệ sinh thái liên quan để có tầm nhìn toàn diện",
        "topics": [
          "Mảng kiến thức liên quan 1",
          "Mảng kiến thức liên quan 2"
        ],
        "resources": [
          {
            "title": "Tên tài nguyên ngắn gọn",
            "url": "https://... (link thật đã kiểm chứng)",
            "note": "Bắt đầu từ đâu"
          }
        ]
      }
    ],
    "mastery_advice": "1–2 câu lời khuyên thực chiến (dự án thực tế, đọc tài liệu chuẩn/source/paper, thiết kế hệ thống) để đạt tới trình độ Master trong lĩnh vực."
  }
}
```

## 2. Quy chuẩn chất lượng nội dung

- **Tên thư mục đầu ra**: Viết hoa phần tên kiến thức, giữ nguyên phần thời lượng viết thường (ví dụ `nhap-mon-hoc-may-14-ngay` → `NHAP-MON-HOC-MAY-14-ngay`, `kubernetes-10-ngay` → `KUBERNETES-10-ngay`).
- **Ngôn ngữ (`language`)**: Đặt `"vi"` khi người học dùng tiếng Việt, `"en"` khi người học dùng tiếng Anh. Toàn bộ nội dung JSON viết nhất quán theo ngôn ngữ đó.
- **Số phần (`modules`)**: Lý tưởng **3–5 phần** (chủ đề dễ 2–3 ngày có thể 2–3 phần; chủ đề trung bình 1–2 tuần nên 4–5 phần). Không chia vụn quá 6 phần.
- **Số khái niệm mỗi phần (`concepts`)**: **3–5 khái niệm** trọng yếu nhất (80/20). Tuyệt đối không viết thành giáo trình dài dòng; mỗi mục gồm tên, vai trò, cách học, phần `explanation` (`terms`, `why_this_way`, `analogy` viết dễ hiểu cho người ngoài ngành) và 1–3 nguồn chọn lọc.
- **URL nguồn học**: Chỉ dùng link thật đã tìm qua công cụ web search hoặc URL tài liệu chính thức chắc chắn tồn tại. Không bịa link.
- **Ví dụ & bài tập**: Mỗi phần có **1–2 ví dụ** thực tế và **2–3 bài tập nhỏ** kèm `done_criteria` rõ ràng.
- **Bài tập lớn (`capstone`)**: Bắt buộc có `milestones` gắn song hành với từng phần trong `modules` để người học vừa học vừa dựng dự án ngay từ ngày đầu.
- **Hướng đi tiếp theo (`next_steps`)**: Dựa trực tiếp vào thông tin từ các prompt ban đầu (chủ đề gốc, nền tảng, mục tiêu). Cung cấp **2–3 hướng `deep_dive`** (đi chuyên sâu vào chính ngách hẹp đang học) và **2–3 hướng `broaden`** (mở rộng sang các mảng liền kề khi xuất phát từ ngành rộng hoặc cần tầm nhìn hệ sinh thái), mỗi hướng kèm `topics` trọng tâm và **1–2 URL thật** đã kiểm chứng, cùng `mastery_advice` ngắn gọn, thực chiến. Trường `next_steps` là tùy chọn về mặt parser (tương thích ngược JSON cũ) nhưng **luôn nên điền đầy đủ** khi sinh tài liệu mới.
