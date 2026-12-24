#!/usr/bin/env python3
"""Self-test for build_guide.py: validates folder naming, 4-col DOCX layout, PNG, and PDF."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

from docx import Document

SCRIPT_DIR = Path(__file__).parent
SCRIPT = SCRIPT_DIR / "build_guide.py"
sys.path.insert(0, str(SCRIPT_DIR))
from build_guide import format_folder_slug  # noqa: E402

SAMPLE_GUIDE = {
    "language": "vi",
    "slug": "kubernetes-thuc-chien-10-ngay",
    "title": "Khung Kiến Thức Kubernetes Thực Chiến (10 Ngày)",
    "subtitle": "Học theo bức tranh toàn cảnh, đi thẳng vào triển khai và gỡ lỗi cụm thực tế",
    "niche": "Triển khai & vận hành ứng dụng web bằng Kubernetes (Developer / DevOps cơ bản)",
    "duration": "10 ngày (2 giờ/ngày)",
    "learner_background": "Đã biết Linux cơ bản, Docker và viết file YAML",
    "target_outcome": "Tự đóng gói, triển khai, expose và debug một ứng dụng web + database trên cụm K8s local (kind/minikube)",
    "overview": [
        "Kubernetes (K8s) là hệ thống điều phối container giúp ứng dụng tự phục hồi, mở rộng và cập nhật không gián đoạn. Thay vì đọc tài liệu theo thứ tự bảng chữ cái, bạn chỉ cần nắm 3 khối cốt lõi: Kiến trúc & Workload, Kết nối mạng & Cấu hình, Lưu trữ & Gỡ lỗi, rồi ghép tất cả vào một dự án hoàn chỉnh.",
        "Trong 10 ngày này, mỗi khái niệm bạn chỉ đọc đủ để hiểu vai trò của nó trong bức tranh chung, sau đó thực hành ngay trên cụm local bằng kubectl."
    ],
    "study_plan": [
        {"day": "Ngày 1–3", "focus": "Phần 1: Kiến trúc K8s, Pod, Deployment", "deliverable": "Chạy cụm local và deploy thành công web app 3 bản sao"},
        {"day": "Ngày 4–6", "focus": "Phần 2: Service, Ingress, ConfigMap & Secret", "deliverable": "Truy cập app qua tên miền local, tách riêng biến môi trường"},
        {"day": "Ngày 7–8", "focus": "Phần 3: Volume, Probes, Logs & Troubleshooting", "deliverable": "Gắn lưu trữ bền vững và tự sửa 3 lỗi Pod phổ biến"},
        {"day": "Ngày 9–10", "focus": "Bài tập lớn Final: Full-stack App trên K8s", "deliverable": "Deploy trọn bộ API + DB + Ingress + tự kiểm chứng rollback"}
    ],
    "modules": [
        {
            "title": "Kiến trúc cụm & Workload cốt lõi",
            "duration": "Ngày 1–3",
            "goal": "Hiểu Control Plane điều khiển Worker Node ra sao và dùng Deployment quản lý Pod thay vì tạo Pod rời.",
            "concepts": [
                {
                    "name": "Kiến trúc Control Plane & Node",
                    "why": "Nắm luồng đi của lệnh kubectl tới API Server → etcd → Scheduler → kubelet.",
                    "how_to_learn": "Vẽ lại sơ đồ 5 thành phần chính trên 1 trang giấy; không cần cài cụm thủ công kiểu Hard Way.",
                    "explanation": {
                        "terms": "Control Plane là 'bộ não' ra quyết định; Worker Node là máy trực tiếp chạy ứng dụng; `kubectl` là bộ đàm gửi lệnh; `etcd` là sổ ghi chép trạng thái; Scheduler là người xếp chỗ.",
                        "why_this_way": "Cài cụm thủ công rất dễ sa vào lỗi cấu hình mạng và chứng chỉ bảo mật, trong khi 90% công việc hằng ngày chỉ cần hiểu ai gọi ai để biết chỗ tìm lỗi.",
                        "analogy": "Giống hãng vận tải: tổng đài điều phối (Control Plane) cầm sổ đơn hàng (`etcd`) phân tuyến (Scheduler) cho các tài xế xe tải (Node) chở hàng đúng địa chỉ."
                    },
                    "resources": [
                        {"title": "Kubernetes Components (Docs)", "url": "https://kubernetes.io/docs/concepts/overview/components/", "note": "Đọc mục Control Plane & Node"},
                        {"title": "Kubernetes Basics Interactive", "url": "https://kubernetes.io/docs/tutorials/kubernetes-basics/", "note": "Module 1–2"}
                    ]
                },
                {
                    "name": "Pod, ReplicaSet & Deployment",
                    "why": "Deployment là đơn vị triển khai thực tế giúp tự hồi sinh Pod và rolling update.",
                    "how_to_learn": "So sánh sự khác nhau giữa tạo Pod trực tiếp và tạo qua Deployment; thử xóa Pod xem K8s tự tạo lại.",
                    "explanation": {
                        "terms": "Pod là đơn vị chạy nhỏ nhất bọc lấy ứng dụng; ReplicaSet là bộ đếm giữ đúng số bản sao đang chạy; Deployment là lớp quản lý giúp nâng cấp phiên bản từ từ (rolling update) không tắt web.",
                        "why_this_way": "Tự tay xóa Pod rồi thấy hệ thống tự dựng lại ngay giúp bạn nhớ bản chất 'khai báo trạng thái mong muốn' nhanh gấp nhiều lần đọc định nghĩa.",
                        "analogy": "Pod như một nhân viên bán hàng; ReplicaSet là quản lý ca luôn bảo đảm có đủ 3 người đứng quầy; Deployment là kế hoạch thay đồng phục lần lượt từng người để cửa hàng không phải đóng cửa."
                    },
                    "resources": [
                        {"title": "Deployments (Official Docs)", "url": "https://kubernetes.io/docs/concepts/workloads/controllers/deployment/", "note": "Tập trung spec.replicas & strategy"}
                    ]
                }
            ],
            "examples": [
                {"title": "Tự phục hồi (Self-healing)", "detail": "Chạy Deployment nginx với replicas: 3, sau đó dùng `kubectl delete pod <tên-pod>`. Quan sát ReplicaSet lập tức khởi tạo Pod thay thế trong vài giây."}
            ],
            "mini_exercises": [
                {
                    "title": "Dựng cụm local và triển khai Rolling Update",
                    "task": "Cài kind hoặc minikube, viết file deployment.yaml chạy nginx:1.25 với 3 replicas, sau đó nâng lên nginx:1.27 rồi rollback lại bản cũ.",
                    "done_criteria": "`kubectl rollout history deployment/nginx` hiện 2 revision và tất cả 3 Pod ở trạng thái Running."
                }
            ]
        },
        {
            "title": "Networking, Cấu hình & Bảo mật cơ bản",
            "duration": "Ngày 4–6",
            "goal": "Kết nối các Pod nói chuyện với nhau ổn định và tách biệt cấu hình khỏi Docker image.",
            "concepts": [
                {
                    "name": "Service (ClusterIP, NodePort) & Ingress",
                    "why": "IP của Pod luôn thay đổi; Service cho địa chỉ DNS cố định, Ingress định tuyến HTTP theo domain/path.",
                    "how_to_learn": "Tự test gọi tên Service giữa 2 Pod bằng curl trước, rồi mới cài Ingress Controller.",
                    "explanation": {
                        "terms": "IP là số nhà tạm của từng Pod (đổi mỗi khi khởi động lại); Service là số hotline cố định chuyển cuộc gọi đến Pod còn sống; Ingress là cổng lễ tân chia khách vào từng phòng theo địa chỉ web.",
                        "why_this_way": "Thử gọi nội bộ trước giúp bạn tách bạch lỗi mạng bên trong cụm với lỗi cấu hình cổng ra ngoài, tránh mò mẫm cả hai cùng lúc.",
                        "analogy": "Thay vì gọi số di động cá nhân của từng nhân viên (IP Pod), khách gọi tổng đài công ty (Service), còn bảng chỉ dẫn ngoài sảnh tòa nhà (Ingress) dẫn đúng tầng bạn cần."
                    },
                    "resources": [
                        {"title": "Service (Official Docs)", "url": "https://kubernetes.io/docs/concepts/services-networking/service/", "note": "Chỉ tập trung ClusterIP & NodePort"},
                        {"title": "Ingress (Official Docs)", "url": "https://kubernetes.io/docs/concepts/services-networking/ingress/", "note": "Đọc phần Path-based routing"}
                    ]
                },
                {
                    "name": "ConfigMap & Secret",
                    "why": "Giúp dùng chung 1 image cho nhiều môi trường mà không hardcode mật khẩu.",
                    "how_to_learn": "Thử truyền ConfigMap qua biến môi trường (`envFrom`) và mount Secret dạng file.",
                    "explanation": {
                        "terms": "ConfigMap là tờ giấy ghi cài đặt thường (tên môi trường, đường dẫn); Secret cũng giống vậy nhưng dành cho dữ liệu nhạy cảm (mật khẩu, khóa API); hardcode là ghi chết thông tin vào mã nguồn.",
                        "why_this_way": "Thực hành song song cả 2 kiểu truyền (biến môi trường và gắn file) vì ứng dụng thực tế dùng đúng 2 cách này, giúp bạn gặp dự án nào cũng đọc hiểu ngay.",
                        "analogy": "Cùng một chiếc máy pha cà phê (Docker image), bạn chỉ cần đổi tờ công thức pha (ConfigMap) và chìa khóa két tiền (Secret) khi đặt ở chi nhánh khác nhau."
                    },
                    "resources": [
                        {"title": "Configuration Best Practices", "url": "https://kubernetes.io/docs/concepts/configuration/configmap/", "note": "Xem ví dụ envFrom"}
                    ]
                }
            ],
            "examples": [
                {"title": "DNS nội bộ trong cụm", "detail": "Pod Frontend gọi `http://api-svc:8080/health` thay vì gõ IP cứng; CoreDNS tự phân giải tên Service trong cùng Namespace."}
            ],
            "mini_exercises": [
                {
                    "title": "Expose ứng dụng với biến môi trường tách rời",
                    "task": "Tạo ConfigMap chứa biến `APP_ENV=staging`, gắn vào Deployment và tạo Service + Ingress để truy cập từ trình duyệt máy host.",
                    "done_criteria": "Mở trình duyệt truy cập URL trả về đúng nội dung đọc từ ConfigMap."
                }
            ]
        },
        {
            "title": "Lưu trữ bền vững, Health Probes & Gỡ lỗi",
            "duration": "Ngày 7–8",
            "goal": "Giữ dữ liệu không mất khi Pod restart và đọc lỗi nhanh khi Pod CrashLoopBackOff.",
            "concepts": [
                {
                    "name": "PV, PVC & StorageClass",
                    "why": "Filesystem trong container mất sạch khi Pod chết; PVC giúp tách vòng đời dữ liệu khỏi Pod.",
                    "how_to_learn": "Tạo một PVC gắn vào Postgres Pod, xóa Pod rồi kiểm tra dữ liệu bảng còn nguyên.",
                    "explanation": {
                        "terms": "PV (PersistentVolume) là ổ cứng thật trong kho; PVC (PersistentVolumeClaim) là phiếu xin mượn dung lượng của ứng dụng; StorageClass là bộ quy tắc tự cấp ổ đĩa mới.",
                        "why_this_way": "Cố tình xóa Pod cơ sở dữ liệu để kiểm chứng là cách duy nhất chắc chắn dữ liệu thực sự nằm ngoài container chứ không bị lưu nhầm vào bộ nhớ tạm.",
                        "analogy": "Pod như nhân viên dùng máy tính công ty; nếu chỉ lưu file ngoài Desktop thì đổi máy sẽ mất, còn gắn PVC giống lưu thẳng lên ổ đĩa chung của phòng ban."
                    },
                    "resources": [
                        {"title": "Persistent Volumes (Docs)", "url": "https://kubernetes.io/docs/concepts/storage/persistent-volumes/", "note": "Nắm luồng Pod → PVC → PV"}
                    ]
                },
                {
                    "name": "Liveness/Readiness Probes & Troubleshooting",
                    "why": "80% thời gian vận hành là kiểm tra vì sao Pod không Ready hoặc bị OOMKilled.",
                    "how_to_learn": "Thuộc bộ 4 lệnh vàng: `get`, `describe`, `logs --previous`, `exec -it`.",
                    "explanation": {
                        "terms": "Readiness Probe hỏi 'ứng dụng đã sẵn sàng đón khách chưa'; Liveness Probe hỏi 'ứng dụng có bị treo đơ không để khởi động lại'; OOMKilled nghĩa là bị tắt do ngốn hết RAM cho phép.",
                        "why_this_way": "Nhớ đúng 4 lệnh cốt lõi giúp bạn khoanh vùng 90% sự cố trong 1 phút mà không bị ngợp giữa hàng chục lệnh quản trị khác.",
                        "analogy": "Giống khám sức khỏe định kỳ: Readiness kiểm tra quán đã mở bếp chưa trước khi cho khách vào, còn Liveness kiểm tra bếp có bị kẹt không để gọi kỹ thuật khởi động lại."
                    },
                    "resources": [
                        {"title": "Debug Running Pods", "url": "https://kubernetes.io/docs/tasks/debug/debug-application/debug-running-pod/", "note": "Thực hành theo checklist"}
                    ]
                }
            ],
            "examples": [
                {"title": "Quy trình 60 giây bắt bệnh CrashLoopBackOff", "detail": "Chạy `kubectl describe pod` xem Events (sai image/lỗi probe) → chạy `kubectl logs <pod> --previous` xem stacktrace ngay trước khi container thoát."}
            ],
            "mini_exercises": [
                {
                    "title": "Phá có chủ đích và tự sửa lỗi",
                    "task": "Cố tình sửa sai tên image, sai biến môi trường DB và đặt memory limit 16Mi để tái hiện ImagePullBackOff và OOMKilled, sau đó chẩn đoán và khôi phục.",
                    "done_criteria": "Ghi lại nguyên nhân từ `describe`/`logs` và đưa toàn bộ Pod về Ready 1/1."
                }
            ]
        }
    ],
    "capstone": {
        "title": "Triển khai hệ thống Quản lý Công việc (API + PostgreSQL + Frontend) trên Kubernetes",
        "summary": "Áp dụng toàn bộ khung kiến thức để đưa một ứng dụng 2–3 tầng chạy ổn định trên cụm local với cấu hình tách biệt, dữ liệu bền vững và cập nhật không gián đoạn.",
        "requirements": [
            "Backend API chạy Deployment tối thiểu 2 replicas, có Readiness & Liveness probe.",
            "PostgreSQL dùng PersistentVolumeClaim và Secret cho mật khẩu.",
            "Frontend và Backend nối qua ClusterIP Service, mở ra ngoài qua 1 Ingress duy nhất.",
            "Toàn bộ manifest YAML lưu trong 1 thư mục `k8s/` chạy được bằng `kubectl apply -f k8s/`."
        ],
        "milestones": [
            "Sau Phần 1: Đóng gói và deploy riêng Backend + Frontend chạy thành công.",
            "Sau Phần 2: Tách toàn bộ cấu hình vào ConfigMap/Secret và nối Ingress.",
            "Sau Phần 3: Thêm PostgreSQL có PVC, cấu hình Probes và kiểm thử xóa Pod."
        ],
        "checklist": [
            "Xóa bất kỳ Backend Pod nào mà ứng dụng không bị ngắt kết nối.",
            "Xóa Postgres Pod nhưng dữ liệu task đã tạo vẫn còn nguyên sau khi Pod lên lại.",
            "Thực hiện nâng phiên bản image và rollback sạch sẽ trong dưới 1 phút."
        ],
        "stretch_goals": [
            "Bật HorizontalPodAutoscaler (HPA) và thử tạo tải để xem số Pod tự tăng.",
            "Đóng gói bộ manifest thành Helm Chart cơ bản."
        ]
    },
    "out_of_scope": [
        "Service Mesh (Istio / Linkerd) — chỉ học khi hệ thống thực sự có hàng chục microservice.",
        "Tự viết Custom Resource Definition (CRD) & Operator bằng Go.",
        "Cài cụm đa master thủ công (Kubernetes The Hard Way) — quá tốn thời gian cho 2 tuần đầu."
    ],
    "next_steps": {
        "context": "Từ nền tảng Linux/Docker và mục tiêu tự triển khai ứng dụng web ban đầu, sau khi hoàn thành cụm local 10 ngày bạn có thể chọn đào sâu năng lực vận hành Kubernetes chuẩn production hoặc mở rộng sang hệ sinh thái DevOps/Cloud-Native xung quanh.",
        "deep_dive": [
            {
                "title": "Đóng gói & vận hành chuẩn Production (Helm, RBAC, NetworkPolicy)",
                "why": "Biến bộ YAML rời thành chart tái sử dụng được cho nhiều môi trường và siết chặt phân quyền bảo mật cụm.",
                "topics": ["Helm Charts & Values", "RBAC & ServiceAccount", "NetworkPolicy", "ResourceQuota & HPA"],
                "resources": [
                    {"title": "Helm Official Docs", "url": "https://helm.sh/docs/", "note": "Làm theo Quickstart & Chart Template Guide"},
                    {"title": "Kubernetes Security Checklist", "url": "https://kubernetes.io/docs/concepts/security/", "note": "Đọc RBAC & Pod Security Standards"}
                ]
            },
            {
                "title": "Quan sát hệ thống & tự động hóa triển khai (Observability & GitOps)",
                "why": "Để đạt trình độ Master vận hành thực chiến, bạn cần phát hiện sự cố trước người dùng và đồng bộ hạ tầng tự động qua Git.",
                "topics": ["Prometheus & Grafana", "OpenTelemetry", "Argo CD (GitOps)"],
                "resources": [
                    {"title": "Argo CD Getting Started", "url": "https://argo-cd.readthedocs.io/en/stable/getting_started/", "note": "Dựng luồng auto-sync từ repo Git"}
                ]
            }
        ],
        "broaden": [
            {
                "title": "Hạ tầng dưới dạng mã (Infrastructure as Code với Terraform)",
                "why": "Nếu mục tiêu rộng hơn là DevOps/Cloud, Terraform giúp bạn dựng cụm Managed K8s (EKS/GKE/AKS) lặp lại được bằng code.",
                "topics": ["Terraform State & Modules", "Managed K8s (EKS / GKE)", "VPC & Load Balancer"],
                "resources": [
                    {"title": "Terraform Tutorials", "url": "https://developer.hashicorp.com/terraform/tutorials", "note": "Bắt đầu với phần Provision EKS/GKE"}
                ]
            },
            {
                "title": "CI/CD Pipeline toàn diện (GitHub Actions + Container Registry)",
                "why": "Nối vòng đời từ lúc commit code → build/scan image → deploy tự động lên Kubernetes.",
                "topics": ["GitHub Actions Workflows", "Image Scanning (Trivy)", "Blue/Green & Canary Deploy"],
                "resources": [
                    {"title": "GitHub Actions Docs", "url": "https://docs.github.com/en/actions", "note": "Xem mẫu build & push Docker image"}
                ]
            }
        ],
        "mastery_advice": "Đưa chính dự án Capstone lên một cụm Managed K8s thực tế với CI/CD + monitoring, chủ động tạo sự cố (chaos testing) và luyện theo khung đề thi thực hành CKA/CKAD để củng cố phản xạ xử lý hệ thống."
    }
}


def main() -> None:
    # Verify folder naming convention: uppercase knowledge part, lowercase duration suffix
    assert format_folder_slug("nhap-mon-hoc-may-14-ngay") == "NHAP-MON-HOC-MAY-14-ngay"
    assert format_folder_slug("kubernetes-thuc-chien-10-ngay") == "KUBERNETES-THUC-CHIEN-10-ngay"
    assert format_folder_slug("aws-serverless-7-days") == "AWS-SERVERLESS-7-days"
    assert format_folder_slug("git-co-ban") == "GIT-CO-BAN"

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        folder_name = format_folder_slug(SAMPLE_GUIDE["slug"])
        out_dir = tmp_dir / folder_name
        out_dir.mkdir(parents=True, exist_ok=True)
        json_path = out_dir / "guide_data.json"
        json_path.write_text(json.dumps(SAMPLE_GUIDE, ensure_ascii=False, indent=2), encoding="utf-8")

        res = subprocess.run(
            [sys.executable, str(SCRIPT), "--input", str(json_path), "--out-dir", str(out_dir)],
            capture_output=True,
            text=True,
        )
        assert res.returncode == 0, f"build_guide.py failed:\nSTDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"
        report = json.loads(res.stdout)
        print("Self-test report:", json.dumps(report, ensure_ascii=False, indent=2))
        assert Path(report["png"]["path"]).exists()
        assert Path(report["docx"]["path"]).exists()
        assert Path(report["pdf"]["path"]).exists()

        # Verify unified hero+metadata table (3x2) and 4-column concept tables
        doc = Document(report["docx"]["path"])
        assert len(doc.tables[0].rows) == 3 and len(doc.tables[0].columns) == 2, "Hero + metadata must be one unified 3x2 table"
        four_col_tables = [t for t in doc.tables if len(t.columns) == 4]
        assert len(four_col_tables) == len(SAMPLE_GUIDE["modules"]), "Each module must have a 4-column concepts table"
        headers = [c.text.strip() for c in four_col_tables[0].rows[0].cells]
        assert headers == [
            "Kiến thức cốt lõi",
            "Cách học hiệu quả",
            "Giải thích kiến thức",
            "Nguồn học chọn lọc",
        ], f"Unexpected 4-col headers: {headers}"

        # Verify Section 6 (Next Steps) renders context, deep_dive, broaden, and mastery_advice
        all_para_text = "\n".join(p.text for p in doc.paragraphs)
        all_table_text = "\n".join(c.text for t in doc.tables for r in t.rows for c in r.cells)
        assert "6. Hướng đi tiếp theo (Lộ trình lên Master)" in all_para_text, "Missing Section 6 heading"
        assert "Lời khuyên để đạt trình độ Master" in all_para_text, "Missing mastery_advice"
        assert "Đi chuyên sâu (Đào sâu ngách hiện tại)" in all_table_text, "Missing deep_dive callout"
        assert "Mở rộng (Khám phá thêm trong ngành rộng)" in all_table_text, "Missing broaden callout"
        assert "Helm Official Docs" in all_table_text and "Terraform Tutorials" in all_table_text, "Missing next_steps resources"

        # Backwards-compatibility check: guide JSON without next_steps still builds cleanly
        legacy = {k: v for k, v in SAMPLE_GUIDE.items() if k != "next_steps"}
        legacy_dir = tmp_dir / "LEGACY-CHECK"
        legacy_dir.mkdir(parents=True, exist_ok=True)
        legacy_json = legacy_dir / "guide_data.json"
        legacy_json.write_text(json.dumps(legacy, ensure_ascii=False, indent=2), encoding="utf-8")
        res_legacy = subprocess.run(
            [sys.executable, str(SCRIPT), "--input", str(legacy_json), "--out-dir", str(legacy_dir), "--docx-only"],
            capture_output=True,
            text=True,
        )
        assert res_legacy.returncode == 0, f"Legacy build without next_steps failed:\n{res_legacy.stderr}"
        legacy_doc = Document(json.loads(res_legacy.stdout)["docx"]["path"])
        assert "6. Hướng đi tiếp theo" not in "\n".join(p.text for p in legacy_doc.paragraphs)
        print("ALL CHECKS PASSED")


if __name__ == "__main__":
    main()
