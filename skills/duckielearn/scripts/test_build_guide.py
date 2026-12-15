#!/usr/bin/env python3
"""Self-test for build_guide.py: validates Vietnamese PNG, DOCX, and PDF output."""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path

SCRIPT = Path(__file__).parent / "build_guide.py"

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
        "Kubernetes (K8s) là hệ thống điều phối container giúp ứng dụng tự phục hồi, mở rộng và cập nhật không gián đoạn. Thay vì đọc tài liệu theo thứ tự bảng chữ cái, bạn chỉ cần nắm 4 khối cốt lõi: Kiến trúc & Workload, Kết nối mạng & Cấu hình, Lưu trữ & Gỡ lỗi, rồi ghép tất cả vào một dự án hoàn chỉnh.",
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
                    "resources": [
                        {"title": "Kubernetes Components (Docs)", "url": "https://kubernetes.io/docs/concepts/overview/components/", "note": "Đọc mục Control Plane & Node"},
                        {"title": "Kubernetes Basics Interactive", "url": "https://kubernetes.io/docs/tutorials/kubernetes-basics/", "note": "Module 1–2"}
                    ]
                },
                {
                    "name": "Pod, ReplicaSet & Deployment",
                    "why": "Deployment là đơn vị triển khai thực tế giúp tự hồi sinh Pod và rolling update.",
                    "how_to_learn": "So sánh sự khác nhau giữa tạo Pod trực tiếp và tạo qua Deployment; thử xóa Pod xem K8s tự tạo lại.",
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
                    "resources": [
                        {"title": "Service (Official Docs)", "url": "https://kubernetes.io/docs/concepts/services-networking/service/", "note": "Chỉ tập trung ClusterIP & NodePort"},
                        {"title": "Ingress (Official Docs)", "url": "https://kubernetes.io/docs/concepts/services-networking/ingress/", "note": "Đọc phần Path-based routing"}
                    ]
                },
                {
                    "name": "ConfigMap & Secret",
                    "why": "Giúp dùng chung 1 image cho nhiều môi trường mà không hardcode mật khẩu.",
                    "how_to_learn": "Thử truyền ConfigMap qua biến môi trường (envFrom) và mount Secret dạng file.",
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
                    "resources": [
                        {"title": "Persistent Volumes (Docs)", "url": "https://kubernetes.io/docs/concepts/storage/persistent-volumes/", "note": "Nắm luồng Pod → PVC → PV"}
                    ]
                },
                {
                    "name": "Liveness/Readiness Probes & Troubleshooting",
                    "why": "80% thời gian vận hành là kiểm tra vì sao Pod không Ready hoặc bị OOMKilled.",
                    "how_to_learn": "Thuộc bộ 4 lệnh vàng: `get`, `describe`, `logs --previous`, `exec -it`.",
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
    ]
}


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        json_path = tmp_dir / "guide_data.json"
        out_dir = tmp_dir / "out"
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
        print("ALL CHECKS PASSED")


if __name__ == "__main__":
    main()
