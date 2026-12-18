"""
tools/migrate_t12_tracking.py — Migrate T12/2026 real tracking data into Tracking v2 workbooks.

Reads the December 2026 tracking context (including Dec 14-15 user updates) and outputs:
- task_tracking_12_2026_v2.xlsx (Tổng hợp Dashboard + Master_Tasks + Issue_Bug_Log + 23 Daily tabs, zero Task_ID/Loại việc)
- project_tracking_12_2026_v2.xlsx (FSD_Mockup_Log + Module_Overview + Chart)
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Any, Dict, List

from core.xlsx.tracker_v2 import (
    build_monthly_task_workbook,
    build_project_tracking_v2_workbook,
)

DEFAULT_OUT_DIR = Path(r"D:\Check_task\T12")


def build_t12_master_tasks() -> List[Dict[str, Any]]:
    """Return deduplicated Master_Tasks extracted from 01-12..15-12 logs (no Task_ID / Loại việc)."""
    return [
        {
            "module": "ESS",
            "feature_code": "ESS.Lịch sử (6 cụm)",
            "name": "Fix điểm cần làm rõ ESS & cập nhật FSD cho 6 cụm tính năng lịch sử",
            "deadline": "02/12/2026",
            "notes": "Hoàn thành 02/12",
        },
        {
            "module": "ESS",
            "feature_code": "ESS.FR.001 / HRM.FR.010",
            "name": "Nghiên cứu nghiệp vụ thêm mới -> phê duyệt trên ESS.FR.001 và HRM.FR.010",
            "deadline": "01/12/2026",
            "notes": "Hoàn thành 01/12",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.FR.010",
            "name": "Thiết lập Thông số nhân sự bắt buộc nhập các trường trong Hồ sơ nhân viên",
            "deadline": "04/12/2026",
            "notes": "Log tới 02/12, chưa chốt hoàn tất",
        },
        {
            "module": "ESS",
            "feature_code": "ESS.FR.079 / HRM.FR.025",
            "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
            "deadline": "10/12/2026",
            "notes": "Đã review chị Thi/chị Hạnh và commit repo ngày 10/12",
        },
        {
            "module": "HRM",
            "feature_code": "ESS.FR.001 / HRM.FR.010",
            "name": "Chỉnh cơ chế chọn Loại thay đổi trong Hồ sơ nhân viên ESS và HRM",
            "deadline": "02/12/2026",
            "notes": "Hoàn thành 02/12",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.HĐLĐ",
            "name": "Sửa tính năng Tạm hoãn HĐLĐ theo feedback & mô tả nghiệp vụ sang TMS/PRM/SIM",
            "deadline": "07/12/2026",
            "notes": "Đã tổng hợp căn cứ pháp lý chờ review chốt (04/12), chưa cập nhật lại",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.Cảnh báo",
            "name": "Cập nhật FSD và Artifact cho Tổng quan cảnh báo",
            "deadline": "05/12/2026",
            "notes": "Cần cập nhật tiếp trạng thái hoàn tất",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.001",
            "name": "Test báo cáo Danh sách nhân viên theo thời gian (52 cột & 6 nhóm mốc)",
            "deadline": "09/12/2026",
            "notes": "Phát hiện 18 lỗi (chi tiết tại Issue_Bug_Log); đã chốt 11 điểm nghiệp vụ",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.FR.009",
            "name": "Fix & bổ sung nghiệp vụ bắt buộc Ngày hết hạn HĐLĐ có thời hạn tại HRM.FR.009",
            "deadline": "09/12/2026",
            "notes": "Phát hiện khi test HRM.RP.001, đã chốt rule hoàn tất 09/12",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.Tuổi",
            "name": "Test báo cáo Danh sách nhân viên theo tuổi",
            "deadline": "11/12/2026",
            "notes": "Bắt đầu từ 09/12, chưa ghi nhận hoàn thành",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.QTLV",
            "name": "Chỉnh Business Rule & đồng bộ giao diện Quá trình làm việc (QTLV)",
            "deadline": "12/12/2026",
            "notes": "Cho phép sửa bản ghi ở mọi trạng thái + thêm nút sửa trên khối lịch sử",
        },
        {
            "module": "ESS",
            "feature_code": "ESS.FR.079",
            "name": "Chỉnh giao diện khung chọn đơn vị ESS.FR.079 & khối lịch sử phụ thuộc",
            "deadline": "11/12/2026",
            "notes": "Hoàn thành 11/12",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.001",
            "name": "Cập nhật FSD, giao diện cho báo cáo Danh sách nhân viên theo thời gian và đẩy lên repo",
            "deadline": "14/12/2026",
            "notes": "Hoàn thành 14/12 (điều chỉnh nghiệp vụ, popup Điều kiện báo cáo & đẩy repo)",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.QTLV",
            "name": "Test màn hình Quá trình làm việc",
            "deadline": "14/12/2026",
            "notes": "Bắt đầu test ngày 11/12",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.Tuổi",
            "name": "Viết FSD cho báo cáo Danh sách nhân viên theo tuổi",
            "deadline": "15/12/2026",
            "notes": "Kế hoạch dự kiến từ 10/12",
        },
        {
            "module": "ESS",
            "feature_code": "ESS.FR.079",
            "name": "Chốt giao diện, cập nhật nghiệp vụ của màn Đăng ký NPT",
            "deadline": "15/12/2026",
            "notes": "Hoàn thành 15/12 (FE, BE, TEST, DEV-TEST, TASK, mock, AC-25)",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.AD.000",
            "name": "Cập nhật giao diện, FSD của màn hình Thông số nhân sự",
            "deadline": "15/12/2026",
            "notes": "Hoàn thành 15/12 (Thông số 20 còn 6 nhóm trường, BR-50, FE/BE/TEST)",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.MD.022",
            "name": "Thêm giá trị khởi tạo cho danh mục Quan hệ gia đình",
            "deadline": "15/12/2026",
            "notes": "Hoàn thành 15/12 (17 giá trị QHGD01-QHGD17, BR-18, AC-04)",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.002",
            "name": "Cập nhật FSD, giao diện cho báo cáo Danh sách nhân viên theo thời gian và đẩy lên repo",
            "deadline": "14/12/2026",
            "notes": "Hoàn thành 14/12 (đồng bộ theo HRM.RP.001, xem trước full màn hình)",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.003",
            "name": "Cập nhật FSD, giao diện cho báo cáo Danh sách nhân viên theo thời gian và đẩy lên repo",
            "deadline": "14/12/2026",
            "notes": "Hoàn thành 14/12 (đồng bộ theo HRM.RP.001, xem trước full màn hình)",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.RP.004",
            "name": "Cập nhật giao diện, FSD và chốt nghiệp vụ với chị Thi của màn báo cáo Danh sách nhân viên luân chuyển",
            "deadline": "16/12/2026",
            "notes": "Đang thực hiện 15/12, dự kiến tiếp tục 16/12",
        },
        {
            "module": "HRM",
            "feature_code": "HRM.MD.087",
            "name": "Cập nhật giao diện, nghiệp vụ sau khi chốt",
            "deadline": "15/12/2026",
            "notes": "Hoàn thành 15/12 (7 loại nghỉ việc mới + cột Phân loại báo cáo)",
        },
    ]


def build_t12_issues() -> List[Dict[str, Any]]:
    """Return structured QA bugs (18+ items) and open questions linked by `Mã tính năng`."""
    bugs_rp001 = [
        ("High", "Vẫn hiển thị nhân viên đã thôi việc trước Đến ngày"),
        ("High", "Hiển thị nhân viên chưa có Ngày vào công ty"),
        ("High", "Ngày vào công ty bị thay đổi theo tham số Đến ngày"),
        ("High", "Khối, Phòng ban, Bộ phận lấy theo tầng cây đơn vị, đơn vị từ tầng 4 trở xuống bị mất"),
        ("Medium", "Các cột Ngày sinh, Tuổi, Dân tộc, Tôn giáo bị trống dữ liệu"),
        ("Medium", "Cột Đảng viên bị trống dữ liệu"),
        ("Medium", "Các cột Bằng cấp, Chuyên ngành, Trường bị trống dữ liệu"),
        ("Medium", "Các cột Hộ khẩu thường trú, Nơi ở hiện nay bị trống dữ liệu"),
        ("Medium", "Nơi sinh bị trống khi hồ sơ chỉ nhập Tỉnh/Xã"),
        ("Medium", "Cột BHTN không đọc đúng cờ tham gia BHTN"),
        ("Low", "Tiêu đề báo cáo lặp chữ 'Công ty Công ty'"),
        ("Low", "Dòng Đơn vị hiển thị tên công ty khi không chọn đơn vị; không chọn Công ty phải in tên Tập đoàn"),
        ("High", "Che dữ liệu nhạy cảm không thống nhất theo vai trò; cột Đoàn viên đánh dấu sai người"),
    ]
    issues: List[Dict[str, Any]] = []
    idx = 1
    for sev, desc in bugs_rp001:
        issues.append(
            {
                "issue_id": f"ISS-{idx:03d}",
                "feature_code": "HRM.RP.001",
                "issue_type": "Bug QA",
                "severity": sev,
                "description": desc,
                "found_date": "08/12/2026",
                "status": "Đang xử lý / Chờ Dev",
                "notes": "Đã tổng hợp gửi người giữ HRM.RP ngày 09/12",
            }
        )
        idx += 1

    other_bugs = [
        ("HRM.FR.010", "Bug QA", "Critical", "Lưu Trình độ học vấn hoặc Trình độ văn hóa bị lỗi HTTP 500", "08/12/2026", "Mở", "Phát hiện khi chuẩn bị dữ liệu test HRM.RP.001"),
        ("HRM.FR.010", "Bug QA", "Critical", "Form hồ sơ trả về giá trị đã che (masked), khi lưu lại ghi đè đè mất dữ liệu thật", "08/12/2026", "Mở", "Cần chặn ghi đè các field đang mask"),
        ("HRM.FR.014", "Bug QA", "High", "Hợp đồng 12 tháng không tự tính Ngày hết hạn", "08/12/2026", "Mở", "Kiểm tra đồng bộ lại với HRM.FR.009"),
        ("OFB.FR.001", "Bug QA", "Low", "Thông báo lỗi còn nội dung cũ 'tắt cờ nháp'", "08/12/2026", "Mở", "Cần cập nhật lại message chuẩn"),
        ("OFB.FR.001", "Bug QA", "High", "Đã ký quyết định thôi việc nhưng Tình trạng làm việc vẫn là Working", "08/12/2026", "Mở", "Ảnh hưởng trực tiếp dữ liệu lọc người nghỉ việc ở HRM.RP.001"),
        ("HRM.MD", "Thiếu danh mục / Hạ tầng", "Medium", "DEV thiếu danh mục Đoàn TNCS và chức vụ Đoàn viên", "09/12/2026", "Mở", "Cần DEV bổ sung master data để map báo cáo"),
        ("SYS.FR.009", "Điểm cần chốt / Open Question", "Medium", "Cần review lại để chốt cấu hình màn setup Khối hướng dẫn lập đơn (SCR-08)", "08/12/2026", "Mở", "Liên quan popup Hướng dẫn lập đơn Đăng ký NPT"),
        ("ESS.FR.079", "Điểm cần chốt / Open Question", "Medium", "Chốt phương án xử lý khi MST nhân viên trống (Mẫu 07 cho phép đăng ký NPT và MST)", "08/12/2026", "Mở", "Cần xác nhận rule validate MST"),
        ("ESS.FR.079", "Điểm cần chốt / Open Question", "Medium", "Kiểm tra bộ cột file Xuất Excel đã đủ tiêu chí cho mẫu 20-ĐKT-TH chưa", "08/12/2026", "Mở", "Đối chiếu mẫu 20-ĐKT-TH"),
        ("ESS.FR.079", "Điểm cần chốt / Open Question", "Medium", "Xem lại Business Rule cho điều kiện đăng ký NPT & chỉnh màn Phê duyệt / Yêu cầu của tôi", "09/12/2026", "Đã đóng", "Đã chốt quy trình và commit repo ngày 10/12"),
        ("HRM.HĐLĐ", "Điểm cần chốt / Open Question", "High", "Chờ review chốt căn cứ pháp lý và mô tả nghiệp vụ Tạm hoãn HĐLĐ sang TMS/PRM/SIM", "04/12/2026", "Mở", "Đã lên dự kiến chốt từ 04/12 nhưng chưa có buổi review"),
    ]
    for f_code, i_type, sev, desc, dt, st, note in other_bugs:
        issues.append(
            {
                "issue_id": f"ISS-{idx:03d}",
                "feature_code": f_code,
                "issue_type": i_type,
                "severity": sev,
                "description": desc,
                "found_date": dt,
                "status": st,
                "notes": note,
            }
        )
        idx += 1

    return issues


def build_t12_daily_logs() -> Dict[str, Dict[str, List[Dict[str, Any]]]]:
    """Return daily progress rows and next-day plans for 01-12..15-12 (separate module + feature_code)."""
    return {
        "01-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.Lịch sử (6 cụm)",
                    "name": "Fix điểm cần làm rõ ESS & cập nhật FSD cho 6 cụm tính năng lịch sử",
                    "status": "Đang thực hiện",
                    "notes": "Rà soát điểm cần làm rõ ESS trong 6 cụm tính năng lịch sử",
                },
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.001 / HRM.FR.010",
                    "name": "Nghiên cứu nghiệp vụ thêm mới -> phê duyệt trên ESS.FR.001 và HRM.FR.010",
                    "status": "Hoàn thành",
                    "notes": "Hoàn tất nghiên cứu luồng thêm mới -> phê duyệt ESS.FR.001 & HRM.FR.010",
                },
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Đang thực hiện",
                    "notes": "Nghiên cứu nghiệp vụ & phương án thiết kế Đăng ký Người phụ thuộc",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.FR.010",
                    "name": "Thiết lập Thông số nhân sự bắt buộc nhập các trường trong Hồ sơ nhân viên",
                    "status": "Đang thực hiện",
                    "notes": "Khảo sát thiết lập Thông số nhân sự cho trường bắt buộc Hồ sơ NV",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "ESS.Lịch sử (6 cụm)", "name": "Cập nhật FSD cho 6 cụm lịch sử"},
                {"module": "ESS", "feature_code": "ESS.FR.079 / HRM.FR.025", "name": "Tiếp tục nghiên cứu phương án thiết kế Đăng ký NPT"},
                {"module": "HRM", "feature_code": "HRM.FR.010", "name": "Tiếp tục thiết lập Thông số nhân sự"},
            ],
        },
        "02-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.Lịch sử (6 cụm)",
                    "name": "Fix điểm cần làm rõ ESS & cập nhật FSD cho 6 cụm tính năng lịch sử",
                    "status": "Hoàn thành",
                    "notes": "Đã cập nhật xong FSD cho 6 cụm lịch sử",
                },
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Đang thực hiện",
                    "notes": "Tiếp tục phương án thiết kế tính năng Đăng ký Người phụ thuộc",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.FR.010",
                    "name": "Thiết lập Thông số nhân sự bắt buộc nhập các trường trong Hồ sơ nhân viên",
                    "status": "Đang thực hiện",
                    "notes": "Rà soát các trường bắt buộc trong Hồ sơ nhân viên",
                },
                {
                    "module": "HRM",
                    "feature_code": "ESS.FR.001 / HRM.FR.010",
                    "name": "Chỉnh cơ chế chọn Loại thay đổi trong Hồ sơ nhân viên ESS và HRM",
                    "status": "Hoàn thành",
                    "notes": "Chốt cơ chế chọn Loại thay đổi trong Hồ sơ nhân viên ESS & HRM",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.HĐLĐ",
                    "name": "Sửa tính năng Tạm hoãn HĐLĐ theo feedback & mô tả nghiệp vụ sang TMS/PRM/SIM",
                    "status": "Đang thực hiện",
                    "notes": "Sửa theo feedback, mô tả phát sinh tạm hoãn cho TMS, PRM, SIM",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.Cảnh báo",
                    "name": "Cập nhật FSD và Artifact cho Tổng quan cảnh báo",
                    "status": "Đang thực hiện",
                    "notes": "Cập nhật FSD, Artifact cho Tổng quan cảnh báo",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "ESS.FR.079 / HRM.FR.025", "name": "Tiếp tục nghiên cứu phương án Đăng ký NPT"},
                {"module": "HRM", "feature_code": "HRM.FR.010", "name": "Hoàn thiện Thông số nhân sự"},
                {"module": "HRM", "feature_code": "HRM.HĐLĐ", "name": "Mô tả chi tiết tạm hoãn cho TMS, PRM, SIM"},
                {"module": "HRM", "feature_code": "HRM.Cảnh báo", "name": "Hoàn thiện FSD/Artifact Tổng quan cảnh báo"},
            ],
        },
        "03-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Đang thực hiện",
                    "notes": "Tiếp tục thiết kế nghiệp vụ Đăng ký Người phụ thuộc",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.HĐLĐ",
                    "name": "Sửa tính năng Tạm hoãn HĐLĐ theo feedback & mô tả nghiệp vụ sang TMS/PRM/SIM",
                    "status": "Đang thực hiện",
                    "notes": "Mô tả nghiệp vụ phát sinh tạm hoãn HĐLĐ cho phân hệ TMS",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "ESS.FR.079 / HRM.FR.025", "name": "Xây dựng artifact & mô tả màn thêm mới NPT"},
                {"module": "HRM", "feature_code": "HRM.HĐLĐ", "name": "Chỉnh mô tả & tổng hợp căn cứ pháp lý chờ review"},
            ],
        },
        "04-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Đang thực hiện",
                    "notes": "Xây dựng artifact, mô tả nghiệp vụ cho màn thêm mới Người phụ thuộc",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.HĐLĐ",
                    "name": "Sửa tính năng Tạm hoãn HĐLĐ theo feedback & mô tả nghiệp vụ sang TMS/PRM/SIM",
                    "status": "Chờ Review / Chờ Dev",
                    "notes": "Chỉnh mô tả/UI, tổng hợp căn cứ pháp lý và suy luận để chờ review",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "", "name": "review artifact của màn thêm mới Người phụ thuộc với chị Thi"},
                {"module": "HRM", "feature_code": "", "name": "review tính năng Tạm hoãn để chốt tính năng"},
            ],
        },
        "08-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Đang thực hiện",
                    "notes": "Cập nhật mock Artifact full quy trình ESS·QT15 (Mẫu 07/TT90, WFS, ESS.FR.036, SYS.FR.009) — chi tiết tại FSD_Mockup_Log",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.001",
                    "name": "Test báo cáo Danh sách nhân viên theo thời gian (52 cột & 6 nhóm mốc)",
                    "status": "Đang thực hiện",
                    "notes": "Test HRM.RP.001 phát hiện 18 lỗi (13 lỗi RP.001 + 5 lỗi FR.010/FR.014/OFB) — đã tách vào Issue_Bug_Log",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "ESS.FR.079 / HRM.FR.025", "name": "Review với chị Thi và chị Hạnh để chốt quy trình Đăng ký NPT"},
                {"module": "HRM", "feature_code": "HRM.RP.001", "name": "Tiếp tục test sâu HRM.RP.001 & chốt điểm nghiệp vụ"},
            ],
        },
        "09-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Chờ Review / Chờ Dev",
                    "notes": "Review với chị Thi & chị Hạnh: chốt thêm 4 cột đơn ESS.FR.079, 3 ô HRM.FR.025, luồng duyệt & trạng thái Thu hồi",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.001",
                    "name": "Test báo cáo Danh sách nhân viên theo thời gian (52 cột & 6 nhóm mốc)",
                    "status": "Hoàn thành",
                    "notes": "Test đủ 10 NV/6 nhóm/5 mốc, đối chiếu 52 cột Excel & CSV, chốt 11 điểm nghiệp vụ và gửi DS lỗi",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.FR.009",
                    "name": "Fix & bổ sung nghiệp vụ bắt buộc Ngày hết hạn HĐLĐ có thời hạn tại HRM.FR.009",
                    "status": "Hoàn thành",
                    "notes": "Chốt rule bắt buộc Ngày hết hạn HĐLĐ có thời hạn (dấu *, báo lỗi khi trống)",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.Tuổi",
                    "name": "Test báo cáo Danh sách nhân viên theo tuổi",
                    "status": "Đang thực hiện",
                    "notes": "Bắt đầu test báo cáo Danh sách nhân viên theo tuổi",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "ESS.FR.079 / HRM.FR.025", "name": "Hoàn thiện tiếp các điểm còn lại của quy trình Đăng ký NPT"},
                {"module": "HRM", "feature_code": "HRM.RP.Tuổi", "name": "Test báo cáo Danh sách nhân viên theo tuổi"},
            ],
        },
        "10-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079 / HRM.FR.025",
                    "name": "Nghiên cứu & thiết kế full quy trình Đăng ký Người phụ thuộc (Mẫu 07/TT90)",
                    "status": "Hoàn thành",
                    "notes": "Hoàn thiện 8 mục ESS.FR.079, ESS.FR.001, HRM.FR.025 (tỷ giá PRM.FR.007, thu hồi, lịch sử phụ thuộc). Đã commit lên repo",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.QTLV",
                    "name": "Chỉnh Business Rule & đồng bộ giao diện Quá trình làm việc (QTLV)",
                    "status": "Đang thực hiện",
                    "notes": "Cho phép chỉnh sửa bản ghi QTLV ở mọi trạng thái, đồng bộ UI tình trạng & thêm nút sửa lịch sử",
                },
            ],
            "next_day": [
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.001",
                    "name": "Cập nhật FSD báo cáo HRM.RP.001",
                    "goal": "Làm FSD cho báo cáo Danh sách nhân viên theo thời gian",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.Tuổi",
                    "name": "Làm FSD cho báo cáo Danh sách nhân viên theo tuổi",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.QTLV",
                    "name": "Test tính năng phân hệ HRM (QTLV)",
                },
            ],
        },
        "11-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079",
                    "name": "Chỉnh giao diện khung chọn đơn vị ESS.FR.079 & khối lịch sử phụ thuộc",
                    "status": "Hoàn thành",
                    "notes": "Sửa lại khung chọn đơn vị cho màn ESS.FR.079 & đổi khối lịch sử phụ thuộc",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.001",
                    "name": "Cập nhật FSD báo cáo HRM.RP.001 (+20 cột mới, bộ lọc & quy tắc định dạng)",
                    "status": "Đang thực hiện",
                    "notes": "Cập nhật FSD HRM.RP.001: +20 cột mới, bộ lọc chuẩn, UI điều kiện, quy tắc xuất file & mapping",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.QTLV",
                    "name": "Test màn hình Quá trình làm việc",
                    "status": "Đang thực hiện",
                    "notes": "Test màn hình Quá trình làm việc",
                },
            ],
            "next_day": [
                {"module": "HRM", "feature_code": "HRM.RP.001", "name": "Tiếp tục hoàn thiện FSD HRM.RP.001"},
                {"module": "HRM", "feature_code": "HRM.QTLV", "name": "Tiếp tục test màn hình Quá trình làm việc"},
            ],
        },
        "14-12": {
            "today": [
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079",
                    "name": "Cập nhật FSD, giao diện theo feedback",
                    "status": "Đang thực hiện",
                    "notes": (
                        "ESS.FR.079 – Đăng ký người phụ thuộc\n\n"
                        "Hộp chọn người thân:\n"
                        "Tích chọn không làm danh sách cuộn về đầu.\n"
                        "Khi hộp mở, trang đứng yên.\n"
                        "Bỏ câu \"Cần nhập tỷ lệ…\".\n"
                        "Người thân đang chờ duyệt vẫn chọn được.\n"
                        "Chỉ hiện mối quan hệ thuộc thông số 20 (Khác và Anh/Chị/Em họ không hiện).\n"
                        "Lưới:\n"
                        "Rút gọn tiêu đề cột.\n"
                        "Ô Cắt/Gia hạn gọn lại, có màu như nhãn trạng thái.\n"
                        "Ngày kết thúc mới hiện \"Nội dung cũ\" kèm nút Hoàn tác.\n"
                        "Nút lịch chọn được ngày.\n"
                        "Lưới có cả Đăng ký và Cắt thì dấu * nằm ở ô của từng dòng.\n"
                        "4 cột hộ chiếu chỉ hiện khi có người nước ngoài.\n"
                        "Tên giấy tờ chứng minh chỉ hiện khi rê chuột.\n"
                        "Câu kiểm tra (d), (f), (g), (h): viết lại thành câu liền, nêu rõ lý do.\n"
                        "Dải từ chối: dùng mã riêng MSG-ESS-371, sửa lỗi \"Cấp NaN\".\n"
                        "Điều kiện: xét theo cờ của HRM.MD.022. Con nuôi và con riêng được tính như Con.\n"
                        "Nơi ở hiện tại: lấy từ Địa chỉ đầy đủ của HRM.FR.025.\n"
                        "Trạng thái: sẽ sửa và cập nhật lên repo vào 15/12/2026"
                    ),
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.AD.000",
                    "name": "Cập nhật FSD, giao diện theo feedback",
                    "status": "Đang thực hiện",
                    "notes": (
                        "Thêm khối \"Mối quan hệ được đăng ký người phụ thuộc\", mặc định chọn sẵn 16 quan hệ, "
                        "không chọn Khác trong thông số 20, chỉnh lại giao diện phần Trường bắt buộc khi đăng ký NPT, "
                        "cập nhật điều kiện trong thông số linh động không fix cứng\n"
                        "Trạng thái: sẽ sửa và cập nhật lên repo vào 15/12/2026"
                    ),
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.MD.022",
                    "name": "Bổ sung mối quan hệ vào màn hình Danh mục",
                    "status": "Đang thực hiện",
                    "notes": (
                        "HRM.MD.022 – Quan hệ gia đình\n\n"
                        "Bộ giá trị khởi tạo: thêm 17 giá trị, thêm Con nuôi hợp pháp, Con riêng của vợ, "
                        "Con riêng của chồng, ông bà và các quan hệ liên quan.\n"
                        "Mã báo cáo thuế TNCN: 01 Con · 02 Vợ/Chồng · 03 Cha/Mẹ · 04 Khác.\n"
                        "Trạng thái: hoàn thiện dưới local, sẽ cập nhật lên repo vào 15/12/2026"
                    ),
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.001",
                    "name": "Cập nhật FSD, giao diện cho báo cáo Danh sách nhân viên theo thời gian và đẩy lên repo",
                    "status": "Hoàn thành",
                    "notes": "Điều chỉnh nghiệp vụ, cập nhật popup Điều kiện báo cáo",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.002",
                    "name": "Cập nhật FSD, giao diện cho báo cáo Danh sách nhân viên theo thời gian và đẩy lên repo",
                    "status": "Hoàn thành",
                    "notes": "Điều chỉnh nghiệp vụ, đồng bộ popup Điều kiện báo cáo theo màn HRM.RP.001, chỉnh màn xem trước thành full màn hình thay vì popup",
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.003",
                    "name": "Cập nhật FSD, giao diện cho báo cáo Danh sách nhân viên theo thời gian và đẩy lên repo",
                    "status": "Hoàn thành",
                    "notes": "Điều chỉnh nghiệp vụ, đồng bộ popup Điều kiện báo cáo theo màn HRM.RP.001, chỉnh màn xem trước thành full màn hình thay vì popup",
                },
            ],
            "next_day": [
                {"module": "ESS", "feature_code": "ESS.FR.079", "name": "Cập nhật FSD, giao diện theo feedback"},
                {"module": "HRM", "feature_code": "HRM.AD.000", "name": "Cập nhật FSD, giao diện theo feedback"},
                {"module": "HRM", "feature_code": "HRM.MD.022", "name": "Bổ sung mối quan hệ vào màn hình Danh mục"},
            ],
        },
        "15-12": {
            "today": [
                {
                    "module": "HRM",
                    "feature_code": "HRM.AD.000",
                    "name": "Cập nhật giao diện, FSD của màn hình Thông số nhân sự",
                    "status": "Hoàn thành",
                    "notes": (
                        "Thông số 20: khi thu gọn, khối trường bắt buộc vẫn hiện các trường đã chọn, gom theo tên nhóm. "
                        "Mở ra chỉ để chọn lại.\n"
                        "Còn 6 nhóm trường: bỏ nhóm Chứng minh nhân dân và nhóm Ghi chú & tệp đính kèm.\n"
                        "Tab Quốc tịch khác không có nhóm CCCD.\n"
                        "Khối hướng dẫn ban đầu (BR-50) có thêm quy tắc tính theo tháng.\n"
                        "FE, BE, TEST, DEV-TEST đã cập nhật theo. Riêng BE: CCCD không bắt buộc với người nước ngoài."
                    ),
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.004",
                    "name": "Cập nhật giao diện, FSD và chốt nghiệp vụ với chị Thi của màn báo cáo Danh sách nhân viên luân chuyển",
                    "status": "Đang thực hiện",
                    "notes": "Chỉnh lại giao diện tệp báo cáo, chỉnh nghiệp vụ về cách lấy dữ liệu về mốc thời gian và dữ liệu từng cột trong báo cáo",
                },
                {
                    "module": "ESS",
                    "feature_code": "ESS.FR.079",
                    "name": "Chốt giao diện, cập nhật nghiệp vụ của màn Đăng ký NPT",
                    "status": "Hoàn thành",
                    "notes": (
                        "Thời điểm giảm trừ so theo tháng/năm: lùi tháng là Cắt, nới tháng là Gia hạn, cùng tháng thì không đổi. "
                        "Ngày lưu đúng như người dùng nhập.\n"
                        "Người thân đã được nhân viên khác giảm trừ trong năm X: không chặn nữa, mặc định bắt đầu từ 01/01/(X+1).\n"
                        "Giấy tờ: người Việt Nam dùng CCCD (bỏ CMND), người nước ngoài dùng Hộ chiếu. Bỏ 4 cột hộ chiếu/địa chỉ.\n"
                        "Lưới: ô ngày bắt buộc còn trống có viền đỏ. Cột \"Điều kiện\" đổi tên thành \"Kết quả kiểm tra\". "
                        "Sửa câu (h) và MSG-ESS-366.\n"
                        "Đã cập nhật FE, BE, TEST, DEV-TEST, TASK và mock, thêm AC-25."
                    ),
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.MD.022",
                    "name": "Thêm giá trị khởi tạo cho danh mục Quan hệ gia đình",
                    "status": "Hoàn thành",
                    "notes": (
                        "Thêm mục §2.7 Bộ giá trị khởi tạo. Khi triển khai, hệ thống tạo sẵn 17 mối quan hệ từ QHGD01 đến QHGD17, "
                        "đều ở tình trạng Sử dụng và sắp xếp theo STT.\n"
                        "Danh sách bám theo Điều 4 Thông tư 87/2026 về người phụ thuộc, mỗi dòng ghi căn cứ đến khoản, điểm.\n"
                        "Mỗi giá trị có Mã, Tên viết tắt, Tên, Giới tính, Ghi chú và Mã dùng cho báo cáo thuế TNCN, "
                        "lấy theo tờ khai Mẫu 20-ĐKT-TH:\n"
                        "Mã 01 (Con): Con, Con nuôi hợp pháp, Con riêng của vợ, Con riêng của chồng.\n"
                        "Mã 02 (Vợ/Chồng): Vợ, Chồng.\n"
                        "Mã 03 (Cha/Mẹ): Bố, Mẹ, Cha/Mẹ nuôi, Cha/Mẹ vợ (chồng), Cha dượng/Mẹ kế.\n"
                        "Mã 04 (Khác): Anh/Chị/Em ruột, Ông/Bà nội, Ông/Bà ngoại, Cô/Dì/Chú/Bác/Cậu ruột, Cháu ruột, Khác.\n"
                        "Bật sẵn cờ: Là cha? cho Bố, Là mẹ? cho Mẹ, Là vợ? cho Vợ, Là chồng? cho Chồng, "
                        "Là con? cho Con, Con nuôi hợp pháp, Con riêng của vợ, Con riêng của chồng. "
                        "Màn ESS.FR.079 dùng các cờ này khi kiểm tra điều kiện người phụ thuộc.\n"
                        "Mẫu 07/XN-NPT-TNCN chỉ áp dụng cho quan hệ có mã 04.\n"
                        "Thêm BR-18: khi triển khai, hệ thống phải tạo đủ 17 giá trị, đúng mọi cột.\n"
                        "Thêm AC-04: mở màn trên hệ thống mới triển khai thì lưới có đủ 17 giá trị, "
                        "và QHGD07, QHGD08, QHGD09 có bật cờ Là con?.\n"
                        "Đóng câu hỏi mở #11 về bộ giá trị khởi tạo. Trước đây URD chỉ liệt kê một phần, còn mock chỉ có dữ liệu mẫu."
                    ),
                },
                {
                    "module": "HRM",
                    "feature_code": "HRM.MD.087",
                    "name": "Cập nhật giao diện, nghiệp vụ sau khi chốt",
                    "status": "Hoàn thành",
                    "notes": (
                        "Thêm 7 giá trị mới về loại nghỉ việc theo hệ thống cũ vào, chỉnh lại mã theo quy tắc URD-HRM-001\n"
                        "Thêm cột Phân loại báo cáo để phân loại Nghỉ việc tự nguyện và Nghỉ việc không tự nguyện"
                    ),
                },
            ],
            "next_day": [
                {
                    "module": "HRM",
                    "feature_code": "HRM.RP.004",
                    "name": "Cập nhật giao diện, FSD và chốt nghiệp vụ với chị Thi của màn báo cáo Danh sách nhân viên luân chuyển",
                },
            ],
        },
    }


def build_t12_fsd_entries() -> List[Dict[str, Any]]:
    """Return full FSD & Mockup specification records separated out of daily notes."""
    return [
        {
            "date": "02/12/2026",
            "module": "ESS",
            "code": "ESS.Lịch sử",
            "name": "Cụm 6 tính năng lịch sử nhân sự ESS",
            "type": "Chỉnh sửa",
            "rules": "Làm rõ và chuẩn hóa nghiệp vụ các điểm vướng về ESS trong cụm 6 tính năng lịch sử.",
            "ui": "Cập nhật tài liệu FSD cho đủ 6 cụm lịch sử.",
            "status": "Đã chốt",
            "notes": "Hoàn thành 02/12",
            "task_id": "ESS-01",
        },
        {
            "date": "02/12/2026",
            "module": "HRM",
            "code": "ESS.FR.001 / HRM.FR.010",
            "name": "Hồ sơ nhân viên — Cơ chế chọn Loại thay đổi & Phê duyệt thêm mới",
            "type": "Chỉnh sửa",
            "rules": "Nghiên cứu luồng thêm mới -> phê duyệt trên ESS.FR.001 & HRM.FR.010; chỉnh cơ chế chọn Loại thay đổi thống nhất giữa ESS và HRM.",
            "ui": "Đồng bộ dropdown/cơ chế chọn Loại thay đổi trên màn hình ESS & HRM.",
            "status": "Đã chốt",
            "notes": "Hoàn thành 01–02/12",
            "task_id": "HRM-02",
        },
        {
            "date": "04/12/2026",
            "module": "HRM",
            "code": "HRM.HĐLĐ",
            "name": "Tạm hoãn hợp đồng lao động (liên thông TMS, PRM, SIM)",
            "type": "Chỉnh sửa",
            "rules": "Sửa lại tính năng Tạm hoãn HĐLĐ theo feedback; bổ sung mô tả nghiệp vụ phát sinh tạm hoãn cho phân hệ TMS, PRM, SIM; tổng hợp căn cứ pháp lý.",
            "ui": "Chỉnh sửa giao diện và mô tả nghiệp vụ màn Tạm hoãn HĐLĐ.",
            "status": "Chờ Review",
            "notes": "Chờ buổi review chốt căn cứ pháp lý",
            "task_id": "HRM-03",
        },
        {
            "date": "09/12/2026",
            "module": "HRM",
            "code": "HRM.FR.009",
            "name": "Thêm mới nhân viên — Ràng buộc Ngày hết hạn HĐLĐ",
            "type": "Bổ sung",
            "rules": "Ngày hết hạn bắt buộc khi loại HĐ có thời hạn (báo lỗi nếu để trống, không cho Hoàn tất). Loại không xác định thời hạn thì khóa, để trống. Ngày hết hạn tự tính theo Thời gian hiệu lực.",
            "ui": "Ô Ngày hết hạn hiển thị dấu * bắt buộc khi hợp đồng có thời hạn.",
            "status": "Đã chốt",
            "notes": "Phát hiện khi test HRM.RP.001, chốt ngày 09/12",
            "task_id": "HRM-06",
        },
        {
            "date": "10/12/2026",
            "module": "ESS",
            "code": "ESS.FR.079",
            "name": "Đăng ký người phụ thuộc (QT15, Mẫu 07/XN-NPT-TNCN TT 90/2026)",
            "type": "Tạo mới",
            "rules": (
                "1. Phạm vi: Bỏ màn DS đơn, theo dõi ở ESS.FR.036; tối đa 1 đơn Tạo mới/NV; sửa đơn Từ chối vào thẳng chế độ sửa.\n"
                "2. Lưới NPT: Loại YC tự xác định theo HRM.FR.025; thêm 4 cột (Mất NLHVDS, Người khuyết tật, Tỷ lệ suy giảm <=100%, Thu nhập BQ tháng quy đổi tỷ giá PRM.FR.007); con <18 tuổi hiện '---'; vượt thu nhập tối đa/thiếu thông tin/đã là NPT của NV khác -> chặn gửi.\n"
                "3. Luồng duyệt WFS (WFS.CORE.005): Chỉ Xác nhận (không Trả về/Từ chối); người gửi nằm trong nhóm duyệt -> bỏ khỏi cấp, chỉ có người gửi -> chuyển QLTT; hỗ trợ Thu hồi đơn Chờ phê duyệt."
            ),
            "ui": "Thẻ NV ghim khi cuộn; dải xanh đơn nháp; hộp xác nhận chuẩn; nút hành động theo trạng thái; 1 ô Giấy UQ 41/UQ-ĐKT & Bảng kê Mẫu 07 có điều kiện; khung chọn đơn vị mới.",
            "status": "Đã chốt",
            "notes": "Đã review chị Thi/chị Hạnh (09/12), commit repo (10/12), tinh chỉnh UI (11/12)",
            "task_id": "ESS-03",
        },
        {
            "date": "10/12/2026",
            "module": "HRM",
            "code": "HRM.FR.025",
            "name": "Quan hệ gia đình — Đồng bộ thông tin Phụ thuộc gia cảnh",
            "type": "Bổ sung",
            "rules": "Đơn ESS.FR.079 duyệt xong ghi 3 trường (Mất NLHVDS, Người khuyết tật, Tỷ lệ suy giảm <=100%) vào hồ sơ; tắt Phụ thuộc gia cảnh tự xóa trắng; Thu nhập BQ tháng chỉ nằm trên đơn; bổ sung 3 cột vào mẫu nhập/xuất Excel.",
            "ui": "Lưới thêm 4 cột; Form cụm Hộ chiếu thêm Nơi thường trú; Khối Phụ thuộc gia cảnh thêm 2 công tắc, 2 ô nhập + nút Lịch sử phụ thuộc mở khoảng đã lưu trữ.",
            "status": "Đã chốt",
            "notes": "Đã cập nhật FE/BE spec & kịch bản kiểm thử, commit repo 10/12",
            "task_id": "ESS-03",
        },
        {
            "date": "10/12/2026",
            "module": "ESS",
            "code": "ESS.FR.001 / SYS.FR.009",
            "name": "Hồ sơ NV (Quan hệ gia đình) & Hướng dẫn lập đơn NPT",
            "type": "Bổ sung",
            "rules": "ESS.FR.001 lọc Người phụ thuộc kèm số người, nút Đăng ký NPT ẩn nếu thiếu quyền, mối quan hệ theo HRM.MD.022; ESS.FR.036 thêm vùng Đăng ký NPT; SYS.FR.009 thêm popup Hướng dẫn lập đơn (SCR-08).",
            "ui": "Thêm cột Mã đơn trên ESS.FR.001/HRM.FR.025; popup SCR-08 trên SYS.FR.009.",
            "status": "Chờ Review",
            "notes": "Cần review chốt phần setup Khối hướng dẫn SYS.FR.009",
            "task_id": "ESS-03",
        },
        {
            "date": "10/12/2026",
            "module": "HRM",
            "code": "HRM.QTLV",
            "name": "Quá trình làm việc — Chỉnh sửa bản ghi đa trạng thái",
            "type": "Chỉnh sửa",
            "rules": "Cho phép chỉnh sửa dù bản ghi QTLV ở bất kỳ trạng thái nào.",
            "ui": "Đồng bộ giao diện tình trạng; thêm nút Sửa trên khối lịch sử của mỗi bản ghi QTLV.",
            "status": "Đang soạn thảo",
            "notes": "Đang test màn hình QTLV ngày 11/12",
            "task_id": "HRM-08",
        },
        {
            "date": "11/12/2026",
            "module": "HRM",
            "code": "HRM.RP.001",
            "name": "Báo cáo Danh sách nhân viên theo thời gian (52 cột)",
            "type": "Bổ sung",
            "rules": "Chốt 11 điểm nghiệp vụ: Ngày vào lấy từ hồ sơ, che dữ liệu theo vai trò, không chọn Công ty in tên Tập đoàn, phân trang 20 dòng/trang, CSV 1 dòng tiêu đề không chân ký, bổ sung quy tắc lấy dữ liệu 20 cột mới.",
            "ui": "Add 20 cột mới; bộ lọc theo chuẩn bộ lọc nhân viên; chỉnh UI điều kiện báo cáo; quyền Xem ẩn nút Tải xuống.",
            "status": "Đang soạn thảo",
            "notes": "Đang cập nhật FSD theo kết quả test ngày 09/12",
            "task_id": "HRM-09",
        },
    ]


def _build_with_lock_fallback(builder_fn: Any, target: Path, **kwargs: Any) -> Path:
    """Write workbook to `target`, falling back to `_updated.xlsx` if Windows locks the open file."""
    try:
        builder_fn(target, **kwargs)
        return target
    except PermissionError:
        fallback = target.with_name(f"{target.stem}_updated{target.suffix}")
        builder_fn(fallback, **kwargs)
        print(f"[WARN] File đang mở/bị khóa bởi Excel ({target.name}) -> đã xuất bản mới tại: {fallback}")
        return fallback


def migrate_t12(out_dir: Path = DEFAULT_OUT_DIR, *, cleanup_stale: bool = True) -> Dict[str, str]:
    """Generate both Tracking v2 workbooks for December 2026 into `out_dir`."""
    out_dir.mkdir(parents=True, exist_ok=True)
    task_target = out_dir / "task_tracking_12_2026_v2.xlsx"
    task_out = _build_with_lock_fallback(
        build_monthly_task_workbook,
        task_target,
        year=2026,
        month=12,
        tasks=build_t12_master_tasks(),
        issues=build_t12_issues(),
        daily_logs=build_t12_daily_logs(),
    )
    proj_out = _build_with_lock_fallback(
        build_project_tracking_v2_workbook,
        out_dir / "project_tracking_12_2026_v2.xlsx",
        entries=build_t12_fsd_entries(),
    )
    if cleanup_stale and task_out == task_target:
        for stale_name in ("task_tracking_12_2026_v2_updated.xlsx", "task_tracking_12_2026_v2(AutoRecovered).xlsx"):
            stale_path = out_dir / stale_name
            if stale_path.exists():
                stale_path.unlink()
    return {"task_v2": str(task_out), "project_v2": str(proj_out)}


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate Tracking v2 T12/2026 workbooks.")
    parser.add_argument("--out-dir", default=str(DEFAULT_OUT_DIR))
    args = parser.parse_args()
    res = migrate_t12(Path(args.out_dir))
    print("Generated:", res)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
