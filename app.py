# -*- coding: utf-8 -*-
"""
PyProctor Studio
Hệ thống Biên soạn Đề thi và Giám sát Khảo thí Trực tuyến Thời gian thực bằng Python.

Cách chạy nhanh:
    pip install -r requirements.txt
    python app.py

Sau đó giáo viên mở  http://127.0.0.1:5000/login  (tự động mở trình duyệt), đăng ký tài khoản và đăng nhập.
Mỗi giáo viên có tài khoản riêng; đề thi, phòng thi, kết quả của ai thì người đó mới thấy.
Thí sinh quét mã QR hoặc mở đường link hiển thị trong phòng thi (không cần tài khoản).

Biến môi trường (tùy chọn):
    PYPROCTOR_PORT          Cổng chạy (mặc định 5000)
    PYPROCTOR_HOST          Địa chỉ lắng nghe (mặc định 0.0.0.0)
    PYPROCTOR_DATA          Thư mục lưu CSDL + ảnh (mặc định ./data)
    PYPROCTOR_REGISTER_CODE Mã mời đăng ký: nếu đặt, giáo viên phải nhập mã này mới tạo được tài khoản
    PYPROCTOR_PUBLIC_URL    Địa chỉ công khai khi triển khai đám mây, ví dụ https://thi.example.com

Quên mật khẩu:  python app.py --reset-password TEN_DANG_NHAP
"""
from __future__ import annotations

import argparse
import getpass
import hmac
import io
import json
import logging
import os
import random
import re
import secrets
import socket
import sqlite3
import sys
import threading
import time
import unicodedata
import uuid
import webbrowser
from contextlib import contextmanager
from datetime import datetime, timedelta
from functools import wraps
from pathlib import Path
from urllib.request import urlopen

import pandas as pd
import qrcode
from flask import (Flask, g, jsonify, redirect, render_template, request,
                   send_file, send_from_directory, session, url_for)
from flask_socketio import SocketIO, join_room
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image
from werkzeug.security import check_password_hash, generate_password_hash

# --------------------------------------------------------------------------- #
# 1. CẤU HÌNH
# --------------------------------------------------------------------------- #
APP_NAME = "PyProctor Studio"
BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("PYPROCTOR_DATA") or (BASE_DIR / "data"))
UPLOAD_DIR = DATA_DIR / "uploads"
DB_PATH = DATA_DIR / "pyproctor.db"
SECRET_FILE = DATA_DIR / "secret.key"
SIO_LOCAL = BASE_DIR / "static" / "js" / "socket.io.min.js"
SIO_CDN = "https://cdn.jsdelivr.net/npm/socket.io-client@4.7.5/dist/socket.io.min.js"

REGISTER_CODE = (os.environ.get("PYPROCTOR_REGISTER_CODE") or "").strip()
PUBLIC_URL = (os.environ.get("PYPROCTOR_PUBLIC_URL") or "").strip().rstrip("/")
CORS_ENV = (os.environ.get("PYPROCTOR_CORS") or "").strip()

GRACE_SECONDS = 10          # độ trễ mạng cho phép khi nộp bài sát giờ
MAX_UPLOAD_MB = 10
SERVER_PORT = 5000          # được cập nhật trong main()

DATA_DIR.mkdir(parents=True, exist_ok=True)
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

Q_TYPES = ("single", "tfgroup", "short")          # các loại được phép tạo mới
LEGACY_Q_TYPES = ("multiple", "truefalse")        # chỉ còn để đọc/chấm dữ liệu cũ, không tạo mới
Q_TYPE_LABELS = {
    "single": "Trắc nghiệm 1 đáp án",
    "tfgroup": "Điền Đúng / Sai (nhiều ý)",
    "short": "Điền đáp án ngắn / tự luận ngắn",
    "multiple": "Trắc nghiệm nhiều đáp án (loại cũ)",
    "truefalse": "Đúng / Sai (loại cũ)",
}
# Chấm điểm câu «Điền Đúng/Sai» theo số ý đúng (thang của đề thi tốt nghiệp THPT khi có 4 ý);
# số ý khác 4 thì chấm theo tỷ lệ. Muốn đổi cách chấm chỉ cần sửa bảng này.
TF_GROUP_LADDER_4 = {0: 0.0, 1: 0.10, 2: 0.25, 3: 0.50, 4: 1.0}
COUNTED_LABELS = {          # vi phạm TÍNH vào ngưỡng cảnh báo
    "tab_switch": "Chuyển tab / thu nhỏ trình duyệt / khóa màn hình",
    "window_blur": "Rời cửa sổ bài thi (mở ứng dụng hoặc cửa sổ khác)",
    "fullscreen_exit": "Thoát chế độ toàn màn hình",
    "screenshot": "Chụp màn hình / in trang (phát hiện phím chụp hoặc in)",
    "devtools": "Mở công cụ nhà phát triển (F12 / Inspect)",
    "copy_attempt": "Cố sao chép, cắt hoặc dán nội dung bài thi",
}
INFO_LABELS = {             # chỉ GHI CHÚ cho giám thị, không tính vào ngưỡng
    "multi_screen": "Ghi chú: máy đang dùng nhiều màn hình (không tính vi phạm)",
    "multi_tab": "Ghi chú: mở bài thi ở nhiều tab/cửa sổ (không tính vi phạm)",
    "offline": "Ghi chú: mất kết nối mạng trong lúc làm bài (không tính vi phạm)",
}
CLIENT_INFO_TYPES = ("multi_screen", "multi_tab")   # 'offline' do máy chủ tự ghi
REFINE_TYPES = ("tab_switch", "window_blur", "fullscreen_exit")
OFFLINE_NOTE_MIN_SECS = 20
# Các PHẦN của đề thi, luôn xuất hiện theo thứ tự này (phần trống thì bỏ qua và đánh số lại liên tục).
SECTIONS = (
    ("single", "Trắc nghiệm (chọn 1 đáp án đúng)", "Mỗi câu chỉ chọn 1 đáp án đúng nhất."),
    ("tfgroup", "Lựa chọn đúng/sai", "Với mỗi ý a), b), c), d) hãy chọn Đúng hoặc Sai."),
    ("short", "Tự luận", "Tự giải rồi nhập đáp án ngắn (kết quả) vào ô trả lời."),
)
SECTION_KEY = {"single": "single", "multiple": "single", "tfgroup": "tfgroup", "truefalse": "tfgroup", "short": "short"}


def group_sections(items, type_of=lambda x: x["q_type"]):
    """Chia danh sách câu hỏi thành các phần theo loại câu; thứ tự trong từng phần được giữ nguyên."""
    buckets = {k: [] for k, _n, _h in SECTIONS}
    for it in items:
        buckets[SECTION_KEY.get(type_of(it), "short")].append(it)
    out = []
    for key, name, hint in SECTIONS:
        if buckets[key]:
            out.append({"n": len(out) + 1, "key": key, "name": name, "hint": hint, "items": buckets[key]})
    return out


VIOLATION_LABELS = dict(COUNTED_LABELS)
VIOLATION_LABELS.update(INFO_LABELS)
SUBMIT_REASON_LABELS = {
    "manual": "Tự nộp bài",
    "timeout": "Hết giờ (tự động thu)",
    "violation": "Bị thu bài do vượt ngưỡng vi phạm",
    "forced": "Giám thị cưỡng chế thu bài",
    "room_closed": "Đóng phòng thi",
}
STATUS_LABELS = {"scheduled": "Chưa mở", "open": "Đang mở", "closed": "Đã đóng"}

# --------------------------------------------------------------------------- #
# 2. TIỆN ÍCH CHUNG
# --------------------------------------------------------------------------- #
CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


class ApiError(Exception):
    def __init__(self, message, status=400, **extra):
        super().__init__(message)
        self.message = message
        self.status = status
        self.extra = extra


def clean_text(value, max_len):
    """Làm sạch chuỗi nhiều dòng: bỏ ký tự điều khiển, cắt độ dài."""
    s = "" if value is None else str(value)
    s = unicodedata.normalize("NFC", CTRL_RE.sub("", s)).replace("\r\n", "\n").replace("\r", "\n").strip()
    return s[:max_len]


def clean_line(value, max_len):
    """Làm sạch chuỗi một dòng: gộp khoảng trắng."""
    s = clean_text(value, max_len * 3)
    return re.sub(r"\s+", " ", s).strip()[:max_len]


def to_int(value, default=None, lo=None, hi=None):
    try:
        if isinstance(value, bool):
            raise ValueError
        n = int(float(str(value).strip().replace(",", ".")))
    except (TypeError, ValueError):
        return default
    if lo is not None and n < lo:
        return default
    if hi is not None and n > hi:
        return default
    return n


def to_float(value, default=None, lo=None, hi=None):
    try:
        if isinstance(value, bool):
            raise ValueError
        n = float(str(value).strip().replace(",", "."))
    except (TypeError, ValueError):
        return default
    if n != n or n in (float("inf"), float("-inf")):
        return default
    if lo is not None and n < lo:
        return default
    if hi is not None and n > hi:
        return default
    return n


def fmt_dt(ts, with_seconds=True):
    if not ts:
        return ""
    fmt = "%d/%m/%Y %H:%M:%S" if with_seconds else "%d/%m/%Y %H:%M"
    return datetime.fromtimestamp(float(ts)).strftime(fmt)


def fmt_clock(ts):
    return datetime.fromtimestamp(float(ts)).strftime("%H:%M:%S") if ts else ""


def normalize_ascii(s):
    """Hạ chữ thường, bỏ dấu tiếng Việt - dùng để nhận diện tiêu đề cột/giá trị trong tệp nhập."""
    s = str(s or "").strip().lower().replace("đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s


# --------------------------------------------------------------------------- #
# 3. CƠ SỞ DỮ LIỆU SQLITE (5 bảng cốt lõi)
# --------------------------------------------------------------------------- #
SCHEMA = """
-- >>> [V1-01] Vy · Mô-đun 1: Bảng Teachers <<<

-- >>> [H1-01] Hiệp · Mô-đun 1: Bảng Exams, Questions <<<

-- >>> [V1-02] Vy · Mô-đun 1: Bảng ExamSessions, Submissions, ViolationLogs <<<
"""


# >>> [H1-02] Hiệp · Mô-đun 1: Kết nối CSDL, giao dịch db(), init_db() và di trú lược đồ <<<


# >>> [H1-03] Hiệp · Mô-đun 1: Mô hình câu hỏi: q_from_row, load_questions, build_question <<<


# >>> [H2-01] Hiệp · Mô-đun 2: Chấm điểm tự động: short_match, tf_group_fraction, grade_question, grade_all <<<


# >>> [S2-01] Sơn · Mô-đun 2: Làm sạch đáp án và thuật toán đảo đề cá nhân hóa <<<


# >>> [V2-01] Vy · Mô-đun 2: Đồng hồ phòng thi: deadline_of, room_state, activate_if_due <<<


# >>> [H1-04] Hiệp · Mô-đun 1: question_count, exam_locked (khóa sửa đề đã dùng) <<<


# >>> [V2-02] Vy · Mô-đun 2: Mạng LAN và mã QR <<<


# >>> [V1-03] Vy · Mô-đun 1: Khởi tạo Flask, SocketIO, băm mật khẩu, phiên, CSRF, teacher_required <<<


# >>> [H1-05] Hiệp · Mô-đun 1: own_exam, own_question (phân quyền kho đề) <<<


# >>> [S1-01] Sơn · Mô-đun 1: own_submission (chặn truy cập chéo bài làm) <<<


# >>> [V1-04] Vy · Mô-đun 1: Chống dò mật khẩu (throttle) và tiêu đề bảo mật HTTP <<<


# >>> [S1-02] Sơn · Mô-đun 1: Xử lý lỗi 401/403/404/413/500 (trang error.html) <<<


# >>> [V2-03] Vy · Mô-đun 2: Theo dõi trực tuyến, monitor_row, finalize_submission, close_session <<<


# >>> [S2-02] Sơn · Mô-đun 2: find_sub, result_payload, state_payload và API thí sinh (vào phòng, lưu, đồng bộ, nộp) <<<


# >>> [V2-04] Vy · Mô-đun 2: Ghi nhận vi phạm, Socket.IO, tiến trình nền thu bài <<<


# >>> [S1-03] Sơn · Mô-đun 1: safe_next, validate_password, đăng nhập, đăng ký, đăng xuất <<<


# >>> [H2-02] Hiệp · Mô-đun 2: Trang /account và trang chủ giáo viên /teacher <<<


# >>> [H1-06] Hiệp · Mô-đun 1: Soạn đề: đề thi, câu hỏi, ảnh, nhân bản (API tạo, sửa, xóa, sắp xếp) <<<


# >>> [H2-03] Hiệp · Mô-đun 2: Nhập đề Excel/CSV và tạo tệp Excel mẫu <<<


# >>> [V2-05] Vy · Mô-đun 2: Mở phòng, giám sát thời gian thực, thống kê, báo cáo, xuất Excel, khởi động <<<


# >>> [V1-05] Vy · Mô-đun 1: reset_password_cli (--reset-password) <<<


# >>> [V2-06] Vy · Mô-đun 2: main(): khởi động máy chủ <<<
