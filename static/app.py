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
CREATE TABLE IF NOT EXISTS Teachers (
    teacher_id    INTEGER PRIMARY KEY AUTOINCREMENT,
    username      TEXT NOT NULL UNIQUE,
    full_name     TEXT NOT NULL,
    school        TEXT NOT NULL DEFAULT '',
    password_hash TEXT NOT NULL,
    created_at    REAL NOT NULL,
    last_login_at REAL
);

CREATE TABLE IF NOT EXISTS Exams (
    exam_id      INTEGER PRIMARY KEY AUTOINCREMENT,
    teacher_id   INTEGER REFERENCES Teachers(teacher_id) ON DELETE CASCADE,
    title        TEXT NOT NULL,
    subject      TEXT NOT NULL DEFAULT '',
    grade_class  TEXT NOT NULL DEFAULT '',
    description  TEXT NOT NULL DEFAULT '',
    created_at   REAL NOT NULL
);
CREATE TABLE IF NOT EXISTS Questions (
    question_id    INTEGER PRIMARY KEY AUTOINCREMENT,
    exam_id        INTEGER NOT NULL REFERENCES Exams(exam_id) ON DELETE CASCADE,
    position       INTEGER NOT NULL DEFAULT 0,
    content        TEXT NOT NULL,
    q_type         TEXT NOT NULL,
    options_json   TEXT NOT NULL DEFAULT '[]',
    correct_answer TEXT NOT NULL,
    points         REAL NOT NULL DEFAULT 1,
    image_file     TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_questions_exam ON Questions(exam_id, position);

CREATE TABLE IF NOT EXISTS ExamSessions (
    session_id      INTEGER PRIMARY KEY AUTOINCREMENT,
    exam_id         INTEGER NOT NULL REFERENCES Exams(exam_id) ON DELETE CASCADE,
    room_code       TEXT NOT NULL UNIQUE,
    duration_mins   INTEGER NOT NULL,
    shuffle_enabled INTEGER NOT NULL DEFAULT 1,
    max_violations  INTEGER NOT NULL DEFAULT 3,
    enforce_mode    TEXT NOT NULL DEFAULT 'flag',
    show_result     TEXT NOT NULL DEFAULT 'full',
    score_scale     REAL NOT NULL DEFAULT 10,
    status          TEXT NOT NULL DEFAULT 'open',
    start_time      REAL NOT NULL,
    entry_closes_at REAL,
    created_at      REAL NOT NULL,
    closed_at       REAL
);
CREATE TABLE IF NOT EXISTS Submissions (
    submission_id     INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id        INTEGER NOT NULL REFERENCES ExamSessions(session_id) ON DELETE CASCADE,
    student_code      TEXT NOT NULL,
    student_name      TEXT NOT NULL,
    student_class     TEXT NOT NULL DEFAULT '',
    token             TEXT,
    layout_json       TEXT NOT NULL DEFAULT '{}',
    answers_json      TEXT NOT NULL DEFAULT '{}',
    answered_count    INTEGER NOT NULL DEFAULT 0,
    correct_count     INTEGER NOT NULL DEFAULT 0,
    score             REAL,
    violation_count   INTEGER NOT NULL DEFAULT 0,
    last_violation_at REAL,
    flagged           INTEGER NOT NULL DEFAULT 0,
    extra_seconds     INTEGER NOT NULL DEFAULT 0,
    status            TEXT NOT NULL DEFAULT 'in_progress',
    submit_reason     TEXT NOT NULL DEFAULT '',
    joined_at         REAL NOT NULL,
    submitted_at      REAL,
    UNIQUE(session_id, student_code)
);
CREATE INDEX IF NOT EXISTS idx_sub_session ON Submissions(session_id);
CREATE TABLE IF NOT EXISTS ViolationLogs (
    log_id            INTEGER PRIMARY KEY AUTOINCREMENT,
    submission_id     INTEGER NOT NULL REFERENCES Submissions(submission_id) ON DELETE CASCADE,
    violation_type    TEXT NOT NULL,
    occurred_at       REAL NOT NULL,
    duration_away_sec REAL NOT NULL DEFAULT 0,
    event_id          TEXT
);
CREATE INDEX IF NOT EXISTS idx_vlog_sub ON ViolationLogs(submission_id);
CREATE UNIQUE INDEX IF NOT EXISTS idx_vlog_event ON ViolationLogs(submission_id, event_id) WHERE event_id IS NOT NULL;
"""


def connect():
    conn = sqlite3.connect(str(DB_PATH), timeout=30, isolation_level=None, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys=ON")
    conn.execute("PRAGMA busy_timeout=30000")
    return conn


@contextmanager
def db(write=False):
    """Mở kết nối; write=True -> giao dịch BEGIN IMMEDIATE (tự COMMIT/ROLLBACK)."""
    conn = connect()
    try:
        if write:
            conn.execute("BEGIN IMMEDIATE")
        yield conn
        if write:
            conn.execute("COMMIT")
    except BaseException:
        if write:
            try:
                conn.execute("ROLLBACK")
            except sqlite3.Error:
                pass
        raise
    finally:
        conn.close()


def init_db():
    conn = connect()
    try:
        conn.execute("PRAGMA journal_mode=WAL")
        conn.executescript(SCHEMA)
        # Nâng cấp CSDL cũ (bản một giáo viên): thêm cột chủ sở hữu cho đề thi.
        # Đề cũ có teacher_id = NULL sẽ được giao cho giáo viên ĐẦU TIÊN đăng ký tài khoản.
        cols = {r[1] for r in conn.execute("PRAGMA table_info(Exams)").fetchall()}
        if "teacher_id" not in cols:
            conn.execute("ALTER TABLE Exams ADD COLUMN teacher_id INTEGER REFERENCES Teachers(teacher_id) ON DELETE CASCADE")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_exams_teacher ON Exams(teacher_id)")
    finally:
        conn.close()


# --------------------------------------------------------------------------- #
# 4. MÔ HÌNH CÂU HỎI, CHẤM ĐIỂM, ĐẢO ĐỀ
# --------------------------------------------------------------------------- #
def q_from_row(r):
    return {
        "question_id": r["question_id"],
        "exam_id": r["exam_id"],
        "position": r["position"],
        "content": r["content"],
        "q_type": r["q_type"],
        "options": json.loads(r["options_json"] or "[]"),
        "correct": json.loads(r["correct_answer"]),
        "points": float(r["points"]),
        "image_file": r["image_file"] or "",
    }


def load_questions(c, exam_id):
    rows = c.execute("SELECT * FROM Questions WHERE exam_id=? ORDER BY position, question_id", (exam_id,)).fetchall()
    return [q_from_row(r) for r in rows]


def media_url(name):
    return "/media/" + name if name else ""


def build_question(q_type, content, options, correct, points):
    """Kiểm tra và chuẩn hóa dữ liệu một câu hỏi. Trả về dict để ghi CSDL."""
    content = clean_text(content, 5000)
    if not content:
        raise ApiError("Nội dung câu hỏi không được để trống.")
    if q_type not in Q_TYPES:
        raise ApiError("Loại câu hỏi không hợp lệ.")
    pts = to_float(points, None, 0, 100)
    if pts is None or pts <= 0:
        raise ApiError("Điểm của câu hỏi phải lớn hơn 0 và không quá 100.")
    pts = round(pts, 2)

    if q_type == "single":
        opts = [clean_line(o, 500) for o in (options or [])]
        if not 2 <= len(opts) <= 6:
            raise ApiError("Câu trắc nghiệm cần từ 2 đến 6 phương án.")
        if any(not o for o in opts):
            raise ApiError("Có phương án trả lời bị bỏ trống.")
        idx = []
        for x in (correct if isinstance(correct, list) else [correct]):
            v = to_int(x, None, 0, len(opts) - 1)
            if v is None:
                raise ApiError("Đáp án đúng không hợp lệ.")
            idx.append(v)
        idx = sorted(set(idx))
        if len(idx) != 1:
            raise ApiError("Câu 1 đáp án phải chọn đúng 1 đáp án đúng.")
        corr = idx[0]
    elif q_type == "tfgroup":
        opts = [clean_line(o, 500) for o in (options or [])]
        if not 2 <= len(opts) <= 6:
            raise ApiError("Câu Điền Đúng/Sai cần từ 2 đến 6 ý.")
        if any(not o for o in opts):
            raise ApiError("Có ý (lời giải) bị bỏ trống nội dung.")
        flags = correct if isinstance(correct, list) else []
        if len(flags) != len(opts):
            raise ApiError("Hãy chọn Đúng hoặc Sai cho tất cả các ý.")
        corr = []
        for i, f in enumerate(flags):
            v = to_int(f, None, 0, 1)
            if v is None:
                raise ApiError(f"Hãy chọn Đúng hoặc Sai cho ý {'abcdef'[i]}).")
            corr.append(v)            # 1 = Đúng, 0 = Sai
    else:
        opts = []
        raw = correct if isinstance(correct, list) else [correct]
        accepted = []
        for a in raw:
            a = clean_line(a, 200)
            if a and a not in accepted:
                accepted.append(a)
        if not accepted:
            raise ApiError("Hãy nhập ít nhất 1 đáp án được chấp nhận.")
        corr = accepted
    return {"content": content, "q_type": q_type, "options": opts, "correct": corr, "points": pts}


_NUM_RE = re.compile(r"^[+-]?\d+(\.\d+)?$")


def norm_short(s):
    s = unicodedata.normalize("NFC", str(s)).strip().casefold()
    return re.sub(r"\s+", " ", s)


def num_or_none(s):
    t = s.replace(",", ".").replace(" ", "")
    return float(t) if _NUM_RE.match(t) else None


def short_match(given, accepted):
    g = norm_short(given)
    if not g:
        return False
    gn = num_or_none(g)
    for a in accepted:
        an = norm_short(a)
        if g == an:
            return True
        if gn is not None:
            av = num_or_none(an)
            if av is not None and abs(gn - av) < 1e-9:
                return True
    return False


def tf_group_fraction(right, n):
    """Tỷ lệ điểm của câu Điền Đúng/Sai khi đúng `right` trên `n` ý."""
    if n == 4:
        return TF_GROUP_LADDER_4.get(right, 0.0)
    return (right / n) if n else 0.0


def grade_question(q, ans):
    """Trả về (điểm đạt được, đã trả lời đầy đủ?, đúng hoàn toàn?)."""
    t = q["q_type"]
    if t == "tfgroup":
        n = len(q["correct"])
        given = ans if isinstance(ans, dict) else {}
        right = sum(1 for i, c in enumerate(q["correct"]) if given.get(str(i)) == c)
        return round(q["points"] * tf_group_fraction(right, n), 4), len(given) == n, right == n
    if t in ("single", "truefalse"):
        answered = isinstance(ans, int) and not isinstance(ans, bool)
        ok = answered and ans == q["correct"]
    elif t == "multiple":
        answered = isinstance(ans, list) and len(ans) > 0
        ok = answered and sorted(set(ans)) == q["correct"]
    else:
        answered = isinstance(ans, str) and ans.strip() != ""
        ok = answered and short_match(ans, q["correct"])
    return (q["points"] if ok else 0.0), bool(answered), bool(ok)


def grade_all(questions, answers, scale):
    earned_total = total_pts = 0.0
    correct = answered = 0
    per = {}
    for q in questions:
        earned, ans, ok = grade_question(q, answers.get(str(q["question_id"])))
        per[q["question_id"]] = (earned, ans, ok)
        earned_total += earned
        total_pts += q["points"]
        correct += 1 if ok else 0
        answered += 1 if ans else 0
    score = round(earned_total / total_pts * float(scale), 2) if total_pts > 0 else 0.0
    return {"score": score, "earned": earned_total, "total_points": total_pts,
            "correct": correct, "answered": answered, "per": per}


def sanitize_answers(raw, questions):
    """Chỉ giữ lại các câu trả lời hợp lệ, đúng kiểu, đúng phạm vi."""
    out = {}
    if not isinstance(raw, dict):
        return out
    for q in questions:
        key = str(q["question_id"])
        if key not in raw:
            continue
        v = raw[key]
        n = len(q["options"])
        if q["q_type"] in ("single", "truefalse"):
            if isinstance(v, int) and not isinstance(v, bool) and 0 <= v < n:
                out[key] = v
        elif q["q_type"] == "tfgroup":
            if isinstance(v, dict):
                vals = {}
                for k in range(n):
                    x = v.get(str(k))
                    if isinstance(x, int) and not isinstance(x, bool) and x in (0, 1):
                        vals[str(k)] = x
                if vals:
                    out[key] = vals
        elif q["q_type"] == "multiple":
            if isinstance(v, list):
                vals = sorted({x for x in v if isinstance(x, int) and not isinstance(x, bool) and 0 <= x < n})
                if vals:
                    out[key] = vals
        else:
            if isinstance(v, str):
                s = re.sub(r"\s+", " ", clean_text(v, 500)).strip()
                if s:
                    out[key] = s
    return out


def make_layout(questions, shuffle):
    """Bố cục riêng cho từng thí sinh. Các phần luôn theo thứ tự 1 -> 2 -> 3;
    nếu bật đảo đề thì chỉ đảo thứ tự câu TRONG từng phần (và đảo phương án A-D của câu trắc nghiệm)."""
    rng = random.SystemRandom()
    order = []
    for sec in group_sections(questions):
        ids = [q["question_id"] for q in sec["items"]]
        if shuffle:
            rng.shuffle(ids)
        order.extend(ids)
    omap = {}
    for q in questions:
        idx = list(range(len(q["options"])))
        if shuffle and q["q_type"] in ("single", "multiple"):
            rng.shuffle(idx)
        omap[str(q["question_id"])] = idx
    return {"q": order, "o": omap}


def student_questions(questions, layout):
    """Danh sách câu hỏi gửi cho thí sinh, đã gắn số phần (sec) và số câu trong phần (no)."""
    by_id = {q["question_id"]: q for q in questions}
    items = []
    for qid in layout.get("q", []):
        q = by_id.get(qid)
        if not q:
            continue
        order = layout.get("o", {}).get(str(qid), list(range(len(q["options"]))))
        opts = [{"oid": i, "text": q["options"][i]} for i in order if 0 <= i < len(q["options"])]
        items.append({"id": qid, "type": q["q_type"], "content": q["content"],
                      "image": media_url(q["image_file"]), "points": q["points"], "options": opts})
    out = []
    # group_sections giữ thứ tự tương đối đã đảo trong từng phần, đồng thời "sửa" cả bố cục cũ lưu từ phiên bản trước
    for sec in group_sections(items, lambda x: x["type"]):
        for no, it in enumerate(sec["items"], 1):
            it["sec"], it["sec_name"], it["sec_hint"], it["no"] = sec["n"], sec["name"], sec["hint"], no
            out.append(it)
    return out


def deadline_of(sub, sess):
    return float(sub["joined_at"]) + int(sess["duration_mins"]) * 60 + int(sub["extra_seconds"])


def room_state(sess, t=None):
    t = time.time() if t is None else t
    if sess["status"] == "closed":
        return "closed"
    if sess["status"] == "scheduled" and sess["start_time"] > t:
        return "scheduled"
    if sess["entry_closes_at"] and t > sess["entry_closes_at"]:
        return "entry_closed"
    return "open"


def activate_if_due(c, sess):
    if sess["status"] == "scheduled" and sess["start_time"] <= time.time():
        c.execute("UPDATE ExamSessions SET status='open' WHERE session_id=? AND status='scheduled'", (sess["session_id"],))
        return c.execute("SELECT * FROM ExamSessions WHERE session_id=?", (sess["session_id"],)).fetchone()
    return sess


_QCOUNT = {}
_QCOUNT_LOCK = threading.Lock()


def question_count(c, exam_id):
    with _QCOUNT_LOCK:
        if exam_id in _QCOUNT:
            return _QCOUNT[exam_id]
    n = c.execute("SELECT COUNT(*) FROM Questions WHERE exam_id=?", (exam_id,)).fetchone()[0]
    # Đề đã có phiên thi thì bị khóa nên số câu không đổi -> an toàn để lưu đệm.
    if c.execute("SELECT 1 FROM ExamSessions WHERE exam_id=? LIMIT 1", (exam_id,)).fetchone():
        with _QCOUNT_LOCK:
            _QCOUNT[exam_id] = n
    return n


def exam_locked(c, exam_id):
    return c.execute("SELECT 1 FROM ExamSessions WHERE exam_id=? LIMIT 1", (exam_id,)).fetchone() is not None


# --------------------------------------------------------------------------- #
# 5. MẠNG LAN, MÃ QR
# --------------------------------------------------------------------------- #
def candidate_ips():
    ips = []

    def add(ip):
        if ip and not ip.startswith("127.") and not ip.startswith("169.254.") and ip not in ips:
            ips.append(ip)

    for target in ("8.8.8.8", "10.255.255.255", "192.168.255.255", "172.16.255.255"):
        s = None
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
            s.settimeout(0.3)
            s.connect((target, 9))
            add(s.getsockname()[0])
        except OSError:
            pass
        finally:
            if s:
                s.close()
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            add(info[4][0])
    except OSError:
        pass
    return ips


def primary_ip():
    ips = candidate_ips()
    return ips[0] if ips else "127.0.0.1"


def room_url(room_code, host=None):
    if PUBLIC_URL:
        return f"{PUBLIC_URL}/r/{room_code}"
    host = host or primary_ip()
    return f"http://{host}:{SERVER_PORT}/r/{room_code}"


def make_qr_png(text):
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=12, border=3)
    qr.add_data(text)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


# --------------------------------------------------------------------------- #
# 6. ỨNG DỤNG FLASK + SOCKET.IO
# --------------------------------------------------------------------------- #
def load_secret_key():
    try:
        if SECRET_FILE.exists():
            key = SECRET_FILE.read_text(encoding="utf-8").strip()
            if len(key) >= 32:
                return key
    except OSError:
        pass
    key = secrets.token_hex(32)
    try:
        SECRET_FILE.write_text(key, encoding="utf-8")
    except OSError:
        pass
    return key


app = Flask(__name__, static_folder=str(BASE_DIR / "static"), template_folder=str(BASE_DIR / "templates"))
app.config.update(
    SECRET_KEY=load_secret_key(),
    MAX_CONTENT_LENGTH=MAX_UPLOAD_MB * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=PUBLIC_URL.startswith("https://"),
    PERMANENT_SESSION_LIFETIME=timedelta(hours=12),
)
app.json.ensure_ascii = False
app.jinja_env.filters["dt"] = fmt_dt
app.jinja_env.filters["clock"] = fmt_clock

_cors = None
if CORS_ENV:
    _cors = "*" if CORS_ENV == "*" else [x.strip() for x in CORS_ENV.split(",") if x.strip()]
socketio = SocketIO(app, async_mode="threading", cors_allowed_origins=_cors,
                    ping_interval=10, ping_timeout=25, max_http_buffer_size=200000)

PW_METHOD = "pbkdf2:sha256:600000"          # tương thích mọi bản Python (không cần scrypt)
DUMMY_HASH = generate_password_hash(secrets.token_hex(8), method=PW_METHOD)   # làm đều thời gian khi sai tên đăng nhập
USERNAME_RE = re.compile(r"[a-z0-9][a-z0-9._@+\-]{2,59}")
PASSWORD_MIN, PASSWORD_MAX = 8, 128


def current_teacher():
    """Giáo viên đang đăng nhập (dict) hoặc None. Đọc từ CSDL để tài khoản bị xóa là mất quyền ngay."""
    if "_teacher" in g:
        return g._teacher
    t = None
    tid = session.get("tid")
    if tid:
        with db() as c:
            row = c.execute("SELECT * FROM Teachers WHERE teacher_id=?", (tid,)).fetchone()
        if row is not None:
            t = dict(row)
        else:
            session.pop("tid", None)
    g._teacher = t
    return t


def tid():
    t = current_teacher()
    if not t:
        raise ApiError("Bạn chưa đăng nhập.", 401, code="login")
    return t["teacher_id"]


def get_csrf():
    tok = session.get("csrf")
    if not tok:
        tok = secrets.token_urlsafe(24)
        session["csrf"] = tok
    return tok


def check_csrf():
    sent = request.headers.get("X-CSRF-Token") or request.form.get("_csrf", "")
    expected = session.get("csrf", "")
    return bool(expected) and hmac.compare_digest(str(sent), str(expected))


def teacher_required(fn):
    """Bắt buộc đăng nhập tài khoản giáo viên; mọi thao tác ghi phải có mã chống CSRF."""
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not current_teacher():
            if request.path.startswith("/api/"):
                return jsonify(ok=False, code="login",
                               error="Phiên đăng nhập đã hết hạn, hãy đăng nhập lại."), 401
            nxt = request.path if request.method == "GET" else "/teacher"
            return redirect(url_for("login", next=nxt))
        if request.method not in ("GET", "HEAD", "OPTIONS") and not check_csrf():
            return jsonify(ok=False, error="Phiên làm việc đã hết hạn, hãy tải lại trang (F5)."), 400
        return fn(*args, **kwargs)
    return wrapper


@app.context_processor
def inject_globals():
    t = current_teacher()
    return {
        "teacher": t,
        "csrf_token": get_csrf() if t else "",
        "app_name": APP_NAME,
        "sio_url": url_for("static", filename="js/socket.io.min.js") if SIO_LOCAL.exists() else SIO_CDN,
        "vlabels": VIOLATION_LABELS,
        "qlabels": Q_TYPE_LABELS,
    }


# ---- quyền sở hữu: giáo viên chỉ truy cập được dữ liệu của chính mình ----
def own_exam(c, exam_id):
    row = c.execute("SELECT * FROM Exams WHERE exam_id=? AND teacher_id=?", (exam_id, tid())).fetchone()
    if not row:
        raise ApiError("Không tìm thấy đề thi (đề không tồn tại hoặc không thuộc tài khoản của bạn).", 404)
    return row


def own_question(c, qid):
    row = c.execute("SELECT q.* FROM Questions q JOIN Exams e ON e.exam_id=q.exam_id "
                    "WHERE q.question_id=? AND e.teacher_id=?", (qid, tid())).fetchone()
    if not row:
        raise ApiError("Không tìm thấy câu hỏi.", 404)
    return row


def own_submission(c, sub_id):
    row = c.execute("SELECT x.* FROM Submissions x JOIN ExamSessions s ON s.session_id=x.session_id "
                    "JOIN Exams e ON e.exam_id=s.exam_id WHERE x.submission_id=? AND e.teacher_id=?",
                    (sub_id, tid())).fetchone()
    if not row:
        raise ApiError("Không tìm thấy thí sinh.", 404)
    return row


# ---- chống dò mật khẩu: giới hạn số lần đăng nhập sai ----
LOGIN_WINDOW = 600
LOGIN_MAX_USER = 5
LOGIN_MAX_IP = 25
REGISTER_MAX_IP = 10
_fail_log = {}
_fail_lock = threading.Lock()


def client_ip():
    return (request.remote_addr or "?").replace("::ffff:", "")


def _recent(key, now):
    lst = [x for x in _fail_log.get(key, []) if now - x < LOGIN_WINDOW]
    if lst:
        _fail_log[key] = lst
    else:
        _fail_log.pop(key, None)
    return lst


def throttle_wait(ip, username):
    """Số giây phải chờ nếu đã sai quá nhiều lần, 0 nếu được phép thử."""
    now = time.time()
    with _fail_lock:
        if len(_fail_log) > 5000:
            for k in list(_fail_log):
                _recent(k, now)
        for key, limit in ((f"u:{ip}:{username}", LOGIN_MAX_USER), (f"i:{ip}", LOGIN_MAX_IP)):
            lst = _recent(key, now)
            if len(lst) >= limit:
                return int(lst[0] + LOGIN_WINDOW - now) + 1
    return 0


def throttle_fail(ip, username):
    now = time.time()
    with _fail_lock:
        for key in (f"u:{ip}:{username}", f"i:{ip}"):
            _fail_log.setdefault(key, []).append(now)


def throttle_clear(ip, username):
    with _fail_lock:
        _fail_log.pop(f"u:{ip}:{username}", None)


def register_throttled(ip):
    now = time.time()
    with _fail_lock:
        lst = _recent(f"r:{ip}", now)
        if len(lst) >= REGISTER_MAX_IP:
            return True
        _fail_log.setdefault(f"r:{ip}", []).append(now)
    return False


@app.after_request
def security_headers(resp):
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("Referrer-Policy", "same-origin")
    resp.headers.setdefault("X-Frame-Options", "DENY")
    ctype = resp.headers.get("Content-Type", "")
    if ctype.startswith("text/html"):
        resp.headers["Cache-Control"] = "no-store"
        resp.headers.setdefault(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self' https://cdn.jsdelivr.net; style-src 'self' 'unsafe-inline'; "
            "img-src 'self' data: blob:; connect-src 'self' ws: wss:; media-src 'self'; "
            "frame-ancestors 'none'; base-uri 'self'; form-action 'self'")
    elif request.path.startswith("/api/"):
        resp.headers["Cache-Control"] = "no-store"
    return resp


@app.errorhandler(ApiError)
def handle_api_error(e):
    if request.path.startswith("/api/"):
        return jsonify(ok=False, error=e.message, **e.extra), e.status
    titles = {401: "Cần đăng nhập", 403: "Không có quyền truy cập", 404: "Không tìm thấy"}
    return render_template("error.html", code=e.status, title=titles.get(e.status, "Có lỗi xảy ra"),
                           message=e.message), e.status


def _http_error(code, title, message):
    if request.path.startswith("/api/"):
        return jsonify(ok=False, error=message), code
    return render_template("error.html", code=code, title=title, message=message), code


@app.errorhandler(404)
def err404(_e):
    return _http_error(404, "Không tìm thấy trang", "Đường dẫn không tồn tại hoặc đã bị xóa.")


@app.errorhandler(413)
def err413(_e):
    return _http_error(413, "Tệp quá lớn", f"Dung lượng tải lên tối đa là {MAX_UPLOAD_MB} MB.")


@app.errorhandler(500)
def err500(_e):
    return _http_error(500, "Lỗi máy chủ", "Đã xảy ra lỗi không mong muốn. Xem cửa sổ dòng lệnh để biết chi tiết.")


# ---- theo dõi kết nối trực tuyến của thí sinh (bộ nhớ tạm) ----
_online_lock = threading.Lock()
_sid_to_sub = {}
_sub_online = {}


def set_online(sub_id, sid):
    with _online_lock:
        _sid_to_sub[sid] = sub_id
        _sub_online.setdefault(sub_id, set()).add(sid)


def set_offline(sid):
    with _online_lock:
        sub_id = _sid_to_sub.pop(sid, None)
        if sub_id is None:
            return None
        sids = _sub_online.get(sub_id, set())
        sids.discard(sid)
        if not sids:
            _sub_online.pop(sub_id, None)
            return sub_id
    return None


_offline_since = {}


def mark_offline_time(sub_id):
    with _online_lock:
        _offline_since[sub_id] = time.time()


def log_offline_gap(sub_id):
    """Khi thí sinh nối lại sau khi mất kết nối đủ lâu: ghi một dòng ghi chú để giám thị thấy (chống mẹo bật chế độ máy bay)."""
    with _online_lock:
        since = _offline_since.pop(sub_id, None)
    if since is None:
        return
    gap = time.time() - since
    if gap < OFFLINE_NOTE_MIN_SECS:
        return
    with db(write=True) as c:
        sub = c.execute("SELECT * FROM Submissions WHERE submission_id=?", (sub_id,)).fetchone()
        if not sub or sub["status"] != "in_progress":
            return
        cur = c.execute("INSERT OR IGNORE INTO ViolationLogs(submission_id, violation_type, occurred_at, duration_away_sec, event_id) "
                        "VALUES (?,?,?,?,?)", (sub_id, "offline", since, round(gap, 1), f"off-{int(since)}"))
        if cur.rowcount == 0:
            return
        session_id, name, code = sub["session_id"], sub["student_name"], sub["student_code"]
    socketio.emit("alert", {"kind": "note", "id": sub_id, "code": code, "name": name, "type": "offline",
                            "label": INFO_LABELS["offline"] + f" — {gap:.0f} giây", "count": 0, "max": 0,
                            "exceeded": False, "action": None, "ts": time.time()}, to=f"mon:{session_id}")


def is_online(sub_id):
    with _online_lock:
        return bool(_sub_online.get(sub_id))


def monitor_row(sub, sess, qn):
    done = sub["status"] != "in_progress"
    return {
        "id": sub["submission_id"], "code": sub["student_code"], "name": sub["student_name"],
        "klass": sub["student_class"], "joined_at": sub["joined_at"],
        "answered": sub["answered_count"], "total": qn,
        "deadline": deadline_of(sub, sess), "violations": sub["violation_count"],
        "max": sess["max_violations"], "last_violation_at": sub["last_violation_at"],
        "status": sub["status"], "reason": sub["submit_reason"],
        "reason_label": SUBMIT_REASON_LABELS.get(sub["submit_reason"], ""),
        "flagged": bool(sub["flagged"]), "online": (not done) and is_online(sub["submission_id"]),
        "score": sub["score"] if done else None, "extra": sub["extra_seconds"],
    }


def push_row(sub_id):
    """Đẩy trạng thái mới nhất của một thí sinh lên bảng giám sát."""
    try:
        with db() as c:
            sub = c.execute("SELECT * FROM Submissions WHERE submission_id=?", (sub_id,)).fetchone()
            if not sub:
                return
            sess = c.execute("SELECT * FROM ExamSessions WHERE session_id=?", (sub["session_id"],)).fetchone()
            row = monitor_row(sub, sess, question_count(c, sess["exam_id"]))
            sid = sess["session_id"]
        socketio.emit("student_update", row, to=f"mon:{sid}")
    except Exception as exc:  # không để lỗi hiển thị làm hỏng luồng chính
        print("[push_row]", exc, file=sys.stderr)


def finalize_submission(sub_id, reason, answers=None, flag=False):
    """Chấm điểm và khóa bài. Chỉ một luồng thành công (UPDATE ... WHERE status='in_progress')."""
    with db(write=True) as c:
        sub = c.execute("SELECT * FROM Submissions WHERE submission_id=?", (sub_id,)).fetchone()
        if not sub or sub["status"] != "in_progress":
            return False
        sess = c.execute("SELECT * FROM ExamSessions WHERE session_id=?", (sub["session_id"],)).fetchone()
        qs = load_questions(c, sess["exam_id"])
        ans = sanitize_answers(answers, qs) if answers is not None else json.loads(sub["answers_json"] or "{}")
        res = grade_all(qs, ans, sess["score_scale"])
        cur = c.execute(
            "UPDATE Submissions SET status='submitted', answers_json=?, score=?, correct_count=?, answered_count=?, "
            "submitted_at=?, submit_reason=?, flagged=CASE WHEN ? THEN 1 ELSE flagged END "
            "WHERE submission_id=? AND status='in_progress'",
            (json.dumps(ans, ensure_ascii=False), res["score"], res["correct"], res["answered"],
             time.time(), reason, 1 if flag else 0, sub_id))
        if cur.rowcount == 0:
            return False
    push_row(sub_id)
    if reason != "manual":
        socketio.emit("force_submit", {"reason": reason, "label": SUBMIT_REASON_LABELS.get(reason, "")}, to=f"stu:{sub_id}")
    return True


def close_session(session_id):
    with db(write=True) as c:
        c.execute("UPDATE ExamSessions SET status='closed', closed_at=? WHERE session_id=? AND status!='closed'",
                  (time.time(), session_id))
        ids = [r[0] for r in c.execute(
            "SELECT submission_id FROM Submissions WHERE session_id=? AND status='in_progress'", (session_id,)).fetchall()]
    for i in ids:
        finalize_submission(i, "room_closed")
    socketio.emit("session_closed", {"session_id": session_id}, to=f"mon:{session_id}")


# ---- tra cứu phiên làm bài theo mã phòng + token ----
def find_sub(c, room, token):
    room = clean_line(room, 16).upper()
    token = clean_line(token, 64)
    if not room or not token:
        return None, None
    sess = c.execute("SELECT * FROM ExamSessions WHERE room_code=?", (room,)).fetchone()
    if not sess:
        return None, None
    sub = c.execute("SELECT * FROM Submissions WHERE session_id=? AND token=?", (sess["session_id"], token)).fetchone()
    if not sub:
        return None, None
    return sub, sess


def result_payload(c, sub, sess):
    mode = sess["show_result"]
    published = mode != "hidden" or sess["status"] == "closed"
    qs = load_questions(c, sess["exam_id"])
    out = {
        "published": published, "reason": sub["submit_reason"],
        "reason_label": SUBMIT_REASON_LABELS.get(sub["submit_reason"], ""),
        "flagged": bool(sub["flagged"]), "violations": sub["violation_count"],
        "total_questions": len(qs), "answered": sub["answered_count"], "mode": mode,
    }
    if not published:
        out["message"] = "Bài làm đã được ghi nhận. Điểm số và đáp án sẽ được công bố khi giám thị kết thúc ca thi."
        return out
    out.update({"score": sub["score"], "scale": sess["score_scale"], "correct": sub["correct_count"]})
    if mode in ("full", "hidden"):
        answers = json.loads(sub["answers_json"] or "{}")
        layout = json.loads(sub["layout_json"] or "{}")
        by_id = {q["question_id"]: q for q in qs}
        details = []
        for item in student_questions(qs, layout):
            q = by_id[item["id"]]
            a = answers.get(str(q["question_id"]))
            earned, answered, ok = grade_question(q, a)
            d = {"content": q["content"], "type": q["q_type"], "image": item["image"], "points": q["points"],
                 "earned": earned, "correct": ok, "answered": answered,
                 "sec": item["sec"], "sec_name": item["sec_name"], "no": item["no"]}
            if q["q_type"] == "short":
                d["given"] = a if isinstance(a, str) else ""
                d["accepted"] = q["correct"]
            elif q["q_type"] == "tfgroup":
                given = a if isinstance(a, dict) else {}
                d["statements"] = [{"text": o["text"], "chosen": given.get(str(o["oid"])),
                                    "correct": q["correct"][o["oid"]],
                                    "right": given.get(str(o["oid"])) == q["correct"][o["oid"]]}
                                   for o in item["options"]]
                d["right_count"] = sum(1 for x in d["statements"] if x["right"])
            else:
                chosen = [a] if isinstance(a, int) else (a if isinstance(a, list) else [])
                right = {q["correct"]} if isinstance(q["correct"], int) else set(q["correct"])
                d["options"] = [{"text": o["text"], "chosen": o["oid"] in chosen, "correct": o["oid"] in right}
                                for o in item["options"]]
            details.append(d)
        out["details"] = details
    return out


def state_payload(c, sub, sess):
    exam = c.execute("SELECT * FROM Exams WHERE exam_id=?", (sess["exam_id"],)).fetchone()
    payload = {
        "ok": True, "token": sub["token"], "server_now": time.time(),
        "student": {"code": sub["student_code"], "name": sub["student_name"], "klass": sub["student_class"]},
        "exam": {"title": exam["title"], "subject": exam["subject"], "description": exam["description"]},
        "max_violations": sess["max_violations"], "enforce_mode": sess["enforce_mode"],
        "violations": sub["violation_count"], "flagged": bool(sub["flagged"]),
        "room_state": room_state(sess),
    }
    if sub["status"] == "in_progress":
        qs = load_questions(c, sess["exam_id"])
        payload.update({
            "state": "in_progress",
            "deadline": deadline_of(sub, sess),
            "answers": json.loads(sub["answers_json"] or "{}"),
            "questions": student_questions(qs, json.loads(sub["layout_json"] or "{}")),
        })
    else:
        payload.update({"state": "submitted", "result": result_payload(c, sub, sess)})
    return payload


# --------------------------------------------------------------------------- #
# 7. API THÍ SINH
# --------------------------------------------------------------------------- #
def normalize_code(raw):
    s = clean_line(raw, 40).upper()
    if not s:
        raise ApiError("Vui lòng nhập Mã số học sinh/sinh viên.")
    if not re.fullmatch(r"[\w.\-/]{1,30}", s):
        raise ApiError("Mã số chỉ gồm chữ, số và các ký tự . _ - / (tối đa 30 ký tự).")
    return s


def enter_room(room, code, name, klass, token, resume_only=False):
    """Vào phòng thi mới, hoặc tiếp tục bài đang làm dở (bằng token của đúng thiết bị đó)."""
    room = clean_line(room, 16).upper()
    token = clean_line(token, 64)
    with db(write=True) as c:
        sess = c.execute("SELECT * FROM ExamSessions WHERE room_code=?", (room,)).fetchone()
        if not sess:
            raise ApiError("Mã phòng thi không tồn tại.", 404, code="no_room")
        sess = activate_if_due(c, sess)
        sub = None
        if token:
            sub = c.execute("SELECT * FROM Submissions WHERE session_id=? AND token=?",
                            (sess["session_id"], token)).fetchone()
        if sub is None:
            if resume_only:
                raise ApiError("Phiên làm bài không còn hiệu lực. Hãy nhập lại thông tin để vào phòng thi.", 401, code="auth")
            existing = c.execute("SELECT * FROM Submissions WHERE session_id=? AND student_code=?",
                                 (sess["session_id"], code)).fetchone()
            if existing:
                if existing["status"] != "in_progress":
                    raise ApiError("Mã số này đã nộp bài trong phiên thi hiện tại.", 409, code="already_submitted")
                if existing["token"] is None:  # giám thị đã mở khóa thiết bị
                    new_token = secrets.token_urlsafe(24)
                    c.execute("UPDATE Submissions SET token=? WHERE submission_id=?", (new_token, existing["submission_id"]))
                    sub = c.execute("SELECT * FROM Submissions WHERE submission_id=?", (existing["submission_id"],)).fetchone()
                else:
                    socketio.emit("alert", {"kind": "duplicate", "id": existing["submission_id"], "code": code,
                                            "name": existing["student_name"], "ts": time.time()},
                                  to=f"mon:{sess['session_id']}")
                    raise ApiError("Mã số này đang được dùng để làm bài trên một thiết bị khác. "
                                   "Nếu bạn bị mất kết nối hoặc đổi thiết bị, hãy báo giám thị để được mở khóa.",
                                   409, code="duplicate")
            else:
                st = room_state(sess)
                if st == "scheduled":
                    raise ApiError("Phòng thi chưa đến giờ mở.", 403, code="scheduled")
                if st == "closed":
                    raise ApiError("Phòng thi đã đóng.", 403, code="closed")
                if st == "entry_closed":
                    raise ApiError("Đã hết thời gian cho phép vào phòng thi.", 403, code="entry_closed")
                qs = load_questions(c, sess["exam_id"])
                if not qs:
                    raise ApiError("Đề thi chưa có câu hỏi.", 400)
                layout = make_layout(qs, bool(sess["shuffle_enabled"]))
                cur = c.execute(
                    "INSERT INTO Submissions(session_id, student_code, student_name, student_class, token, layout_json, joined_at) "
                    "VALUES (?,?,?,?,?,?,?)",
                    (sess["session_id"], code, name, klass, secrets.token_urlsafe(24),
                     json.dumps(layout), time.time()))
                sub = c.execute("SELECT * FROM Submissions WHERE submission_id=?", (cur.lastrowid,)).fetchone()
        payload = state_payload(c, sub, sess)
        sub_id = sub["submission_id"]
    push_row(sub_id)
    return payload


@app.get("/media/<name>")
def media(name):
    if not re.fullmatch(r"[a-f0-9]{32}\.(png|jpg|gif|webp)", name):
        return _http_error(404, "Không tìm thấy", "Tệp không tồn tại.")
    return send_from_directory(str(UPLOAD_DIR), name, max_age=3600)


@app.get("/")
def home():
    return render_template("home.html")


@app.get("/r/<code>")
def room_page(code):
    code = clean_line(code, 16).upper()
    return render_template("join.html", boot={"room": code})


@app.get("/api/room/<code>")
def api_room(code):
    code = clean_line(code, 16).upper()
    with db() as c:
        sess = c.execute("SELECT * FROM ExamSessions WHERE room_code=?", (code,)).fetchone()
        if not sess:
            raise ApiError("Mã phòng thi không tồn tại.", 404, code="no_room")
        exam = c.execute("SELECT * FROM Exams WHERE exam_id=?", (sess["exam_id"],)).fetchone()
        qn = question_count(c, sess["exam_id"])
    return jsonify(ok=True, room=code, state=room_state(sess), server_now=time.time(),
                   starts_at=sess["start_time"], entry_closes_at=sess["entry_closes_at"],
                   exam={"title": exam["title"], "subject": exam["subject"], "grade_class": exam["grade_class"],
                         "description": exam["description"], "question_count": qn,
                         "duration_mins": sess["duration_mins"], "max_violations": sess["max_violations"],
                         "enforce_mode": sess["enforce_mode"], "shuffle": bool(sess["shuffle_enabled"]),
                         "show_result": sess["show_result"]})


@app.post("/api/join")
def api_join():
    d = request.get_json(silent=True) or {}
    code = normalize_code(d.get("student_code"))
    name = clean_line(d.get("student_name"), 60)
    if len(name) < 2:
        raise ApiError("Vui lòng nhập Họ và tên (ít nhất 2 ký tự).")
    klass = clean_line(d.get("student_class"), 30)
    return jsonify(enter_room(d.get("room"), code, name, klass, d.get("token")))


@app.post("/api/resume")
def api_resume():
    d = request.get_json(silent=True) or {}
    return jsonify(enter_room(d.get("room"), None, None, None, d.get("token"), resume_only=True))


@app.post("/api/save")
def api_save():
    d = request.get_json(silent=True) or {}
    with db(write=True) as c:
        sub, sess = find_sub(c, d.get("room"), d.get("token"))
        if not sub:
            raise ApiError("Phiên làm bài không hợp lệ hoặc đã bị giám thị đặt lại.", 401, code="auth")
        t = time.time()
        if sub["status"] != "in_progress":
            return jsonify(ok=True, finished=True, server_now=t)
        if t > deadline_of(sub, sess) + GRACE_SECONDS:
            return jsonify(ok=True, expired=True, server_now=t)
        qs = load_questions(c, sess["exam_id"])
        ans = sanitize_answers(d.get("answers"), qs)
        answered = sum(1 for q in qs if grade_question(q, ans.get(str(q["question_id"])))[1])
        c.execute("UPDATE Submissions SET answers_json=?, answered_count=? WHERE submission_id=?",
                  (json.dumps(ans, ensure_ascii=False), answered, sub["submission_id"]))
        deadline = deadline_of(sub, sess)
        sub_id = sub["submission_id"]
    push_row(sub_id)
    return jsonify(ok=True, answered=answered, deadline=deadline, server_now=t)


@app.post("/api/sync")
def api_sync():
    d = request.get_json(silent=True) or {}
    with db() as c:
        sub, sess = find_sub(c, d.get("room"), d.get("token"))
        if not sub:
            raise ApiError("Phiên làm bài không hợp lệ hoặc đã bị giám thị đặt lại.", 401, code="auth")
        return jsonify(ok=True, status=sub["status"], deadline=deadline_of(sub, sess), server_now=time.time(),
                       violations=sub["violation_count"], room_state=room_state(sess))


@app.post("/api/submit")
def api_submit():
    d = request.get_json(silent=True) or {}
    with db() as c:
        sub, sess = find_sub(c, d.get("room"), d.get("token"))
        if not sub:
            raise ApiError("Phiên làm bài không hợp lệ hoặc đã bị giám thị đặt lại.", 401, code="auth")
        in_time = time.time() <= deadline_of(sub, sess) + GRACE_SECONDS
        sub_id, in_progress = sub["submission_id"], sub["status"] == "in_progress"
        room, token = sess["room_code"], sub["token"]
    if in_progress:
        finalize_submission(sub_id, "manual" if in_time else "timeout", d.get("answers") if in_time else None)
    with db() as c:
        sub, sess = find_sub(c, room, token)
        if not sub:
            raise ApiError("Phiên làm bài không hợp lệ.", 401, code="auth")
        return jsonify(state_payload(c, sub, sess))


def handle_violation_event(op, data):
    """Xử lý sự kiện giám sát từ trình duyệt thí sinh (dùng chung cho WebSocket và HTTP dự phòng)."""
    if not isinstance(data, dict):
        return {"ok": False, "error": "bad_request"}
    eid = clean_line(data.get("eid"), 64)
    if not eid:
        return {"ok": False, "error": "bad_request"}

    if op == "add":
        vtype = data.get("type")
        if vtype not in COUNTED_LABELS and vtype not in CLIENT_INFO_TYPES:
            return {"ok": False, "error": "bad_type"}
        info = vtype in INFO_LABELS
        ago = to_float(data.get("ago_ms"), 0.0, 0, 600000) / 1000.0
        force = False
        with db(write=True) as c:
            sub, sess = find_sub(c, data.get("room"), data.get("token"))
            if not sub:
                return {"ok": False, "error": "auth"}
            if sub["status"] != "in_progress":
                return {"ok": True, "finished": True}
            sub_id, session_id = sub["submission_id"], sess["session_id"]
            t = time.time()
            cur = c.execute(
                "INSERT OR IGNORE INTO ViolationLogs(submission_id, violation_type, occurred_at, duration_away_sec, event_id) "
                "VALUES (?,?,?,0,?)", (sub_id, vtype, t - ago, eid))
            dup = cur.rowcount == 0
            if not dup and not info:
                c.execute("UPDATE Submissions SET violation_count=violation_count+1, last_violation_at=? WHERE submission_id=?",
                          (t, sub_id))
            count = c.execute("SELECT violation_count FROM Submissions WHERE submission_id=?", (sub_id,)).fetchone()[0]
            maxv = sess["max_violations"]
            exceeded = count > maxv and not info
            action = None
            if exceeded:
                action = "force" if sess["enforce_mode"] == "force" else "flag"
                if not dup:
                    c.execute("UPDATE Submissions SET flagged=1 WHERE submission_id=?", (sub_id,))
                    force = action == "force"
            name, code = sub["student_name"], sub["student_code"]
        if not dup:
            socketio.emit("alert", {"kind": "note" if info else "violation", "id": sub_id, "code": code, "name": name,
                                    "type": vtype, "label": VIOLATION_LABELS[vtype], "count": count, "max": maxv,
                                    "exceeded": exceeded, "action": action, "ts": t}, to=f"mon:{session_id}")
            if force:
                finalize_submission(sub_id, "violation", flag=True)
            elif not info:
                push_row(sub_id)
        return {"ok": True, "count": count, "max": maxv, "exceeded": exceeded, "action": action, "dup": dup,
                "info": info}

    if op in ("return", "refine"):
        with db(write=True) as c:
            sub, _sess = find_sub(c, data.get("room"), data.get("token"))
            if not sub:
                return {"ok": False, "error": "auth"}
            if op == "return":
                dur = to_float(data.get("duration"), 0.0, 0, 86400)
                c.execute("UPDATE ViolationLogs SET duration_away_sec=? WHERE submission_id=? AND event_id=?",
                          (round(dur, 1), sub["submission_id"], eid))
            else:
                vtype = data.get("type")
                if vtype in REFINE_TYPES:
                    c.execute("UPDATE ViolationLogs SET violation_type=? WHERE submission_id=? AND event_id=?",
                              (vtype, sub["submission_id"], eid))
        return {"ok": True}
    return {"ok": False, "error": "bad_op"}


@app.post("/api/violation")
def api_violation():
    d = request.get_json(silent=True) or {}
    return jsonify(handle_violation_event(str(d.get("op") or "add"), d))


# ---- Socket.IO ----
@socketio.on("monitor_join")
def sio_monitor_join(data):
    t = current_teacher()
    if not t:
        return {"ok": False, "error": "forbidden"}
    sid = to_int((data or {}).get("session_id"), None, 1)
    if sid is None:
        return {"ok": False, "error": "bad_request"}
    with db() as c:      # chỉ chủ phòng thi mới được nghe luồng giám sát của phòng đó
        mine = c.execute("SELECT 1 FROM ExamSessions s JOIN Exams e ON e.exam_id=s.exam_id "
                         "WHERE s.session_id=? AND e.teacher_id=?", (sid, t["teacher_id"])).fetchone()
    if not mine:
        return {"ok": False, "error": "forbidden"}
    join_room(f"mon:{sid}")
    return {"ok": True, "server_now": time.time()}


@socketio.on("student_join")
def sio_student_join(data):
    data = data if isinstance(data, dict) else {}
    with db() as c:
        sub, sess = find_sub(c, data.get("room"), data.get("token"))
        if not sub:
            return {"ok": False, "error": "auth"}
        sub_id, session_id = sub["submission_id"], sess["session_id"]
    join_room(f"stu:{sub_id}")
    join_room(f"room:{session_id}")
    log_offline_gap(sub_id)
    set_online(sub_id, request.sid)
    push_row(sub_id)
    return {"ok": True, "server_now": time.time()}


@socketio.on("disconnect")
def sio_disconnect(*_args):
    sub_id = set_offline(request.sid)
    if sub_id:
        mark_offline_time(sub_id)
        push_row(sub_id)


@socketio.on("violation")
def sio_violation(data):
    return handle_violation_event("add", data)


@socketio.on("violation_return")
def sio_violation_return(data):
    return handle_violation_event("return", data)


@socketio.on("violation_refine")
def sio_violation_refine(data):
    return handle_violation_event("refine", data)


# --------------------------------------------------------------------------- #
# 8. TIẾN TRÌNH NỀN: TỰ ĐỘNG THU BÀI HẾT GIỜ, MỞ/ĐÓNG PHÒNG THEO LỊCH
# --------------------------------------------------------------------------- #
def watcher_tick():
    t = time.time()
    with db(write=True) as c:
        c.execute("UPDATE ExamSessions SET status='open' WHERE status='scheduled' AND start_time<=?", (t,))
        overdue = [r[0] for r in c.execute(
            "SELECT s.submission_id FROM Submissions s JOIN ExamSessions e ON e.session_id=s.session_id "
            "WHERE s.status='in_progress' AND (s.joined_at + e.duration_mins*60 + s.extra_seconds + ?) < ?",
            (GRACE_SECONDS, t)).fetchall()]
    for sub_id in overdue:
        finalize_submission(sub_id, "timeout")
    with db() as c:
        due = [r[0] for r in c.execute(
            "SELECT e.session_id FROM ExamSessions e WHERE e.status='open' AND e.entry_closes_at IS NOT NULL "
            "AND e.entry_closes_at < ? AND NOT EXISTS "
            "(SELECT 1 FROM Submissions s WHERE s.session_id=e.session_id AND s.status='in_progress')", (t,)).fetchall()]
    for sid in due:
        close_session(sid)


def watcher_loop():
    while True:
        time.sleep(1.5)
        try:
            watcher_tick()
        except Exception as exc:
            print("[watcher]", exc, file=sys.stderr)


# --------------------------------------------------------------------------- #
# 9. KHU VỰC GIÁO VIÊN: ĐĂNG NHẬP (khi có PIN), TRANG CHỦ
# --------------------------------------------------------------------------- #
def safe_next(nxt):
    nxt = nxt or ""
    if not nxt.startswith("/") or nxt.startswith("//") or nxt.startswith("/\\"):
        return "/teacher"
    return nxt


def start_login(teacher_id):
    """Mở phiên đăng nhập mới (xóa phiên cũ để chống session fixation)."""
    session.clear()
    session["tid"] = teacher_id
    session.permanent = True
    get_csrf()
    g.pop("_teacher", None)


def validate_password(pw, username=""):
    if len(pw) < PASSWORD_MIN:
        return f"Mật khẩu cần có ít nhất {PASSWORD_MIN} ký tự."
    if len(pw) > PASSWORD_MAX:
        return f"Mật khẩu tối đa {PASSWORD_MAX} ký tự."
    if username and pw.lower() == username.lower():
        return "Mật khẩu không được trùng với tên đăng nhập."
    if pw.isdigit() or len(set(pw)) < 3:
        return "Mật khẩu quá dễ đoán, hãy trộn chữ và số."
    return ""


@app.route("/login", methods=["GET", "POST"])
def login():
    nxt = safe_next(request.values.get("next", ""))
    if current_teacher():
        return redirect(nxt)
    error, username = "", ""
    if request.method == "POST":
        username = clean_line(request.form.get("username"), 60).lower()
        password = request.form.get("password", "")
        ip = client_ip()
        if not check_csrf():
            error = "Phiên làm việc đã hết hạn, hãy thử lại."
        elif (wait := throttle_wait(ip, username)):
            error = f"Đăng nhập sai quá nhiều lần. Hãy thử lại sau khoảng {wait // 60 + 1} phút."
        else:
            with db() as c:
                row = c.execute("SELECT * FROM Teachers WHERE username=?", (username,)).fetchone()
            ok = False
            if len(password) <= PASSWORD_MAX:
                ok = check_password_hash(row["password_hash"] if row else DUMMY_HASH, password) and row is not None
            if ok:
                throttle_clear(ip, username)
                with db(write=True) as c:
                    c.execute("UPDATE Teachers SET last_login_at=? WHERE teacher_id=?", (time.time(), row["teacher_id"]))
                start_login(row["teacher_id"])
                return redirect(nxt)
            throttle_fail(ip, username)
            time.sleep(0.6)
            error = "Sai tên đăng nhập hoặc mật khẩu."
    return render_template("login.html", error=error, next=nxt, username=username, form_csrf=get_csrf())


@app.route("/register", methods=["GET", "POST"])
def register():
    if current_teacher():
        return redirect(url_for("teacher_home"))
    error = ""
    form = {"full_name": "", "school": "", "username": ""}
    if request.method == "POST":
        form = {"full_name": clean_line(request.form.get("full_name"), 80),
                "school": clean_line(request.form.get("school"), 100),
                "username": clean_line(request.form.get("username"), 60).lower()}
        pw, pw2 = request.form.get("password", ""), request.form.get("password2", "")
        code = request.form.get("invite", "")
        if not check_csrf():
            error = "Phiên làm việc đã hết hạn, hãy thử lại."
        elif len(form["full_name"]) < 2:
            error = "Vui lòng nhập họ và tên giáo viên."
        elif not USERNAME_RE.fullmatch(form["username"]):
            error = "Tên đăng nhập gồm 3–60 ký tự: chữ thường không dấu, số và các ký tự . _ - @ +"
        elif validate_password(pw, form["username"]):
            error = validate_password(pw, form["username"])
        elif pw != pw2:
            error = "Hai lần nhập mật khẩu không khớp."
        elif REGISTER_CODE and not hmac.compare_digest(code.encode("utf-8"), REGISTER_CODE.encode("utf-8")):
            error = "Mã mời đăng ký không đúng. Hãy hỏi quản trị viên của trường."
        elif register_throttled(client_ip()):
            error = "Bạn đã tạo quá nhiều tài khoản trong thời gian ngắn. Hãy thử lại sau."
        else:
            try:
                with db(write=True) as c:
                    first = c.execute("SELECT COUNT(*) FROM Teachers").fetchone()[0] == 0
                    cur = c.execute("INSERT INTO Teachers(username, full_name, school, password_hash, created_at) "
                                    "VALUES (?,?,?,?,?)",
                                    (form["username"], form["full_name"], form["school"],
                                     generate_password_hash(pw, method=PW_METHOD), time.time()))
                    new_id = cur.lastrowid
                    if first:       # dữ liệu từ bản một-giáo-viên cũ được giao cho tài khoản đầu tiên
                        c.execute("UPDATE Exams SET teacher_id=? WHERE teacher_id IS NULL", (new_id,))
            except sqlite3.IntegrityError:
                error = "Tên đăng nhập này đã có người dùng, hãy chọn tên khác."
            else:
                start_login(new_id)
                return redirect(url_for("teacher_home"))
    return render_template("register.html", error=error, form=form, form_csrf=get_csrf(),
                           need_code=bool(REGISTER_CODE))


@app.post("/logout")
def logout():
    if check_csrf():
        session.clear()
    return redirect(url_for("home"))


@app.route("/account", methods=["GET", "POST"])
@teacher_required
def account():
    msg, err = "", ""
    t = current_teacher()
    if request.method == "POST":
        action = request.form.get("action")
        if action == "profile":
            name = clean_line(request.form.get("full_name"), 80)
            school = clean_line(request.form.get("school"), 100)
            if len(name) < 2:
                err = "Vui lòng nhập họ và tên."
            else:
                with db(write=True) as c:
                    c.execute("UPDATE Teachers SET full_name=?, school=? WHERE teacher_id=?", (name, school, t["teacher_id"]))
                g.pop("_teacher", None)
                t = current_teacher()
                msg = "Đã cập nhật thông tin."
        elif action == "password":
            old, new, new2 = (request.form.get(k, "") for k in ("old", "new", "new2"))
            if len(old) > PASSWORD_MAX or not check_password_hash(t["password_hash"], old):
                err = "Mật khẩu hiện tại không đúng."
            elif validate_password(new, t["username"]):
                err = validate_password(new, t["username"])
            elif new != new2:
                err = "Hai lần nhập mật khẩu mới không khớp."
            else:
                with db(write=True) as c:
                    c.execute("UPDATE Teachers SET password_hash=? WHERE teacher_id=?",
                              (generate_password_hash(new, method=PW_METHOD), t["teacher_id"]))
                msg = "Đã đổi mật khẩu."
        else:
            err = "Yêu cầu không hợp lệ."
    with db() as c:
        stats = c.execute("SELECT (SELECT COUNT(*) FROM Exams WHERE teacher_id=?) AS exams, "
                          "(SELECT COUNT(*) FROM ExamSessions s JOIN Exams e ON e.exam_id=s.exam_id WHERE e.teacher_id=?) AS sessions",
                          (t["teacher_id"], t["teacher_id"])).fetchone()
    return render_template("account.html", msg=msg, err=err, stats=dict(stats))


@app.get("/teacher")
@teacher_required
def teacher_home():
    with db() as c:
        exams = [dict(r) for r in c.execute(
            "SELECT e.*, (SELECT COUNT(*) FROM Questions q WHERE q.exam_id=e.exam_id) AS q_count, "
            "(SELECT COUNT(*) FROM ExamSessions s WHERE s.exam_id=e.exam_id) AS s_count "
            "FROM Exams e WHERE e.teacher_id=? ORDER BY e.created_at DESC, e.exam_id DESC", (tid(),)).fetchall()]
        sessions = [dict(r) for r in c.execute(
            "SELECT s.*, e.title, e.subject, "
            "(SELECT COUNT(*) FROM Submissions x WHERE x.session_id=s.session_id) AS n_sub, "
            "(SELECT COUNT(*) FROM Submissions x WHERE x.session_id=s.session_id AND x.status='in_progress') AS n_run "
            "FROM ExamSessions s JOIN Exams e ON e.exam_id=s.exam_id WHERE e.teacher_id=? "
            "ORDER BY s.created_at DESC, s.session_id DESC LIMIT 100", (tid(),)).fetchall()]
    for s_ in sessions:
        s_["state"] = room_state(s_)
    return render_template("teacher_home.html", exams=exams, sessions=sessions)


# --------------------------------------------------------------------------- #
# 10. SOẠN ĐỀ: ĐỀ THI, CÂU HỎI, ẢNH, NHÂN BẢN, NHẬP EXCEL/CSV
# --------------------------------------------------------------------------- #
def safe_unlink(name):
    if name and re.fullmatch(r"[a-f0-9]{32}\.(png|jpg|gif|webp)", name):
        try:
            (UPLOAD_DIR / name).unlink()
        except OSError:
            pass


def copy_image(name):
    if not name or not re.fullmatch(r"[a-f0-9]{32}\.(png|jpg|gif|webp)", name):
        return ""
    src = UPLOAD_DIR / name
    if not src.exists():
        return ""
    new_name = uuid.uuid4().hex + "." + name.rsplit(".", 1)[1]
    try:
        (UPLOAD_DIR / new_name).write_bytes(src.read_bytes())
    except OSError:
        return ""
    return new_name


def save_image(file_storage):
    data = file_storage.read()
    if not data:
        return ""
    if len(data) > 5 * 1024 * 1024:
        raise ApiError("Ảnh quá lớn (tối đa 5 MB).")
    try:
        img = Image.open(io.BytesIO(data))
        fmt = (img.format or "").upper()
        img.verify()
    except Exception:
        raise ApiError("Tệp ảnh không hợp lệ.")
    ext = {"PNG": "png", "JPEG": "jpg", "GIF": "gif", "WEBP": "webp"}.get(fmt)
    if not ext:
        raise ApiError("Chỉ hỗ trợ ảnh PNG, JPG, GIF hoặc WEBP.")
    name = f"{uuid.uuid4().hex}.{ext}"
    (UPLOAD_DIR / name).write_bytes(data)
    return name


def q_for_teacher(q):
    d = dict(q)
    d["image"] = media_url(q["image_file"])
    d["type_label"] = Q_TYPE_LABELS.get(q["q_type"], q["q_type"])
    return d


@app.get("/teacher/exam/<int:exam_id>")
@teacher_required
def exam_edit_page(exam_id):
    with db() as c:
        exam = own_exam(c, exam_id)
        questions = [q_for_teacher(q) for q in load_questions(c, exam_id)]
        locked = exam_locked(c, exam_id)
    sections = group_sections(questions)
    for sec in sections:
        sec["points"] = round(sum(q["points"] for q in sec["items"]), 2)
    return render_template("exam_edit.html", exam=dict(exam), questions=questions, sections=sections, locked=locked,
                           boot={"exam_id": exam_id, "locked": locked, "questions": questions})


@app.post("/api/teacher/exam/save")
@teacher_required
def api_exam_save():
    d = request.get_json(silent=True) or {}
    title = clean_line(d.get("title"), 200)
    if not title:
        raise ApiError("Hãy nhập tên kỳ thi / bài kiểm tra.")
    subject = clean_line(d.get("subject"), 100)
    grade = clean_line(d.get("grade_class"), 100)
    desc = clean_text(d.get("description"), 3000)
    exam_id = to_int(d.get("exam_id"), None, 1)
    with db(write=True) as c:
        if exam_id:
            own_exam(c, exam_id)
            c.execute("UPDATE Exams SET title=?, subject=?, grade_class=?, description=? WHERE exam_id=?",
                      (title, subject, grade, desc, exam_id))
        else:
            cur = c.execute("INSERT INTO Exams(teacher_id, title, subject, grade_class, description, created_at) "
                            "VALUES (?,?,?,?,?,?)", (tid(), title, subject, grade, desc, time.time()))
            exam_id = cur.lastrowid
    return jsonify(ok=True, exam_id=exam_id)


@app.post("/api/teacher/exam/<int:exam_id>/delete")
@teacher_required
def api_exam_delete(exam_id):
    with db(write=True) as c:
        own_exam(c, exam_id)
        if c.execute("SELECT 1 FROM ExamSessions WHERE exam_id=? AND status!='closed' LIMIT 1", (exam_id,)).fetchone():
            raise ApiError("Đề đang có phòng thi chưa đóng. Hãy đóng phòng thi trước khi xóa đề.", 409)
        files = [r[0] for r in c.execute("SELECT image_file FROM Questions WHERE exam_id=? AND image_file!=''", (exam_id,)).fetchall()]
        c.execute("DELETE FROM Exams WHERE exam_id=?", (exam_id,))
    with _QCOUNT_LOCK:
        _QCOUNT.pop(exam_id, None)
    for f in files:
        safe_unlink(f)
    return jsonify(ok=True)


@app.post("/api/teacher/exam/<int:exam_id>/clone")
@teacher_required
def api_exam_clone(exam_id):
    new_files = []
    try:
        with db(write=True) as c:
            ex = own_exam(c, exam_id)
            cur = c.execute("INSERT INTO Exams(teacher_id, title, subject, grade_class, description, created_at) "
                            "VALUES (?,?,?,?,?,?)",
                            (tid(), clean_line(ex["title"] + " (bản sao)", 200), ex["subject"], ex["grade_class"],
                             ex["description"], time.time()))
            new_id = cur.lastrowid
            for q in c.execute("SELECT * FROM Questions WHERE exam_id=? ORDER BY position, question_id", (exam_id,)).fetchall():
                img = copy_image(q["image_file"])
                if img:
                    new_files.append(img)
                c.execute("INSERT INTO Questions(exam_id, position, content, q_type, options_json, correct_answer, points, image_file) "
                          "VALUES (?,?,?,?,?,?,?,?)",
                          (new_id, q["position"], q["content"], q["q_type"], q["options_json"], q["correct_answer"],
                           q["points"], img))
    except BaseException:
        for f in new_files:
            safe_unlink(f)
        raise
    return jsonify(ok=True, exam_id=new_id)


@app.post("/api/teacher/exam/<int:exam_id>/question/save")
@teacher_required
def api_question_save(exam_id):
    f = request.form
    qid = to_int(f.get("question_id"), None, 1)
    try:
        options = json.loads(f.get("options") or "[]")
        correct = json.loads(f.get("correct") or "null")
    except ValueError:
        raise ApiError("Dữ liệu câu hỏi không hợp lệ.")
    data = build_question(f.get("q_type"), f.get("content"), options, correct, f.get("points"))
    with db() as c:
        own_exam(c, exam_id)          # kiểm tra quyền trước khi ghi ảnh lên đĩa
    upload = request.files.get("image")
    new_img = save_image(upload) if upload and upload.filename else ""
    remove_img = f.get("remove_image") == "1"
    old_to_delete = ""
    try:
        with db(write=True) as c:
            own_exam(c, exam_id)
            if exam_locked(c, exam_id):
                raise ApiError("Đề này đã được dùng trong phòng thi nên không thể sửa câu hỏi. "
                               "Hãy bấm «Nhân bản» để tạo bản sao rồi chỉnh sửa.", 409)
            vals = (data["content"], data["q_type"], json.dumps(data["options"], ensure_ascii=False),
                    json.dumps(data["correct"], ensure_ascii=False), data["points"])
            if qid:
                row = c.execute("SELECT * FROM Questions WHERE question_id=? AND exam_id=?", (qid, exam_id)).fetchone()
                if not row:
                    raise ApiError("Không tìm thấy câu hỏi.", 404)
                image = row["image_file"]
                if new_img:
                    old_to_delete, image = image, new_img
                elif remove_img:
                    old_to_delete, image = image, ""
                c.execute("UPDATE Questions SET content=?, q_type=?, options_json=?, correct_answer=?, points=?, image_file=? "
                          "WHERE question_id=?", vals + (image, qid))
            else:
                pos = c.execute("SELECT COALESCE(MAX(position),0) FROM Questions WHERE exam_id=?", (exam_id,)).fetchone()[0] + 1
                c.execute("INSERT INTO Questions(content, q_type, options_json, correct_answer, points, exam_id, position, image_file) "
                          "VALUES (?,?,?,?,?,?,?,?)", vals + (exam_id, pos, new_img))
    except BaseException:
        safe_unlink(new_img)
        raise
    safe_unlink(old_to_delete)
    return jsonify(ok=True)


@app.post("/api/teacher/question/<int:qid>/delete")
@teacher_required
def api_question_delete(qid):
    with db(write=True) as c:
        row = own_question(c, qid)
        if exam_locked(c, row["exam_id"]):
            raise ApiError("Đề này đã được dùng trong phòng thi nên không thể xóa câu hỏi. Hãy nhân bản đề.", 409)
        c.execute("DELETE FROM Questions WHERE question_id=?", (qid,))
        ids = [r[0] for r in c.execute("SELECT question_id FROM Questions WHERE exam_id=? ORDER BY position, question_id",
                                       (row["exam_id"],)).fetchall()]
        for i, q in enumerate(ids, 1):
            c.execute("UPDATE Questions SET position=? WHERE question_id=?", (i, q))
    safe_unlink(row["image_file"])
    return jsonify(ok=True)


@app.post("/api/teacher/question/<int:qid>/move")
@teacher_required
def api_question_move(qid):
    d = request.get_json(silent=True) or {}
    direction = d.get("dir")
    if direction not in ("up", "down"):
        raise ApiError("Hướng di chuyển không hợp lệ.")
    with db(write=True) as c:
        row = own_question(c, qid)
        if exam_locked(c, row["exam_id"]):
            raise ApiError("Đề này đã được dùng trong phòng thi nên không thể đổi thứ tự. Hãy nhân bản đề.", 409)
        rows = c.execute("SELECT question_id, q_type FROM Questions WHERE exam_id=? ORDER BY position, question_id",
                         (row["exam_id"],)).fetchall()
        ids = [r[0] for r in rows]
        sec_of = {r[0]: SECTION_KEY.get(r[1], "short") for r in rows}
        i = ids.index(qid)
        step = -1 if direction == "up" else 1
        j = i + step
        while 0 <= j < len(ids) and sec_of[ids[j]] != sec_of[qid]:   # bỏ qua câu thuộc phần khác
            j += step
        if 0 <= j < len(ids):
            ids[i], ids[j] = ids[j], ids[i]
        for pos, q in enumerate(ids, 1):
            c.execute("UPDATE Questions SET position=? WHERE question_id=?", (pos, q))
    return jsonify(ok=True)


# ---- Nhập đề từ Excel / CSV ----
IMPORT_MAX_ROWS = 500
TYPE_ALIASES = {
    "single": {"single", "mcq", "motdapan", "1dapan", "tracnghiem", "tracnghiem1dapan", "tracnghiemmotdapan",
               "tn", "motluachon", "chonmot"},
    "tfgroup": {"tfgroup", "truefalse", "tf", "dungsai", "ds", "diendungsai", "dungsainhieuy", "dungsai4y", "nhieuy"},
    "short": {"short", "text", "diendapan", "dienkhuyet", "tuluanngan", "ngan", "dien", "tuluan"},
}
TF_TRUE = {"d", "dung", "t", "true", "1"}
TF_FALSE = {"s", "sai", "f", "false", "0"}
LETTERS_RE = re.compile(r"[A-Fa-f](?:[\s,;|&+/]*[A-Fa-f])*")


def parse_tf_sequence(answer, n):
    """«Đ,S,Đ,Đ» / «ĐSĐĐ» / «Đúng Sai Đúng Đúng» -> [1,0,1,1] (1 = Đúng). Phải đủ n giá trị."""
    a = normalize_ascii(answer)
    tokens = [t for t in re.split(r"[\s,;|/]+", a) if t]
    if len(tokens) == 1 and len(tokens[0]) > 1 and re.fullmatch(r"[dstf01]+", tokens[0]):
        tokens = list(tokens[0])
    if len(tokens) != n:
        raise ApiError(f"Câu có {n} ý nên cột Đáp án cần đúng {n} giá trị Đ/S (ví dụ Đ,S,Đ,Đ), hiện có {len(tokens)}.")
    out = []
    for t in tokens:
        if t in TF_TRUE:
            out.append(1)
        elif t in TF_FALSE:
            out.append(0)
        else:
            raise ApiError(f"Giá trị «{t}» trong cột Đáp án không hợp lệ (chỉ dùng Đ/S hoặc Đúng/Sai).")
    return out


def _key(s):
    return re.sub(r"[^a-z0-9]", "", normalize_ascii(s))


def read_table(filename, data):
    name = (filename or "").lower()
    try:
        if name.endswith((".xlsx", ".xlsm")):
            return pd.read_excel(io.BytesIO(data), dtype=str, keep_default_na=False, engine="openpyxl")
        if name.endswith((".csv", ".txt")):
            encodings = ["utf-8-sig"]
            if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
                encodings.append("utf-16")
            encodings += ["cp1258", "cp1252"]
            text = None
            for enc in encodings:
                try:
                    text = data.decode(enc)
                    break
                except UnicodeError:
                    continue
            if text is None:
                raise ApiError("Không nhận diện được bảng mã của tệp CSV (hãy lưu dạng CSV UTF-8).")
            return pd.read_csv(io.StringIO(text), sep=None, engine="python", dtype=str, keep_default_na=False)
    except ApiError:
        raise
    except Exception as exc:
        raise ApiError(f"Không đọc được tệp: {exc}")
    raise ApiError("Chỉ hỗ trợ tệp Excel (.xlsx) hoặc CSV (.csv).")


def parse_questions_file(filename, data):
    """Trả về (danh sách câu hỏi hợp lệ, danh sách lỗi theo dòng)."""
    df = read_table(filename, data)
    fields, opt_cols = {}, {}
    for col in df.columns:
        k = _key(col)
        if k in ("cauhoi", "noidung", "noidungcauhoi", "question", "content"):
            fields.setdefault("content", col)
        elif k in ("loai", "loaicauhoi", "dang", "dangcauhoi", "type"):
            fields.setdefault("type", col)
        elif k in ("dapan", "dapandung", "dapanchinhxac", "answer", "key"):
            fields.setdefault("answer", col)
        elif k in ("diem", "point", "points", "thangdiem"):
            fields.setdefault("points", col)
        else:
            m = re.fullmatch(r"(?:phuongan|luachon|dapan|option)?([a-f])", k)
            if m:
                opt_cols[ord(m.group(1)) - 97] = col
    if "content" not in fields:
        raise ApiError("Không tìm thấy cột «Câu hỏi» ở dòng tiêu đề (dòng đầu tiên).")
    if "answer" not in fields:
        raise ApiError("Không tìm thấy cột «Đáp án» ở dòng tiêu đề (dòng đầu tiên).")

    questions, errors = [], []
    for i, row in enumerate(df.to_dict("records")):
        rownum = i + 2
        content = clean_text(row.get(fields["content"], ""), 5000)
        raw_opts = [clean_line(row.get(opt_cols[k], ""), 500) if k in opt_cols else "" for k in range(6)]
        answer = clean_line(row.get(fields["answer"], ""), 500)
        raw_type = clean_line(row.get(fields["type"], ""), 60) if "type" in fields else ""
        raw_pts = clean_line(row.get(fields["points"], ""), 20) if "points" in fields else ""
        if not content and not answer and not any(raw_opts):
            continue  # dòng trống
        if len(questions) >= IMPORT_MAX_ROWS:
            errors.append(f"Tệp có quá {IMPORT_MAX_ROWS} câu hỏi, hãy tách thành nhiều tệp.")
            break
        try:
            n = 0
            for k in range(6):
                if raw_opts[k]:
                    n = k + 1
            opts = raw_opts[:n]
            if any(not o for o in opts):
                missing = "ABCDEF"[opts.index("")]
                raise ApiError(f"Phương án {missing} bị bỏ trống nhưng phía sau vẫn còn phương án khác.")
            tkey = _key(raw_type)
            q_type = None
            if tkey:
                for t, names in TYPE_ALIASES.items():
                    if tkey in names:
                        q_type = t
                        break
                if q_type is None:
                    raise ApiError(f"Loại câu hỏi «{raw_type}» không hợp lệ "
                                   "(dùng: Một đáp án / Điền đúng sai / Điền đáp án).")
            if not answer:
                raise ApiError("Thiếu đáp án.")
            if q_type is None:  # tự suy luận loại câu hỏi khi để trống cột Loại
                if not opts:
                    q_type = "short"
                elif LETTERS_RE.fullmatch(answer) and len(re.findall(r"[A-Fa-f]", answer)) == 1:
                    q_type = "single"
                else:
                    try:
                        parse_tf_sequence(answer, len(opts))
                        q_type = "tfgroup"
                    except ApiError:
                        raise ApiError("Không xác định được loại câu hỏi, hãy điền cột «Loại».")
            if q_type == "single":
                if not (LETTERS_RE.fullmatch(answer) and len(re.findall(r"[A-Fa-f]", answer)) == 1):
                    raise ApiError("Đáp án phải là đúng 1 chữ cái phương án, ví dụ B.")
                correct = ord(answer.strip()[0].upper()) - 65
                if correct >= len(opts):
                    raise ApiError("Đáp án trỏ tới phương án không tồn tại.")
            elif q_type == "tfgroup":
                correct = parse_tf_sequence(answer, len(opts))
            else:
                opts = []
                correct = [x.strip() for x in re.split(r"[|\n]", answer) if x.strip()]
            pts = 1.0
            if raw_pts:
                pts = to_float(raw_pts, None, 0, 100)
                if pts is None or pts <= 0:
                    raise ApiError("Điểm phải là số lớn hơn 0.")
            questions.append(build_question(q_type, content, opts, correct, pts))
        except ApiError as e:
            errors.append(f"Dòng {rownum}: {e.message}")
    return questions, errors


@app.post("/api/teacher/import")
@teacher_required
def api_import():
    f = request.files.get("file")
    if not f or not f.filename:
        raise ApiError("Hãy chọn tệp Excel (.xlsx) hoặc CSV.")
    rows, errors = parse_questions_file(f.filename, f.read())
    if errors:
        return jsonify(ok=False, error="Tệp có lỗi định dạng, chưa có câu hỏi nào được nhập:", errors=errors[:60]), 400
    if not rows:
        raise ApiError("Tệp không có câu hỏi nào.")
    exam_id = to_int(request.form.get("exam_id"), None, 1)
    with db(write=True) as c:
        if exam_id:
            own_exam(c, exam_id)
            if exam_locked(c, exam_id):
                raise ApiError("Đề này đã được dùng trong phòng thi nên không thể thêm câu hỏi. Hãy nhân bản đề.", 409)
            pos = c.execute("SELECT COALESCE(MAX(position),0) FROM Questions WHERE exam_id=?", (exam_id,)).fetchone()[0]
        else:
            title = clean_line(request.form.get("title"), 200) or clean_line(Path(f.filename).stem, 200) or "Đề thi mới"
            cur = c.execute("INSERT INTO Exams(teacher_id, title, subject, grade_class, description, created_at) "
                            "VALUES (?,?,?,?,?,?)",
                            (tid(), title, clean_line(request.form.get("subject"), 100), "", "", time.time()))
            exam_id, pos = cur.lastrowid, 0
        for q in rows:
            pos += 1
            c.execute("INSERT INTO Questions(exam_id, position, content, q_type, options_json, correct_answer, points, image_file) "
                      "VALUES (?,?,?,?,?,?,?,'')",
                      (exam_id, pos, q["content"], q["q_type"], json.dumps(q["options"], ensure_ascii=False),
                       json.dumps(q["correct"], ensure_ascii=False), q["points"]))
    return jsonify(ok=True, exam_id=exam_id, count=len(rows))


def xl(ws, row, col, value):
    """Ghi ô Excel an toàn: bỏ ký tự điều khiển, không để chuỗi bắt đầu bằng '=' bị hiểu là công thức."""
    if isinstance(value, str):
        value = CTRL_RE.sub("", value)
    cell = ws.cell(row=row, column=col, value=value)
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"
    return cell


HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def style_header(ws, ncols, row=1):
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def set_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


@app.get("/teacher/template.xlsx")
@teacher_required
def teacher_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Câu hỏi"
    headers = ["Câu hỏi", "Loại", "A", "B", "C", "D", "E", "F", "Đáp án", "Điểm"]
    for i, h in enumerate(headers, 1):
        xl(ws, 1, i, h)
    style_header(ws, len(headers))
    set_widths(ws, [60, 18, 24, 24, 24, 24, 16, 16, 18, 8])
    ws.freeze_panes = "A2"

    guide = wb.create_sheet("Hướng dẫn")
    lines = [
        "HƯỚNG DẪN NHẬP ĐỀ THI TỪ EXCEL (PyProctor Studio)",
        "",
        "1. Nhập câu hỏi vào sheet «Câu hỏi», mỗi câu một dòng, KHÔNG đổi tên các cột ở dòng đầu.",
        "2. Có 3 loại câu hỏi ở cột «Loại» (có thể để trống, hệ thống tự suy luận):",
        "     - Một đáp án  : trắc nghiệm chọn 1 đáp án đúng.",
        "     - Điền đúng sai: một đề bài kèm 2-6 ý (lời giải); thí sinh chọn Đúng hoặc Sai cho TỪNG ý.",
        "     - Điền đáp án : thí sinh tự gõ đáp án ngắn.",
        "3. Cột A–F:",
        "     - Một đáp án: các phương án trả lời (điền liên tục từ A, tối thiểu 2).",
        "     - Điền đúng sai: mỗi ô là MỘT Ý (lời giải) cần xét Đúng/Sai: A là ý a, B là ý b... (điền từ A, 2-6 ý).",
        "     - Điền đáp án: bỏ trống.",
        "4. Cột «Đáp án»:",
        "     - Một đáp án: một chữ cái, ví dụ  B",
        "     - Điền đúng sai: một giá trị Đ/S cho mỗi ý theo thứ tự, ví dụ  Đ,S,Đ,Đ  (hoặc ĐSĐĐ hoặc Đúng,Sai,Đúng,Đúng)",
        "     - Điền đáp án: nội dung đáp án; nhiều cách viết đúng cách nhau bằng dấu |, ví dụ  Hà Nội|Ha Noi",
        "5. Cột «Điểm»: số điểm của câu (để trống = 1). Điểm cuối cùng được quy đổi theo thang điểm bạn chọn khi mở phòng thi.",
        "6. Cách chấm câu Điền đúng sai: câu có 4 ý được 10% / 25% / 50% / 100% điểm khi đúng 1 / 2 / 3 / 4 ý;",
        "   câu có số ý khác 4 được chấm theo tỷ lệ số ý đúng.",
        "7. Xem sheet «Ví dụ» để biết cách điền, sau đó sao chép dòng cần dùng sang sheet «Câu hỏi».",
    ]
    for i, line in enumerate(lines, 1):
        xl(guide, i, 1, line)
    guide["A1"].font = Font(bold=True, size=13)
    guide.column_dimensions["A"].width = 120

    ex = wb.create_sheet("Ví dụ")
    for i, h in enumerate(headers, 1):
        xl(ex, 1, i, h)
    style_header(ex, len(headers))
    set_widths(ex, [60, 18, 24, 24, 24, 24, 16, 16, 18, 8])
    samples = [
        ["Thủ đô của Việt Nam là gì?", "Một đáp án", "Hà Nội", "Huế", "Đà Nẵng", "TP. Hồ Chí Minh", "", "", "A", 1],
        ["Cho hàm số f(x) = x². Xét tính đúng sai của các khẳng định sau:", "Điền đúng sai",
         "f(2) = 4", "f(-1) = -1", "f'(x) = 2x", "Đồ thị của f là một parabol", "", "", "Đ,S,Đ,Đ", 1],
        ["Kết quả của 12 × 12 là bao nhiêu?", "Điền đáp án", "", "", "", "", "", "", "144", 1],
    ]
    for r, row in enumerate(samples, 2):
        for ci, v in enumerate(row, 1):
            xl(ex, r, ci, v)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="mau_nhap_de_thi.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# --------------------------------------------------------------------------- #
# 11. CẤU HÌNH LUẬT THI VÀ MỞ PHÒNG
# --------------------------------------------------------------------------- #
@app.get("/teacher/exam/<int:exam_id>/open")
@teacher_required
def exam_open_page(exam_id):
    with db() as c:
        exam = own_exam(c, exam_id)
        qs = load_questions(c, exam_id)
    qn, pts = len(qs), sum(q["points"] for q in qs)
    sections = [{"n": sec["n"], "name": sec["name"], "count": len(sec["items"]),
                 "points": round(sum(q["points"] for q in sec["items"]), 2)} for sec in group_sections(qs)]
    return render_template("exam_open.html", exam=dict(exam), qn=qn, pts=pts, sections=sections)


def gen_room_code(c):
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    for _ in range(50):
        code = "".join(secrets.choice(alphabet) for _ in range(6))
        if not c.execute("SELECT 1 FROM ExamSessions WHERE room_code=?", (code,)).fetchone():
            return code
    raise ApiError("Không tạo được mã phòng thi, hãy thử lại.", 500)


@app.post("/api/teacher/exam/<int:exam_id>/session")
@teacher_required
def api_session_create(exam_id):
    d = request.get_json(silent=True) or {}
    duration = to_int(d.get("duration_mins"), None, 1, 600)
    if duration is None:
        raise ApiError("Thời gian làm bài phải từ 1 đến 600 phút.")
    max_viol = to_int(d.get("max_violations"), None, 1, 50)
    if max_viol is None:
        raise ApiError("Số lần cảnh báo tối đa phải từ 1 đến 50.")
    enforce = d.get("enforce_mode")
    if enforce not in ("flag", "force"):
        raise ApiError("Cách xử lý khi vượt ngưỡng không hợp lệ.")
    show = d.get("show_result")
    if show not in ("full", "score", "hidden"):
        raise ApiError("Chế độ hiển thị kết quả không hợp lệ.")
    scale = to_float(d.get("score_scale"), None, 1, 1000)
    if scale is None:
        raise ApiError("Thang điểm phải từ 1 đến 1000.")
    entry_window = to_int(d.get("entry_window_mins"), 0, 0, 1440)
    shuffle = 1 if d.get("shuffle") else 0
    t = time.time()
    start = t
    sched = clean_line(d.get("schedule"), 32)
    if sched:
        try:
            start = datetime.strptime(sched, "%Y-%m-%dT%H:%M").timestamp()
        except ValueError:
            raise ApiError("Giờ hẹn mở phòng không hợp lệ.")
        if start <= t + 5:
            start = t
    status = "open" if start <= t else "scheduled"
    entry_closes = (start + entry_window * 60) if entry_window > 0 else None
    with db(write=True) as c:
        own_exam(c, exam_id)
        if c.execute("SELECT COUNT(*) FROM Questions WHERE exam_id=?", (exam_id,)).fetchone()[0] == 0:
            raise ApiError("Đề thi chưa có câu hỏi nào, hãy thêm câu hỏi trước khi mở phòng.")
        code = gen_room_code(c)
        cur = c.execute(
            "INSERT INTO ExamSessions(exam_id, room_code, duration_mins, shuffle_enabled, max_violations, enforce_mode, "
            "show_result, score_scale, status, start_time, entry_closes_at, created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
            (exam_id, code, duration, shuffle, max_viol, enforce, show, scale, status, start, entry_closes, t))
        session_id = cur.lastrowid
    return jsonify(ok=True, session_id=session_id, room=code, url=url_for("monitor_page", session_id=session_id))


# --------------------------------------------------------------------------- #
# 12. GIÁM SÁT THỜI GIAN THỰC
# --------------------------------------------------------------------------- #
def get_session_or_404(c, session_id):
    """Phòng thi của giáo viên đang đăng nhập (phòng của người khác coi như không tồn tại)."""
    sess = c.execute("SELECT s.* FROM ExamSessions s JOIN Exams e ON e.exam_id=s.exam_id "
                     "WHERE s.session_id=? AND e.teacher_id=?", (session_id, tid())).fetchone()
    if not sess:
        raise ApiError("Không tìm thấy phòng thi (phòng không tồn tại hoặc không thuộc tài khoản của bạn).", 404)
    return activate_if_due(c, sess)


@app.get("/teacher/session/<int:session_id>")
@teacher_required
def monitor_page(session_id):
    with db() as c:
        sess = get_session_or_404(c, session_id)
        exam = c.execute("SELECT * FROM Exams WHERE exam_id=?", (sess["exam_id"],)).fetchone()
    ips = [] if PUBLIC_URL else (candidate_ips() or ["127.0.0.1"])
    urls = {ip: room_url(sess["room_code"], ip) for ip in ips} if ips else {"": room_url(sess["room_code"])}
    boot = {"session_id": session_id, "room": sess["room_code"], "max": sess["max_violations"],
            "enforce": sess["enforce_mode"], "urls": urls, "ips": list(urls.keys())}
    return render_template("monitor.html", sess=dict(sess), exam=dict(exam), boot=boot, urls=urls,
                           main_url=next(iter(urls.values())), main_host=next(iter(urls.keys())),
                           state=room_state(sess))


@app.get("/teacher/session/<int:session_id>/qr.png")
@teacher_required
def session_qr(session_id):
    host = clean_line(request.args.get("host", ""), 100)
    if host and not re.fullmatch(r"[A-Za-z0-9.\-]{1,100}", host):
        host = ""
    with db() as c:
        sess = get_session_or_404(c, session_id)
    resp = send_file(make_qr_png(room_url(sess["room_code"], host or None)), mimetype="image/png", max_age=0)
    resp.headers["Cache-Control"] = "no-store"
    return resp


@app.get("/api/teacher/session/<int:session_id>/state")
@teacher_required
def api_session_state(session_id):
    with db() as c:
        sess = get_session_or_404(c, session_id)
        qn = question_count(c, sess["exam_id"])
        subs = c.execute("SELECT * FROM Submissions WHERE session_id=? ORDER BY submission_id", (session_id,)).fetchall()
        rows = [monitor_row(s, sess, qn) for s in subs]
    return jsonify(ok=True, server_now=time.time(), students=rows,
                   session={"status": sess["status"], "state": room_state(sess), "room": sess["room_code"],
                            "max": sess["max_violations"], "entry_closes_at": sess["entry_closes_at"]})


@app.get("/api/teacher/submission/<int:sub_id>/logs")
@teacher_required
def api_submission_logs(sub_id):
    with db() as c:
        sub = own_submission(c, sub_id)
        logs = c.execute("SELECT * FROM ViolationLogs WHERE submission_id=? ORDER BY occurred_at, log_id", (sub_id,)).fetchall()
    return jsonify(ok=True, name=sub["student_name"], code=sub["student_code"], logs=[
        {"time": fmt_clock(r["occurred_at"]), "date": fmt_dt(r["occurred_at"]),
         "type": r["violation_type"], "label": VIOLATION_LABELS.get(r["violation_type"], r["violation_type"]),
         "away": r["duration_away_sec"]} for r in logs])


def _get_sub_for_action(c, sub_id, need_running=True):
    sub = own_submission(c, sub_id)
    if need_running and sub["status"] != "in_progress":
        raise ApiError("Thí sinh này đã nộp bài.", 409)
    return sub


@app.post("/api/teacher/submission/<int:sub_id>/message")
@teacher_required
def api_sub_message(sub_id):
    text = clean_text((request.get_json(silent=True) or {}).get("text"), 500)
    if not text:
        raise ApiError("Hãy nhập nội dung thông điệp.")
    with db() as c:
        _get_sub_for_action(c, sub_id)
    socketio.emit("message", {"text": text}, to=f"stu:{sub_id}")
    return jsonify(ok=True)


def _add_time(c, sub_id, seconds):
    c.execute("UPDATE Submissions SET extra_seconds = extra_seconds + ? WHERE submission_id=? AND status='in_progress'",
              (seconds, sub_id))
    sub = c.execute("SELECT * FROM Submissions WHERE submission_id=?", (sub_id,)).fetchone()
    sess = c.execute("SELECT * FROM ExamSessions WHERE session_id=?", (sub["session_id"],)).fetchone()
    return deadline_of(sub, sess)


@app.post("/api/teacher/submission/<int:sub_id>/add_time")
@teacher_required
def api_sub_add_time(sub_id):
    minutes = to_int((request.get_json(silent=True) or {}).get("minutes"), None, 1, 180)
    if minutes is None:
        raise ApiError("Số phút cộng thêm phải từ 1 đến 180.")
    with db(write=True) as c:
        _get_sub_for_action(c, sub_id)
        deadline = _add_time(c, sub_id, minutes * 60)
    socketio.emit("time_update", {"deadline": deadline, "server_now": time.time(), "minutes": minutes}, to=f"stu:{sub_id}")
    push_row(sub_id)
    return jsonify(ok=True)


@app.post("/api/teacher/submission/<int:sub_id>/force_submit")
@teacher_required
def api_sub_force(sub_id):
    with db() as c:
        _get_sub_for_action(c, sub_id)
    finalize_submission(sub_id, "forced", flag=True)
    return jsonify(ok=True)


@app.post("/api/teacher/submission/<int:sub_id>/release")
@teacher_required
def api_sub_release(sub_id):
    with db(write=True) as c:
        _get_sub_for_action(c, sub_id)
        c.execute("UPDATE Submissions SET token=NULL WHERE submission_id=?", (sub_id,))
    socketio.emit("kicked", {"text": "Giám thị đã đặt lại phiên làm bài của bạn. Hãy nhập lại Mã số để tiếp tục."},
                  to=f"stu:{sub_id}")
    push_row(sub_id)
    return jsonify(ok=True)


@app.post("/api/teacher/session/<int:session_id>/broadcast")
@teacher_required
def api_session_broadcast(session_id):
    text = clean_text((request.get_json(silent=True) or {}).get("text"), 500)
    if not text:
        raise ApiError("Hãy nhập nội dung thông điệp.")
    with db() as c:
        get_session_or_404(c, session_id)
    socketio.emit("message", {"text": text}, to=f"room:{session_id}")
    return jsonify(ok=True)


@app.post("/api/teacher/session/<int:session_id>/add_time_all")
@teacher_required
def api_session_add_time_all(session_id):
    minutes = to_int((request.get_json(silent=True) or {}).get("minutes"), None, 1, 180)
    if minutes is None:
        raise ApiError("Số phút cộng thêm phải từ 1 đến 180.")
    updates = []
    with db(write=True) as c:
        get_session_or_404(c, session_id)
        ids = [r[0] for r in c.execute("SELECT submission_id FROM Submissions WHERE session_id=? AND status='in_progress'",
                                       (session_id,)).fetchall()]
        for i in ids:
            updates.append((i, _add_time(c, i, minutes * 60)))
    for i, deadline in updates:
        socketio.emit("time_update", {"deadline": deadline, "server_now": time.time(), "minutes": minutes}, to=f"stu:{i}")
        push_row(i)
    return jsonify(ok=True, count=len(updates))


@app.post("/api/teacher/session/<int:session_id>/close")
@teacher_required
def api_session_close(session_id):
    with db() as c:
        get_session_or_404(c, session_id)
    close_session(session_id)
    return jsonify(ok=True)


@app.post("/api/teacher/session/<int:session_id>/delete")
@teacher_required
def api_session_delete(session_id):
    with db(write=True) as c:
        sess = get_session_or_404(c, session_id)
        if sess["status"] != "closed":
            raise ApiError("Hãy đóng phòng thi trước khi xóa.", 409)
        c.execute("DELETE FROM ExamSessions WHERE session_id=?", (session_id,))
    return jsonify(ok=True)


# --------------------------------------------------------------------------- #
# 13. THỐNG KÊ, BÁO CÁO, XUẤT EXCEL
# --------------------------------------------------------------------------- #
def session_results(c, sess):
    qs = load_questions(c, sess["exam_id"])
    subs = c.execute("SELECT * FROM Submissions WHERE session_id=? ORDER BY joined_at, submission_id",
                     (sess["session_id"],)).fetchall()
    logs = {}
    for r in c.execute("SELECT l.* FROM ViolationLogs l JOIN Submissions s ON s.submission_id=l.submission_id "
                       "WHERE s.session_id=? ORDER BY l.occurred_at, l.log_id", (sess["session_id"],)).fetchall():
        logs.setdefault(r["submission_id"], []).append(dict(r))
    qstats = {q["question_id"]: {"attempted": 0, "answered": 0, "correct": 0} for q in qs}
    students, scores = [], []
    for s in subs:
        done = s["status"] == "submitted"
        if done:
            ans = json.loads(s["answers_json"] or "{}")
            g = grade_all(qs, ans, sess["score_scale"])
            scores.append(s["score"] if s["score"] is not None else g["score"])
            for qid, (_earned, answered, ok) in g["per"].items():
                st = qstats[qid]
                st["attempted"] += 1
                st["answered"] += 1 if answered else 0
                st["correct"] += 1 if ok else 0
        lg = logs.get(s["submission_id"], [])
        notes = "; ".join(
            f"{fmt_clock(x['occurred_at'])} – {VIOLATION_LABELS.get(x['violation_type'], x['violation_type'])}"
            + (f" ({x['duration_away_sec']:g} giây)" if x["duration_away_sec"] else "") for x in lg)
        students.append({
            "id": s["submission_id"], "code": s["student_code"], "name": s["student_name"], "klass": s["student_class"],
            "joined_at": s["joined_at"], "submitted_at": s["submitted_at"], "done": done,
            "duration_min": round((s["submitted_at"] - s["joined_at"]) / 60, 1) if done and s["submitted_at"] else None,
            "score": s["score"] if done else None, "correct": s["correct_count"] if done else None,
            "violations": s["violation_count"], "flagged": bool(s["flagged"]),
            "reason": SUBMIT_REASON_LABELS.get(s["submit_reason"], "Đang làm bài" if not done else ""),
            "notes": notes, "logs": lg,
        })
    scale = float(sess["score_scale"])
    bins = [0] * 10
    for sc in scores:
        bins[min(int(sc / scale * 10), 9) if scale > 0 else 0] += 1
    hist = [{"label": f"{i * scale / 10:g}–{(i + 1) * scale / 10:g}", "n": bins[i]} for i in range(10)]
    qrows = []
    for sec in group_sections(qs):
        for no, q in enumerate(sec["items"], 1):
            st = qstats[q["question_id"]]
            pct = round(st["correct"] / st["attempted"] * 100, 1) if st["attempted"] else None
            qrows.append({"sec": sec["n"], "sec_name": sec["name"], "no": no, "content": q["content"],
                          "type": Q_TYPE_LABELS.get(q["q_type"], q["q_type"]),
                          "attempted": st["attempted"], "correct": st["correct"], "pct": pct})
    summary = {
        "total": len(subs), "submitted": len(scores), "running": sum(1 for s in subs if s["status"] == "in_progress"),
        "avg": round(sum(scores) / len(scores), 2) if scores else None,
        "max": max(scores) if scores else None, "min": min(scores) if scores else None,
        "violators": sum(1 for s in subs if s["violation_count"] > 0),
        "flagged": sum(1 for s in subs if s["flagged"]),
        "total_violations": sum(s["violation_count"] for s in subs),
    }
    return {"students": students, "questions": qrows, "hist": hist, "summary": summary,
            "hist_max": max(bins) if bins and max(bins) > 0 else 1}


@app.get("/teacher/session/<int:session_id>/report")
@teacher_required
def report_page(session_id):
    with db() as c:
        sess = get_session_or_404(c, session_id)
        exam = c.execute("SELECT * FROM Exams WHERE exam_id=?", (sess["exam_id"],)).fetchone()
        res = session_results(c, sess)
    return render_template("report.html", sess=dict(sess), exam=dict(exam), res=res, state=room_state(sess))


@app.get("/teacher/session/<int:session_id>/export.xlsx")
@teacher_required
def export_xlsx(session_id):
    with db() as c:
        sess = get_session_or_404(c, session_id)
        exam = c.execute("SELECT * FROM Exams WHERE exam_id=?", (sess["exam_id"],)).fetchone()
        res = session_results(c, sess)

    wb = Workbook()
    ws = wb.active
    ws.title = "Bảng điểm"
    xl(ws, 1, 1, f"BIÊN BẢN THI: {exam['title']}")
    ws["A1"].font = Font(bold=True, size=14)
    xl(ws, 2, 1, f"Môn: {exam['subject']}  |  Mã phòng: {sess['room_code']}  |  Thời gian: {sess['duration_mins']} phút  |  "
                 f"Thang điểm: {sess['score_scale']:g}  |  Mở lúc: {fmt_dt(sess['start_time'])}")
    headers = ["STT", "Mã số", "Họ và tên", "Lớp", "Bắt đầu", "Kết thúc", "Thời gian làm (phút)", "Điểm",
               "Số câu đúng", "Tổng số câu", "Số lần vi phạm", "Vi phạm nghiêm trọng", "Hình thức nộp",
               "Nhật ký vi phạm"]
    hr = 4
    for i, h in enumerate(headers, 1):
        xl(ws, hr, i, h)
    style_header(ws, len(headers), hr)
    total_q = len(res["questions"])
    for n, s in enumerate(res["students"], 1):
        r = hr + n
        vals = [n, s["code"], s["name"], s["klass"], fmt_dt(s["joined_at"]), fmt_dt(s["submitted_at"]),
                s["duration_min"], s["score"], s["correct"], total_q, s["violations"],
                "Có" if s["flagged"] else "Không", s["reason"], s["notes"]]
        for i, v in enumerate(vals, 1):
            cell = xl(ws, r, i, v)
            if i == 14:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    set_widths(ws, [6, 14, 28, 12, 20, 20, 14, 9, 11, 11, 12, 14, 30, 70])
    ws.freeze_panes = ws.cell(row=hr + 1, column=4)

    sm = res["summary"]
    base = hr + len(res["students"]) + 2
    for k, (label, val) in enumerate([
            ("Số thí sinh", sm["total"]), ("Đã nộp bài", sm["submitted"]), ("Điểm trung bình", sm["avg"]),
            ("Điểm cao nhất", sm["max"]), ("Điểm thấp nhất", sm["min"]), ("Số thí sinh có vi phạm", sm["violators"])]):
        xl(ws, base + k, 2, label).font = Font(bold=True)
        xl(ws, base + k, 3, val)

    lg = wb.create_sheet("Nhật ký vi phạm")
    h2 = ["Mã số", "Họ và tên", "Thời điểm", "Hành vi", "Thời gian rời trang (giây)"]
    for i, h in enumerate(h2, 1):
        xl(lg, 1, i, h)
    style_header(lg, len(h2))
    r = 2
    for s in res["students"]:
        for x in s["logs"]:
            for i, v in enumerate([s["code"], s["name"], fmt_dt(x["occurred_at"]),
                                   VIOLATION_LABELS.get(x["violation_type"], x["violation_type"]),
                                   x["duration_away_sec"]], 1):
                xl(lg, r, i, v)
            r += 1
    set_widths(lg, [14, 28, 20, 55, 22])
    lg.freeze_panes = "A2"

    qs = wb.create_sheet("Thống kê câu hỏi")
    h3 = ["Phần", "Câu", "Nội dung", "Loại", "Số bài tính", "Số bài đúng", "Tỷ lệ đúng (%)"]
    for i, h in enumerate(h3, 1):
        xl(qs, 1, i, h)
    style_header(qs, len(h3))
    for r, q in enumerate(res["questions"], 2):
        for i, v in enumerate([f"Phần {q['sec']}. {q['sec_name']}", q["no"], q["content"], q["type"], q["attempted"],
                               q["correct"], q["pct"]], 1):
            cell = xl(qs, r, i, v)
            if i == 3:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    set_widths(qs, [34, 6, 70, 26, 12, 12, 14])
    qs.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=f"bang_diem_{sess['room_code']}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# --------------------------------------------------------------------------- #
# 14. KHỞI ĐỘNG
# --------------------------------------------------------------------------- #
def ensure_socketio_client():
    """Bảo đảm có tệp socket.io client cục bộ để lớp học không có Internet vẫn chạy được."""
    if SIO_LOCAL.exists():
        return
    try:
        SIO_LOCAL.parent.mkdir(parents=True, exist_ok=True)
        with urlopen(SIO_CDN, timeout=8) as resp:
            SIO_LOCAL.write_bytes(resp.read())
        print("  Đã tải thư viện socket.io client về static/js/.")
    except Exception:
        print("  (!) Chưa có static/js/socket.io.min.js và không tải được từ Internet; "
              "trang sẽ dùng CDN nên máy thí sinh cần có Internet.")


class _QuietClosedSocket(logging.Filter):
    """Ẩn traceback vô hại khi trình duyệt thí sinh đóng kết nối WebSocket đột ngột (tắt tab, mất sóng)."""

    def filter(self, record):
        exc = record.exc_info[1] if record.exc_info else None
        while exc is not None:
            if exc.__class__.__name__ == "ConnectionClosed":
                return False
            exc = exc.__context__ or exc.__cause__
        return True


def pick_port(host, start):
    for port in range(start, start + 30):
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            if os.name != "nt":      # tắt rồi chạy lại ngay: cổng còn ở trạng thái TIME_WAIT vẫn dùng được (như Werkzeug)
                s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            s.bind((host, port))
            return port
        except OSError:
            continue
        finally:
            s.close()
    raise SystemExit(f"Không tìm được cổng trống từ {start} đến {start + 29}.")


def reset_password_cli(username):
    """python app.py --reset-password TEN_DANG_NHAP : quản trị viên đặt lại mật khẩu giáo viên ngay trên máy chủ."""
    init_db()
    username = clean_line(username, 60).lower()
    with db() as c:
        row = c.execute("SELECT * FROM Teachers WHERE username=?", (username,)).fetchone()
    if not row:
        raise SystemExit(f"Không có tài khoản «{username}».")
    pw = getpass.getpass(f"Mật khẩu mới cho {username}: ")
    if pw != getpass.getpass("Nhập lại mật khẩu mới: "):
        raise SystemExit("Hai lần nhập không khớp.")
    problem = validate_password(pw, username)
    if problem:
        raise SystemExit(problem)
    with db(write=True) as c:
        c.execute("UPDATE Teachers SET password_hash=? WHERE teacher_id=?",
                  (generate_password_hash(pw, method=PW_METHOD), row["teacher_id"]))
    print("Đã đặt lại mật khẩu.")


def main():
    global SERVER_PORT
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description=f"{APP_NAME} - hệ thống biên soạn đề và giám sát thi trực tuyến")
    parser.add_argument("--host", default=os.environ.get("PYPROCTOR_HOST", "0.0.0.0"))
    parser.add_argument("--port", type=int, default=to_int(os.environ.get("PYPROCTOR_PORT"), 5000))
    parser.add_argument("--no-browser", action="store_true", help="không tự mở trình duyệt")
    parser.add_argument("--reset-password", metavar="TEN_DANG_NHAP",
                        help="đặt lại mật khẩu cho một tài khoản giáo viên (dùng khi quên mật khẩu) rồi thoát")
    args = parser.parse_args()
    if args.reset_password:
        reset_password_cli(args.reset_password)
        return

    wlog = logging.getLogger("werkzeug")
    wlog.setLevel(logging.WARNING)           # không in từng yêu cầu HTTP (lớp 40 em sẽ tràn màn hình), chỉ in cảnh báo/lỗi
    wlog.addFilter(_QuietClosedSocket())
    init_db()
    print(f"=== {APP_NAME} ===")
    ensure_socketio_client()
    SERVER_PORT = pick_port(args.host, args.port)
    threading.Thread(target=watcher_loop, name="watcher", daemon=True).start()

    local = f"http://127.0.0.1:{SERVER_PORT}"
    print(f"  Giáo viên đăng nhập : {local}/login")
    if PUBLIC_URL:
        print(f"  Địa chỉ công khai   : {PUBLIC_URL}")
    else:
        for ip in candidate_ips()[:3]:
            print(f"  Thí sinh (cùng Wi-Fi): http://{ip}:{SERVER_PORT}/")
    print(f"  Cơ sở dữ liệu       : {DB_PATH}")
    if REGISTER_CODE:
        print("  Đăng ký tài khoản giáo viên yêu cầu mã mời (PYPROCTOR_REGISTER_CODE).")
    print("  Nhấn Ctrl+C để dừng. Nếu thí sinh không vào được, hãy cho phép Python qua tường lửa (Private network).")
    if not args.no_browser:
        threading.Timer(1.5, lambda: webbrowser.open(f"{local}/login")).start()
    socketio.run(app, host=args.host, port=SERVER_PORT, debug=False, use_reloader=False, allow_unsafe_werkzeug=True)


if __name__ == "__main__":
    main()
