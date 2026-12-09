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

-- >>> [V1-02] Vy · Mô-đun 1: Bảng ExamSessions, Submissions, ViolationLogs <<<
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


# >>> [V2-01] Vy · Mô-đun 2: Đồng hồ phòng thi: deadline_of, room_state, activate_if_due <<<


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


# >>> [V2-02] Vy · Mô-đun 2: Mạng LAN và mã QR <<<


# >>> [V1-03] Vy · Mô-đun 1: Khởi tạo Flask, SocketIO, băm mật khẩu, phiên, CSRF, teacher_required <<<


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


# >>> [V1-04] Vy · Mô-đun 1: Chống dò mật khẩu (throttle) và tiêu đề bảo mật HTTP <<<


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


# >>> [V2-03] Vy · Mô-đun 2: Theo dõi trực tuyến, monitor_row, finalize_submission, close_session <<<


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


# >>> [V2-04] Vy · Mô-đun 2: Ghi nhận vi phạm, Socket.IO, tiến trình nền thu bài <<<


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


# >>> [V2-05] Vy · Mô-đun 2: Mở phòng, giám sát thời gian thực, thống kê, báo cáo, xuất Excel, khởi động <<<


# >>> [V1-05] Vy · Mô-đun 1: reset_password_cli (--reset-password) <<<


# >>> [V2-06] Vy · Mô-đun 2: main(): khởi động máy chủ <<<
