# -*- coding: utf-8 -*-
"""
سامانه حضور و غیاب با تشخیص چهره - نسخه ۹ (رابط فارسی، PySide6)

نصب:  pip install -r requirements.txt
اجرا:  python p6.py
فونت: فایل‌های Vazirmatn (.ttf) را در پوشه fonts کنار برنامه قرار دهید.
"""
import os
import re
import sys
import json
import time
import queue
import random
import platform
import threading
import traceback
from collections import deque, Counter
from datetime import datetime

import cv2
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QImage, QPixmap, QFontDatabase, QFont, QColor, QBrush
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QLineEdit, QCheckBox, QFrame, QStackedWidget, QTableWidget, QTableWidgetItem,
    QHeaderView, QAbstractItemView, QProgressBar, QListWidget, QComboBox, QSlider,
    QDialog, QMessageBox, QFileDialog, QButtonGroup, QSizePolicy)


# ----------------------------------------------------------------------------
# مسیرها
# ----------------------------------------------------------------------------
def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def resource_path(rel):
    base = getattr(sys, "_MEIPASS", None) or app_dir()
    return os.path.join(base, rel)


DATA_DIR = app_dir()
FACES_DIR = os.path.join(DATA_DIR, "faces")
STUDENTS_FILE = os.path.join(DATA_DIR, "students.json")
ATTENDANCE_FILE = os.path.join(DATA_DIR, "attendance.json")
SETTINGS_FILE = os.path.join(DATA_DIR, "settings.json")
EVENT_LOG = os.path.join(DATA_DIR, "events.log")

MIN_DETECT = 70
MIN_FACE = 90
COMPETE_RATIO = 0.30
HISTORY = 8
STABLE_MIN = 6
ENROLL_SAMPLES = 30
ENROLL_TIMEOUT = 60
VERIFY_TIMEOUT = 30
TURN_HITS_NEEDED = 3     # تعداد فریم‌هایی که نیم‌رخ باید دیده شود
MOVE_X = 0.12            # حالت «حرکت سر»: جابه‌جایی افقی لازم (نسبت به عرض تصویر)
MOVE_Y = 0.07            # حالت «حرکت سر»: جابه‌جایی عمودی لازم (نسبت به ارتفاع تصویر)
BORDER_RATIO = 0.45

DIR_FA = {"left": "چپ", "right": "راست", "up": "بالا", "down": "پایین"}
DEFAULT_SETTINGS = {"theme": "dark", "threshold": 70, "border_check": True,
                    "liveness_mode": "turn", "auto": False}


# ----------------------------------------------------------------------------
# ابزارهای فارسی: ارقام و تاریخ شمسی
# ----------------------------------------------------------------------------
_FA = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")


def fa(x):
    return str(x).translate(_FA)


def gregorian_to_jalali(gy, gm, gd):
    g_d_m = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
    if gy > 1600:
        jy, gy = 979, gy - 1600
    else:
        jy, gy = 0, gy - 621
    gy2 = gy + 1 if gm > 2 else gy
    days = (365 * gy + (gy2 + 3) // 4 - (gy2 + 99) // 100 + (gy2 + 399) // 400
            - 80 + gd + g_d_m[gm - 1])
    jy += 33 * (days // 12053)
    days %= 12053
    jy += 4 * (days // 1461)
    days %= 1461
    if days > 365:
        jy += (days - 1) // 365
        days = (days - 1) % 365
    if days < 186:
        jm, jd = 1 + days // 31, 1 + days % 31
    else:
        jm, jd = 7 + (days - 186) // 30, 1 + (days - 186) % 30
    return jy, jm, jd


def jalali_str(dt, with_time=True):
    jy, jm, jd = gregorian_to_jalali(dt.year, dt.month, dt.day)
    s = f"{jy:04d}/{jm:02d}/{jd:02d}"
    if with_time:
        s += f"  {dt.hour:02d}:{dt.minute:02d}"
    return fa(s)


def jalali_from_text(text, with_time=True):
    try:
        return jalali_str(datetime.strptime(text, "%Y-%m-%d %H:%M:%S"), with_time)
    except Exception:
        return fa(text)


def log_event(msg):
    try:
        with open(EVENT_LOG, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}  {msg}\n")
    except Exception:
        pass


# ----------------------------------------------------------------------------
# ذخیره‌سازی
# ----------------------------------------------------------------------------
def load_json(path, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        try:
            os.replace(path, path + ".corrupt")
        except Exception:
            pass
        return default


def atomic_write_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def safe_name(text):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", text).strip("_") or "session"


class AttendanceSystem:
    def __init__(self):
        self.students, self.sessions, self.attendance_records = {}, [], {}
        self.load_data()

    def load_data(self):
        self.students = load_json(STUDENTS_FILE, {})
        data = load_json(ATTENDANCE_FILE, {})
        self.sessions = data.get("sessions", [])
        self.attendance_records = data.get("records", {})

    def save_data(self):
        atomic_write_json(STUDENTS_FILE, self.students)
        atomic_write_json(ATTENDANCE_FILE, {"sessions": self.sessions,
                                            "records": self.attendance_records})

    def create_session(self, course):
        sid = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{safe_name(course)}"
        self.sessions.append({"id": sid, "course": course, "status": "active",
                              "date": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
        self.attendance_records[sid] = {}
        self.save_data()
        return sid

    def end_session(self, session_id):
        for s in self.sessions:
            if s["id"] == session_id:
                s["status"] = "finished"
        self.save_data()

    def active_session(self):
        for s in reversed(self.sessions):
            if s.get("status") == "active":
                return s
        return None

    def mark_attendance(self, session_id, student_id, match):
        recs = self.attendance_records.setdefault(session_id, {})
        if student_id in recs:
            return False
        recs[student_id] = {"time": datetime.now().strftime("%H:%M:%S"),
                            "confidence": round(float(match), 1),
                            "name": self.students.get(student_id, {}).get("name", "")}
        self.save_data()
        return True

    def get_report(self, session_id):
        session = next((s for s in self.sessions if s["id"] == session_id), None)
        if not session:
            return None
        records = self.attendance_records.get(session_id, {})
        rep = {"session": session, "present": [], "absent": []}
        for sid, d in self.students.items():
            if sid in records:
                r = records[sid]
                rep["present"].append({"id": sid, "name": d["name"], "time": r["time"],
                                       "match": r.get("confidence", 0)})
            else:
                rep["absent"].append({"id": sid, "name": d["name"]})
        for sid, r in records.items():
            if sid not in self.students:
                rep["present"].append({"id": sid, "name": (r.get("name") or "؟") + " (حذف‌شده)",
                                       "time": r["time"], "match": r.get("confidence", 0)})
        rep["present"].sort(key=lambda x: x["time"])
        return rep

    def export_excel(self, session_id, path):
        rep = self.get_report(session_id)
        if not rep:
            return None
        wb = Workbook()
        ws = wb.active
        ws.title = "حضور و غیاب"
        ws.sheet_view.rightToLeft = True
        ws.append(["درس", rep["session"]["course"]])
        ws.append(["تاریخ", jalali_from_text(rep["session"]["date"])])
        ws.append(["حاضر", len(rep["present"]), "غایب", len(rep["absent"])])
        ws.append([])
        ws.append(["شناسه", "نام", "وضعیت", "ساعت", "درصد تطابق"])
        hdr = ws.max_row
        for c in range(1, 6):
            cell = ws.cell(row=hdr, column=c)
            cell.font = Font(bold=True, color="FFFFFF", size=12)
            cell.fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for p in rep["present"]:
            ws.append([p["id"], p["name"], "حاضر", fa(p["time"]), fa(f"{max(0, min(100, p['match'])):.0f}٪")])
            ws.cell(row=ws.max_row, column=3).fill = PatternFill(start_color="BBF7D0", end_color="BBF7D0", fill_type="solid")
        for a in rep["absent"]:
            ws.append([a["id"], a["name"], "غایب", "-", "-"])
            ws.cell(row=ws.max_row, column=3).fill = PatternFill(start_color="FECACA", end_color="FECACA", fill_type="solid")
        for c in range(1, 6):
            ws.column_dimensions[get_column_letter(c)].width = 22
        ws.freeze_panes = ws.cell(row=hdr + 1, column=1)
        wb.save(path)
        return path


# ----------------------------------------------------------------------------
# توابع چهره (سازگار با مسیرهای فارسی/یونیکد در ویندوز)
# ----------------------------------------------------------------------------
def load_cascade(name, required=True):
    candidates = [resource_path(name), os.path.join(cv2.data.haarcascades, name)]
    for p in candidates:
        if not os.path.exists(p):
            continue
        c = cv2.CascadeClassifier()
        try:
            with open(p, "rb") as f:
                xml = f.read().decode("utf-8", errors="ignore")
            fs = cv2.FileStorage(xml, cv2.FILE_STORAGE_READ | cv2.FILE_STORAGE_MEMORY)
            if c.read(fs.getFirstTopLevelNode()) and not c.empty():
                return c
        except Exception:
            pass
        c = cv2.CascadeClassifier(p)
        if not c.empty():
            return c
    if required:
        raise RuntimeError(f"Cannot load cascade: {name}")
    return None


def read_gray(path):
    try:
        return cv2.imdecode(np.fromfile(path, dtype=np.uint8), cv2.IMREAD_GRAYSCALE)
    except Exception:
        return None


def write_png(path, img):
    try:
        ok, buf = cv2.imencode(".png", img)
        if not ok:
            return False
        buf.tofile(path)
        return os.path.exists(path)
    except Exception:
        return False


def preprocess(gray_crop):
    return cv2.equalizeHist(cv2.resize(gray_crop, (100, 100), interpolation=cv2.INTER_AREA))


def match_percent(distance):
    return max(0.0, min(100.0, 100.0 - float(distance)))


def count_samples(student_id):
    d = os.path.join(FACES_DIR, student_id)
    return len([f for f in os.listdir(d) if f.lower().endswith(".png")]) if os.path.isdir(d) else 0


def train_model():
    images, labs, labels = [], [], {}
    if os.path.isdir(FACES_DIR):
        for sid in sorted(d for d in os.listdir(FACES_DIR) if os.path.isdir(os.path.join(FACES_DIR, d))):
            label, added = len(labels), 0
            for fn in sorted(os.listdir(os.path.join(FACES_DIR, sid))):
                if not fn.lower().endswith(".png"):
                    continue
                img = read_gray(os.path.join(FACES_DIR, sid, fn))
                if img is None:
                    continue
                if img.shape != (100, 100):
                    img = preprocess(img)
                images.append(img)
                labs.append(label)
                added += 1
            if added:
                labels[label] = sid
    if not images:
        return None, {}
    rec = cv2.face.LBPHFaceRecognizer_create(radius=1, neighbors=8, grid_x=8, grid_y=8)
    rec.train(images, np.array(labs, dtype=np.int32))
    return rec, labels


def load_model():
    try:
        if os.path.isdir(FACES_DIR) and os.listdir(FACES_DIR):
            return train_model()
    except Exception:
        log_event("model load failed: " + traceback.format_exc())
    return None, {}


def find_border_around_face(gray, rect):
    """قاب چهارگوش (گوشی/تبلت/عکس) که کل صورت را دور می‌زند."""
    H, W = gray.shape[:2]
    x, y, w, h = rect
    x0, y0 = max(0, x - w), max(0, y - int(0.8 * h))
    x1, y1 = min(W, x + 2 * w), min(H, y + int(2.2 * h))
    roi = gray[y0:y1, x0:x1]
    if roi.size == 0:
        return False
    edges = cv2.Canny(cv2.GaussianBlur(roi, (5, 5), 0), 40, 120)
    edges = cv2.dilate(edges, np.ones((3, 3), np.uint8), iterations=1)
    cnts, _ = cv2.findContours(edges, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
    face_area = float(w * h)
    fx, fy = x - x0, y - y0
    corners = [(fx, fy), (fx + w, fy), (fx, fy + h), (fx + w, fy + h)]
    for c in cnts:
        if cv2.contourArea(c) < 1.4 * face_area:
            continue
        approx = cv2.approxPolyDP(c, 0.03 * cv2.arcLength(c, True), True)
        if len(approx) != 4 or not cv2.isContourConvex(approx):
            continue
        if not (1.4 * face_area <= cv2.contourArea(approx) <= 7.0 * face_area):
            continue
        if all(cv2.pointPolygonTest(approx, (float(px), float(py)), False) > 0 for px, py in corners):
            return True
    return False


# ----------------------------------------------------------------------------
# موتور تشخیص (در ریسه دوربین؛ بدون هیچ کد رابط)
# ----------------------------------------------------------------------------
class FaceEngine:
    def __init__(self, names_lookup, settings):
        self.face_cascade = load_cascade("haarcascade_frontalface_default.xml")
        self.eye_cascade = load_cascade("haarcascade_eye.xml")
        self.profile_cascade = load_cascade("haarcascade_profileface.xml", required=False)
        self.names_lookup = names_lookup
        self.settings = settings
        self.lock = threading.Lock()
        self.recognizer, self.labels = None, {}
        self.history = deque(maxlen=HISTORY)
        self.verify = None
        self.enroll = None
        self.results = queue.Queue()
        self.frame = None
        self.snap = {"faces": 0, "sid": None, "dist": None, "prompt": "در حال راه‌اندازی دوربین...",
                     "level": "info", "verifying": False}
        self.camera_ok = False
        self.camera_msg = "در حال راه‌اندازی دوربین..."
        self.stop_flag = False
        self.frame_i = 0
        self.border_cache = False
        self.prev_faces = []
        self.thread = threading.Thread(target=self.run, daemon=True)

    @property
    def threshold(self):
        return float(self.settings.get("threshold", 70))

    @property
    def border_check(self):
        return bool(self.settings.get("border_check", True))

    def effective_mode(self):
        mode = self.settings.get("liveness_mode", "turn")
        if mode == "turn" and self.profile_cascade is None:
            mode = "move"
        return mode

    def set_model(self, rec, labels):
        with self.lock:
            self.recognizer, self.labels = rec, dict(labels)
        self.history.clear()

    def has_model(self):
        return self.recognizer is not None and bool(self.labels)

    def start(self):
        self.thread.start()

    def stop(self):
        self.stop_flag = True

    def _open_camera(self):
        backends = [cv2.CAP_DSHOW, cv2.CAP_MSMF, cv2.CAP_ANY] if platform.system() == "Windows" else [cv2.CAP_ANY]
        for backend in backends:
            for index in (0, 1):
                try:
                    cap = cv2.VideoCapture(index, backend)
                    if cap.isOpened():
                        cap.set(cv2.CAP_PROP_FRAME_WIDTH, 640)
                        cap.set(cv2.CAP_PROP_FRAME_HEIGHT, 480)
                        ok, fr = cap.read()
                        if ok and fr is not None:
                            return cap
                    cap.release()
                except Exception:
                    pass
        return None

    def run(self):
        cap, fails = None, 0
        while not self.stop_flag:
            if cap is None:
                cap = self._open_camera()
                if cap is None:
                    self.camera_ok = False
                    self.camera_msg = "دوربین پیدا نشد؛ اتصال آن را بررسی کنید یا برنامه‌های دیگر را ببندید"
                    time.sleep(2)
                    continue
                self.camera_ok, self.camera_msg, fails = True, "", 0
            ok, frame = cap.read()
            if not ok or frame is None:
                fails += 1
                if fails > 30:
                    cap.release()
                    cap = None
                    self.camera_ok = False
                    self.camera_msg = "ارتباط با دوربین قطع شد؛ در حال اتصال مجدد..."
                time.sleep(0.03)
                continue
            fails = 0
            h, w = frame.shape[:2]
            if w != 640:
                frame = cv2.resize(frame, (640, int(h * 640 / w)))
            frame = cv2.flip(frame, 1)
            try:
                self.frame = self.process(frame)
            except Exception:
                log_event("process error: " + traceback.format_exc())
                self.frame = frame
        if cap is not None:
            cap.release()

    @staticmethod
    def _iou(a, b):
        ax, ay, aw, ah = a
        bx, by, bw, bh = b
        ix = max(0, min(ax + aw, bx + bw) - max(ax, bx))
        iy = max(0, min(ay + ah, by + bh) - max(ay, by))
        inter = ix * iy
        union = aw * ah + bw * bh - inter
        return inter / union if union else 0.0

    def _validate_faces(self, geq, candidates):
        """حذف تشخیص‌های اشتباه (اشیای اطراف): هر کادر باید چشم داشته باشد
        یا ادامه چهره‌ای باشد که در فریم قبل تأیید شده است."""
        valid = []
        for f in candidates:
            x, y, w, h = f
            if not (0.75 <= w / float(h) <= 1.35):
                continue
            if any(self._iou(f, p) > 0.3 for p in self.prev_faces):
                valid.append(f)
                continue
            roi = geq[y + int(0.15 * h): y + int(0.6 * h), x: x + w]
            if roi.size == 0:
                continue
            m = max(10, w // 10)
            eyes = self.eye_cascade.detectMultiScale(roi, 1.1, 4, minSize=(m, m))
            if len(eyes) >= 1:
                valid.append(f)
        self.prev_faces = valid
        return valid

    def _recognize(self, gray, rec, labels, rect):
        if rec is None or not labels:
            return None, None
        x, y, w, h = rect
        try:
            label, dist = rec.predict(preprocess(gray[y:y + h, x:x + w]))
        except Exception:
            return None, None
        sid = labels.get(label)
        return (sid if (sid and dist <= self.threshold) else None), float(dist)

    def _stable(self):
        if len(self.history) < STABLE_MIN:
            return None, None
        ids = [s for s, _ in self.history if s]
        if not ids:
            return None, None
        sid, cnt = Counter(ids).most_common(1)[0]
        if cnt < STABLE_MIN:
            return None, None
        ds = [d for s, d in self.history if s == sid and d is not None]
        return sid, (sum(ds) / len(ds) if ds else None)

    def begin_verify(self):
        mode = self.effective_mode()
        dirs = ["left", "right", "up", "down"]
        first = random.choice(dirs)
        second = random.choice([d for d in dirs if d != first])
        self.verify = {"t0": time.time(), "last_seen": time.time(), "bf_total": 0, "bf_hits": 0,
                       "mode": mode, "stage": "identify", "target": None, "dist": None,
                       "mismatch": 0, "steps": [first, second], "step_i": 0,
                       "base_cx": None, "base_cy": None, "base_w": None,
                       "last_c": None, "last_w": None, "turn_hits": 0, "turned": False}

    def cancel_verify(self):
        self.verify = None

    def begin_enroll(self):
        self.enroll = {"samples": [], "t0": time.time(), "last": 0.0, "done": False, "timeout": False}

    def end_enroll(self):
        e, self.enroll = self.enroll, None
        return e

    def process(self, frame):
        now = time.time()
        self.frame_i += 1
        H, W = frame.shape[:2]
        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        geq = cv2.equalizeHist(gray)
        raw = self.face_cascade.detectMultiScale(geq, scaleFactor=1.1, minNeighbors=8,
                                                 minSize=(MIN_DETECT, MIN_DETECT))
        faces = self._validate_faces(geq, [tuple(int(v) for v in f) for f in raw])
        faces.sort(key=lambda f: f[2] * f[3], reverse=True)
        with self.lock:
            rec, labels = self.recognizer, self.labels
        sig, bg = [], []
        if faces:
            ma = faces[0][2] * faces[0][3]
            for f in faces:
                (sig if f[2] * f[3] >= COMPETE_RATIO * ma else bg).append(f)
        ids = [self._recognize(gray, rec, labels, f) for f in sig]
        n = len(sig)
        main = sig[0] if n else None
        sid, dist = ids[0] if n else (None, None)

        if n == 1 and main[2] >= MIN_FACE:
            self.history.append((sid, dist))
        else:
            self.history.clear()
        stable_sid, stable_dist = self._stable()

        for f in bg:
            cv2.rectangle(frame, (f[0], f[1]), (f[0] + f[2], f[1] + f[3]), (150, 150, 150), 1)
        for f, (s, d) in zip(sig, ids):
            color = (166, 184, 45) if s else (68, 68, 239)
            if n > 1:
                color = (11, 158, 245)
            x, y, w, h = f
            cv2.rectangle(frame, (x, y), (x + w, y + h), color, 2)
            txt = s[:14] if s else "?"
            cv2.rectangle(frame, (x, max(0, y - 26)), (x + max(60, 12 * len(txt)), y), color, -1)
            cv2.putText(frame, txt, (x + 4, max(14, y - 8)), cv2.FONT_HERSHEY_SIMPLEX, 0.55,
                        (255, 255, 255), 1, cv2.LINE_AA)

        if self.enroll and not self.enroll["done"]:
            prompt, level = self._step_enroll(now, gray, n, main)
        elif self.verify:
            if main is not None and self.border_check and self.frame_i % 2 == 0:
                self.border_cache = find_border_around_face(gray, main)
                self.verify["bf_total"] += 1
                self.verify["bf_hits"] += 1 if self.border_cache else 0
            prompt, level = self._step_verify(now, geq, W, H, n, main, sid, stable_sid, stable_dist)
        else:
            prompt, level = self._idle_prompt(rec, labels, n, main, stable_sid)

        self.snap = {"faces": n, "sid": stable_sid, "dist": stable_dist, "prompt": prompt,
                     "level": level, "verifying": self.verify is not None}
        return frame

    def _idle_prompt(self, rec, labels, n, main, stable_sid):
        if n == 0:
            return "در انتظار چهره...", "info"
        if n > 1:
            return "چند نفر در تصویر هستند؛ هر بار فقط یک نفر مقابل دوربین باشد", "warn"
        if main[2] < MIN_FACE:
            return "کمی به دوربین نزدیک‌تر شوید", "warn"
        if rec is None or not labels:
            return "هنوز دانشجویی ثبت نشده است", "info"
        if stable_sid:
            return f"شناسایی شد: {self.names_lookup(stable_sid)}", "ok"
        if len(self.history) >= STABLE_MIN and not any(s for s, _ in self.history):
            return "چهره شناخته نشد", "bad"
        return "در حال شناسایی...", "info"

    def _step_enroll(self, now, gray, n, main):
        e = self.enroll
        got = len(e["samples"])
        if now - e["t0"] > ENROLL_TIMEOUT:
            e["done"], e["timeout"] = True, True
            return "زمان ثبت چهره تمام شد", "bad"
        if n == 0:
            return "چهره‌ای دیده نمی‌شود؛ به دوربین نگاه کنید", "warn"
        if n > 1:
            return "فقط یک نفر باید مقابل دوربین باشد", "warn"
        if main[2] < MIN_FACE:
            return "کمی به دوربین نزدیک‌تر شوید", "warn"
        msg = f"در حال ثبت چهره: {fa(got)} از {fa(ENROLL_SAMPLES)} — سر را کمی بچرخانید"
        if now - e["last"] < 0.30:
            return msg, "info"
        x, y, w, h = main
        crop = gray[y:y + h, x:x + w]
        small = cv2.resize(crop, (100, 100), interpolation=cv2.INTER_AREA)
        if small.mean() < 40 or cv2.Laplacian(small, cv2.CV_64F).var() < 8:
            return "تصویر تاریک یا تار است؛ نور را بهتر کنید و ثابت بمانید", "warn"
        e["samples"].append(preprocess(crop))
        e["last"] = now
        if len(e["samples"]) >= ENROLL_SAMPLES:
            e["done"] = True
        return f"در حال ثبت چهره: {fa(len(e['samples']))} از {fa(ENROLL_SAMPLES)} — سر را کمی بچرخانید", "info"

    def _fail(self, reason):
        log_event("VERIFY FAILED: " + reason)
        self.verify = None
        self.history.clear()
        self.results.put({"type": "failed", "reason": reason})
        return reason, "bad"

    def _success(self, v):
        self.results.put({"type": "verified", "sid": v["target"], "dist": v["dist"]})
        self.verify = None
        self.history.clear()
        return "تأیید شد!", "ok"

    # ---- معیار «چرخش سر» (نیم‌رخ) ----
    def _profile_near(self, geq, v):
        """آیا نیم‌رخی نزدیک محل آخرین چهره روبه‌رو دیده می‌شود؟ (هر دو جهت بررسی می‌شود)"""
        if self.profile_cascade is None or v["last_c"] is None:
            return False
        cx, cy = v["last_c"]
        lw = float(v["last_w"])
        Wd = geq.shape[1]
        for img, flipped in ((geq, False), (cv2.flip(geq, 1), True)):
            rects = self.profile_cascade.detectMultiScale(img, 1.1, 3, minSize=(60, 60))
            for (x, y, w, h) in rects:
                if flipped:
                    x = Wd - x - w
                if abs(x + w / 2.0 - cx) < 1.6 * lw and abs(y + h / 2.0 - cy) < 1.3 * lw:
                    return True
        return False

    def _step_turn(self, now, geq, n, main, stable_sid, v):
        if n > 1:
            return self._fail("بیش از یک نفر در تصویر بود؛ ثبت لغو شد")
        if not v["turned"]:
            if n == 1 and main[2] >= MIN_FACE:
                x, y, w, h = main
                v["last_c"], v["last_w"] = (x + w / 2.0, y + h / 2.0), w
                v["turn_hits"] = max(0, v["turn_hits"] - 1)
                return "سر را آهسته به یک طرف بچرخانید تا نیم‌رخ شما دیده شود", "info"
            if n == 0 and self._profile_near(geq, v):
                v["turn_hits"] += 1
                if v["turn_hits"] >= TURN_HITS_NEEDED:
                    v["turned"] = True
                    return "عالی! حالا دوباره رو به دوربین کنید", "info"
            return "سر را آهسته به یک طرف بچرخانید تا نیم‌رخ شما دیده شود", "info"
        # برگشت به حالت روبه‌رو: هویت باید همان فرد قبلی باشد
        if stable_sid:
            if stable_sid != v["target"]:
                return self._fail("هویت فرد بعد از چرخش سر تغییر کرد")
            return self._success(v)
        return "حالا دوباره رو به دوربین کنید و ثابت بمانید", "info"

    # ---- معیار «حرکت سر» (ساده‌تر) ----
    def _start_move_stage(self, v, rect):
        x, y, w, h = rect
        v["stage"] = "move"
        v["base_cx"], v["base_cy"], v["base_w"] = x + w / 2.0, y + h / 2.0, w

    def _move_prompt(self, v):
        d = DIR_FA[v["steps"][v["step_i"]]]
        return f"سر را آهسته به سمت {d} ببرید ({fa(v['step_i'] + 1)} از {fa(len(v['steps']))})"

    def _step_verify(self, now, geq, W, H, n, main, sid, stable_sid, stable_dist):
        v = self.verify
        if now - v["t0"] > VERIFY_TIMEOUT:
            return self._fail("زمان تأیید هویت تمام شد؛ دوباره تلاش کنید")

        if v["stage"] == "turn":
            if self.border_check and v["bf_total"] >= 6 and v["bf_hits"] / v["bf_total"] > BORDER_RATIO:
                return self._fail("قاب گوشی، صفحه‌نمایش یا عکس تشخیص داده شد؛ احتمال تقلب")
            return self._step_turn(now, geq, n, main, stable_sid, v)

        if n == 0:
            if now - v["last_seen"] > 2.0:
                return self._fail("چهره از دید دوربین خارج شد")
            return "به دوربین نگاه کنید", "warn"
        v["last_seen"] = now
        if n > 1:
            return self._fail("بیش از یک نفر در تصویر بود؛ ثبت لغو شد")
        if main[2] < MIN_FACE:
            return "کمی به دوربین نزدیک‌تر شوید", "warn"
        if self.border_check and v["bf_total"] >= 6 and v["bf_hits"] / v["bf_total"] > BORDER_RATIO:
            return self._fail("قاب گوشی، صفحه‌نمایش یا عکس تشخیص داده شد؛ احتمال تقلب")

        if v["stage"] == "identify":
            if not stable_sid:
                return "ثابت بمانید؛ در حال شناسایی...", "info"
            v["target"], v["dist"] = stable_sid, stable_dist
            name = self.names_lookup(stable_sid)
            if v["mode"] == "off":
                return self._success(v)
            if v["mode"] == "turn":
                x, y, w, h = main
                v["stage"] = "turn"
                v["last_c"], v["last_w"] = (x + w / 2.0, y + h / 2.0), w
                return f"سلام {name}! سر را آهسته به یک طرف بچرخانید تا نیم‌رخ دیده شود", "info"
            self._start_move_stage(v, main)
            return f"سلام {name}! " + self._move_prompt(v), "info"

        if v["stage"] == "move":
            if sid != v["target"]:
                v["mismatch"] += 1
                if v["mismatch"] > 6:
                    return self._fail("هویت فرد در حین تأیید تغییر کرد")
            else:
                v["mismatch"] = 0
            x, y, w, h = main
            d = v["steps"][v["step_i"]]
            dx = ((x + w / 2.0) - v["base_cx"]) / float(W)
            dy = ((y + h / 2.0) - v["base_cy"]) / float(H)
            size_ok = 0.75 <= w / float(v["base_w"]) <= 1.3
            reached = ((d == "left" and dx <= -MOVE_X) or (d == "right" and dx >= MOVE_X) or
                       (d == "up" and dy <= -MOVE_Y) or (d == "down" and dy >= MOVE_Y))
            if reached and size_ok:
                v["step_i"] += 1
                if v["step_i"] >= len(v["steps"]):
                    return self._success(v)
                self._start_move_stage(v, main)
                return "آفرین! حالا " + self._move_prompt(v), "info"
            return self._move_prompt(v), "info"
        return "", "info"


# ----------------------------------------------------------------------------
# تم و فونت
# ----------------------------------------------------------------------------
THEMES = {
    "dark": dict(bg="#14161A", surface="#1C1F25", surface2="#242831", border="#2D323C",
                 text="#E8EAEE", muted="#8B93A3", accent="#2DD4BF", on_accent="#04211D",
                 ok="#34D399", warn="#FBBF24", bad="#F87171", sel="#2A3B3A"),
    "light": dict(bg="#F4F5F7", surface="#FFFFFF", surface2="#F0F2F5", border="#E1E4EA",
                  text="#1B1F27", muted="#6B7280", accent="#0F766E", on_accent="#FFFFFF",
                  ok="#15803D", warn="#B45309", bad="#B91C1C", sel="#D9F0EC"),
}

QSS = """
* { font-family: "%FONT%"; font-size: 13px; color: %text%; }
QMainWindow, QDialog { background: %bg%; }
QWidget#page { background: %bg%; }
QFrame#sidebar { background: %surface%; border: none; border-left: 1px solid %border%; }
QLabel#appTitle { font-size: 17px; font-weight: bold; }
QLabel#muted { color: %muted%; }
QLabel#h1 { font-size: 18px; font-weight: bold; }
QLabel#bigName { font-size: 20px; font-weight: bold; }
QFrame#card { background: %surface%; border: 1px solid %border%; border-radius: 14px; }
QFrame#chip { background: %surface2%; border: 1px solid %border%; border-radius: 10px; }
QLabel#chipNum { font-size: 20px; font-weight: bold; }
QPushButton { background: %surface2%; border: 1px solid %border%; border-radius: 9px; padding: 8px 16px; }
QPushButton:hover { border-color: %accent%; }
QPushButton:disabled { color: %muted%; background: %surface%; border-color: %border%; }
QPushButton#primary { background: %accent%; color: %on_accent%; border: none; font-weight: bold; }
QPushButton#primary:disabled { background: %border%; color: %muted%; }
QPushButton#danger { color: %bad%; border-color: %bad%; background: transparent; }
QPushButton#danger:disabled { color: %muted%; border-color: %border%; }
QPushButton#nav { text-align: right; padding: 11px 16px; border: none; background: transparent; border-radius: 10px; font-size: 14px; }
QPushButton#nav:hover { background: %surface2%; }
QPushButton#nav:checked { background: %sel%; color: %accent%; font-weight: bold; }
QLineEdit, QComboBox { background: %surface2%; border: 1px solid %border%; border-radius: 9px; padding: 8px 12px; selection-background-color: %accent%; }
QLineEdit:focus, QComboBox:focus { border-color: %accent%; }
QComboBox QAbstractItemView { background: %surface%; border: 1px solid %border%; selection-background-color: %sel%; selection-color: %text%; }
QCheckBox { spacing: 8px; }
QCheckBox::indicator { width: 18px; height: 18px; border-radius: 5px; border: 1px solid %border%; background: %surface2%; }
QCheckBox::indicator:checked { background: %accent%; border-color: %accent%; }
QTableWidget { background: %surface%; alternate-background-color: %surface2%; border: 1px solid %border%; border-radius: 12px; gridline-color: transparent; selection-background-color: %sel%; selection-color: %text%; }
QHeaderView::section { background: %surface2%; color: %muted%; border: none; border-bottom: 1px solid %border%; padding: 9px; font-weight: bold; }
QListWidget { background: transparent; border: none; }
QListWidget::item { padding: 9px 8px; border-bottom: 1px solid %border%; }
QProgressBar { background: %surface2%; border: none; border-radius: 6px; height: 12px; text-align: center; color: transparent; }
QProgressBar::chunk { background: %accent%; border-radius: 6px; }
QSlider::groove:horizontal { height: 6px; background: %border%; border-radius: 3px; }
QSlider::sub-page:horizontal { background: %accent%; border-radius: 3px; }
QSlider::handle:horizontal { width: 18px; height: 18px; margin: -6px 0; border-radius: 9px; background: %accent%; }
QScrollBar:vertical { background: transparent; width: 10px; }
QScrollBar::handle:vertical { background: %border%; border-radius: 5px; min-height: 30px; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0; width: 0; }
QMessageBox { background: %surface%; }
"""


def build_qss(theme, family):
    s = QSS.replace("%FONT%", family)
    for k, v in THEMES[theme].items():
        s = s.replace(f"%{k}%", v)
    return s


def setup_fonts():
    fams = []
    for d in {resource_path("fonts"), os.path.join(DATA_DIR, "fonts")}:
        if os.path.isdir(d):
            for f in sorted(os.listdir(d)):
                if f.lower().endswith((".ttf", ".otf")):
                    fid = QFontDatabase.addApplicationFont(os.path.join(d, f))
                    if fid >= 0:
                        fams += QFontDatabase.applicationFontFamilies(fid)
    for pref in ("Vazirmatn", "Vazir", "Sahel", "Shabnam", "IRANSans", "Samim"):
        for f in fams:
            if pref.lower() in f.lower():
                return f
    available = set(QFontDatabase.families())
    for fb in ("Segoe UI", "Tahoma", "Noto Naskh Arabic", "DejaVu Sans"):
        if fb in available:
            return fb
    return QApplication.font().family()


# ----------------------------------------------------------------------------
# پیام‌ها و دیالوگ‌ها
# ----------------------------------------------------------------------------
def show_msg(parent, kind, title, text):
    box = QMessageBox(parent)
    box.setIcon({"info": QMessageBox.Information, "warn": QMessageBox.Warning,
                 "error": QMessageBox.Critical}[kind])
    box.setWindowTitle(title)
    box.setText(text)
    box.addButton("باشه", QMessageBox.AcceptRole)
    box.exec()


def ask(parent, title, text, yes="بله", no="خیر"):
    box = QMessageBox(parent)
    box.setIcon(QMessageBox.Question)
    box.setWindowTitle(title)
    box.setText(text)
    y = box.addButton(yes, QMessageBox.YesRole)
    box.addButton(no, QMessageBox.NoRole)
    box.exec()
    return box.clickedButton() is y


class StudentDialog(QDialog):
    def __init__(self, parent, title, sid="", name="", lock_id=False):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(380)
        self.result_data = None
        lay = QVBoxLayout(self)
        lay.setContentsMargins(22, 20, 22, 20)
        lay.setSpacing(12)
        lay.addWidget(self._lbl("شناسه / شماره دانشجویی (حروف، عدد، _ و -)"))
        self.e_id = QLineEdit(sid)
        self.e_id.setEnabled(not lock_id)
        self.e_id.setLayoutDirection(Qt.LeftToRight)
        lay.addWidget(self.e_id)
        lay.addWidget(self._lbl("نام و نام خانوادگی"))
        self.e_name = QLineEdit(name)
        lay.addWidget(self.e_name)
        row = QHBoxLayout()
        ok = QPushButton("تأیید")
        ok.setObjectName("primary")
        ok.clicked.connect(self.accept_data)
        cancel = QPushButton("انصراف")
        cancel.clicked.connect(self.reject)
        row.addWidget(ok)
        row.addWidget(cancel)
        row.addStretch(1)
        lay.addLayout(row)
        (self.e_name if lock_id else self.e_id).setFocus()

    def _lbl(self, t):
        l = QLabel(t)
        l.setObjectName("muted")
        return l

    def accept_data(self):
        sid, name = self.e_id.text().strip(), self.e_name.text().strip()
        if not re.fullmatch(r"[\w\-]{1,32}", sid):
            show_msg(self, "error", "شناسه نامعتبر", "شناسه باید ۱ تا ۳۲ کاراکتر شامل حروف، عدد، _ یا - باشد.")
            return
        if not name:
            show_msg(self, "error", "نام نامعتبر", "نام نمی‌تواند خالی باشد.")
            return
        self.result_data = (sid, name)
        self.accept()


def make_table(headers):
    t = QTableWidget(0, len(headers))
    t.setHorizontalHeaderLabels(headers)
    t.setEditTriggers(QAbstractItemView.NoEditTriggers)
    t.setSelectionBehavior(QAbstractItemView.SelectRows)
    t.setSelectionMode(QAbstractItemView.SingleSelection)
    t.setAlternatingRowColors(True)
    t.setShowGrid(False)
    t.verticalHeader().setVisible(False)
    t.verticalHeader().setDefaultSectionSize(40)
    t.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
    return t


def add_row(table, values, color=None):
    r = table.rowCount()
    table.insertRow(r)
    for c, v in enumerate(values):
        it = QTableWidgetItem(str(v))
        it.setTextAlignment(Qt.AlignCenter)
        if color and c in color:
            it.setForeground(QBrush(QColor(color[c])))
        table.setItem(r, c, it)
    return r


def card(layout_cls=QVBoxLayout, margins=(16, 14, 16, 14), spacing=10):
    f = QFrame()
    f.setObjectName("card")
    lay = layout_cls(f)
    lay.setContentsMargins(*margins)
    lay.setSpacing(spacing)
    return f, lay


def chip(title):
    f = QFrame()
    f.setObjectName("chip")
    lay = QVBoxLayout(f)
    lay.setContentsMargins(12, 8, 12, 8)
    lay.setSpacing(0)
    num = QLabel("۰")
    num.setObjectName("chipNum")
    num.setAlignment(Qt.AlignCenter)
    t = QLabel(title)
    t.setObjectName("muted")
    t.setAlignment(Qt.AlignCenter)
    lay.addWidget(num)
    lay.addWidget(t)
    return f, num


# ----------------------------------------------------------------------------
# پنجره اصلی
# ----------------------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self, family):
        super().__init__()
        self.family = family
        self.setWindowTitle("سامانه حضور و غیاب هوشمند")
        self.resize(1320, 800)
        self.setMinimumSize(1100, 680)
        self.setLayoutDirection(Qt.RightToLeft)

        self.settings = {**DEFAULT_SETTINGS, **load_json(SETTINGS_FILE, {})}
        if self.settings.get("liveness_mode") not in ("turn", "move", "off"):
            self.settings["liveness_mode"] = "turn"
        self.att = AttendanceSystem()
        self.current_session = None
        self.enroll_ctx = None
        self.cooldown_until = 0.0
        self.flash_until = 0.0
        self.flash_text, self.flash_level = "", "info"
        self.last_frame = None

        os.makedirs(FACES_DIR, exist_ok=True)
        self.engine = FaceEngine(self.student_name, self.settings)
        rec, labels = load_model()
        self.engine.set_model(rec, labels)

        self.build_ui()
        self.apply_theme()
        self.refresh_students()
        self.resume_session_if_any()

        self.engine.start()
        self.timer = QTimer(self)
        self.timer.timeout.connect(self.tick)
        self.timer.start(40)

    def student_name(self, sid):
        return self.att.students.get(sid, {}).get("name", sid)

    def save_settings(self):
        try:
            atomic_write_json(SETTINGS_FILE, self.settings)
        except Exception:
            pass

    def apply_theme(self):
        QApplication.instance().setStyleSheet(build_qss(self.settings["theme"], self.family))

    def build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        side = QFrame()
        side.setObjectName("sidebar")
        side.setFixedWidth(210)
        sl = QVBoxLayout(side)
        sl.setContentsMargins(14, 22, 14, 18)
        sl.setSpacing(6)
        title = QLabel("حضور و غیاب هوشمند")
        title.setObjectName("appTitle")
        title.setWordWrap(True)
        sub = QLabel("تشخیص چهره با تأیید زنده بودن")
        sub.setObjectName("muted")
        sub.setWordWrap(True)
        sl.addWidget(title)
        sl.addWidget(sub)
        sl.addSpacing(18)
        self.nav_group = QButtonGroup(self)
        self.nav_group.setExclusive(True)
        self.pages = QStackedWidget()
        for i, name in enumerate(["حضور زنده", "دانشجویان", "گزارش‌ها", "تنظیمات"]):
            b = QPushButton(name)
            b.setObjectName("nav")
            b.setCheckable(True)
            b.setCursor(Qt.PointingHandCursor)
            self.nav_group.addButton(b, i)
            sl.addWidget(b)
        self.nav_group.button(0).setChecked(True)
        self.nav_group.idClicked.connect(self.on_nav)
        sl.addStretch(1)
        self.date_label = QLabel("")
        self.date_label.setObjectName("muted")
        self.date_label.setAlignment(Qt.AlignCenter)
        sl.addWidget(self.date_label)

        self.pages.addWidget(self.build_live_page())
        self.pages.addWidget(self.build_students_page())
        self.pages.addWidget(self.build_reports_page())
        self.pages.addWidget(self.build_settings_page())

        root.addWidget(side)
        root.addWidget(self.pages, 1)

    def on_nav(self, idx):
        self.pages.setCurrentIndex(idx)
        if idx == 1:
            self.refresh_students()
        elif idx == 2:
            self.refresh_session_choices(select_current=True)

    def page(self):
        w = QWidget()
        w.setObjectName("page")
        lay = QVBoxLayout(w)
        lay.setContentsMargins(22, 20, 22, 18)
        lay.setSpacing(14)
        return w, lay

    def build_live_page(self):
        w, lay = self.page()

        top, tl = card(QHBoxLayout, (14, 10, 14, 10), 10)
        self.course_edit = QLineEdit()
        self.course_edit.setPlaceholderText("نام درس یا کلاس را بنویسید…")
        self.course_edit.setMinimumWidth(260)
        self.start_btn = QPushButton("شروع جلسه")
        self.start_btn.setObjectName("primary")
        self.start_btn.clicked.connect(self.start_session)
        self.end_btn = QPushButton("پایان جلسه")
        self.end_btn.setObjectName("danger")
        self.end_btn.clicked.connect(self.end_session)
        self.end_btn.setEnabled(False)
        self.session_chip = QLabel("جلسه‌ای فعال نیست")
        self.session_chip.setObjectName("muted")
        self.auto_check = QCheckBox("ثبت خودکار حضور")
        self.auto_check.setChecked(bool(self.settings.get("auto")))
        self.auto_check.toggled.connect(self.on_auto_toggled)
        tl.addWidget(self.course_edit)
        tl.addWidget(self.start_btn)
        tl.addWidget(self.end_btn)
        tl.addStretch(1)
        tl.addWidget(self.session_chip)
        tl.addSpacing(12)
        tl.addWidget(self.auto_check)
        lay.addWidget(top)

        body = QHBoxLayout()
        body.setSpacing(14)

        vcard, vl = card(QVBoxLayout, (12, 12, 12, 12), 10)
        self.video = QLabel("در حال راه‌اندازی دوربین…")
        self.video.setAlignment(Qt.AlignCenter)
        self.video.setMinimumSize(520, 390)
        self.video.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Ignored)
        self.video.setStyleSheet("background:#0A0B0D; border-radius:10px; color:#9AA1AE;")
        vl.addWidget(self.video, 1)
        self.banner = QLabel("")
        self.banner.setAlignment(Qt.AlignCenter)
        self.banner.setMinimumHeight(48)
        self.banner.setWordWrap(True)
        vl.addWidget(self.banner)
        self.enroll_box = QWidget()
        el = QHBoxLayout(self.enroll_box)
        el.setContentsMargins(0, 0, 0, 0)
        self.enroll_bar = QProgressBar()
        self.enroll_bar.setMaximum(ENROLL_SAMPLES)
        self.enroll_bar.setTextVisible(False)
        cancel_enroll = QPushButton("لغو ثبت چهره")
        cancel_enroll.clicked.connect(self.cancel_enroll)
        el.addWidget(self.enroll_bar, 1)
        el.addWidget(cancel_enroll)
        self.enroll_box.setVisible(False)
        vl.addWidget(self.enroll_box)
        body.addWidget(vcard, 1)

        pcard, pl = card(QVBoxLayout, (16, 16, 16, 16), 10)
        pcard.setFixedWidth(330)
        cap = QLabel("فرد مقابل دوربین")
        cap.setObjectName("muted")
        self.person_name = QLabel("—")
        self.person_name.setObjectName("bigName")
        self.person_name.setWordWrap(True)
        self.person_meta = QLabel("")
        self.person_meta.setObjectName("muted")
        self.match_bar = QProgressBar()
        self.match_bar.setMaximum(100)
        self.match_bar.setTextVisible(False)
        pl.addWidget(cap)
        pl.addWidget(self.person_name)
        pl.addWidget(self.person_meta)
        pl.addWidget(self.match_bar)
        self.verify_btn = QPushButton("تأیید هویت و ثبت حضور")
        self.verify_btn.setObjectName("primary")
        self.verify_btn.clicked.connect(self.start_verify)
        self.cancel_btn = QPushButton("لغو تأیید")
        self.cancel_btn.clicked.connect(self.cancel_verify)
        pl.addSpacing(4)
        pl.addWidget(self.verify_btn)
        pl.addWidget(self.cancel_btn)
        pl.addSpacing(6)
        chips = QHBoxLayout()
        c1, self.num_present = chip("حاضر")
        c2, self.num_absent = chip("غایب")
        c3, self.num_total = chip("کل")
        for c in (c1, c2, c3):
            chips.addWidget(c)
        pl.addLayout(chips)
        lcap = QLabel("حاضرین این جلسه")
        lcap.setObjectName("muted")
        pl.addWidget(lcap)
        self.present_list = QListWidget()
        pl.addWidget(self.present_list, 1)
        body.addWidget(pcard)
        lay.addLayout(body, 1)
        return w

    def build_students_page(self):
        w, lay = self.page()
        head = QHBoxLayout()
        t = QLabel("دانشجویان")
        t.setObjectName("h1")
        head.addWidget(t)
        self.students_count = QLabel("")
        self.students_count.setObjectName("muted")
        head.addWidget(self.students_count)
        head.addStretch(1)
        lay.addLayout(head)

        bar, bl = card(QHBoxLayout, (12, 10, 12, 10), 8)
        self.search = QLineEdit()
        self.search.setPlaceholderText("جستجو بر اساس نام یا شناسه…")
        self.search.setMinimumWidth(280)
        self.search.textChanged.connect(self.refresh_students)
        add = QPushButton("افزودن دانشجو")
        add.setObjectName("primary")
        add.clicked.connect(self.add_student)
        edit = QPushButton("ویرایش نام")
        edit.clicked.connect(self.update_student)
        rec = QPushButton("ثبت مجدد چهره")
        rec.clicked.connect(self.recapture_student)
        dele = QPushButton("حذف")
        dele.setObjectName("danger")
        dele.clicked.connect(self.delete_student)
        bl.addWidget(self.search)
        bl.addStretch(1)
        for x in (add, edit, rec, dele):
            bl.addWidget(x)
        lay.addWidget(bar)
        self.stu_table = make_table(["شناسه", "نام", "نمونه‌های چهره", "تاریخ ثبت"])
        lay.addWidget(self.stu_table, 1)
        return w

    def build_reports_page(self):
        w, lay = self.page()
        t = QLabel("گزارش‌ها")
        t.setObjectName("h1")
        lay.addWidget(t)
        bar, bl = card(QHBoxLayout, (12, 10, 12, 10), 8)
        lab = QLabel("جلسه:")
        self.session_combo = QComboBox()
        self.session_combo.setMinimumWidth(380)
        self.session_combo.currentIndexChanged.connect(self.show_report)
        exp = QPushButton("خروجی اکسل")
        exp.setObjectName("primary")
        exp.clicked.connect(self.export_excel)
        bl.addWidget(lab)
        bl.addWidget(self.session_combo)
        bl.addStretch(1)
        chips = QHBoxLayout()
        c1, self.rep_present = chip("حاضر")
        c2, self.rep_absent = chip("غایب")
        chips.addWidget(c1)
        chips.addWidget(c2)
        bl.addLayout(chips)
        bl.addWidget(exp)
        lay.addWidget(bar)
        self.rep_table = make_table(["شناسه", "نام", "وضعیت", "ساعت", "درصد تطابق"])
        lay.addWidget(self.rep_table, 1)
        return w

    def build_settings_page(self):
        w, lay = self.page()
        t = QLabel("تنظیمات")
        t.setObjectName("h1")
        lay.addWidget(t)

        c1, l1 = card()
        l1.addWidget(QLabel("ظاهر برنامه"))
        self.theme_combo = QComboBox()
        self.theme_combo.addItem("تیره", "dark")
        self.theme_combo.addItem("روشن", "light")
        self.theme_combo.setCurrentIndex(0 if self.settings["theme"] == "dark" else 1)
        self.theme_combo.currentIndexChanged.connect(self.on_theme_changed)
        self.theme_combo.setMaximumWidth(220)
        l1.addWidget(self.theme_combo)
        lay.addWidget(c1)

        c2, l2 = card()
        l2.addWidget(QLabel("حساسیت تشخیص چهره"))
        hint = QLabel("عدد کمتر = سخت‌گیرانه‌تر (خطای شناسایی کمتر، ولی ممکن است دانشجوی واقعی هم رد شود)")
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        l2.addWidget(hint)
        row = QHBoxLayout()
        self.thr_slider = QSlider(Qt.Horizontal)
        self.thr_slider.setRange(40, 90)
        self.thr_slider.setValue(int(self.settings["threshold"]))
        self.thr_slider.setLayoutDirection(Qt.LeftToRight)
        self.thr_label = QLabel(fa(self.settings["threshold"]))
        self.thr_slider.valueChanged.connect(self.on_threshold)
        row.addWidget(self.thr_slider, 1)
        row.addWidget(self.thr_label)
        l2.addLayout(row)
        lay.addWidget(c2)

        c3, l3 = card()
        l3.addWidget(QLabel("معیار ضدتقلب (تشخیص عکس و فیلم)"))
        self.mode_combo = QComboBox()
        self.mode_combo.addItem("چرخش سر به یک طرف و برگشت (نیم‌رخ) — پیشنهادی", "turn")
        self.mode_combo.addItem("حرکت سر در دو جهت تصادفی (ساده‌تر)", "move")
        self.mode_combo.addItem("بدون چالش (فقط تشخیص چهره)", "off")
        idx = self.mode_combo.findData(self.settings.get("liveness_mode", "turn"))
        self.mode_combo.setCurrentIndex(max(0, idx))
        self.mode_combo.currentIndexChanged.connect(self.on_mode_changed)
        self.mode_combo.setMaximumWidth(480)
        l3.addWidget(self.mode_combo)
        mode_hint = QLabel("در حالت چرخش سر، باید سر را آن‌قدر بچرخانید که نیم‌رخ دیده شود و دوباره رو به دوربین کنید. "
                           "عکس نمی‌تواند این کار را انجام دهد و هویت بعد از برگشت دوباره بررسی می‌شود.")
        mode_hint.setObjectName("muted")
        mode_hint.setWordWrap(True)
        l3.addWidget(mode_hint)
        self.border_check = QCheckBox("تشخیص قاب گوشی / صفحه‌نمایش / عکس دور صورت")
        self.border_check.setChecked(bool(self.settings.get("border_check", True)))
        self.border_check.toggled.connect(self.on_border)
        l3.addWidget(self.border_check)
        lay.addWidget(c3)
        lay.addStretch(1)
        return w

    def on_theme_changed(self):
        self.settings["theme"] = self.theme_combo.currentData()
        self.save_settings()
        self.apply_theme()

    def on_threshold(self, v):
        self.settings["threshold"] = v
        self.thr_label.setText(fa(v))
        self.save_settings()

    def on_mode_changed(self):
        self.settings["liveness_mode"] = self.mode_combo.currentData()
        self.save_settings()

    def on_border(self, on):
        self.settings["border_check"] = bool(on)
        self.save_settings()

    def on_auto_toggled(self, on):
        self.settings["auto"] = bool(on)
        self.save_settings()

    def resume_session_if_any(self):
        s = self.att.active_session()
        if not s:
            return
        if ask(self, "ادامه جلسه", f"جلسه نیمه‌تمام «{s['course']}» ({jalali_from_text(s['date'])}) پیدا شد.\nادامه دهید؟",
               "ادامه جلسه", "پایان آن"):
            self.current_session = s["id"]
            self.course_edit.setText(s["course"])
            self.update_session_ui()
        else:
            self.att.end_session(s["id"])

    def update_session_ui(self):
        if self.current_session:
            s = next((x for x in self.att.sessions if x["id"] == self.current_session), None)
            self.session_chip.setText(f"جلسه فعال: {s['course'] if s else ''}")
            self.session_chip.setStyleSheet(f"color:{THEMES[self.settings['theme']]['ok']}; font-weight:bold;")
            self.start_btn.setEnabled(False)
            self.end_btn.setEnabled(True)
            self.course_edit.setEnabled(False)
        else:
            self.session_chip.setText("جلسه‌ای فعال نیست")
            self.session_chip.setStyleSheet("")
            self.start_btn.setEnabled(True)
            self.end_btn.setEnabled(False)
            self.course_edit.setEnabled(True)
        self.refresh_present()

    def refresh_present(self):
        self.present_list.clear()
        total = len(self.att.students)
        n = 0
        if self.current_session:
            recs = self.att.attendance_records.get(self.current_session, {})
            n = len(recs)
            for sid, r in sorted(recs.items(), key=lambda kv: kv[1]["time"], reverse=True):
                self.present_list.addItem(f"{self.student_name(sid)}    {fa(r['time'][:5])}")
        self.num_present.setText(fa(n))
        self.num_total.setText(fa(total))
        self.num_absent.setText(fa(max(0, total - n)))

    def start_session(self):
        course = self.course_edit.text().strip()
        if not course:
            show_msg(self, "error", "نام درس", "لطفاً نام درس یا کلاس را وارد کنید.")
            return
        self.current_session = self.att.create_session(course)
        self.update_session_ui()
        self.flash(f"جلسه «{course}» شروع شد", "ok")

    def end_session(self):
        if not self.current_session:
            return
        if not ask(self, "پایان جلسه", "جلسه فعلی پایان یابد؟"):
            return
        self.engine.cancel_verify()
        self.att.end_session(self.current_session)
        self.current_session = None
        self.update_session_ui()
        self.flash("جلسه پایان یافت", "info")

    def start_verify(self):
        if not self.current_session:
            show_msg(self, "warn", "جلسه", "ابتدا یک جلسه را شروع کنید.")
            return
        if not self.engine.has_model():
            show_msg(self, "warn", "دانشجویان", "هنوز چهره‌ای ثبت نشده است. ابتدا یک دانشجو اضافه کنید.")
            return
        if not self.enroll_ctx:
            self.engine.begin_verify()

    def cancel_verify(self):
        self.engine.cancel_verify()
        self.cooldown_until = time.time() + 2

    def consume_results(self):
        while True:
            try:
                r = self.engine.results.get_nowait()
            except queue.Empty:
                break
            if r["type"] == "verified":
                if not self.current_session:
                    continue
                sid = r["sid"]
                match = match_percent(r["dist"] if r["dist"] is not None else 100)
                if self.att.mark_attendance(self.current_session, sid, match):
                    self.flash(f"حضور {self.student_name(sid)} ثبت شد", "ok")
                    log_event(f"MARKED {sid} match={match:.0f}%")
                    self.refresh_present()
                else:
                    self.flash(f"حضور {self.student_name(sid)} قبلاً ثبت شده است", "warn")
                self.cooldown_until = time.time() + 3
            else:
                self.flash(r["reason"], "bad")
                self.cooldown_until = time.time() + 6

    def flash(self, text, level):
        self.flash_text, self.flash_level, self.flash_until = text, level, time.time() + 4

    def auto_logic(self):
        if not self.auto_check.isChecked() or not self.current_session or self.enroll_ctx:
            return
        if self.engine.verify or time.time() < self.cooldown_until:
            return
        snap = self.engine.snap
        sid = snap["sid"]
        if sid and snap["faces"] == 1 and sid not in self.att.attendance_records.get(self.current_session, {}):
            self.engine.begin_verify()

    def refresh_students(self):
        q = self.search.text().strip().lower() if hasattr(self, "search") else ""
        t = self.stu_table
        t.setRowCount(0)
        missing = 0
        bad = THEMES[self.settings["theme"]]["bad"]
        for sid, d in self.att.students.items():
            n = count_samples(sid)
            if n == 0:
                missing += 1
            if q and q not in sid.lower() and q not in d["name"].lower():
                continue
            add_row(t, [sid, d["name"], fa(n) if n else "نیاز به ثبت مجدد",
                        jalali_from_text(d.get("registered_date", ""), False)],
                    color={2: bad} if n == 0 else None)
        txt = f"{fa(len(self.att.students))} نفر"
        if missing:
            txt += f"  ·  {fa(missing)} نفر نیازمند ثبت مجدد چهره"
        self.students_count.setText(txt)
        self.refresh_present()

    def selected_student(self):
        rows = self.stu_table.selectionModel().selectedRows()
        if not rows:
            show_msg(self, "warn", "انتخاب دانشجو", "ابتدا یک دانشجو را از فهرست انتخاب کنید.")
            return None
        return self.stu_table.item(rows[0].row(), 0).text()

    def add_student(self):
        if not self.engine.camera_ok:
            show_msg(self, "error", "دوربین", "دوربین در دسترس نیست.")
            return
        dlg = StudentDialog(self, "افزودن دانشجو")
        if dlg.exec() != QDialog.Accepted or not dlg.result_data:
            return
        sid, name = dlg.result_data
        if sid in self.att.students:
            show_msg(self, "error", "شناسه تکراری", "دانشجویی با این شناسه قبلاً ثبت شده است.")
            return
        self.begin_enrollment(sid, name, True)

    def recapture_student(self):
        sid = self.selected_student()
        if sid:
            if not self.engine.camera_ok:
                show_msg(self, "error", "دوربین", "دوربین در دسترس نیست.")
                return
            self.begin_enrollment(sid, self.student_name(sid), False)

    def begin_enrollment(self, sid, name, new):
        self.engine.cancel_verify()
        self.enroll_ctx = {"sid": sid, "name": name, "new": new}
        self.engine.begin_enroll()
        self.nav_group.button(0).setChecked(True)
        self.pages.setCurrentIndex(0)
        self.enroll_bar.setValue(0)
        self.enroll_box.setVisible(True)
        self.flash(f"ثبت چهره {name}: فقط یک نفر مقابل دوربین باشد", "info")

    def cancel_enroll(self):
        self.engine.end_enroll()
        self.enroll_ctx = None
        self.enroll_box.setVisible(False)
        self.flash("ثبت چهره لغو شد", "warn")

    def check_enrollment(self):
        if not self.enroll_ctx or not self.engine.enroll:
            return
        e = self.engine.enroll
        self.enroll_bar.setValue(len(e["samples"]))
        if not e["done"]:
            return
        samples, ctx = list(e["samples"]), self.enroll_ctx
        self.engine.end_enroll()
        self.enroll_ctx = None
        self.enroll_box.setVisible(False)
        if len(samples) < ENROLL_SAMPLES // 2:
            show_msg(self, "error", "ثبت چهره", "نمونه‌های کافی و باکیفیتی گرفته نشد. نور را بهتر کنید و دوباره تلاش کنید.")
            return
        self.finish_enrollment(ctx, samples)

    def finish_enrollment(self, ctx, samples):
        sid, name = ctx["sid"], ctx["name"]
        rec, labels = self.engine.recognizer, self.engine.labels
        if rec is not None and labels:
            hits = Counter()
            for img in samples[:12]:
                try:
                    lb, d = rec.predict(img)
                    if d < self.engine.threshold - 10 and labels.get(lb) != sid:
                        hits[labels.get(lb)] += 1
                except Exception:
                    pass
            if hits:
                other, cnt = hits.most_common(1)[0]
                if cnt >= 6 and not ask(self, "احتمال تکراری بودن",
                                        f"این چهره شبیه دانشجوی ثبت‌شده «{self.student_name(other)}» ({other}) است.\nبا این حال ثبت شود؟"):
                    return
        folder = os.path.join(FACES_DIR, sid)
        os.makedirs(folder, exist_ok=True)
        for f in os.listdir(folder):
            try:
                os.remove(os.path.join(folder, f))
            except Exception:
                pass
        saved = sum(1 for i, img in enumerate(samples) if write_png(os.path.join(folder, f"{i:03d}.png"), img))
        if saved == 0:
            show_msg(self, "error", "خطا در ذخیره",
                     f"ذخیره نمونه‌های چهره ممکن نشد. دسترسی نوشتن در این پوشه را بررسی کنید:\n{folder}")
            return
        if ctx["new"]:
            self.att.students[sid] = {"name": name,
                                      "registered_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
            self.att.save_data()
        self.retrain()
        self.refresh_students()
        self.flash(f"{name} با موفقیت ثبت شد", "ok")

    def retrain(self):
        try:
            rec, labels = train_model()
            self.engine.set_model(rec, labels)
        except Exception as e:
            log_event("train error: " + traceback.format_exc())
            show_msg(self, "error", "خطا در آموزش مدل", str(e))

    def delete_student(self):
        sid = self.selected_student()
        if not sid:
            return
        name = self.student_name(sid)
        if not ask(self, "حذف دانشجو", f"«{name}» ({sid}) حذف شود؟\nسوابق حضور قبلی حفظ می‌شود.", "حذف", "انصراف"):
            return
        self.att.students.pop(sid, None)
        self.att.save_data()
        folder = os.path.join(FACES_DIR, sid)
        if os.path.isdir(folder):
            for f in os.listdir(folder):
                try:
                    os.remove(os.path.join(folder, f))
                except Exception:
                    pass
            try:
                os.rmdir(folder)
            except Exception:
                pass
        self.retrain()
        self.refresh_students()

    def update_student(self):
        sid = self.selected_student()
        if not sid:
            return
        dlg = StudentDialog(self, "ویرایش دانشجو", sid, self.student_name(sid), lock_id=True)
        if dlg.exec() == QDialog.Accepted and dlg.result_data:
            self.att.students[sid]["name"] = dlg.result_data[1]
            self.att.save_data()
            self.refresh_students()

    def refresh_session_choices(self, select_current=False):
        self.session_combo.blockSignals(True)
        self.session_combo.clear()
        for s in reversed(self.att.sessions):
            st = "فعال" if s["status"] == "active" else "پایان‌یافته"
            self.session_combo.addItem(f"{s['course']}  ·  {jalali_from_text(s['date'])}  ·  {st}", s["id"])
        if select_current and self.current_session:
            i = self.session_combo.findData(self.current_session)
            if i >= 0:
                self.session_combo.setCurrentIndex(i)
        self.session_combo.blockSignals(False)
        self.show_report()

    def show_report(self):
        t = self.rep_table
        t.setRowCount(0)
        sid = self.session_combo.currentData()
        rep = self.att.get_report(sid) if sid else None
        if not rep:
            self.rep_present.setText("۰")
            self.rep_absent.setText("۰")
            return
        th = THEMES[self.settings["theme"]]
        for p in rep["present"]:
            add_row(t, [p["id"], p["name"], "حاضر", fa(p["time"]), fa(f"{max(0, min(100, p['match'])):.0f}٪")],
                    color={2: th["ok"]})
        for a in rep["absent"]:
            add_row(t, [a["id"], a["name"], "غایب", "-", "-"], color={2: th["bad"]})
        self.rep_present.setText(fa(len(rep["present"])))
        self.rep_absent.setText(fa(len(rep["absent"])))

    def export_excel(self):
        sid = self.session_combo.currentData()
        if not sid:
            show_msg(self, "warn", "خروجی", "ابتدا یک جلسه را انتخاب کنید.")
            return
        path, _ = QFileDialog.getSaveFileName(self, "ذخیره گزارش", f"attendance_{sid}.xlsx", "Excel (*.xlsx)")
        if not path:
            return
        try:
            self.att.export_excel(sid, path)
            show_msg(self, "info", "خروجی اکسل", "گزارش با موفقیت ذخیره شد.")
        except Exception as e:
            show_msg(self, "error", "خطا در ذخیره", str(e))

    def tick(self):
        try:
            self.date_label.setText(jalali_str(datetime.now()))
            self.render_video()
            self.sync_state()
            self.consume_results()
            self.check_enrollment()
            self.auto_logic()
        except Exception:
            log_event("tick error: " + traceback.format_exc())

    def render_video(self):
        if not self.engine.camera_ok:
            self.video.setPixmap(QPixmap())
            self.video.setText(self.engine.camera_msg or "در حال راه‌اندازی دوربین…")
            self.last_frame = None
            return
        frame = self.engine.frame
        if frame is None or frame is self.last_frame:
            return
        self.last_frame = frame
        rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        h, w = rgb.shape[:2]
        img = QImage(rgb.data, w, h, 3 * w, QImage.Format_RGB888).copy()
        self.video.setPixmap(QPixmap.fromImage(img).scaled(self.video.size(), Qt.KeepAspectRatio,
                                                           Qt.SmoothTransformation))

    def sync_state(self):
        th = THEMES[self.settings["theme"]]
        snap = self.engine.snap
        text, level = snap["prompt"], snap["level"]
        if self.flash_until > time.time():
            text, level = self.flash_text, self.flash_level
        col = {"info": th["muted"], "ok": th["ok"], "warn": th["warn"], "bad": th["bad"]}[level]
        self.banner.setText(text)
        self.banner.setStyleSheet(f"color:{col}; border:1px solid {col}; border-radius:10px; "
                                  f"padding:8px 12px; font-size:15px; font-weight:bold;")
        sid = snap["sid"]
        if sid:
            self.person_name.setText(self.student_name(sid))
            m = match_percent(snap["dist"]) if snap["dist"] is not None else 0
            self.person_meta.setText(f"شناسه: {sid}   ·   تطابق: {fa(f'{m:.0f}')}٪")
            self.match_bar.setValue(int(m))
        else:
            self.person_name.setText("—")
            self.person_meta.setText(f"تعداد چهره در تصویر: {fa(snap['faces'])}")
            self.match_bar.setValue(0)
        verifying = snap["verifying"]
        self.verify_btn.setEnabled(bool(self.current_session) and not verifying and not self.enroll_ctx)
        self.cancel_btn.setEnabled(verifying)

    def closeEvent(self, event):
        self.timer.stop()
        self.engine.stop()
        try:
            self.engine.thread.join(timeout=2)
        except Exception:
            pass
        event.accept()


def main():
    app = QApplication(sys.argv)
    app.setLayoutDirection(Qt.RightToLeft)
    if not hasattr(cv2, "face"):
        show_msg(None, "error", "بسته ناقص", "ماژول cv2.face پیدا نشد.\nدستور زیر را اجرا کنید:\n\npip install opencv-contrib-python")
        return 1
    family = setup_fonts()
    app.setFont(QFont(family, 10))
    win = MainWindow(family)
    win.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
