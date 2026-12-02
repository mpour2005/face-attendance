# -*- coding: utf-8 -*-
"""
سامانه حضور و غیاب با تشخیص چهره - نسخه ۴: تأیید زنده بودن و ثبت حضور

افزوده‌ها: دو معیار ضدتقلب (چرخش سر تا نیم‌رخ / حرکت سر در دو جهت تصادفی)،
تشخیص قاب گوشی یا عکس، تأیید دوباره هویت و ثبت حضور در جلسه.
هنوز رابط گرافیکی ندارد؛ نمایش آزمایشی با پنجره OpenCV.

اجرا:  python project.py   (s جلسه | v تأیید هویت | e ثبت چهره | x پایان جلسه | q خروج)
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



def save_enrollment(sid, name, samples):
    folder = os.path.join(FACES_DIR, sid)
    os.makedirs(folder, exist_ok=True)
    for i, img in enumerate(samples):
        write_png(os.path.join(folder, f"{i:03d}.png"), img)
    students = load_json(STUDENTS_FILE, {})
    students[sid] = {"name": name, "registered_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    atomic_write_json(STUDENTS_FILE, students)


def main():
    if not hasattr(cv2, "face"):
        print("pip install opencv-contrib-python")
        return 1
    att = AttendanceSystem()
    engine = FaceEngine(lambda s: att.students.get(s, {}).get("name", s), dict(DEFAULT_SETTINGS))
    rec, labels = load_model()
    engine.set_model(rec, labels)
    engine.start()
    print("کلیدها: s = شروع جلسه | v = تأیید هویت و ثبت حضور | e = ثبت چهره | x = پایان جلسه | q = خروج")
    last, ctx, session = "", None, None
    while True:
        if engine.frame is not None:
            cv2.imshow("attendance demo", engine.frame)
        key = cv2.waitKey(30) & 0xFF
        prompt = engine.snap["prompt"]
        if prompt != last:
            print(prompt)
            last = prompt
        if key == ord("q"):
            break
        if key == ord("s") and not session:
            session = att.create_session(input("نام درس: ").strip() or "demo")
        if key == ord("x") and session:
            att.end_session(session)
            session = None
        if key == ord("v") and session and engine.has_model() and not engine.enroll:
            engine.begin_verify()
        if key == ord("e") and not engine.enroll:
            sid, name = input("شناسه: ").strip(), input("نام: ").strip()
            if sid and name:
                ctx = (sid, name)
                engine.begin_enroll()
        e = engine.enroll
        if ctx and e and e["done"]:
            samples = list(e["samples"])
            engine.end_enroll()
            if len(samples) >= ENROLL_SAMPLES // 2:
                save_enrollment(ctx[0], ctx[1], samples)
                att.load_data()
                rec, labels = train_model()
                engine.set_model(rec, labels)
                print("ثبت شد:", ctx[1])
            ctx = None
        while True:
            try:
                r = engine.results.get_nowait()
            except queue.Empty:
                break
            if r["type"] == "verified" and session:
                m = match_percent(r["dist"] if r["dist"] is not None else 100)
                ok = att.mark_attendance(session, r["sid"], m)
                print("حضور ثبت شد" if ok else "قبلاً ثبت شده", r["sid"], f"{m:.0f}%")
            elif r["type"] == "failed":
                print("ناموفق:", r["reason"])
    engine.stop()
    cv2.destroyAllWindows()
    return 0


if __name__ == "__main__":
    sys.exit(main())
