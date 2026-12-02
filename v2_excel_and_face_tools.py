# -*- coding: utf-8 -*-
"""
سامانه حضور و غیاب با تشخیص چهره - نسخه ۲: اکسل و ابزارهای چهره

افزوده‌ها نسبت به نسخه ۱: خروجی اکسل فارسی (راست‌به‌چپ)، بارگذاری cascade
سازگار با مسیرهای یونیکد، خواندن/نوشتن تصویر، آموزش مدل LBPH و آشکارساز قاب.

نصب:  pip install -r requirements.txt
اجرا:  python project.py demo                (ساخت داده آزمایشی)
       python project.py export <شناسه جلسه> out.xlsx
       python project.py train               (آموزش مدل از پوشه faces)
"""
import os
import re
import sys
import json
import traceback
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


def main(argv):
    cmd = argv[1] if len(argv) > 1 else "help"
    if cmd == "demo":
        att = AttendanceSystem()
        att.students.setdefault("1001", {"name": "علی رضایی",
                                         "registered_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
        sid = att.create_session("آزمایشی")
        att.mark_attendance(sid, "1001", 92.5)
        att.end_session(sid)
        print("جلسه ساخته شد:", sid)
    elif cmd == "export" and len(argv) >= 4:
        print("ذخیره شد:", AttendanceSystem().export_excel(argv[2], argv[3]))
    elif cmd == "train":
        if not hasattr(cv2, "face"):
            print("pip install opencv-contrib-python")
            return 1
        rec, labels = train_model()
        print("مدل آموزش داده شد." if rec is not None else "پوشه faces خالی است.", labels)
    else:
        print(__doc__)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
