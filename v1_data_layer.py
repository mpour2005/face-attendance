# -*- coding: utf-8 -*-
"""
سامانه حضور و غیاب با تشخیص چهره - نسخه ۱: لایه داده

این مرحله فقط هستهٔ داده است: تاریخ شمسی، ذخیره‌سازی امن JSON،
دانشجویان، جلسه‌ها و ثبت حضور (هنوز دوربین و رابط گرافیکی ندارد).

اجرا (نمایش آزمایشی در ترمینال):  python project.py
"""
import os
import re
import sys
import json
from datetime import datetime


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


def demo():
    """نمایش آزمایشی: یک دانشجو و یک جلسه می‌سازد و گزارش را چاپ می‌کند."""
    att = AttendanceSystem()
    att.students.setdefault("1001", {"name": "علی رضایی",
                                     "registered_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
    att.students.setdefault("1002", {"name": "سارا محمدی",
                                     "registered_date": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
    sid = att.create_session("آزمایشی")
    att.mark_attendance(sid, "1001", 92.5)
    rep = att.get_report(sid)
    print("تاریخ امروز:", jalali_str(datetime.now()))
    print("حاضر:", [(p["id"], p["name"]) for p in rep["present"]])
    print("غایب:", [(a["id"], a["name"]) for a in rep["absent"]])
    att.end_session(sid)


if __name__ == "__main__":
    demo()
