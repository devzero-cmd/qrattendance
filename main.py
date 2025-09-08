"""
Modern QR Attendance System with Auto QR Generator + SMS (ADB-based)
====================================================================

Tech stack:
- Python 3.9+
- PySide6 (Qt for Python) — modern desktop UI
- OpenCV (cv2) — camera and QR detection
- qrcode[pil] — QR code generation
- SQLite (built-in) — lightweight storage
- ADB (Android Debug Bridge) — SMS sending
- openpyxl — Excel export (template with headers & logo)

Install deps:
    pip install PySide6 opencv-python qrcode[pil] openpyxl pillow

Run:
    python qr_attendance.py

This single-file app provides:
- Registration tab: create users (with phone) and auto-generate QR PNGs
- Scan tab: live camera preview, instant QR attendance logging (debounced) + SMS
- Logs tab: view & export attendance to CSV or Excel school template

Notes:
- OpenCV's QRCodeDetector is used (no external zbar dependency).
- All data stored in local SQLite file: attendance.db
- QR images saved in ./qrcodes/
- Phone numbers should be E.164 (e.g., +639XXXXXXXXX for PH).
- SMS requires an Android device connected via ADB with USB debugging enabled.
"""

from __future__ import annotations

import json
import os
import sqlite3
import sys
import time
from datetime import datetime, date
from pathlib import Path
from typing import Optional, Tuple, List, Dict
import subprocess

import cv2
import qrcode
from PySide6 import QtCore, QtGui, QtWidgets
from openpyxl.utils import get_column_letter

# === Excel template deps ===
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.drawing.image import Image as XLImage

DB_PATH = Path("attendance.db")
QRCODE_DIR = Path("qrcodes")
QRCODE_DIR.mkdir(exist_ok=True)

APP_TITLE = "QR Attendance System"
LOGO_PATH = Path("logo.png")  # optional; place logo.png beside this script


# -------------------------- ADB SMS Helper -------------------------- #
def send_sms_via_adb(phone_number: str, student_name: str, mode: str):
    """Send SMS using adb with compact format (One-liner)."""
    now_str = datetime.now().strftime("%I:%M%p")  # e.g., 07:40AM
    mode_clean = mode.replace(" ", "")  # remove spaces para safe sa text
    body = f"{student_name} {mode_clean}:{now_str}"

    try:
        # 1. Open SMS app with number
        subprocess.run(
            [
                "adb",
                "shell",
                "am",
                "start",
                "-a",
                "android.intent.action.SENDTO",
                "-d",
                f"sms:{phone_number}",
            ],
            check=False,
        )

        # 2. Input message text
        subprocess.run(
            ["adb", "shell", "input", "text", body.replace(" ", "%s")], check=False
        )

        # 3. Tap Send button (coords depende sa phone mo)
        subprocess.run(["adb", "shell", "input", "tap", "661", "950"], check=False)

        print(f"[ADB SMS SENT] -> {phone_number}: {body}")
    except Exception as e:
        print(f"[ADB SMS ERROR] {e}")


# -------------------------- SMS Helpers -------------------------- #
def normalize_numbers(raw_or_list) -> List[str]:
    """Normalize PH numbers into +63 format."""
    if raw_or_list is None:
        return []
    if isinstance(raw_or_list, list):
        parts = []
        for p in raw_or_list:
            parts.extend([s.strip() for s in str(p).split(",") if s.strip()])
    else:
        parts = [s.strip() for s in str(raw_or_list).split(",") if s.strip()]

    cleaned = []
    for p in parts:
        s = "".join(ch for ch in p if ch.isdigit() or ch == "+")
        if not s:
            continue
        if s.startswith("09") and len(s) == 11:
            s = "+63" + s[1:]
        if s.startswith("639") and len(s) == 12 and not s.startswith("+"):
            s = "+" + s
        if len(s) == 10 and s.startswith("9"):
            s = "+63" + s
        if s.startswith("63") and not s.startswith("+"):
            s = "+" + s
        if s.startswith("+"):
            cleaned.append(s)
        else:
            cleaned.append(s)
    return list(dict.fromkeys(cleaned))


# -------------------------- Database Layer -------------------------- #
class Database:
    def __init__(self, db_path: Path = DB_PATH):
        self.db_path = db_path
        self._init_db()

    def _connect(self):
        return sqlite3.connect(self.db_path)

    def _init_db(self):
        with self._connect() as con:
            cur = con.cursor()
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS users (
                    user_id TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    department TEXT,
                    phone TEXT,
                    qr_path TEXT
                );
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS attendance (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    user_id TEXT NOT NULL,
                    ts TEXT NOT NULL,
                    mode TEXT,
                    FOREIGN KEY(user_id) REFERENCES users(user_id)
                );
                """
            )
            # Migration: ensure 'mode' column exists
            cur.execute("PRAGMA table_info(attendance);")
            cols = {row[1] for row in cur.fetchall()}
            if "mode" not in cols:
                try:
                    cur.execute("ALTER TABLE attendance ADD COLUMN mode TEXT;")
                except Exception:
                    pass

            # Ensure 'phone' in users (legacy)
            cur.execute("PRAGMA table_info(users);")
            cols = {row[1] for row in cur.fetchall()}
            if "phone" not in cols:
                try:
                    cur.execute("ALTER TABLE users ADD COLUMN phone TEXT;")
                except Exception:
                    pass
            con.commit()

    def upsert_user(
        self, user_id: str, name: str, department: str, phone: str, qr_path: str
    ):
        with self._connect() as con:
            cur = con.cursor()
            cur.execute(
                """
                INSERT INTO users(user_id, name, department, phone, qr_path)
                VALUES(?,?,?,?,?)
                ON CONFLICT(user_id) DO UPDATE SET
                    name=excluded.name,
                    department=excluded.department,
                    phone=excluded.phone,
                    qr_path=excluded.qr_path;
                """,
                (user_id, name, department, phone, qr_path),
            )
            con.commit()

    def get_user(self, user_id: str) -> Optional[Tuple[str, str, str, str, str]]:
        with self._connect() as con:
            cur = con.cursor()
            cur.execute(
                "SELECT user_id, name, department, phone, qr_path FROM users WHERE user_id=?",
                (user_id,),
            )
            return cur.fetchone()

    def list_users(self):
        with self._connect() as con:
            cur = con.cursor()
            cur.execute(
                "SELECT user_id, name, department, phone, qr_path FROM users ORDER BY name ASC"
            )
            return cur.fetchall()

    def log_attendance(
        self, user_id: str, ts: Optional[str] = None, mode: Optional[str] = None
    ):
        ts = ts or datetime.now().isoformat(timespec="seconds")
        with self._connect() as con:
            cur = con.cursor()
            cur.execute(
                "INSERT INTO attendance(user_id, ts, mode) VALUES(?, ?, ?)",
                (user_id, ts, mode),
            )
            con.commit()

    def recent_attendance(self, limit: int = 500):
        with self._connect() as con:
            cur = con.cursor()
            cur.execute(
                """
                SELECT a.id, a.user_id, u.name, u.department, a.ts, a.mode
                FROM attendance a
                LEFT JOIN users u ON a.user_id = u.user_id
                ORDER BY a.id DESC
                LIMIT ?;
                """,
                (limit,),
            )
            return cur.fetchall()

    def export_csv(self, dest_path: Path):
        import csv

        rows = self.recent_attendance(limit=1_000_000)
        with open(dest_path, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(
                ["RecordID", "UserID", "Name", "Department", "Timestamp", "Mode"]
            )
            writer.writerows(rows)

    def attendance_for_date(self, d: date):
        """Return rows for a given date (joined with users)."""
        d_str = d.strftime("%Y-%m-%d")
        with self._connect() as con:
            cur = con.cursor()
            # ts stored as ISO like 'YYYY-MM-DDTHH:MM:SS' -> substr(ts,1,10) is date part
            cur.execute(
                """
                SELECT u.user_id, u.name, u.department, a.ts, a.mode
                FROM attendance a
                LEFT JOIN users u ON a.user_id = u.user_id
                WHERE substr(a.ts,1,10)=?
                ORDER BY u.name ASC, a.ts ASC
                """,
                (d_str,),
            )
            return cur.fetchall()

    def all_user_names(self) -> Dict[str, str]:
        """Map user_id -> name."""
        with self._connect() as con:
            cur = con.cursor()
            cur.execute("SELECT user_id, name FROM users")
            return {row[0]: row[1] for row in cur.fetchall()}


# --------------------------Helper-------------------------------#


def build_template_rows_for_date(db: Database, d: date):
    """
    Build rows for the Excel export.
    Splits attendance into Time-In AM, Time-Out AM, Time-In PM, Time-Out PM.
    """
    rows = []
    records = db.attendance_for_date(d)
    # returns: (user_id, name, department, ts, mode)

    student_map = {}  # name -> [name, tin_am, tout_am, tin_pm, tout_pm]

    for user_id, name, dept, ts, mode in records:
        if name not in student_map:
            student_map[name] = [name, "", "", "", ""]

        t = datetime.fromisoformat(ts)
        time_str = t.strftime("%I:%M %p")

        if t.hour < 12:
            if mode == "IN":
                student_map[name][1] = time_str
            elif mode == "OUT":
                student_map[name][2] = time_str
        else:
            if mode == "IN":
                student_map[name][3] = time_str
            elif mode == "OUT":
                student_map[name][4] = time_str

    rows = list(student_map.values())
    summary = {"Total Students": len(rows), "Date": d.isoformat()}
    return rows, summary


# -------------------------- Utilities -------------------------- #
def make_dark_palette(app: QtWidgets.QApplication):
    app.setStyle("Fusion")
    palette = QtGui.QPalette()
    palette.setColor(QtGui.QPalette.Window, QtGui.QColor(30, 30, 30))
    palette.setColor(QtGui.QPalette.WindowText, QtCore.Qt.white)
    palette.setColor(QtGui.QPalette.Base, QtGui.QColor(20, 20, 20))
    palette.setColor(QtGui.QPalette.AlternateBase, QtGui.QColor(45, 45, 45))
    palette.setColor(QtGui.QPalette.Text, QtCore.Qt.white)
    palette.setColor(QtGui.QPalette.Button, QtGui.QColor(45, 45, 45))
    palette.setColor(QtGui.QPalette.ButtonText, QtCore.Qt.white)
    palette.setColor(QtGui.QPalette.Highlight, QtGui.QColor(76, 163, 224))
    palette.setColor(QtGui.QPalette.HighlightedText, QtCore.Qt.black)
    app.setPalette(palette)


def cv2_to_qimage(frame_bgr):
    h, w, ch = frame_bgr.shape
    bytes_per_line = ch * w
    rgb = cv2.cvtColor(frame_bgr, cv2.COLOR_BGR2RGB)
    return QtGui.QImage(rgb.data, w, h, bytes_per_line, QtGui.QImage.Format_RGB888)


# -------------------------- QR Generator -------------------------- #
def generate_qr_png(payload: str, out_path: Path, box_size: int = 10, border: int = 4):
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=box_size,
        border=border,
    )
    qr.add_data(payload)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white")
    img.save(out_path)


# -------------------------- Excel Template Export -------------------------- #
def export_attendance_excel(path, rows, summary):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance"

    # === HEADER SECTION ===
    ws.merge_cells("A1:F1")
    ws["A1"] = "Republic of the Philippines"
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A1"].font = Font(bold=True, size=12)

    ws.merge_cells("A2:F2")
    ws["A2"] = "Department of Education"
    ws["A2"].alignment = Alignment(horizontal="center")
    ws["A2"].font = Font(bold=True, size=12)

    ws.merge_cells("A3:F3")
    ws["A3"] = "REGION II (CAGAYAN VALLEY)"
    ws["A3"].alignment = Alignment(horizontal="center")
    ws["A3"].font = Font(bold=True, size=12)

    ws.merge_cells("A4:F4")
    ws["A4"] = "SCHOOL DIVISION OFFICE OF ISABELA"
    ws["A4"].alignment = Alignment(horizontal="center")
    ws["A4"].font = Font(bold=True, size=12)

    ws.merge_cells("A5:F5")
    ws["A5"] = "LUNA DISTRICT"
    ws["A5"].alignment = Alignment(horizontal="center")
    ws["A5"].font = Font(bold=True, size=12)

    ws.merge_cells("A6:F6")
    ws["A6"] = "300558 – LUNA NATIONAL HIGH SCHOOL"
    ws["A6"].alignment = Alignment(horizontal="center")
    ws["A6"].font = Font(bold=True, size=12)

    ws.append([])  # spacer

    # === TABLE HEADER ===
    headers = [
        "Name",
        "Time-In AM",
        "Time-Out AM",
        "Time-In PM",
        "Time-Out PM",
        "Remarks",
    ]
    ws.append(headers)

    header_fill = PatternFill(
        start_color="B7DEE8", end_color="B7DEE8", fill_type="solid"
    )
    for col_num, header in enumerate(headers, 1):
        cell = ws.cell(row=ws.max_row, column=col_num)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # === STUDENT ROWS ===
    for row in rows:
        ws.append(row + ["Present"])  # add remarks column

    ws.append([])  # spacer

    # === SUMMARY SECTION ===
    ws.merge_cells(f"A{ws.max_row+1}:F{ws.max_row+1}")
    ws[f"A{ws.max_row}"] = "SUMMARY SECTION"
    ws[f"A{ws.max_row}"].font = Font(bold=True)
    ws[f"A{ws.max_row}"].alignment = Alignment(horizontal="center")

    ws.append(["Category", "Total Users"])
    ws.append(["Total AM Time In", summary.get("Total_AM_IN", 0)])
    ws.append(["Total AM Time Out", summary.get("Total_AM_OUT", 0)])
    ws.append(["Total PM Time In", summary.get("Total_PM_IN", 0)])
    ws.append(["Total PM Time Out", summary.get("Total_PM_OUT", 0)])

    # === FOOTER INFO ===
    ws.append([])
    ws.append(["Address: LUAYO, LUNA ISABELA"])
    ws.append(["School ID: 300558"])
    ws.append(["Tel No (078) 307 5057 Junior High"])
    ws.append(["(078) 307 5073 Senior High"])

    # === AUTO-FIT COLUMNS ===
    for col in ws.columns:
        max_length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max_length + 3

    wb.save(path)


# -------------------------- Camera Thread -------------------------- #
class CameraWorker(QtCore.QObject):
    frame_ready = QtCore.Signal(QtGui.QImage)
    decoded = QtCore.Signal(str)
    status = QtCore.Signal(str)

    def __init__(self, cam_index: int = 0, parent=None):
        super().__init__(parent)
        self.cam_index = cam_index
        self._running = False
        self._cap = None
        self._detector = cv2.QRCodeDetector()

    @QtCore.Slot()
    def start(self):
        if self._running:
            return
        self._running = True
        self.status.emit(f"Opening camera {self.cam_index}...")
        self._cap = cv2.VideoCapture(self.cam_index, cv2.CAP_DSHOW)
        if not self._cap.isOpened():
            self.status.emit("Failed to open camera.")
            self._running = False
            return
        self.status.emit("Camera started.")

        while self._running:
            ok, frame = self._cap.read()
            if not ok:
                self.status.emit("Camera read failed.")
                time.sleep(0.05)
                continue

            try:
                data, points, _ = self._detector.detectAndDecode(frame)
                if data:
                    self.decoded.emit(data)
                    if points is not None and len(points) > 0:
                        pts = points.astype(int).reshape(-1, 2)
                        for i in range(len(pts)):
                            cv2.line(
                                frame,
                                tuple(pts[i]),
                                tuple(pts[(i + 1) % len(pts)]),
                                (0, 255, 0),
                                2,
                            )
            except cv2.error as e:
                self.status.emit(f"QR detection error: {e}")

            qimg = cv2_to_qimage(frame)
            self.frame_ready.emit(qimg)

    @QtCore.Slot()
    def stop(self):
        self._running = False
        if self._cap is not None:
            try:
                self._cap.release()
            except Exception:
                pass
            self._cap = None
        self.status.emit("Camera stopped.")

# -------------------------- UI: Tabs -------------------------- #
class RegisterTab(QtWidgets.QWidget):
    toast = QtCore.Signal(str)

    def __init__(self, db: Database, parent=None):
        super().__init__(parent)
        self.db = db
        self._build()

    def _build(self):
        layout = QtWidgets.QVBoxLayout(self)

        form = QtWidgets.QFormLayout()
        self.id_edit = QtWidgets.QLineEdit()
        self.name_edit = QtWidgets.QLineEdit()
        self.dept_edit = QtWidgets.QLineEdit()
        self.phone_edit = QtWidgets.QLineEdit()

        form.addRow("User ID", self.id_edit)
        form.addRow("Name", self.name_edit)
        form.addRow("Department", self.dept_edit)
        form.addRow("Phone", self.phone_edit)

        btn_row = QtWidgets.QHBoxLayout()
        self.btn_generate = QtWidgets.QPushButton("Generate QR & Save User")
        btn_row.addWidget(self.btn_generate)
        btn_row.addStretch(1)

        preview_group = QtWidgets.QGroupBox("QR Preview")
        pv_layout = QtWidgets.QVBoxLayout(preview_group)
        self.qr_label = QtWidgets.QLabel()
        self.qr_label.setAlignment(QtCore.Qt.AlignCenter)
        self.qr_label.setMinimumHeight(220)
        self.qr_label.setStyleSheet(
            "QLabel { background: #111; border: 1px solid #333; border-radius: 8px; }"
        )
        pv_layout.addWidget(self.qr_label)

        layout.addLayout(form)
        layout.addLayout(btn_row)
        layout.addWidget(preview_group)
        layout.addStretch(1)

        self.btn_generate.clicked.connect(self.on_generate)

    @QtCore.Slot()
    def on_generate(self):
        user_id = self.id_edit.text().strip()
        name = self.name_edit.text().strip()
        dept = self.dept_edit.text().strip()
        phone = self.phone_edit.text().strip()

        if not user_id or not name:
            self.toast.emit("Please enter User ID and Name.")
            return

        payload = json.dumps({"user_id": user_id})
        out_path = QRCODE_DIR / f"{user_id}.png"
        try:
            generate_qr_png(payload, out_path)
        except Exception as e:
            self.toast.emit(f"QR generation failed: {e}")
            return

        self.db.upsert_user(user_id, name, dept, phone, str(out_path))
        self.toast.emit(f"Saved user {name} and QR at {out_path}.")

        pix = QtGui.QPixmap(str(out_path))
        self.qr_label.setPixmap(
            pix.scaled(
                300, 300, QtCore.Qt.KeepAspectRatio, QtCore.Qt.SmoothTransformation
            )
        )


class ScanTab(QtWidgets.QWidget):
    toast = QtCore.Signal(str)

    def __init__(self, db: Database, parent=None):
        super().__init__(parent)
        self.db = db
        self._thread: Optional[QtCore.QThread] = None
        self._worker: Optional[CameraWorker] = None
        self._last_seen = {}
        self._cooldown_sec = 8
        self._build()

    def _build(self):
        layout = QtWidgets.QVBoxLayout(self)

        top = QtWidgets.QHBoxLayout()
        self.cam_combo = QtWidgets.QComboBox()
        self.cam_combo.addItems(["Camera 0", "Camera 1", "Camera 2", "Camera 3"])
        self.btn_start = QtWidgets.QPushButton("Start Camera")
        self.btn_stop = QtWidgets.QPushButton("Stop")
        self.btn_stop.setEnabled(False)
        top.addWidget(QtWidgets.QLabel("Select Camera:"))
        top.addWidget(self.cam_combo)
        top.addStretch(1)
        top.addWidget(self.btn_start)
        top.addWidget(self.btn_stop)

        self.video_label = QtWidgets.QLabel()
        self.video_label.setAlignment(QtCore.Qt.AlignCenter)
        self.video_label.setMinimumHeight(360)
        self.video_label.setStyleSheet(
            "QLabel { background: #111; border: 1px solid #333; border-radius: 8px; }"
        )

        self.status_label = QtWidgets.QLabel("Idle")
        self.status_label.setStyleSheet("color: #9ad;")

        # Mode toggle
        self.mode_combo = QtWidgets.QComboBox()
        self.mode_combo.addItems(
            ["AM - Time In", "AM - Time Out", "PM - Time In", "PM - Time Out"]
        )

        layout.addLayout(top)
        layout.addWidget(self.video_label)
        layout.addWidget(self.status_label)
        layout.addWidget(QtWidgets.QLabel("Select Attendance Mode:"))
        layout.addWidget(self.mode_combo)
        layout.addStretch(1)

        self.btn_start.clicked.connect(self.start_camera)
        self.btn_stop.clicked.connect(self.stop_camera)

    @QtCore.Slot()
    def start_camera(self):
        if self._thread is not None:
            return
        idx = self.cam_combo.currentIndex()
        self._thread = QtCore.QThread()
        self._worker = CameraWorker(cam_index=idx)
        self._worker.moveToThread(self._thread)
        self._thread.started.connect(self._worker.start)
        self._worker.frame_ready.connect(self.on_frame)
        self._worker.decoded.connect(self.on_decoded)
        self._worker.status.connect(self.on_status)
        self._thread.start()
        self.btn_start.setEnabled(False)
        self.btn_stop.setEnabled(True)

    @QtCore.Slot()
    def stop_camera(self):
        if self._worker:
            self._worker.stop()
        if self._thread:
            self._thread.quit()
            self._thread.wait(1500)
            self._thread = None
            self._worker = None
        self.btn_start.setEnabled(True)
        self.btn_stop.setEnabled(False)

    @QtCore.Slot(QtGui.QImage)
    def on_frame(self, qimg: QtGui.QImage):
        pix = QtGui.QPixmap.fromImage(qimg)
        self.video_label.setPixmap(
            pix.scaled(
                self.video_label.size(),
                QtCore.Qt.KeepAspectRatio,
                QtCore.Qt.SmoothTransformation,
            )
        )

    @QtCore.Slot(str)
    def on_decoded(self, data: str):
        try:
            obj = json.loads(data)
            user_id = obj.get("user_id")
        except Exception:
            user_id = data.strip()
        if not user_id:
            return

        now = time.time()
        last = self._last_seen.get(user_id, 0)
        if now - last < self._cooldown_sec:
            return
        self._last_seen[user_id] = now

        user = self.db.get_user(user_id)
        if not user:
            self.toast.emit(f"Unknown QR: {user_id}")
            return

        # Log with selected mode
        mode = self.mode_combo.currentText()
        self.db.log_attendance(user_id, mode=mode)

        name = user[1]
        user_phone_raw = user[3] or ""
        recipients = normalize_numbers(user_phone_raw)
        if not recipients:
            self.toast.emit(f"No phone number for {name}")
            return

        for number in recipients:
            send_sms_via_adb(number, name, mode)

        self.toast.emit(f"Attendance logged for {name} ({mode}).")

    @QtCore.Slot(str)
    def on_status(self, msg: str):
        self.status_label.setText(msg)


class LogsTab(QtWidgets.QWidget):
    toast = QtCore.Signal(str)

    def __init__(self, db: Database, parent=None):
        super().__init__(parent)
        self.db = db
        self._build()
        self.refresh()

    def _build(self):
        layout = QtWidgets.QVBoxLayout(self)
        top = QtWidgets.QHBoxLayout()

        self.btn_refresh = QtWidgets.QPushButton("Refresh")
        self.btn_export = QtWidgets.QPushButton("Export CSV")
        self.btn_export_xlsx = QtWidgets.QPushButton("Export Excel (Template)")

        # Date picker for Excel export
        self.date_edit = QtWidgets.QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDate(QtCore.QDate.currentDate())

        top.addWidget(self.btn_refresh)
        top.addWidget(self.btn_export)
        top.addStretch(1)
        top.addWidget(QtWidgets.QLabel("Date:"))
        top.addWidget(self.date_edit)
        top.addWidget(self.btn_export_xlsx)

        self.table = QtWidgets.QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(
            ["RecordID", "UserID", "Name", "Department", "Timestamp", "Mode"]
        )
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.horizontalHeader().setSectionResizeMode(
            QtWidgets.QHeaderView.Stretch
        )
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QtWidgets.QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QtWidgets.QAbstractItemView.SelectRows)

        layout.addLayout(top)
        layout.addWidget(self.table)

        self.btn_refresh.clicked.connect(self.refresh)
        self.btn_export.clicked.connect(self.export_csv)
        self.btn_export_xlsx.clicked.connect(self.export_xlsx_template)

    @QtCore.Slot()
    def refresh(self):
        rows = self.db.recent_attendance()
        self.table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            for c, val in enumerate(row):
                item = QtWidgets.QTableWidgetItem(str(val) if val else "")
                self.table.setItem(r, c, item)

    @QtCore.Slot()
    def export_csv(self):
        path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Export Attendance CSV", "attendance.csv", "CSV Files (*.csv)"
        )
        if not path:
            return
        try:
            self.db.export_csv(Path(path))
            self.toast.emit(f"Exported to {path}")
        except Exception as e:
            self.toast.emit(f"Export failed: {e}")

    @QtCore.Slot()
    def export_xlsx_template(self):
        qd = self.date_edit.date()
        d = date(qd.year(), qd.month(), qd.day())
        suggested = f"Attendance_{d.isoformat()}.xlsx"
        path, _ = QtWidgets.QFileDialog.getSaveFileName(
            self, "Export Excel Template", suggested, "Excel Files (*.xlsx)"
        )
        if not path:
            return
        try:
            rows, summary = build_template_rows_for_date(self.db, d)
            if not rows:
                self.toast.emit("No records for selected date.")
            export_attendance_excel(Path(path), rows, summary)
            self.toast.emit(f"Excel exported to {path}")
        except Exception as e:
            self.toast.emit(f"Excel export failed: {e}")


# -------------------------- Main Window -------------------------- #
class MainWindow(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.setMinimumSize(980, 640)
        self.db = Database(DB_PATH)
        self._build()

    def keyPressEvent(self, event):
        if event.key() == QtCore.Qt.Key_Escape and self.isFullScreen():
            self.showNormal()
        else:
            super().keyPressEvent(event)

    def _build(self):
        central = QtWidgets.QWidget()
        self.setCentralWidget(central)
        v = QtWidgets.QVBoxLayout(central)

        header_row = QtWidgets.QHBoxLayout()
        header = QtWidgets.QLabel("QR Attendance System")
        header.setAlignment(QtCore.Qt.AlignLeft | QtCore.Qt.AlignVCenter)
        header.setStyleSheet("font-size: 22px; font-weight: 700; padding: 8px 4px;")

        btn_exit = QtWidgets.QPushButton("Exit")
        btn_exit.clicked.connect(self.close)

        header_row.addWidget(header)
        header_row.addStretch(1)
        header_row.addWidget(btn_exit)

        tabs = QtWidgets.QTabWidget()
        self.tab_register = RegisterTab(self.db)
        self.tab_scan = ScanTab(self.db)
        self.tab_logs = LogsTab(self.db)
        for t in (self.tab_register, self.tab_scan, self.tab_logs):
            t.toast.connect(self.show_toast)

        tabs.addTab(self.tab_register, "Register")
        tabs.addTab(self.tab_scan, "Scan")
        tabs.addTab(self.tab_logs, "Logs")

        v.addLayout(header_row)
        v.addWidget(tabs, 1)

        self._sb = self.statusBar()
        self._sb.showMessage("Ready")

    @QtCore.Slot(str)
    def show_toast(self, msg: str):
        self._sb.showMessage(msg, 5000)


# -------------------------- Entry Point -------------------------- #
def main():
    app = QtWidgets.QApplication(sys.argv)
    make_dark_palette(app)
    w = MainWindow()
    w.showFullScreen()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
