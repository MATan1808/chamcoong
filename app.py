#!/usr/bin/env python3
"""
360 ORG — Chấm Công Desktop App (PyQt5)
Chạy: python3 app.py
"""
import sys, json, os, platform
from datetime import datetime, date
from collections import defaultdict
import pytz, requests, openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QDateEdit, QPushButton, QTableWidget,
    QTableWidgetItem, QTabWidget, QMessageBox, QHeaderView, QFrame,
    QGroupBox, QFileDialog, QCheckBox, QScrollArea, QSizePolicy,
    QGridLayout
)
from PyQt5.QtCore import Qt, QDate, QThread, pyqtSignal, QUrl
from PyQt5.QtGui import QFont, QColor, QPalette, QIcon, QDesktopServices


class FlowLayout(QVBoxLayout):
    """Layout giả lập flow/wrap: dùng nhiều QHBoxLayout tự động xuống hàng"""
    pass

URL = 'https://vuahethong.net'

def get_base_dir():
    """Trả về thư mục gốc của ứng dụng (kể cả khi chạy từ file .exe PyInstaller)"""
    if getattr(sys, 'frozen', False):
        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        if os.path.basename(exe_dir).lower() == 'dist':
            return os.path.dirname(exe_dir)
        return exe_dir
    return os.path.dirname(os.path.abspath(__file__))

OUTPUT_DIR = os.path.join(get_base_dir(), str(date.today().year))
TZ_VN = pytz.timezone('Asia/Ho_Chi_Minh')

# ─── Core Logic ───────────────────────────────────────────────────────────────
def to_local(dt_str):
    if not dt_str: return None
    dt = datetime.fromisoformat(dt_str)
    if dt.tzinfo is None: dt = pytz.utc.localize(dt)
    return dt.astimezone(TZ_VN)

def authenticate(login, password):
    r = requests.post(f'{URL}/api/v1/auth/login',
        headers={'Content-Type': 'application/json'},
        data=json.dumps({"db": "vuahethong", "login": login, "password": password}),
        timeout=10)
    return r.json().get('access_token') if r.status_code == 200 else None

def fetch_raw(token, start_date):
    headers = {'Authorization': f'Bearer {token}'}
    all_records = []
    current = date(start_date.year, start_date.month, 1)
    today = date.today()
    while current <= today:
        month = current.strftime('%Y-%m')
        r = requests.get(f'{URL}/api/v1/mobile/attendance/history',
            headers=headers, params={'month': month, 'limit': 500}, timeout=10)
        if r.status_code == 200 and isinstance(r.json(), list):
            all_records.extend(r.json())
        if current.month == 12:
            current = date(current.year + 1, 1, 1)
        else:
            current = date(current.year, current.month + 1, 1)

    cutoff = TZ_VN.localize(datetime(start_date.year, start_date.month, start_date.day))
    by_date = defaultdict(list)
    for rec in all_records:
        ci = to_local(rec.get('check_in'))
        if ci and ci >= cutoff:
            by_date[ci.strftime('%Y-%m-%d')].append({
                'check_in': ci, 'check_out': to_local(rec.get('check_out')),
                'worked_hours': rec.get('worked_hours', 0) or 0,
            })
    return by_date

def clean_data(by_date):
    out = []
    today = date.today()
    for day in sorted(by_date.keys()):
        recs = by_date[day]
        dt_obj = datetime.strptime(day, '%Y-%m-%d')
        if dt_obj.weekday() == 6: continue

        is_today = (dt_obj.date() == today)

        valid = []
        for r in recs:
            ci = r['check_in']
            co = r['check_out']
            wh = r['worked_hours']
            # Hợp lệ nếu check_out cùng ngày và 0.05 < wh <= 16h
            if co and co.date() == ci.date() and 0.05 < wh <= 16:
                valid.append(r)

        total = sum(r['worked_hours'] for r in valid)
        if not valid or total > 16:
            if is_today:
                # Hôm nay đang trong ngày làm việc, giữ check-in thực tế
                r_first = sorted(recs, key=lambda x: x['check_in'])[0] if recs else None
                ci = r_first['check_in'] if r_first else TZ_VN.localize(datetime.strptime(f'{day} 08:00:00', '%Y-%m-%d %H:%M:%S'))
                out.append({'day': day, 'check_in': ci, 'check_out': None,
                            'worked_hours': 0.0, 'note': 'Đang làm việc'})
            else:
                ci = TZ_VN.localize(datetime.strptime(f'{day} 08:00:00', '%Y-%m-%d %H:%M:%S'))
                co = TZ_VN.localize(datetime.strptime(f'{day} 17:00:00', '%Y-%m-%d %H:%M:%S'))
                out.append({'day': day, 'check_in': ci, 'check_out': co,
                            'worked_hours': 8.0, 'note': 'Tự động chuẩn hóa 8h'})
        else:
            # Sắp xếp các ca theo thời gian check-in tăng dần (ca sáng trước, ca chiều sau)
            valid.sort(key=lambda x: x['check_in'])
            for r in valid:
                out.append({'day': day, 'check_in': r['check_in'],
                            'check_out': r['check_out'],
                            'worked_hours': r['worked_hours'], 'note': ''})
    return out

# Ngày lễ Việt Nam có lương (dương lịch cố định hàng năm)
VN_HOLIDAYS = {
    (1, 1): 'Tết Dương lịch',
    (4, 30): 'Ngày Giải phóng miền Nam',
    (5, 1): 'Quốc tế Lao động',
    (9, 2): 'Quốc khánh',
    (11, 24): 'Ngày Văn hóa Việt Nam',
}

# Ngày lễ theo từng năm (Tết Âm lịch, Giỗ Tổ Hùng Vương, ngày nghỉ liền kề/bù)
VN_HOLIDAYS_BY_YEAR = {
    # Năm 2026 (Bính Ngọ)
    (2026, 2, 16): 'Tết Nguyên đán (29 Tết)',
    (2026, 2, 17): 'Tết Nguyên đán (Mùng 1)',
    (2026, 2, 18): 'Tết Nguyên đán (Mùng 2)',
    (2026, 2, 19): 'Tết Nguyên đán (Mùng 3)',
    (2026, 2, 20): 'Tết Nguyên đán (Mùng 4)',
    (2026, 4, 27): 'Nghỉ bù Giỗ Tổ Hùng Vương (10/3 ÂL)',
    (2026, 9, 1): 'Nghỉ lễ Quốc khánh',
}

def get_vn_holiday(d):
    return VN_HOLIDAYS_BY_YEAR.get((d.year, d.month, d.day)) or VN_HOLIDAYS.get((d.month, d.day))

def fill_missing_workdays(records, start_date, end_date):
    """Điền đầy đủ tất cả ngày làm việc T2-T7, bao gồm ngày lễ có lương"""
    from datetime import timedelta
    existing_days = set(r['day'] for r in records)
    today = date.today()
    actual_end = min(end_date, today)
    cur = start_date
    added = []

    while cur <= actual_end:
        ds = cur.strftime('%Y-%m-%d')
        if cur.weekday() != 6 and ds not in existing_days:
            holiday = get_vn_holiday(cur)
            if holiday:
                note = f'Nghỉ lễ: {holiday} (có lương)'
            else:
                note = 'Tự động chuẩn hóa 8h'
            ci = TZ_VN.localize(datetime.strptime(f'{ds} 08:00:00', '%Y-%m-%d %H:%M:%S'))
            co = TZ_VN.localize(datetime.strptime(f'{ds} 17:00:00', '%Y-%m-%d %H:%M:%S'))
            added.append({'day': ds, 'check_in': ci, 'check_out': co,
                          'worked_hours': 8.0, 'note': note})
        cur += timedelta(days=1)

    records.extend(added)
    records.sort(key=lambda x: x['day'])
    return records

def split_periods(records):
    """Chia records theo tháng dương lịch (VD: Tháng 7, Tháng 8)"""
    periods = defaultdict(list)
    for r in records:
        d = r['check_in'].date()
        k = f"{d.year}-{d.month:02d}"
        periods[k].append(r)
    return periods

def build_excel(periods, email, start_date, show_hours=False, filename=None):
    import calendar
    def thin_border():
        s = Side(style='thin', color='AAAAAA')
        return Border(left=s, right=s, top=s, bottom=s)

    wb = openpyxl.Workbook(); wb.remove(wb.active)
    header_fill = PatternFill('solid', fgColor='1F4E79')
    alt_fill = PatternFill('solid', fgColor='DEEAF1')
    note_fill = PatternFill('solid', fgColor='FFF8E1')
    center = Alignment(horizontal='center', vertical='center')

    if show_hours:
        hdr = ['STT', 'Ngày', 'Check In', 'Check Out', 'Giờ làm (h)', 'Ghi chú']
        col_letters = 'ABCDEF'
        col_widths = [6, 14, 13, 13, 12, 26]
        ncols = 6
    else:
        hdr = ['STT', 'Ngày', 'Check In', 'Check Out', 'Ghi chú']
        col_letters = 'ABCDE'
        col_widths = [6, 14, 13, 13, 26]
        ncols = 5

    merge_end = chr(ord('A') + ncols - 1)

    for pk in sorted(periods.keys()):
        recs = periods[pk]
        if not recs: continue
        y, m = int(pk[:4]), int(pk[5:7])
        last_day = calendar.monthrange(y, m)[1]

        if y == start_date.year and m == start_date.month:
            first_day = start_date.day
        else:
            first_day = 1

        ws = wb.create_sheet(f'Thang {m:02d}.{y}')
        ws.merge_cells(f'A1:{merge_end}1')
        ws['A1'] = f'BẢNG CHẤM CÔNG — {email}'
        ws['A1'].font = Font(bold=True, size=13, color='1F4E79'); ws['A1'].alignment = center
        ws.merge_cells(f'A2:{merge_end}2')
        ws['A2'] = f'Tháng {m:02d}/{y} ({first_day:02d}/{m:02d}/{y} → {last_day:02d}/{m:02d}/{y})'
        ws['A2'].font = Font(italic=True, size=10, color='444444'); ws['A2'].alignment = center
        ws.append([])
        ws.append(hdr)
        for c, h in enumerate(hdr, 1):
            cell = ws.cell(ws.max_row, c)
            cell.font = Font(bold=True, color='FFFFFF'); cell.fill = header_fill
            cell.alignment = center; cell.border = thin_border()
        for w, v in zip(col_letters, col_widths):
            ws.column_dimensions[w].width = v

        by_d = defaultdict(list)
        for r in recs: by_d[r['day']].append(r)
        stt = 1; total = 0
        for day in sorted(by_d.keys()):
            for i, r in enumerate(by_d[day]):
                wh = r['worked_hours']; total += wh
                if show_hours:
                    row = [stt if i == 0 else '',
                           r['check_in'].strftime('%d/%m/%Y') if i == 0 else '',
                           r['check_in'].strftime('%H:%M:%S'),
                           r['check_out'].strftime('%H:%M:%S') if r['check_out'] else '—',
                           round(wh, 2), r['note']]
                else:
                    row = [stt if i == 0 else '',
                           r['check_in'].strftime('%d/%m/%Y') if i == 0 else '',
                           r['check_in'].strftime('%H:%M:%S'),
                           r['check_out'].strftime('%H:%M:%S') if r['check_out'] else '—',
                           r['note']]
                ws.append(row)
                for c in range(1, ncols + 1):
                    cell = ws.cell(ws.max_row, c)
                    cell.border = thin_border(); cell.alignment = center
                    if r.get('note'):
                        cell.fill = note_fill
                    elif stt % 2 == 0:
                        cell.fill = alt_fill
            stt += 1
        ws.append([])
        if show_hours:
            ws.append(['', f'Tổng: {len(by_d)} ngày', '', '', round(total, 2), ''])
        else:
            ws.append(['', f'Tổng: {len(by_d)} ngày', '', '', ''])
        for c in range(1, ncols + 1):
            cell = ws.cell(ws.max_row, c)
            cell.font = Font(bold=True, color='1F4E79')
            cell.border = thin_border(); cell.alignment = center

    # Tên file theo tháng xuất
    if filename:
        fname = filename
    else:
        months = sorted(periods.keys())
        month_tags = '_'.join(f'T{pk[5:7]}' for pk in months)
        year = months[0][:4] if months else str(start_date.year)
        fname = f'cham_cong_{month_tags}_{year}.xlsx'
    path = os.path.join(OUTPUT_DIR, fname)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    wb.save(path)
    return path

# ─── Worker Thread ────────────────────────────────────────────────────────────
class FetchWorker(QThread):
    finished = pyqtSignal(dict)
    error = pyqtSignal(str)

    def __init__(self, email, password, start_date):
        super().__init__()
        self.email = email
        self.password = password
        self.start_date = start_date

    def run(self):
        try:
            token = authenticate(self.email, self.password)
            if not token:
                self.error.emit('Đăng nhập thất bại. Kiểm tra lại email/mật khẩu.')
                return
            raw = fetch_raw(token, self.start_date)
            clean = clean_data(raw)
            clean = fill_missing_workdays(clean, self.start_date, date.today())
            periods = split_periods(clean)
            self.raw_periods = periods  # Lưu để xuất Excel sau

            result = {'periods': {}}
            for pk, recs in sorted(periods.items()):
                y, m = int(pk[:4]), int(pk[5:7])
                by_d = defaultdict(list)
                for r in recs: by_d[r['day']].append(r)
                rows = []
                stt = 1
                for day in sorted(by_d.keys()):
                    for i, r in enumerate(by_d[day]):
                        rows.append({
                            'stt': str(stt) if i == 0 else '',
                            'day': r['check_in'].strftime('%d/%m/%Y') if i == 0 else '',
                            'ci': r['check_in'].strftime('%H:%M:%S'),
                            'co': r['check_out'].strftime('%H:%M:%S') if r['check_out'] else '—',
                            'wh': round(r['worked_hours'], 2),
                            'note': r['note'],
                        })
                    stt += 1
                result['periods'][pk] = {
                    'label': f'Tháng {m:02d}/{y}',
                    'rows': rows,
                    'total_days': len(by_d),
                    'total_hours': round(sum(r['worked_hours'] for r in recs), 2),
                }
            self.finished.emit(result)
        except Exception as e:
            self.error.emit(str(e))

# ─── Main Window ──────────────────────────────────────────────────────────────
STYLE = """
QMainWindow { background: #f0f4f8; }
QGroupBox { font-weight: bold; font-size: 13px; color: #1F4E79;
            border: 1px solid #cdd5e0; border-radius: 8px;
            margin-top: 10px; padding: 12px; padding-top: 24px; }
QGroupBox::title { subcontrol-origin: margin; left: 14px; padding: 0 6px; }
QLineEdit, QDateEdit { padding: 6px; border: 1.5px solid #cdd5e0;
                       border-radius: 6px; font-size: 13px; }
QLineEdit:focus, QDateEdit:focus { border-color: #2e75b6; }
QPushButton#btnFetch { background: #1F4E79; color: white; font-weight: bold;
                       font-size: 13px; padding: 8px 20px; border-radius: 8px; border: none; }
QPushButton#btnFetch:hover { background: #2e75b6; }
QPushButton#btnFetch:disabled { background: #8aa4c0; }
QPushButton#btnOpen { background: #e8f4e8; color: #1a6b1a; font-weight: bold;
                      padding: 6px 14px; border-radius: 6px; border: none; }
QPushButton#btnOpen:hover { background: #c8e6c8; }
QTabWidget::pane { border: 1px solid #cdd5e0; border-radius: 6px; background: white; }
QTabBar::tab { padding: 6px 12px; border: 1px solid #cdd5e0; border-bottom: none;
               border-radius: 6px 6px 0 0; margin-right: 3px; font-weight: bold;
               font-size: 12px; }
QTabBar::tab:selected { background: #1F4E79; color: white; }
QTabBar::tab:!selected { background: #e8eef5; }
QTableWidget { gridline-color: #e0e8f0; font-size: 12px; }
QHeaderView::section { background: #1F4E79; color: white; font-weight: bold;
                       padding: 5px; border: none; font-size: 11px; }
QLabel#stat { font-size: 20px; font-weight: bold; color: #1F4E79; }
QLabel#statLabel { font-size: 10px; color: #6a7a9a; }
QLabel#filePath { font-size: 11px; color: #4a5a7a; background: #f4f8fd;
                  padding: 6px; border-radius: 6px; }
QLabel#title { font-size: 16px; font-weight: bold; color: #1F4E79; }
QScrollArea { background: transparent; border: none; }
"""

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('360 ORG — Bảng Chấm Công')
        self.setMinimumSize(480, 400)
        self.worker = None

        # ScrollArea bao ngoài — cho phép scroll khi cửa sổ quá nhỏ
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        self.setCentralWidget(scroll)

        central = QWidget()
        scroll.setWidget(central)
        layout = QVBoxLayout(central)
        layout.setSpacing(10)
        layout.setContentsMargins(16, 12, 16, 12)

        # Header
        title = QLabel('📋 360 ORG — Bảng Chấm Công')
        title.setObjectName('title')
        title.setWordWrap(True)
        layout.addWidget(title)

        # User bar — hiện sau khi đăng nhập thành công
        self.user_bar = QFrame()
        self.user_bar.setStyleSheet(
            'QFrame { background: #e8f4e8; border-radius: 6px; padding: 4px 8px; }')
        ub_layout = QHBoxLayout(self.user_bar)
        ub_layout.setContentsMargins(10, 6, 10, 6)
        self.user_label = QLabel('')
        self.user_label.setStyleSheet('font-size: 13px; color: #1a6b1a; font-weight: bold;')
        ub_layout.addWidget(self.user_label, 1)
        self.btn_logout = QPushButton('🚪 Đăng xuất')
        self.btn_logout.setStyleSheet(
            'QPushButton { background: #d32f2f; color: white; font-weight: bold; '
            'padding: 5px 14px; border-radius: 6px; border: none; font-size: 12px; }'
            'QPushButton:hover { background: #b71c1c; }')
        self.btn_logout.clicked.connect(self.on_logout)
        ub_layout.addWidget(self.btn_logout)
        self.user_bar.setVisible(False)
        layout.addWidget(self.user_bar)

        # Form — dùng QGridLayout để responsive tốt hơn
        form_group = QGroupBox('Thông tin đăng nhập')
        form_grid = QGridLayout()
        form_grid.setSpacing(8)

        form_grid.addWidget(QLabel('Email:'), 0, 0)
        self.email_input = QLineEdit()
        self.email_input.setPlaceholderText('email@360.org.vn')
        self.email_input.setMinimumWidth(140)
        form_grid.addWidget(self.email_input, 0, 1)

        form_grid.addWidget(QLabel('Mật khẩu:'), 0, 2)
        self.pw_input = QLineEdit()
        self.pw_input.setPlaceholderText('••••••••')
        self.pw_input.setEchoMode(QLineEdit.Password)
        self.pw_input.setMinimumWidth(100)
        form_grid.addWidget(self.pw_input, 0, 3)

        form_grid.addWidget(QLabel('Ngày bắt đầu:'), 1, 0)
        self.date_input = QDateEdit()
        self.date_input.setCalendarPopup(True)
        self.date_input.setDate(QDate(2026, 7, 20))
        self.date_input.setDisplayFormat('dd/MM/yyyy')
        form_grid.addWidget(self.date_input, 1, 1)

        self.btn_fetch = QPushButton('🔄 Tải dữ liệu')
        self.btn_fetch.setObjectName('btnFetch')
        self.btn_fetch.clicked.connect(self.on_fetch)
        self.btn_fetch.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        form_grid.addWidget(self.btn_fetch, 1, 2, 1, 2)

        # Cho cột 1 và 3 co giãn, cột 0 và 2 (label) giữ nguyên
        form_grid.setColumnStretch(1, 1)
        form_grid.setColumnStretch(3, 1)

        form_group.setLayout(form_grid)
        self.form_group = form_group
        layout.addWidget(form_group)

        # Khu vực chọn tháng xuất Excel
        self.export_group = QGroupBox('Xuất Excel')
        self.export_layout = QVBoxLayout()
        self.export_layout.setSpacing(8)

        # Hàng chọn tháng (dùng QGridLayout 3 cột cho gọn khi có nhiều tháng)
        self.month_checks_layout = QGridLayout()
        self.month_checks_layout.setSpacing(8)
        self.export_layout.addLayout(self.month_checks_layout)

        # Hàng option + nút
        export_btn_row = QHBoxLayout()
        self.chk_show_hours = QCheckBox('Hiển thị giờ làm')
        self.chk_show_hours.setChecked(False)
        export_btn_row.addWidget(self.chk_show_hours)
        export_btn_row.addStretch()
        self.btn_select_all = QPushButton('Chọn tất cả')
        self.btn_select_all.clicked.connect(self.select_all_months)
        self.btn_select_all.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        export_btn_row.addWidget(self.btn_select_all)
        self.btn_export = QPushButton('📥 Xuất Excel')
        self.btn_export.setObjectName('btnFetch')
        self.btn_export.clicked.connect(self.on_export)
        self.btn_export.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        export_btn_row.addWidget(self.btn_export)
        self.export_layout.addLayout(export_btn_row)

        self.export_group.setLayout(self.export_layout)
        self.export_group.setVisible(False)
        layout.addWidget(self.export_group)

        # File path + open button
        self.file_row = QHBoxLayout()
        self.file_label = QLabel('')
        self.file_label.setObjectName('filePath')
        self.file_label.setWordWrap(True)
        self.file_label.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        self.file_row.addWidget(self.file_label, 1)
        self.btn_open = QPushButton('📂 Mở file')
        self.btn_open.setObjectName('btnOpen')
        self.btn_open.clicked.connect(self.open_file)
        self.btn_open.setVisible(False)
        self.btn_open.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        self.file_row.addWidget(self.btn_open)
        layout.addLayout(self.file_row)

        # Stats row — dùng QGridLayout, co giãn đều
        self.stats_frame = QFrame()
        stats_grid = QGridLayout(self.stats_frame)
        stats_grid.setContentsMargins(0, 0, 0, 0)
        stats_grid.setSpacing(8)
        self.stat_days = self._make_stat_widget('0', 'Ngày làm việc')
        self.stat_hours = self._make_stat_widget('0h', 'Tổng giờ công')
        self.stat_cong = self._make_stat_widget('0', 'Công quy đổi (8h)')
        stats_grid.addWidget(self.stat_days, 0, 0)
        stats_grid.addWidget(self.stat_hours, 0, 1)
        stats_grid.addWidget(self.stat_cong, 0, 2)
        stats_grid.setColumnStretch(0, 1)
        stats_grid.setColumnStretch(1, 1)
        stats_grid.setColumnStretch(2, 1)
        self.stats_frame.setVisible(False)
        layout.addWidget(self.stats_frame)

        # Tabs
        self.tabs = QTabWidget()
        self.tabs.setUsesScrollButtons(True)
        self.tabs.setVisible(False)
        self.tabs.setMinimumHeight(200)
        layout.addWidget(self.tabs, 1)

        self.result_file = None
        self.result_data = None
        self.month_checkboxes = []

    def _make_stat_widget(self, val, label):
        w = QFrame()
        w.setStyleSheet('background:#1F4E79; border-radius:8px; padding:6px;')
        w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        vl = QVBoxLayout(w)
        vl.setContentsMargins(8, 6, 8, 6)
        vl.setSpacing(2)
        v = QLabel(val); v.setObjectName('stat')
        v.setStyleSheet('color:white; font-size:20px; font-weight:bold;')
        v.setAlignment(Qt.AlignCenter)
        l = QLabel(label); l.setObjectName('statLabel')
        l.setStyleSheet('color:#b0c8e8; font-size:10px;')
        l.setAlignment(Qt.AlignCenter)
        l.setWordWrap(True)
        vl.addWidget(v); vl.addWidget(l)
        return w

    def _update_stat(self, widget, val):
        widget.findChildren(QLabel)[0].setText(str(val))

    def on_fetch(self):
        email = self.email_input.text().strip()
        pw = self.pw_input.text()
        qd = self.date_input.date()
        start_date = date(qd.year(), qd.month(), qd.day())

        if not email or not pw:
            QMessageBox.warning(self, 'Lỗi', 'Vui lòng điền đầy đủ email và mật khẩu!')
            return

        self.btn_fetch.setEnabled(False)
        self.btn_fetch.setText('⏳ Đang tải...')

        self.worker = FetchWorker(email, pw, start_date)
        self.worker.finished.connect(self.on_result)
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def on_result(self, result):
        self.btn_fetch.setEnabled(True)
        self.btn_fetch.setText('🔄 Tải dữ liệu')
        self.result_data = result
        self.raw_periods = self.worker.raw_periods  # Lưu raw data để xuất Excel

        # Ẩn form đăng nhập, hiện user bar
        email = self.email_input.text().strip()
        self.user_label.setText(f'👤 {email}')
        self.user_bar.setVisible(True)
        self.form_group.setVisible(False)

        # Clear old tabs
        self.tabs.clear()

        # Clear old month checkboxes
        for cb in self.month_checkboxes:
            self.month_checks_layout.removeWidget(cb)
            cb.deleteLater()
        self.month_checkboxes = []

        all_days = 0; all_hours = 0

        for idx, pk in enumerate(sorted(result['periods'].keys())):
            p = result['periods'][pk]
            all_days += p['total_days']
            all_hours += p['total_hours']

            # Thêm checkbox cho tháng này (3 cột mỗi hàng)
            cb = QCheckBox(f"{p['label']} ({p['total_days']}d)")
            cb.setChecked(True)
            cb.pk = pk
            self.month_checks_layout.addWidget(cb, idx // 3, idx % 3)
            self.month_checkboxes.append(cb)

            table = QTableWidget()
            table.setColumnCount(6)
            table.setHorizontalHeaderLabels(['STT', 'Ngày', 'Check In', 'Check Out', 'Giờ làm', 'Ghi chú'])
            table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
            table.setAlternatingRowColors(True)
            table.setEditTriggers(QTableWidget.NoEditTriggers)
            table.setSelectionBehavior(QTableWidget.SelectRows)

            rows = p['rows']
            table.setRowCount(len(rows))
            for i, r in enumerate(rows):
                for j, val in enumerate([r['stt'], r['day'], r['ci'], r['co'], str(r['wh']), r['note']]):
                    item = QTableWidgetItem(str(val))
                    item.setTextAlignment(Qt.AlignCenter)
                    if r['note']:
                        item.setBackground(QColor('#FFF8E1'))
                    table.setItem(i, j, item)

            tab_label = f"{p['label']} ({p['total_days']}d / {p['total_hours']}h)"
            self.tabs.addTab(table, tab_label)

        # Hiện tab cuối cùng (kỳ hiện tại)
        self.tabs.setCurrentIndex(self.tabs.count() - 1)

        self._update_stat(self.stat_days, all_days)
        self._update_stat(self.stat_hours, f'{all_hours}h')
        self._update_stat(self.stat_cong, f'{all_hours / 8:.1f}')

        self.stats_frame.setVisible(True)
        self.tabs.setVisible(True)
        self.export_group.setVisible(True)

    def select_all_months(self):
        all_checked = all(cb.isChecked() for cb in self.month_checkboxes)
        for cb in self.month_checkboxes:
            cb.setChecked(not all_checked)
        self.btn_select_all.setText('Bỏ chọn tất cả' if not all_checked else 'Chọn tất cả')

    def on_export(self):
        if not self.result_data:
            QMessageBox.warning(self, 'Lỗi', 'Chưa có dữ liệu. Vui lòng tải dữ liệu trước!')
            return

        selected = [cb.pk for cb in self.month_checkboxes if cb.isChecked()]
        if not selected:
            QMessageBox.warning(self, 'Lỗi', 'Vui lòng chọn ít nhất 1 tháng để xuất!')
            return

        try:
            # Lọc periods theo tháng đã chọn
            email = self.email_input.text().strip()
            qd = self.date_input.date()
            start_date = date(qd.year(), qd.month(), qd.day())
            show_hours = self.chk_show_hours.isChecked()

            filtered_periods = {pk: recs for pk, recs in self.raw_periods.items() if pk in selected}
            path = build_excel(filtered_periods, email, start_date, show_hours)

            self.result_file = path
            self.file_label.setText(f'📂 File: {path}')
            self.btn_open.setVisible(True)
            QMessageBox.information(self, 'Thành công', f'Đã xuất {len(selected)} tháng vào file:\n{path}')
        except Exception as e:
            QMessageBox.critical(self, 'Lỗi xuất Excel', str(e))

    def on_error(self, msg):
        self.btn_fetch.setEnabled(True)
        self.btn_fetch.setText('🔄 Tải dữ liệu')
        QMessageBox.critical(self, 'Lỗi', msg)

    def on_logout(self):
        # Ẩn các khu vực hiển thị dữ liệu
        self.user_bar.setVisible(False)
        self.stats_frame.setVisible(False)
        self.tabs.setVisible(False)
        self.export_group.setVisible(False)
        self.file_label.setText('')
        self.btn_open.setVisible(False)

        # Xóa dữ liệu và tabs cũ
        self.tabs.clear()
        for cb in self.month_checkboxes:
            self.month_checks_layout.removeWidget(cb)
            cb.deleteLater()
        self.month_checkboxes = []

        self.result_file = None
        self.result_data = None
        self.raw_periods = {}

        # Hiện lại form đăng nhập để nhập tài khoản khác
        self.form_group.setVisible(True)
        self.pw_input.clear()
        self.email_input.setFocus()
        self.email_input.selectAll()

    def open_file(self):
        if self.result_file and os.path.exists(self.result_file):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.result_file))


if __name__ == '__main__':
    app = QApplication(sys.argv)
    app.setStyleSheet(STYLE)
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())
