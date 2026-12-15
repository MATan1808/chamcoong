#!/usr/bin/env python3
"""
360 ORG — Chấm Công Desktop App (PyQt5)
Chạy: python3 app.py
"""
import sys, json, os, platform, shutil
from datetime import datetime, date, timedelta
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
CONFIG_FILE = os.path.join(get_base_dir(), '.chamcong_config.json')
TZ_VN = pytz.timezone('Asia/Ho_Chi_Minh')


def load_config():
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
    except Exception:
        pass
    return {}


def save_config(email, start_date_str):
    try:
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump({'email': email, 'start_date': start_date_str}, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def get_desktop_dir():
    home = os.path.expanduser('~')
    desktop = os.path.join(home, 'Desktop')
    if os.path.isdir(desktop):
        return desktop
    return None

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


def clone_periods(periods):
    """Tạo bản sao độc lập của periods để áp dụng tùy chọn không phá dữ liệu gốc"""
    cloned = {}
    for pk, recs in periods.items():
        cloned[pk] = [dict(r) for r in recs]
    return cloned


def apply_normalize_8h(periods):
    """Chuẩn hóa các ngày bị lố giờ (quên check-out), check-in bất thường hoặc thiếu giờ về 8h công (+1h nghỉ trưa)"""
    out_periods = {}
    for pk, recs in periods.items():
        by_day = defaultdict(list)
        for r in recs:
            by_day[r['day']].append(dict(r))

        new_recs = []
        for day in sorted(by_day.keys()):
            day_recs = by_day[day]
            # Giữ nguyên ngày đang làm việc hôm nay
            if len(day_recs) == 1 and day_recs[0].get('check_out') is None:
                new_recs.extend(day_recs)
                continue

            if len(day_recs) == 1:
                r = day_recs[0]
                ci = r['check_in']
                co = r['check_out']
                span_sec = (co - ci).total_seconds()
                if ci.hour < 7 or ci.hour >= 9:
                    # Check-in bất thường (quá sớm < 7h hoặc quá muộn >= 9h) -> 08:00 - 17:00
                    r['check_in'] = TZ_VN.localize(datetime.strptime(f'{day} 08:00:00', '%Y-%m-%d %H:%M:%S'))
                    r['check_out'] = TZ_VN.localize(datetime.strptime(f'{day} 17:00:00', '%Y-%m-%d %H:%M:%S'))
                    r['worked_hours'] = 8.0
                elif co.hour >= 18 or span_sec < 8.75 * 3600:
                    # Quên check-out (sau 18h) hoặc thiếu giờ (< 8h45 gồm nghỉ trưa) -> kéo về đủ 8h công
                    if ci.hour < 8:
                        new_min = (ci.minute % 15) + 5
                        r['check_out'] = ci.replace(hour=17, minute=new_min, second=co.second)
                    else:
                        r['check_out'] = ci + timedelta(hours=9)
                    r['worked_hours'] = 8.0
                new_recs.append(r)
            else:
                total_wh = sum(r.get('worked_hours', 0) for r in day_recs)
                if total_wh > 10.5 or total_wh < 7.5:
                    ci = TZ_VN.localize(datetime.strptime(f'{day} 08:00:00', '%Y-%m-%d %H:%M:%S'))
                    co = TZ_VN.localize(datetime.strptime(f'{day} 17:00:00', '%Y-%m-%d %H:%M:%S'))
                    new_recs.append({
                        'day': day, 'check_in': ci, 'check_out': co,
                        'worked_hours': 8.0, 'note': day_recs[0].get('note', '')
                    })
                else:
                    new_recs.extend(day_recs)

        out_periods[pk] = new_recs
    return out_periods


def apply_fill_26_days(periods, start_date):
    """Tự động bù đủ 26 ngày công cho các tháng đủ tháng có 5 Chủ Nhật (chỉ được 25 ngày T2-T7)"""
    import calendar
    today = date.today()
    out_periods = clone_periods(periods)

    for pk, recs in out_periods.items():
        y, m = int(pk[:4]), int(pk[5:7])
        last_day = calendar.monthrange(y, m)[1]
        month_end = date(y, m, last_day)

        # Chỉ bù cho tháng đã đủ trọn tháng (không bù tháng bắt đầu lẻ hoặc tháng đang chạy chưa hết)
        if y == start_date.year and m == start_date.month and start_date.day > 1:
            continue
        if today < month_end:
            continue

        existing_days = set(r['day'] for r in recs)
        if len(existing_days) >= 26:
            continue

        for d_num in range(1, last_day + 1):
            if len(existing_days) >= 26:
                break
            cur = date(y, m, d_num)
            ds = cur.strftime('%Y-%m-%d')
            if ds not in existing_days:
                ci = TZ_VN.localize(datetime.strptime(f'{ds} 08:00:00', '%Y-%m-%d %H:%M:%S'))
                co = TZ_VN.localize(datetime.strptime(f'{ds} 17:00:00', '%Y-%m-%d %H:%M:%S'))
                recs.append({
                    'day': ds, 'check_in': ci, 'check_out': co,
                    'worked_hours': 8.0, 'note': 'Tự động chuẩn hóa 8h'
                })
                existing_days.add(ds)

        recs.sort(key=lambda x: x['day'])
    return out_periods


def build_excel(periods, email, start_date, show_hours=False, show_notes=False, filename=None):
    import calendar
    def thin_border():
        s = Side(style='thin', color='B8C4D4')
        return Border(left=s, right=s, top=s, bottom=s)

    wb = openpyxl.Workbook(); wb.remove(wb.active)
    header_fill = PatternFill('solid', fgColor='1F4E79')
    alt_fill = PatternFill('solid', fgColor='DEEAF1')
    note_fill = PatternFill('solid', fgColor='FFF8E1')
    total_fill = PatternFill('solid', fgColor='E9EDF4')
    center = Alignment(horizontal='center', vertical='center')

    hdr = ['STT', 'Ngày', 'Check In', 'Check Out']
    col_widths = [8, 16, 16, 16]
    if show_hours:
        hdr.append('Giờ làm (h)')
        col_widths.append(14)
    if show_notes:
        hdr.append('Ghi chú')
        col_widths.append(44)

    ncols = len(hdr)
    col_letters = [chr(ord('A') + i) for i in range(ncols)]
    merge_end = col_letters[-1]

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
        ws['A1'].font = Font(name='Calibri', bold=True, size=13, color='1F4E79')
        ws['A1'].alignment = center
        ws.row_dimensions[1].height = 26

        ws.merge_cells(f'A2:{merge_end}2')
        ws['A2'] = f'Tháng {m:02d}/{y} ({first_day:02d}/{m:02d}/{y} → {last_day:02d}/{m:02d}/{y})'
        ws['A2'].font = Font(name='Calibri', italic=True, size=10, color='444444')
        ws['A2'].alignment = center
        ws.row_dimensions[2].height = 19

        ws.append([])
        ws.row_dimensions[3].height = 8

        ws.append(hdr)
        ws.row_dimensions[4].height = 24
        for c, h in enumerate(hdr, 1):
            cell = ws.cell(4, c)
            cell.font = Font(name='Calibri', bold=True, size=11, color='FFFFFF')
            cell.fill = header_fill
            cell.alignment = center
            cell.border = thin_border()
        for w, v in zip(col_letters, col_widths):
            ws.column_dimensions[w].width = v

        by_d = defaultdict(list)
        for r in recs: by_d[r['day']].append(r)
        stt = 1; total = 0
        for day in sorted(by_d.keys()):
            for i, r in enumerate(by_d[day]):
                wh = r['worked_hours']; total += wh
                row = [
                    stt if i == 0 else '',
                    r['check_in'].strftime('%d/%m/%Y') if i == 0 else '',
                    r['check_in'].strftime('%H:%M:%S'),
                    r['check_out'].strftime('%H:%M:%S') if r['check_out'] else '—',
                ]
                if show_hours:
                    row.append(round(wh, 2))
                if show_notes:
                    row.append(r.get('note', ''))
                ws.append(row)
                ws.row_dimensions[ws.max_row].height = 20
                for c in range(1, ncols + 1):
                    cell = ws.cell(ws.max_row, c)
                    cell.font = Font(name='Calibri', size=11, color='1A1A1A')
                    cell.border = thin_border()
                    cell.alignment = center
                    if show_notes and r.get('note'):
                        cell.fill = note_fill
                    elif stt % 2 == 0:
                        cell.fill = alt_fill
            stt += 1

        ws.append([])
        ws.row_dimensions[ws.max_row].height = 8

        sum_row = ws.max_row + 1
        ws.row_dimensions[sum_row].height = 24
        if show_hours:
            summary_vals = ['', f'Tổng cộng: {len(by_d)} ngày công', '', '', round(total, 2)]
            if show_notes:
                summary_vals.append('')
            ws.append(summary_vals)
        else:
            ws.merge_cells(f'A{sum_row}:{merge_end}{sum_row}')
            ws.cell(sum_row, 1, f'Tổng cộng: {len(by_d)} ngày công')
        for c in range(1, ncols + 1):
            cell = ws.cell(sum_row, c)
            cell.font = Font(name='Calibri', bold=True, size=11, color='1F4E79')
            cell.fill = total_fill
            cell.border = thin_border()
            cell.alignment = center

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

        # Tự điền lại Email & Ngày bắt đầu từ lần đăng nhập trước (không lưu mật khẩu)
        cfg = load_config()
        if cfg.get('email'):
            self.email_input.setText(cfg['email'])
            self.pw_input.setFocus()
        if cfg.get('start_date'):
            try:
                y, m, d = [int(x) for x in cfg['start_date'].split('-')]
                self.date_input.setDate(QDate(y, m, d))
            except Exception:
                pass

        # Khu vực chọn tháng xuất Excel
        self.export_group = QGroupBox('Tùy chọn & Xuất Excel')
        self.export_layout = QVBoxLayout()
        self.export_layout.setSpacing(8)

        # Hàng chọn tháng (dùng QGridLayout 3 cột cho gọn khi có nhiều tháng)
        self.month_checks_layout = QGridLayout()
        self.month_checks_layout.setSpacing(8)
        self.export_layout.addLayout(self.month_checks_layout)

        # Hàng tùy chọn chuẩn hóa & định dạng (lưới 2 hàng x 3 cột gọn gàng)
        options_grid = QGridLayout()
        options_grid.setSpacing(6)
        self.chk_normalize_8h = QCheckBox('Chuẩn hóa 8h (chỉnh ngày lố/thiếu giờ)')
        self.chk_normalize_8h.setChecked(True)
        self.chk_normalize_8h.stateChanged.connect(self.on_options_changed)
        options_grid.addWidget(self.chk_normalize_8h, 0, 0)

        self.chk_fill_26 = QCheckBox('Bù đủ 26 công/tháng')
        self.chk_fill_26.setChecked(True)
        self.chk_fill_26.stateChanged.connect(self.on_options_changed)
        options_grid.addWidget(self.chk_fill_26, 0, 1)

        self.chk_copy_desktop = QCheckBox('Lưu thêm ra Desktop')
        self.chk_copy_desktop.setChecked(True)
        options_grid.addWidget(self.chk_copy_desktop, 0, 2)

        self.chk_show_notes = QCheckBox('Hiển thị cột Ghi chú')
        self.chk_show_notes.setChecked(False)
        options_grid.addWidget(self.chk_show_notes, 1, 0)

        self.chk_show_hours = QCheckBox('Hiển thị giờ làm')
        self.chk_show_hours.setChecked(False)
        options_grid.addWidget(self.chk_show_hours, 1, 1)
        self.export_layout.addLayout(options_grid)

        # Hàng nút hành động
        export_btn_row = QHBoxLayout()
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

        # Mẹo chỉnh sửa trực tiếp
        self.edit_hint = QLabel('💡 Mẹo: Bấm đúp vào ô Check In, Check Out hoặc Ghi chú trong bảng để sửa nhanh trước khi xuất Excel.')
        self.edit_hint.setStyleSheet('font-size: 11px; color: #5a6a85; padding: 2px 4px;')
        self.edit_hint.setWordWrap(True)
        self.edit_hint.setVisible(False)
        layout.addWidget(self.edit_hint)

        # Tabs
        self.tabs = QTabWidget()
        self.tabs.setUsesScrollButtons(True)
        self.tabs.setVisible(False)
        self.tabs.setMinimumHeight(200)
        layout.addWidget(self.tabs, 1)

        self.result_file = None
        self.result_data = None
        self.raw_periods = {}
        self.display_periods = {}
        self.month_checkboxes = []
        self._updating_table = False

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
        self.raw_periods = clone_periods(self.worker.raw_periods)

        # Lưu email & ngày bắt đầu cho lần mở sau
        email = self.email_input.text().strip()
        qd = self.date_input.date()
        save_config(email, f'{qd.year():04d}-{qd.month():02d}-{qd.day():02d}')

        # Ẩn form đăng nhập, hiện user bar
        self.user_label.setText(f'👤 {email}')
        self.user_bar.setVisible(True)
        self.form_group.setVisible(False)

        self.rebuild_display_periods(preserve_selection=False)

        self.stats_frame.setVisible(True)
        self.edit_hint.setVisible(True)
        self.tabs.setVisible(True)
        self.export_group.setVisible(True)

    def on_options_changed(self):
        if self.raw_periods:
            self.rebuild_display_periods(preserve_selection=True)

    def rebuild_display_periods(self, preserve_selection=True):
        """Áp dụng tùy chọn chuẩn hóa 8h / bù 26 công và render lại bảng xem trước"""
        prev_checked = {cb.pk: cb.isChecked() for cb in self.month_checkboxes} if preserve_selection else {}
        prev_tab_idx = self.tabs.currentIndex() if preserve_selection and self.tabs.count() > 0 else -1

        qd = self.date_input.date()
        start_date = date(qd.year(), qd.month(), qd.day())

        periods = clone_periods(self.raw_periods)
        if self.chk_normalize_8h.isChecked():
            periods = apply_normalize_8h(periods)
        if self.chk_fill_26.isChecked():
            periods = apply_fill_26_days(periods, start_date)
        self.display_periods = periods

        self.tabs.clear()
        for cb in self.month_checkboxes:
            self.month_checks_layout.removeWidget(cb)
            cb.deleteLater()
        self.month_checkboxes = []

        all_days = 0
        all_hours = 0.0
        self._updating_table = True
        try:
            for idx, pk in enumerate(sorted(self.display_periods.keys())):
                recs = self.display_periods[pk]
                y, m = int(pk[:4]), int(pk[5:7])
                label = f'Tháng {m:02d}/{y}'

                by_d = defaultdict(list)
                for r in recs:
                    by_d[r['day']].append(r)

                total_days = len(by_d)
                total_hours = round(sum(r['worked_hours'] for r in recs), 2)
                all_days += total_days
                all_hours += total_hours

                cb = QCheckBox(f"{label} ({total_days}d)")
                cb.setChecked(prev_checked.get(pk, True))
                cb.pk = pk
                self.month_checks_layout.addWidget(cb, idx // 3, idx % 3)
                self.month_checkboxes.append(cb)

                table = QTableWidget()
                table.setColumnCount(6)
                table.setHorizontalHeaderLabels(['STT', 'Ngày', 'Check In', 'Check Out', 'Giờ làm', 'Ghi chú'])
                table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
                table.setAlternatingRowColors(True)
                table.setEditTriggers(QTableWidget.DoubleClicked | QTableWidget.EditKeyPressed)
                table.setSelectionBehavior(QTableWidget.SelectItems)

                flat_refs = []
                row_items = []
                stt = 1
                for day in sorted(by_d.keys()):
                    for i, r in enumerate(by_d[day]):
                        flat_refs.append(r)
                        row_items.append([
                            str(stt) if i == 0 else '',
                            r['check_in'].strftime('%d/%m/%Y') if i == 0 else '',
                            r['check_in'].strftime('%H:%M:%S'),
                            r['check_out'].strftime('%H:%M:%S') if r['check_out'] else '—',
                            str(round(r['worked_hours'], 2)),
                            r.get('note', ''),
                        ])
                    stt += 1

                table.setRowCount(len(row_items))
                for i, vals in enumerate(row_items):
                    note_text = vals[5]
                    for j, val in enumerate(vals):
                        item = QTableWidgetItem(str(val))
                        item.setTextAlignment(Qt.AlignCenter)
                        # Chỉ cho phép sửa trực tiếp Check In (2), Check Out (3), Ghi chú (5)
                        if j not in (2, 3, 5):
                            item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                        if note_text:
                            item.setBackground(QColor('#FFF8E1'))
                        table.setItem(i, j, item)

                table.pk = pk
                table.flat_refs = flat_refs
                table.itemChanged.connect(lambda item, t=table: self.on_table_item_changed(t, item))

                tab_label = f"{label} ({total_days}d / {total_hours}h)"
                self.tabs.addTab(table, tab_label)
        finally:
            self._updating_table = False

        if 0 <= prev_tab_idx < self.tabs.count():
            self.tabs.setCurrentIndex(prev_tab_idx)
        elif self.tabs.count() > 0:
            self.tabs.setCurrentIndex(self.tabs.count() - 1)

        self._update_stat(self.stat_days, all_days)
        self._update_stat(self.stat_hours, f'{round(all_hours, 1)}h')
        self._update_stat(self.stat_cong, f'{all_hours / 8:.1f}')

    def on_table_item_changed(self, table, item):
        if self._updating_table:
            return
        row = item.row()
        col = item.column()
        if row < 0 or row >= len(table.flat_refs):
            return
        rec = table.flat_refs[row]
        text = item.text().strip()

        self._updating_table = True
        try:
            if col == 2:  # Check In
                parsed = self._parse_time_for_day(rec['day'], text)
                if parsed:
                    rec['check_in'] = parsed
                    item.setText(parsed.strftime('%H:%M:%S'))
                else:
                    item.setText(rec['check_in'].strftime('%H:%M:%S'))
            elif col == 3:  # Check Out
                if text in ('', '—', '-'):
                    rec['check_out'] = None
                    item.setText('—')
                else:
                    parsed = self._parse_time_for_day(rec['day'], text)
                    if parsed:
                        rec['check_out'] = parsed
                        item.setText(parsed.strftime('%H:%M:%S'))
                    else:
                        item.setText(rec['check_out'].strftime('%H:%M:%S') if rec['check_out'] else '—')
            elif col == 5:  # Ghi chú
                rec['note'] = text
        finally:
            self._updating_table = False

    def _parse_time_for_day(self, day_str, time_str):
        for fmt in ('%H:%M:%S', '%H:%M'):
            try:
                t = datetime.strptime(time_str, fmt)
                return TZ_VN.localize(datetime.strptime(
                    f"{day_str} {t.hour:02d}:{t.minute:02d}:{t.second:02d}", '%Y-%m-%d %H:%M:%S'))
            except ValueError:
                continue
        return None

    def select_all_months(self):
        all_checked = all(cb.isChecked() for cb in self.month_checkboxes)
        for cb in self.month_checkboxes:
            cb.setChecked(not all_checked)
        self.btn_select_all.setText('Bỏ chọn tất cả' if not all_checked else 'Chọn tất cả')

    def on_export(self):
        if not self.display_periods:
            QMessageBox.warning(self, 'Lỗi', 'Chưa có dữ liệu. Vui lòng tải dữ liệu trước!')
            return

        selected = [cb.pk for cb in self.month_checkboxes if cb.isChecked()]
        if not selected:
            QMessageBox.warning(self, 'Lỗi', 'Vui lòng chọn ít nhất 1 tháng để xuất!')
            return

        try:
            email = self.email_input.text().strip()
            qd = self.date_input.date()
            start_date = date(qd.year(), qd.month(), qd.day())
            show_hours = self.chk_show_hours.isChecked()
            show_notes = self.chk_show_notes.isChecked()

            filtered_periods = {pk: recs for pk, recs in self.display_periods.items() if pk in selected}
            path = build_excel(filtered_periods, email, start_date, show_hours=show_hours, show_notes=show_notes)

            msg = f'Đã xuất {len(selected)} tháng vào file:\n{path}'
            if self.chk_copy_desktop.isChecked():
                desktop = get_desktop_dir()
                if desktop:
                    desktop_path = os.path.join(desktop, os.path.basename(path))
                    try:
                        shutil.copy2(path, desktop_path)
                        msg += f'\n\nĐã lưu thêm bản ra Desktop:\n{desktop_path}'
                    except Exception as ce:
                        msg += f'\n\n(Không thể copy ra Desktop: {ce})'

            self.result_file = path
            self.file_label.setText(f'📂 File: {path}')
            self.btn_open.setVisible(True)
            QMessageBox.information(self, 'Thành công', msg)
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
        self.edit_hint.setVisible(False)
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
        self.display_periods = {}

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
