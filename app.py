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
    QCheckBox, QSizePolicy, QGridLayout, QStackedWidget, QProxyStyle, QStyle
)
from PyQt5.QtCore import Qt, QDate, QThread, pyqtSignal, QUrl, QSize, QByteArray, QRectF
from PyQt5.QtGui import QFont, QColor, QIcon, QDesktopServices, QPixmap, QPainter, QPen, QPainterPath
from PyQt5.QtSvg import QSvgRenderer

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

# ─── SVG Icon Helper (Lucide-style 16px, stroke 1.5) ──────────────────────────
ICONS = {
    'download': '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>',
    'folder': '<path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/>',
    'logout': '<path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/>',
    'refresh': '<polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/>',
}


def make_svg_icon(name, color='#4B5563', size=16):
    body = ICONS.get(name, '')
    svg = (
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" '
        f'viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="1.75" '
        f'stroke-linecap="round" stroke-linejoin="round">{body}</svg>'
    )
    renderer = QSvgRenderer(QByteArray(svg.encode('utf-8')))
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    renderer.render(painter)
    painter.end()
    return QIcon(pixmap)


class CrispControlStyle(QProxyStyle):
    """Vẽ dấu tick vector sắc nét cho checkbox và mũi tên gọn cho DateEdit"""
    def drawPrimitive(self, element, option, painter, widget=None):
        if element == QStyle.PE_IndicatorCheckBox:
            r = option.rect.adjusted(1, 1, -1, -1)
            checked = bool(option.state & QStyle.State_On)
            hovered = bool(option.state & QStyle.State_MouseOver)
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing)
            if checked:
                painter.setBrush(QColor('#1E3A5F'))
                painter.setPen(QPen(QColor('#1E3A5F'), 1))
            else:
                painter.setBrush(QColor('#FFFFFF'))
                painter.setPen(QPen(QColor('#1E3A5F' if hovered else '#CBD5E1'), 1.2))
            painter.drawRoundedRect(QRectF(r), 4.0, 4.0)
            if checked:
                pen = QPen(QColor('#FFFFFF'), 1.8, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
                painter.setPen(pen)
                path = QPainterPath()
                path.moveTo(r.left() + r.width() * 0.24, r.top() + r.height() * 0.52)
                path.lineTo(r.left() + r.width() * 0.43, r.top() + r.height() * 0.72)
                path.lineTo(r.left() + r.width() * 0.77, r.top() + r.height() * 0.30)
                painter.drawPath(path)
            painter.restore()
            return
        if element == QStyle.PE_IndicatorArrowDown:
            r = option.rect
            cx, cy = r.center().x(), r.center().y()
            painter.save()
            painter.setRenderHint(QPainter.Antialiasing)
            painter.setPen(QPen(QColor('#6B7280'), 1.6, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            path = QPainterPath()
            path.moveTo(cx - 4, cy - 2)
            path.lineTo(cx, cy + 2)
            path.lineTo(cx + 4, cy - 2)
            painter.drawPath(path)
            painter.restore()
            return
        super().drawPrimitive(element, option, painter, widget)


# ─── Main Window ──────────────────────────────────────────────────────────────
STYLE = """
QMainWindow, QWidget#rootWidget {
    background: #F6F7F9;
    color: #111827;
    font-family: "Segoe UI", "Inter", sans-serif;
    font-size: 13px;
}

/* Cards & Surfaces */
QFrame#card, QFrame#loginCard, QFrame#statCard {
    background: #FFFFFF;
    border: 1px solid #E2E6EC;
    border-radius: 12px;
}
QFrame#fileBar {
    background: #FFFFFF;
    border: 1px solid #E2E6EC;
    border-radius: 8px;
}
QFrame#topBar {
    background: transparent;
    border: none;
}
QFrame#divider {
    background: #E5E7EB;
    max-height: 1px;
    min-height: 1px;
}

/* Typography */
QLabel#brandTitle {
    font-size: 16px;
    font-weight: 600;
    color: #111827;
}
QLabel#brandSub {
    font-size: 13px;
    font-weight: 400;
    color: #6B7280;
}
QLabel#loginHeading {
    font-size: 20px;
    font-weight: 600;
    color: #111827;
}
QLabel#loginSub {
    font-size: 13px;
    color: #6B7280;
}
QLabel#fieldLabel {
    font-size: 12px;
    font-weight: 500;
    color: #374151;
}
QLabel#sectionLabel {
    font-size: 12px;
    font-weight: 500;
    color: #6B7280;
}
QLabel#userEmail {
    font-size: 13px;
    font-weight: 500;
    color: #374151;
}
QLabel#statusDot {
    background: #16A34A;
    border-radius: 3px;
    min-width: 6px;
    max-width: 6px;
    min-height: 6px;
    max-height: 6px;
}
QLabel#statValue {
    font-family: "Consolas", "Segoe UI", monospace;
    font-size: 22px;
    font-weight: 600;
    color: #111827;
}
QLabel#statValueAccent {
    font-family: "Consolas", "Segoe UI", monospace;
    font-size: 22px;
    font-weight: 600;
    color: #1E3A5F;
}
QLabel#statLabel {
    font-size: 12px;
    font-weight: 400;
    color: #6B7280;
}
QLabel#filePath {
    font-family: "Consolas", "Segoe UI", monospace;
    font-size: 12px;
    color: #4B5563;
}
QLabel#editHint {
    font-size: 12px;
    color: #6B7280;
}

/* Inputs */
QLineEdit, QDateEdit {
    background: #FFFFFF;
    color: #111827;
    border: 1px solid #D1D5DB;
    border-radius: 8px;
    padding: 0 12px;
    min-height: 36px;
    font-size: 13px;
}
QLineEdit:hover, QDateEdit:hover {
    border-color: #9CA3AF;
}
QLineEdit:focus, QDateEdit:focus {
    border: 1.5px solid #1E3A5F;
    background: #FFFFFF;
}
QDateEdit::drop-down {
    border: none;
    width: 28px;
}

/* Buttons */
QPushButton#btnPrimary {
    background: #1E3A5F;
    color: #FFFFFF;
    font-weight: 500;
    font-size: 13px;
    padding: 0 16px;
    min-height: 36px;
    border-radius: 8px;
    border: none;
}
QPushButton#btnPrimary:hover {
    background: #162D4A;
}
QPushButton#btnPrimary:pressed {
    background: #102238;
}
QPushButton#btnPrimary:disabled {
    background: #94A3B8;
}

QPushButton#btnSecondary {
    background: #FFFFFF;
    color: #374151;
    font-weight: 500;
    font-size: 13px;
    padding: 0 12px;
    min-height: 36px;
    border-radius: 8px;
    border: 1px solid #D1D5DB;
}
QPushButton#btnSecondary:hover {
    background: #F9FAFB;
    border-color: #9CA3AF;
    color: #111827;
}
QPushButton#btnSecondary:pressed {
    background: #F3F4F6;
}

QPushButton#btnGhost {
    background: transparent;
    color: #6B7280;
    font-weight: 500;
    font-size: 12px;
    padding: 0 10px;
    min-height: 32px;
    border-radius: 6px;
    border: 1px solid transparent;
}
QPushButton#btnGhost:hover {
    background: #FEF2F2;
    color: #DC2626;
    border-color: #FECACA;
}

/* Checkboxes */
QCheckBox {
    spacing: 8px;
    color: #374151;
    font-size: 13px;
}

/* Tabs */
QTabWidget::pane {
    border: 1px solid #E2E6EC;
    border-radius: 0 8px 8px 8px;
    background: #FFFFFF;
    top: -1px;
}
QTabBar::tab {
    background: #F1F3F6;
    color: #4B5563;
    padding: 8px 14px;
    min-width: 88px;
    border: 1px solid #E2E6EC;
    border-bottom: none;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    margin-right: 4px;
    font-size: 13px;
    font-weight: 500;
}
QTabBar::tab:hover:!selected {
    background: #E8ECF1;
    color: #111827;
}
QTabBar::tab:selected {
    background: #FFFFFF;
    color: #1E3A5F;
    font-weight: 600;
    border-bottom: 1px solid #FFFFFF;
}

/* Table */
QTableWidget {
    background: #FFFFFF;
    alternate-background-color: #FAFBFD;
    gridline-color: #EDF0F4;
    border: none;
    font-size: 13px;
    color: #111827;
    selection-background-color: #EBF2FA;
    selection-color: #1E3A5F;
    outline: 0;
}
QTableWidget::item {
    padding: 0 8px;
    border: none;
}
QTableWidget::item:focus {
    background: #EBF2FA;
    color: #111827;
}
QHeaderView::section {
    background: #F8F9FB;
    color: #4B5563;
    font-weight: 600;
    font-size: 12px;
    padding: 8px 8px;
    border: none;
    border-bottom: 1px solid #E2E6EC;
}

/* Scrollbar */
QScrollBar:vertical {
    background: transparent;
    width: 8px;
    margin: 4px 2px;
}
QScrollBar::handle:vertical {
    background: #CBD5E1;
    border-radius: 4px;
    min-height: 24px;
}
QScrollBar::handle:vertical:hover {
    background: #94A3B8;
}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
    height: 0;
}
"""


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('360 ORG — Bảng Chấm Công')
        self.setMinimumSize(760, 560)
        self.resize(960, 700)
        self.worker = None

        self.result_file = None
        self.result_data = None
        self.raw_periods = {}
        self.display_periods = {}
        self.month_checkboxes = []
        self._updating_table = False

        root = QWidget()
        root.setObjectName('rootWidget')
        self.setCentralWidget(root)
        root_layout = QVBoxLayout(root)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        self.stack = QStackedWidget()
        root_layout.addWidget(self.stack)

        self._build_login_page()
        self._build_dashboard_page()
        self.stack.setCurrentIndex(0)

        # Giữ tương thích thuộc tính cũ
        self.form_group = self.login_page

    def _build_login_page(self):
        self.login_page = QWidget()
        outer = QVBoxLayout(self.login_page)
        outer.setContentsMargins(24, 24, 24, 24)
        outer.addStretch(2)

        center_row = QHBoxLayout()
        center_row.addStretch(1)

        card = QFrame()
        card.setObjectName('loginCard')
        card.setFixedWidth(440)
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(28, 28, 28, 28)
        card_layout.setSpacing(16)

        # Header
        hdr_box = QVBoxLayout()
        hdr_box.setSpacing(4)
        kicker = QLabel('360 ORG')
        kicker.setStyleSheet('font-size: 12px; font-weight: 600; color: #1E3A5F;')
        heading = QLabel('Bảng chấm công')
        heading.setObjectName('loginHeading')
        sub = QLabel('Đăng nhập tài khoản Odoo tại vuahethong.net')
        sub.setObjectName('loginSub')
        hdr_box.addWidget(kicker)
        hdr_box.addWidget(heading)
        hdr_box.addWidget(sub)
        card_layout.addLayout(hdr_box)

        div = QFrame()
        div.setObjectName('divider')
        card_layout.addWidget(div)

        # Form fields
        fields = QVBoxLayout()
        fields.setSpacing(12)

        email_box = QVBoxLayout()
        email_box.setSpacing(4)
        lbl_email = QLabel('Email')
        lbl_email.setObjectName('fieldLabel')
        self.email_input = QLineEdit()
        self.email_input.setPlaceholderText('ten@360.org.vn')
        email_box.addWidget(lbl_email)
        email_box.addWidget(self.email_input)
        fields.addLayout(email_box)

        pw_box = QVBoxLayout()
        pw_box.setSpacing(4)
        lbl_pw = QLabel('Mật khẩu')
        lbl_pw.setObjectName('fieldLabel')
        self.pw_input = QLineEdit()
        self.pw_input.setPlaceholderText('Nhập mật khẩu')
        self.pw_input.setEchoMode(QLineEdit.Password)
        self.pw_input.returnPressed.connect(self.on_fetch)
        pw_box.addWidget(lbl_pw)
        pw_box.addWidget(self.pw_input)
        fields.addLayout(pw_box)

        date_box = QVBoxLayout()
        date_box.setSpacing(4)
        lbl_date = QLabel('Ngày bắt đầu lấy công')
        lbl_date.setObjectName('fieldLabel')
        self.date_input = QDateEdit()
        self.date_input.setCalendarPopup(True)
        self.date_input.setDate(QDate(2026, 7, 20))
        self.date_input.setDisplayFormat('dd/MM/yyyy')
        date_box.addWidget(lbl_date)
        date_box.addWidget(self.date_input)
        fields.addLayout(date_box)

        card_layout.addLayout(fields)

        self.btn_fetch = QPushButton(' Tải dữ liệu chấm công')
        self.btn_fetch.setObjectName('btnPrimary')
        self.btn_fetch.setIcon(make_svg_icon('refresh', '#FFFFFF', 15))
        self.btn_fetch.setIconSize(QSize(15, 15))
        self.btn_fetch.setCursor(Qt.PointingHandCursor)
        self.btn_fetch.clicked.connect(self.on_fetch)
        card_layout.addWidget(self.btn_fetch)

        center_row.addWidget(card)
        center_row.addStretch(1)
        outer.addLayout(center_row)
        outer.addStretch(3)

        self.stack.addWidget(self.login_page)

        # Tự điền lại Email & Ngày bắt đầu từ lần đăng nhập trước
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

    def _build_dashboard_page(self):
        self.dashboard_page = QWidget()
        layout = QVBoxLayout(self.dashboard_page)
        layout.setContentsMargins(24, 16, 24, 20)
        layout.setSpacing(12)

        # ── Top Bar (Wordmark left, User + Logout right) ──
        self.user_bar = QFrame()
        self.user_bar.setObjectName('topBar')
        top_layout = QHBoxLayout(self.user_bar)
        top_layout.setContentsMargins(0, 0, 0, 4)
        top_layout.setSpacing(8)

        brand_title = QLabel('360 ORG')
        brand_title.setObjectName('brandTitle')
        brand_sep = QLabel('·')
        brand_sep.setObjectName('brandSub')
        brand_sub = QLabel('Bảng chấm công')
        brand_sub.setObjectName('brandSub')
        top_layout.addWidget(brand_title)
        top_layout.addWidget(brand_sep)
        top_layout.addWidget(brand_sub)
        top_layout.addStretch(1)

        dot = QLabel()
        dot.setObjectName('statusDot')
        self.user_label = QLabel('')
        self.user_label.setObjectName('userEmail')
        self.btn_logout = QPushButton(' Đăng xuất')
        self.btn_logout.setObjectName('btnGhost')
        self.btn_logout.setIcon(make_svg_icon('logout', '#6B7280', 14))
        self.btn_logout.setIconSize(QSize(14, 14))
        self.btn_logout.setCursor(Qt.PointingHandCursor)
        self.btn_logout.clicked.connect(self.on_logout)

        top_layout.addWidget(dot)
        top_layout.addWidget(self.user_label)
        top_layout.addSpacing(8)
        top_layout.addWidget(self.btn_logout)
        layout.addWidget(self.user_bar)

        # ── Stats Strip (3 clean hairline cards) ──
        self.stats_frame = QFrame()
        stats_grid = QHBoxLayout(self.stats_frame)
        stats_grid.setContentsMargins(0, 0, 0, 0)
        stats_grid.setSpacing(12)
        self.stat_days = self._make_stat_widget('0', 'Ngày làm việc', accent=True)
        self.stat_hours = self._make_stat_widget('0.0 h', 'Tổng giờ công', accent=False)
        self.stat_cong = self._make_stat_widget('0.0', 'Công quy đổi (8h)', accent=False)
        stats_grid.addWidget(self.stat_days, 1)
        stats_grid.addWidget(self.stat_hours, 1)
        stats_grid.addWidget(self.stat_cong, 1)
        layout.addWidget(self.stats_frame)

        # ── Export & Options Card ──
        self.export_group = QFrame()
        self.export_group.setObjectName('card')
        export_layout = QVBoxLayout(self.export_group)
        export_layout.setContentsMargins(16, 12, 16, 12)
        export_layout.setSpacing(12)

        # Hàng 1: Kỳ công + Nút hành động
        months_row = QHBoxLayout()
        months_row.setSpacing(12)

        months_left = QVBoxLayout()
        months_left.setSpacing(6)
        lbl_months = QLabel('Kỳ công xuất Excel')
        lbl_months.setObjectName('sectionLabel')
        months_left.addWidget(lbl_months)

        self.month_checks_layout = QGridLayout()
        self.month_checks_layout.setHorizontalSpacing(16)
        self.month_checks_layout.setVerticalSpacing(6)
        months_left.addLayout(self.month_checks_layout)
        months_row.addLayout(months_left, 1)

        btn_col = QHBoxLayout()
        btn_col.setSpacing(8)
        self.btn_select_all = QPushButton('Bỏ chọn tất cả')
        self.btn_select_all.setObjectName('btnSecondary')
        self.btn_select_all.setCursor(Qt.PointingHandCursor)
        self.btn_select_all.clicked.connect(self.select_all_months)
        self.btn_export = QPushButton(' Xuất Excel')
        self.btn_export.setObjectName('btnPrimary')
        self.btn_export.setIcon(make_svg_icon('download', '#FFFFFF', 15))
        self.btn_export.setIconSize(QSize(15, 15))
        self.btn_export.setCursor(Qt.PointingHandCursor)
        self.btn_export.clicked.connect(self.on_export)
        btn_col.addWidget(self.btn_select_all)
        btn_col.addWidget(self.btn_export)
        months_row.addLayout(btn_col)
        export_layout.addLayout(months_row)

        div = QFrame()
        div.setObjectName('divider')
        export_layout.addWidget(div)

        # Hàng 2: Tùy chọn xử lý & cột hiển thị
        options_row = QHBoxLayout()
        options_row.setSpacing(16)

        self.chk_normalize_8h = QCheckBox('Chuẩn hóa 8h/ngày')
        self.chk_normalize_8h.setToolTip('Tự đưa ngày quên check-out, check-in bất thường hoặc thiếu giờ về chuẩn 8h công')
        self.chk_normalize_8h.setChecked(True)
        self.chk_normalize_8h.stateChanged.connect(self.on_options_changed)
        options_row.addWidget(self.chk_normalize_8h)

        self.chk_fill_26 = QCheckBox('Bù đủ 26 công')
        self.chk_fill_26.setToolTip('Tự bù thêm 1 ngày công cho tháng đủ tháng có 5 Chủ Nhật')
        self.chk_fill_26.setChecked(True)
        self.chk_fill_26.stateChanged.connect(self.on_options_changed)
        options_row.addWidget(self.chk_fill_26)

        self.chk_copy_desktop = QCheckBox('Lưu thêm ra Desktop')
        self.chk_copy_desktop.setChecked(True)
        options_row.addWidget(self.chk_copy_desktop)

        self.chk_show_notes = QCheckBox('Cột Ghi chú')
        self.chk_show_notes.setChecked(False)
        options_row.addWidget(self.chk_show_notes)

        self.chk_show_hours = QCheckBox('Cột Giờ làm')
        self.chk_show_hours.setChecked(False)
        options_row.addWidget(self.chk_show_hours)

        options_row.addStretch(1)
        export_layout.addLayout(options_row)
        layout.addWidget(self.export_group)

        # ── Exported File Bar (ẩn hoàn toàn khi chưa xuất) ──
        self.file_bar = QFrame()
        self.file_bar.setObjectName('fileBar')
        file_layout = QHBoxLayout(self.file_bar)
        file_layout.setContentsMargins(12, 6, 8, 6)
        file_layout.setSpacing(12)
        self.file_label = QLabel('')
        self.file_label.setObjectName('filePath')
        self.file_label.setWordWrap(False)
        file_layout.addWidget(self.file_label, 1)
        self.btn_open = QPushButton(' Mở file')
        self.btn_open.setObjectName('btnSecondary')
        self.btn_open.setIcon(make_svg_icon('folder', '#374151', 14))
        self.btn_open.setIconSize(QSize(14, 14))
        self.btn_open.setCursor(Qt.PointingHandCursor)
        self.btn_open.clicked.connect(self.open_file)
        file_layout.addWidget(self.btn_open)
        self.file_bar.setVisible(False)
        layout.addWidget(self.file_bar)

        # ── Table Header Row (Hint) ──
        self.edit_hint = QLabel('Bấm đúp ô Check In, Check Out hoặc Ghi chú để sửa trực tiếp trước khi xuất')
        self.edit_hint.setObjectName('editHint')
        layout.addWidget(self.edit_hint)

        # ── Attendance Tabs & Tables (Main Moment) ──
        self.tabs = QTabWidget()
        self.tabs.setUsesScrollButtons(True)
        self.tabs.tabBar().setExpanding(False)
        self.tabs.tabBar().setElideMode(Qt.ElideNone)
        self.tabs.setMinimumHeight(260)
        layout.addWidget(self.tabs, 1)

        self.stack.addWidget(self.dashboard_page)

    def _make_stat_widget(self, val, label, accent=False):
        w = QFrame()
        w.setObjectName('statCard')
        w.setFixedHeight(76)
        vl = QVBoxLayout(w)
        vl.setContentsMargins(16, 12, 16, 12)
        vl.setSpacing(4)
        l = QLabel(label)
        l.setObjectName('statLabel')
        v = QLabel(val)
        v.setObjectName('statValueAccent' if accent else 'statValue')
        vl.addWidget(l)
        vl.addWidget(v)
        return w

    def _update_stat(self, widget, val):
        labels = widget.findChildren(QLabel)
        if len(labels) >= 2:
            labels[1].setText(str(val))

    def on_fetch(self):
        email = self.email_input.text().strip()
        pw = self.pw_input.text()
        qd = self.date_input.date()
        start_date = date(qd.year(), qd.month(), qd.day())

        if not email or not pw:
            QMessageBox.warning(self, 'Thiếu thông tin', 'Vui lòng nhập đầy đủ email và mật khẩu')
            return

        self.btn_fetch.setEnabled(False)
        self.btn_fetch.setText(' Đang tải dữ liệu...')

        self.worker = FetchWorker(email, pw, start_date)
        self.worker.finished.connect(self.on_result)
        self.worker.error.connect(self.on_error)
        self.worker.start()

    def on_result(self, result):
        self.btn_fetch.setEnabled(True)
        self.btn_fetch.setText(' Tải dữ liệu chấm công')
        self.result_data = result
        self.raw_periods = clone_periods(self.worker.raw_periods)

        email = self.email_input.text().strip()
        qd = self.date_input.date()
        save_config(email, f'{qd.year():04d}-{qd.month():02d}-{qd.day():02d}')

        self.user_label.setText(email)
        self.rebuild_display_periods(preserve_selection=False)
        self.stack.setCurrentIndex(1)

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
        mono_font = QFont('Consolas', 10)
        self._updating_table = True
        try:
            for idx, pk in enumerate(sorted(self.display_periods.keys())):
                recs = self.display_periods[pk]
                y, m = int(pk[:4]), int(pk[5:7])
                short_tag = f'T{m:02d}/{y}'

                by_d = defaultdict(list)
                for r in recs:
                    by_d[r['day']].append(r)

                total_days = len(by_d)
                total_hours = round(sum(r['worked_hours'] for r in recs), 1)
                all_days += total_days
                all_hours += total_hours

                cb = QCheckBox(f"{short_tag} ({total_days}d)")
                cb.setChecked(prev_checked.get(pk, True))
                cb.pk = pk
                self.month_checks_layout.addWidget(cb, idx // 4, idx % 4)
                self.month_checkboxes.append(cb)

                table = QTableWidget()
                table.setColumnCount(6)
                table.setHorizontalHeaderLabels(['STT', 'Ngày', 'Check In', 'Check Out', 'Giờ làm', 'Ghi chú'])
                table.verticalHeader().setVisible(False)
                table.verticalHeader().setDefaultSectionSize(34)
                table.setAlternatingRowColors(True)
                table.setShowGrid(True)
                table.setEditTriggers(QTableWidget.DoubleClicked | QTableWidget.EditKeyPressed)
                table.setSelectionBehavior(QTableWidget.SelectRows)

                hdr = table.horizontalHeader()
                hdr.setHighlightSections(False)
                hdr.setSectionResizeMode(0, QHeaderView.Fixed)
                hdr.setSectionResizeMode(1, QHeaderView.Fixed)
                hdr.setSectionResizeMode(2, QHeaderView.Fixed)
                hdr.setSectionResizeMode(3, QHeaderView.Fixed)
                hdr.setSectionResizeMode(4, QHeaderView.Fixed)
                hdr.setSectionResizeMode(5, QHeaderView.Stretch)
                table.setColumnWidth(0, 56)
                table.setColumnWidth(1, 116)
                table.setColumnWidth(2, 108)
                table.setColumnWidth(3, 108)
                table.setColumnWidth(4, 84)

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
                            f"{r['worked_hours']:.1f}",
                            r.get('note', ''),
                        ])
                    stt += 1

                table.setRowCount(len(row_items))
                for i, vals in enumerate(row_items):
                    note_text = vals[5]
                    is_holiday = note_text.startswith('Nghỉ lễ')
                    for j, val in enumerate(vals):
                        item = QTableWidgetItem(str(val))
                        if j == 5:
                            item.setTextAlignment(Qt.AlignVCenter | Qt.AlignLeft)
                        else:
                            item.setTextAlignment(Qt.AlignCenter)
                        if j in (0, 1, 2, 3, 4):
                            item.setFont(mono_font)
                        if j not in (2, 3, 5):
                            item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                        if is_holiday:
                            item.setBackground(QColor('#FEFCE8'))
                            if j == 5:
                                item.setForeground(QColor('#854D0E'))
                        elif note_text and j == 5:
                            item.setForeground(QColor('#6B7280'))
                        table.setItem(i, j, item)

                table.pk = pk
                table.flat_refs = flat_refs
                table.itemChanged.connect(lambda item, t=table: self.on_table_item_changed(t, item))

                self.tabs.addTab(table, short_tag)
        finally:
            self._updating_table = False

        if 0 <= prev_tab_idx < self.tabs.count():
            self.tabs.setCurrentIndex(prev_tab_idx)
        elif self.tabs.count() > 0:
            self.tabs.setCurrentIndex(self.tabs.count() - 1)

        self._update_stat(self.stat_days, f'{all_days} ngày')
        self._update_stat(self.stat_hours, f'{all_hours:.1f} h')
        self._update_stat(self.stat_cong, f'{all_hours / 8:.1f}')

        all_checked = all(cb.isChecked() for cb in self.month_checkboxes) if self.month_checkboxes else True
        self.btn_select_all.setText('Bỏ chọn tất cả' if all_checked else 'Chọn tất cả')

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
            if col == 2:
                parsed = self._parse_time_for_day(rec['day'], text)
                if parsed:
                    rec['check_in'] = parsed
                    item.setText(parsed.strftime('%H:%M:%S'))
                else:
                    item.setText(rec['check_in'].strftime('%H:%M:%S'))
            elif col == 3:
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
            elif col == 5:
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
            QMessageBox.warning(self, 'Chưa có dữ liệu', 'Vui lòng tải dữ liệu trước khi xuất')
            return

        selected = [cb.pk for cb in self.month_checkboxes if cb.isChecked()]
        if not selected:
            QMessageBox.warning(self, 'Chưa chọn kỳ công', 'Vui lòng chọn ít nhất 1 tháng để xuất')
            return

        try:
            email = self.email_input.text().strip()
            qd = self.date_input.date()
            start_date = date(qd.year(), qd.month(), qd.day())
            show_hours = self.chk_show_hours.isChecked()
            show_notes = self.chk_show_notes.isChecked()

            filtered_periods = {pk: recs for pk, recs in self.display_periods.items() if pk in selected}
            path = build_excel(filtered_periods, email, start_date, show_hours=show_hours, show_notes=show_notes)

            msg = f'Đã xuất {len(selected)} tháng vào:\n{path}'
            if self.chk_copy_desktop.isChecked():
                desktop = get_desktop_dir()
                if desktop:
                    desktop_path = os.path.join(desktop, os.path.basename(path))
                    try:
                        shutil.copy2(path, desktop_path)
                        msg += f'\n\nBản sao trên Desktop:\n{desktop_path}'
                    except Exception as ce:
                        msg += f'\n\nKhông thể lưu ra Desktop: {ce}'

            self.result_file = path
            self.file_label.setText(path)
            self.file_bar.setVisible(True)
            QMessageBox.information(self, 'Xuất Excel thành công', msg)
        except Exception as e:
            QMessageBox.critical(self, 'Lỗi xuất Excel', str(e))

    def on_error(self, msg):
        self.btn_fetch.setEnabled(True)
        self.btn_fetch.setText(' Tải dữ liệu chấm công')
        QMessageBox.critical(self, 'Không thể tải dữ liệu', msg)

    def on_logout(self):
        self.file_label.setText('')
        self.file_bar.setVisible(False)
        self.tabs.clear()
        for cb in self.month_checkboxes:
            self.month_checks_layout.removeWidget(cb)
            cb.deleteLater()
        self.month_checkboxes = []

        self.result_file = None
        self.result_data = None
        self.raw_periods = {}
        self.display_periods = {}

        self.stack.setCurrentIndex(0)
        self.pw_input.clear()
        self.pw_input.setFocus()

    def open_file(self):
        if self.result_file and os.path.exists(self.result_file):
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.result_file))


if __name__ == '__main__':
    app = QApplication(sys.argv)
    app.setStyle(CrispControlStyle(app.style()))
    app.setStyleSheet(STYLE)
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())
