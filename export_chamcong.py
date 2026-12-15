#!/usr/bin/env python3
import requests
import json
import argparse
from datetime import datetime, date
import pytz
from collections import defaultdict
import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# ================= CẤU HÌNH =================
URL = 'https://vuahethong.net'
DEFAULT_LOGIN = ''
DEFAULT_PASSWORD = ''
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), str(date.today().year))
TZ_VN = pytz.timezone('Asia/Ho_Chi_Minh')
# ============================================

def to_local(dt_str):
    if not dt_str:
        return None
    dt = datetime.fromisoformat(dt_str)
    if dt.tzinfo is None:
        dt = pytz.utc.localize(dt)
    return dt.astimezone(TZ_VN)

def authenticate(login, password):
    print(f"🔄 Đang kết nối tới {URL}...")
    r = requests.post(f'{URL}/api/v1/auth/login',
        headers={'Content-Type': 'application/json'},
        data=json.dumps({"db": "vuahethong", "login": login, "password": password}))

    if r.status_code != 200:
        print(f"❌ Đăng nhập thất bại: {r.status_code} - {r.text}")
        return None

    token = r.json().get('access_token')
    if not token:
        print("❌ Đăng nhập thất bại: Không nhận được token hợp lệ.")
        return None

    print("✅ Đăng nhập thành công!")
    return token

def fetch_attendance(token, start_date):
    print("🔄 Đang tải dữ liệu chấm công từ hệ thống...")
    headers = {'Authorization': f'Bearer {token}'}
    all_records = []

    # Tính số tháng cần query
    today = date.today()
    start = start_date
    current = date(start.year, start.month, 1)

    months = []
    while current <= today:
        months.append(current.strftime('%Y-%m'))
        if current.month == 12:
            current = date(current.year + 1, 1, 1)
        else:
            current = date(current.year, current.month + 1, 1)

    for month in months:
        r = requests.get(f'{URL}/api/v1/mobile/attendance/history',
            headers=headers, params={'month': month, 'limit': 500})
        if r.status_code == 200:
            data = r.json()
            if isinstance(data, list):
                all_records.extend(data)

    cutoff = TZ_VN.localize(datetime(start_date.year, start_date.month, start_date.day))

    by_date = defaultdict(list)
    for r in all_records:
        ci = to_local(r.get('check_in'))
        if ci and ci >= cutoff:
            by_date[ci.strftime('%Y-%m-%d')].append({
                'check_in': ci,
                'check_out': to_local(r.get('check_out')),
                'worked_hours': r.get('worked_hours', 0) or 0,
            })
    return by_date

def clean_data(by_date):
    print("🔧 Đang chuẩn hóa dữ liệu (Tự điền 8h cho ngày quên check-out, bỏ Chủ Nhật)...")
    processed_records = []
    today = date.today()

    for day in sorted(by_date.keys()):
        recs = by_date[day]
        dt_obj = datetime.strptime(day, '%Y-%m-%d')

        # Bỏ qua Chủ Nhật
        if dt_obj.weekday() == 6:
            continue

        is_today = (dt_obj.date() == today)

        valid_recs = []
        for r in recs:
            ci = r['check_in']
            co = r['check_out']
            wh = r['worked_hours']
            # Hợp lệ nếu check_out cùng ngày và 0.05 < wh <= 16h
            if co and co.date() == ci.date() and 0.05 < wh <= 16:
                valid_recs.append(r)

        total_wh = sum(r['worked_hours'] for r in valid_recs)
        if not valid_recs or total_wh > 16:
            if is_today:
                # Hôm nay đang trong ngày làm việc, giữ check-in thực tế
                r_first = sorted(recs, key=lambda x: x['check_in'])[0] if recs else None
                ci = r_first['check_in'] if r_first else TZ_VN.localize(datetime.strptime(f"{day} 08:00:00", '%Y-%m-%d %H:%M:%S'))
                processed_records.append({
                    'day': day,
                    'check_in': ci,
                    'check_out': None,
                    'worked_hours': 0.0,
                    'note': 'Đang làm việc'
                })
            else:
                # Ngày lỗi (Quên check-out hoặc bấm nhầm) -> Gán 8h chuẩn
                ci = TZ_VN.localize(datetime.strptime(f"{day} 08:00:00", '%Y-%m-%d %H:%M:%S'))
                co = TZ_VN.localize(datetime.strptime(f"{day} 17:00:00", '%Y-%m-%d %H:%M:%S'))

                processed_records.append({
                    'day': day,
                    'check_in': ci,
                    'check_out': co,
                    'worked_hours': 8.0,
                    'note': 'Tự động chuẩn hóa 8h'
                })
        else:
            # Sắp xếp các ca theo thời gian check-in tăng dần (ca sáng trước, ca chiều sau)
            valid_recs.sort(key=lambda x: x['check_in'])
            for r in valid_recs:
                processed_records.append({
                    'day': day,
                    'check_in': r['check_in'],
                    'check_out': r['check_out'],
                    'worked_hours': r['worked_hours'],
                    'note': ''
                })
    return processed_records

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
            ci = TZ_VN.localize(datetime.strptime(f"{ds} 08:00:00", '%Y-%m-%d %H:%M:%S'))
            co = TZ_VN.localize(datetime.strptime(f"{ds} 17:00:00", '%Y-%m-%d %H:%M:%S'))
            added.append({'day': ds, 'check_in': ci, 'check_out': co,
                          'worked_hours': 8.0, 'note': note})
        cur += timedelta(days=1)

    records.extend(added)
    records.sort(key=lambda x: x['day'])
    return records

def create_sheet(wb, title, records, title_desc, user_email):
    ws = wb.create_sheet(title)

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    alt_fill = PatternFill("solid", fgColor="DEEAF1")
    thin = Side(style='thin', color="AAAAAA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal='center', vertical='center')

    ws.merge_cells('A1:F1')
    ws['A1'] = f'BẢNG CÔNG — {user_email}'
    ws['A1'].font = Font(bold=True, size=13, color="1F4E79")
    ws['A1'].alignment = center

    ws.merge_cells('A2:F2')
    ws['A2'] = title_desc
    ws['A2'].font = Font(italic=True, size=10, color="444444")
    ws['A2'].alignment = center

    ws.append([])
    headers_row = ['STT', 'Ngày', 'Check In', 'Check Out', 'Giờ làm (h)', 'Ghi chú']
    ws.append(headers_row)

    hrow = ws.max_row
    for col, h in enumerate(headers_row, 1):
        cell = ws.cell(hrow, col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 15
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 25

    by_date_clean = defaultdict(list)
    for r in records:
        by_date_clean[r['day']].append(r)

    stt = 1
    total_hours = 0
    for day in sorted(by_date_clean.keys()):
        recs = by_date_clean[day]
        for i, r in enumerate(recs):
            ci_str = r['check_in'].strftime('%H:%M:%S')
            co_str = r['check_out'].strftime('%H:%M:%S') if r['check_out'] else '—'
            wh = r['worked_hours']
            total_hours += wh

            row_data = [
                stt if i == 0 else '',
                r['check_in'].strftime('%d/%m/%Y') if i == 0 else '',
                ci_str,
                co_str,
                round(wh, 2),
                r['note']
            ]
            ws.append(row_data)

            for col in range(1, 7):
                cell = ws.cell(ws.max_row, col)
                cell.border = border
                cell.alignment = center
                if stt % 2 == 0:
                    cell.fill = alt_fill
        stt += 1

    ws.append([])
    ws.append(['', f'Tổng: {len(by_date_clean)} ngày', '', '', round(total_hours, 2), ''])
    for col in range(1, 7):
        cell = ws.cell(ws.max_row, col)
        cell.font = Font(bold=True, color="1F4E79")
        cell.border = border
        cell.alignment = center

def split_periods(records, start_date):
    """Chia records theo tháng dương lịch (VD: Tháng 7, Tháng 8)"""
    periods = defaultdict(list)

    for r in records:
        ci_date = r['check_in'].date()
        period_key = f"{ci_date.year}-{ci_date.month:02d}"
        periods[period_key].append(r)

    return periods

def export_to_excel(periods, email, start_date):
    import calendar
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    for p_key in sorted(periods.keys()):
        p_records = periods[p_key]
        if not p_records:
            continue

        y, m = int(p_key[:4]), int(p_key[5:7])
        last_day = calendar.monthrange(y, m)[1]

        if y == start_date.year and m == start_date.month:
            first_day = start_date.day
        else:
            first_day = 1

        lm = m + 1; ly = y
        if lm > 12: lm = 1; ly += 1

        title = f"Thang {m:02d}.{y}"
        desc = f"Tháng {m:02d}/{y} ({first_day:02d}/{m:02d}/{y} → {last_day:02d}/{m:02d}/{y})"

        create_sheet(wb, title, p_records, desc, email)

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    out_path = os.path.join(OUTPUT_DIR, f'bang_cong_chuan_{timestamp}.xlsx')
    wb.save(out_path)
    print(f"\n🎉 HOÀN TẤT! Đã xuất Excel chuẩn hoá tại:\n   👉 {out_path}")


def main():
    parser = argparse.ArgumentParser(description="Tool tự động lấy và làm sạch bảng công Odoo 360")
    parser.add_argument('-e', '--email', default=DEFAULT_LOGIN, help='Email đăng nhập Odoo')
    parser.add_argument('-p', '--password', default=DEFAULT_PASSWORD, help='Mật khẩu')
    parser.add_argument('-s', '--start', default='2026-07-20', help='Ngày bắt đầu tính công (YYYY-MM-DD)')

    args = parser.parse_args()

    try:
        start_date = datetime.strptime(args.start, '%Y-%m-%d').date()
    except ValueError:
        print("❌ Lỗi: Định dạng ngày bắt đầu phải là YYYY-MM-DD (VD: 2026-07-20)")
        return

    print(f"\n====== 360 ORG - TOOL XUẤT BẢNG CÔNG ======")
    print(f"👤 Tài khoản: {args.email}")
    print(f"📅 Bắt đầu từ: {start_date.strftime('%d/%m/%Y')}")
    print("===========================================\n")

    token = authenticate(args.email, args.password)
    if not token:
        return

    raw_data = fetch_attendance(token, start_date)
    if not raw_data:
        print("❌ Không tìm thấy dữ liệu chấm công nào!")
        return

    clean_records = clean_data(raw_data)
    clean_records = fill_missing_workdays(clean_records, start_date, date.today())

    periods = split_periods(clean_records, start_date)

    export_to_excel(periods, args.email, start_date)

if __name__ == '__main__':
    main()
