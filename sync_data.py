# -*- coding: utf-8 -*-
"""
FUNiX Way - Google Sheets Realtime Synchronization Script
Author: Agent CCO FX
Syncs all 4 menus + P1 report + OLAP Fact/Dimension data bundle according to FUNiX Way rules:
- Menu 1: Lead (Col K == 'FUNiX Way'), Doanh thu (Col R == 'FUNiX Way'), Sales & Rooms (Category Col G & H), Dimension 'Phòng Tuyển Sinh'.
- Menu 2: Tổng lead (Col N), P0 (DA), P1 (BA), P2 (EA), P3 (BN+CA), P4 (EN+FA), Other (CN).
- Menu 3: Sales Performance normalized to Category Col G & H (13 sales + 'Khác').
- Menu 4: Doanh thu Report with Dòng SP according to Category Col B, Hannix (Col G) & Phòng (Col H).
"""

import os
import sys
import json
import time
import re
import datetime
import urllib.request
import urllib.parse
from google.oauth2 import service_account

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')
if hasattr(sys.stderr, 'reconfigure'):
    sys.stderr.reconfigure(encoding='utf-8')

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
PROJECT_DIR = os.path.abspath(os.path.join(CURRENT_DIR, ".."))
ROOT_DIR = os.path.abspath(os.path.join(CURRENT_DIR, "../../.."))

SERVICE_ACCOUNT_PATHS = [
    os.path.join(CURRENT_DIR, "service_account.json"),
    os.path.join(ROOT_DIR, "service_account.json"),
    "D:/FUNiX/service_account.json",
    "C:/Users/ADMIN/Downloads/service_account.json"
]

DASHBOARD_DEV_HTML = os.path.join(CURRENT_DIR, "dashboard_dev.html")
GITHUB_REPO_DIR = CURRENT_DIR if os.path.exists(os.path.join(CURRENT_DIR, "index.html")) else "D:/FUNiX/funix-dashboard-performance"

SPREADSHEET_DOANH_THU = "1vFoo_Oe3zOZMDGYGA0R-6rCIOvZ-n8Z2iKDhg2CJ6gs"
SPREADSHEET_P1_REPORT = "1wgD_sas1F4-zq-ukey5pqALecFAl8jtYZD-uKq_pVT4"
SPREADSHEET_SYS_ENROLLMENT = "1nS5NvVbrZfCRzG_qLcXB2E10x4z_8eMRsz9VEl5CuMY"
SPREADSHEET_SYS_LEAD = "1Va5kVC2y7YOUyZw-Zqiu2w3X_RsDgsoM3sAaG5h6n_4"
MERGE_CUTOFF_DATE = datetime.date(2026, 11, 1)

SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive.readonly'
]

def parse_num(val):
    if not val: return 0
    if isinstance(val, (int, float)): return val
    s = str(val).strip().replace(' ', '')
    if s.endswith('%'):
        s = s.replace(',', '.').replace('%', '')
        try: return float(s) / 100.0
        except ValueError: return 0
    s = s.replace('.', '').replace(',', '.')
    try: return float(s)
    except ValueError: return 0

def get_google_access_token():
    # 1. Check environment variable (for GitHub Actions or cloud execution)
    sa_env = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON") or os.environ.get("GCP_SA_KEY")
    if sa_env:
        try:
            info = json.loads(sa_env)
            creds = service_account.Credentials.from_service_account_info(info, scopes=SCOPES)
            assertion = creds._make_authorization_grant_assertion()
            data = urllib.parse.urlencode({
                'grant_type': 'urn:ietf:params:oauth:grant-type:jwt-bearer',
                'assertion': assertion
            }).encode('utf-8')
            req = urllib.request.Request('https://oauth2.googleapis.com/token', data=data)
            with urllib.request.urlopen(req, timeout=30) as resp:
                return json.loads(resp.read().decode('utf-8'))['access_token']
        except Exception as e:
            print(f"[Cảnh báo] Lỗi xác thực từ biến môi trường: {e}")

    # 2. Check local file paths
    sa_file = None
    for p in SERVICE_ACCOUNT_PATHS:
        if os.path.exists(p):
            sa_file = p
            break
    if not sa_file:
        raise FileNotFoundError("Không tìm thấy file service_account.json hoặc biến môi trường GOOGLE_SERVICE_ACCOUNT_JSON")

    for attempt in range(5):
        try:
            creds = service_account.Credentials.from_service_account_file(sa_file, scopes=SCOPES)
            assertion = creds._make_authorization_grant_assertion()
            data = urllib.parse.urlencode({
                'grant_type': 'urn:ietf:params:oauth:grant-type:jwt-bearer',
                'assertion': assertion
            }).encode('utf-8')
            req = urllib.request.Request('https://oauth2.googleapis.com/token', data=data)
            with urllib.request.urlopen(req, timeout=30) as resp:
                return json.loads(resp.read().decode('utf-8'))['access_token']
        except Exception as e:
            time.sleep(2)
    raise Exception("Lỗi xác thực Google Service Account")

def fetch_sheet_values(token, spreadsheet_id, sheet_range):
    for attempt in range(4):
        try:
            enc = urllib.parse.quote(sheet_range)
            url = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}/values/{enc}"
            req = urllib.request.Request(url, headers={'Authorization': f'Bearer {token}'})
            with urllib.request.urlopen(req, timeout=60) as resp:
                if resp.status != 200:
                    raise Exception(f"HTTP {resp.status}")
                return json.loads(resp.read().decode('utf-8')).get('values', [])
        except Exception:
            time.sleep(3)
    raise Exception(f"Lỗi đọc sheet {sheet_range}")

def append_sheet_values(token, spreadsheet_id, sheet_range, values):
    enc = urllib.parse.quote(sheet_range)
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}/values/{enc}?valueInputOption=USER_ENTERED"
    body = json.dumps({"values": values}, ensure_ascii=False).encode('utf-8')
    req = urllib.request.Request(
        url, data=body, method='PUT',
        headers={'Authorization': f'Bearer {token}', 'Content-Type': 'application/json'}
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode('utf-8'))

def append_rows_insert(token, spreadsheet_id, sheet_range, rows):
    if not rows:
        return
    enc = urllib.parse.quote(sheet_range)
    url = f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}/values/{enc}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS"
    batch_size = 1500
    for i in range(0, len(rows), batch_size):
        chunk = rows[i:i + batch_size]
        body = json.dumps({"values": chunk}, ensure_ascii=False).encode('utf-8')
        req = urllib.request.Request(
            url, data=body, method='POST',
            headers={'Authorization': f'Bearer {token}', 'Content-Type': 'application/json'}
        )
        with urllib.request.urlopen(req, timeout=60) as resp:
            resp.read()

def parse_vn_date(s):
    if not s:
        return None
    part = str(s).strip().split(' ')[0]
    if '-' in part:
        pts = part.split('-')
        if len(pts) == 3 and pts[0].isdigit() and pts[1].isdigit() and pts[2].isdigit():
            if len(pts[0]) == 4:
                y, m, d = int(pts[0]), int(pts[1]), int(pts[2])
            else:
                d, m, y = int(pts[0]), int(pts[1]), int(pts[2])
            if m > 12 and d <= 12:
                d, m = m, d
            try: return datetime.date(y, m, d)
            except ValueError: return None
    if '/' in part:
        pts = part.split('/')
        if len(pts) == 3 and pts[0].isdigit() and pts[1].isdigit() and pts[2].isdigit():
            a, b, c = int(pts[0]), int(pts[1]), int(pts[2])
            if c >= 1000:
                d, m, y = a, b, c
            elif a >= 1000:
                y, m, d = a, b, c
            else:
                d, m, y = a, b, 2000 + c
            if m > 12 and d <= 12:
                d, m = m, d
            try: return datetime.date(y, m, d)
            except ValueError: return None
    return None

def format_vn_datetime(s, d_obj):
    if not d_obj:
        return s
    parts = str(s).strip().split(' ', 1)
    time_part = parts[1] if len(parts) > 1 else ''
    d_str = d_obj.strftime('%d/%m/%Y')
    return f"{d_str} {time_part}".strip()

def merge_system_sources_to_master(token):
    print("\n[1.5/6] Đang kiểm tra & hợp nhất dữ liệu mới (>= 01/11/2026) từ 2 file hệ thống...")
    try:
        # 1. Merge Lead FUNiX Way -> Raw Lead
        dst_raw = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "Raw Lead!A2:X")
        existing_chkd = set()
        existing_lead_fallback = set()
        lead_lookup = {}
        for r in dst_raw:
            lc = (r[0] if len(r) > 0 else '').strip()
            chkd = (r[1] if len(r) > 1 else '').strip()
            ngay = (r[23] if len(r) > 23 else '').strip()
            if chkd:
                existing_chkd.add(chkd)
                lead_lookup[chkd] = (
                    (r[8] if len(r) > 8 else '').strip(),
                    (r[11] if len(r) > 11 else '').strip(),
                    ngay
                )
            existing_lead_fallback.add((lc, chkd, ngay))

        src_lead = fetch_sheet_values(token, SPREADSHEET_SYS_LEAD, "Lead FUNiX Way!A2:X")
        leads_to_append = []
        for r in src_lead:
            d_str = (r[23] if len(r) > 23 else '').strip()
            d_obj = parse_vn_date(d_str)
            if not d_obj or d_obj < MERGE_CUTOFF_DATE:
                continue
            lc = (r[0] if len(r) > 0 else '').strip()
            chkd = (r[1] if len(r) > 1 else '').strip()
            if chkd:
                if chkd in existing_chkd:
                    continue
                existing_chkd.add(chkd)
                lead_lookup[chkd] = (
                    (r[8] if len(r) > 8 else '').strip(),
                    (r[11] if len(r) > 11 else '').strip(),
                    d_str
                )
            else:
                if (lc, chkd, d_str) in existing_lead_fallback:
                    continue
                existing_lead_fallback.add((lc, chkd, d_str))
            padded = [(r[idx] if idx < len(r) else '') for idx in range(24)]
            padded[23] = format_vn_datetime(d_str, d_obj)
            leads_to_append.append(padded)

        if leads_to_append:
            append_rows_insert(token, SPREADSHEET_DOANH_THU, "Raw Lead!A:X", leads_to_append)
        print(f"      -> Raw Lead: Đã nối thêm {len(leads_to_append)} bản ghi mới từ file hệ thống.")

        # 2. Merge Daily enrollment -> Doanh thu
        dst_dt = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "Doanh thu!A2:AC")
        existing_dt_keys = set()
        for r in dst_dt:
            ma_nh = (r[0] if len(r) > 0 else '').strip()
            ma_tp = (r[1] if len(r) > 1 else '').strip()
            amt = str(parse_num(r[4] if len(r) > 4 else 0))
            ngay_k = (r[5] if len(r) > 5 else '').strip()
            existing_dt_keys.add((ma_nh, ma_tp, ngay_k, amt))

        src_dt = fetch_sheet_values(token, SPREADSHEET_SYS_ENROLLMENT, "Daily enrollment!A2:Q")
        dt_to_append = []
        for r in src_dt:
            ngay_k = (r[5] if len(r) > 5 else '').strip()
            d_khop = parse_vn_date(ngay_k)
            if not d_khop or d_khop < MERGE_CUTOFF_DATE:
                continue
            ma_nh = (r[0] if len(r) > 0 else '').strip()
            ma_tp = (r[1] if len(r) > 1 else '').strip()
            amt_num = parse_num(r[4] if len(r) > 4 else 0)
            key = (ma_nh, ma_tp, ngay_k, str(amt_num))
            if key in existing_dt_keys:
                continue
            existing_dt_keys.add(key)

            lead_id = (r[10] if len(r) > 10 else '').strip()
            khts_lead, doi_tuong, ngay_tao_lead = lead_lookup.get(lead_id, ('', '', ''))
            d_lead = parse_vn_date(ngay_tao_lead)
            cycle_days = max(0, (d_khop - d_lead).days) if (d_khop and d_lead) else 0

            row_out = [''] * 29
            for idx in range(14):
                row_out[idx] = (r[idx] if idx < len(r) else '')
            row_out[4] = amt_num
            row_out[14] = khts_lead
            row_out[15] = ''  # Loại KHTS NE (get_dong_sp tự fallback sang Khóa học)
            row_out[16] = (r[14] if len(r) > 14 else '')  # Loại NE
            row_out[17] = (r[15] if len(r) > 15 else '')  # Sản phẩm - NE
            row_out[18] = (r[16] if len(r) > 16 else '')  # UTM-Content
            row_out[19] = doi_tuong
            row_out[26] = cycle_days
            row_out[27] = ngay_tao_lead
            row_out[28] = cycle_days
            dt_to_append.append(row_out)

        if dt_to_append:
            append_rows_insert(token, SPREADSHEET_DOANH_THU, "Doanh thu!A:AC", dt_to_append)
        print(f"      -> Doanh thu: Đã nối thêm {len(dt_to_append)} giao dịch mới từ file hệ thống.")
    except Exception as ex:
        print(f"      -> [Cảnh báo] Lỗi khi hợp nhất dữ liệu từ file hệ thống: {ex}")

def main():
    print("=" * 70)
    print("  FUNIX WAY - TIẾN TRÌNH ĐỒNG BỘ DỮ LIỆU GOOGLE SHEETS TOÀN DIỆN V2")
    print("=" * 70)
    print("[1/6] Xác thực Google Service Account...")
    token = get_google_access_token()
    print("      -> Xác thực thành công!")

    merge_system_sources_to_master(token)

    # 1. Fetch Category sheet
    print(f"\n[2/6] Đang tải dữ liệu mapping từ tab 'Category' (GID: 770210720)...")
    cat_rows = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "Category!A1:O300")
    category_map = {}
    sales_norm_map = {}
    sales_list = []
    room_map = {}
    mid_role_map = {}
    channel_rules_specific = {}
    channel_rules_default = {}
    existing_j_set = set()
    existing_n_set = set()
    last_j_row = 1
    last_n_row = 1

    for idx_cat, r in enumerate(cat_rows[1:], 2):
        prod = (r[0] if len(r) > 0 else '').strip()
        cat = (r[1] if len(r) > 1 else '').strip()
        khts = (r[2] if len(r) > 2 else '').strip()
        sale = (r[6] if len(r) > 6 else '').strip()
        phong = (r[7] if len(r) > 7 else '').strip()
        nguon_tt_rule = (r[9] if len(r) > 9 else '').strip()
        mid_req_rule = (r[10] if len(r) > 10 else '').strip()
        kenh_mkt_rule = (r[11] if len(r) > 11 else '').strip()
        mid_name = (r[13] if len(r) > 13 else '').strip()
        mid_role = (r[14] if len(r) > 14 else '').strip()

        if nguon_tt_rule:
            existing_j_set.add(nguon_tt_rule.lower())
            last_j_row = idx_cat
        if mid_name:
            existing_n_set.add(mid_name.lower())
            last_n_row = idx_cat

        if mid_name and mid_role:
            mid_role_map[mid_name.lower()] = mid_role

        if nguon_tt_rule and kenh_mkt_rule:
            if mid_req_rule:
                for token_req in [t.strip().lower() for t in mid_req_rule.split(',') if t.strip()]:
                    channel_rules_specific[(nguon_tt_rule.lower(), token_req)] = kenh_mkt_rule
            else:
                channel_rules_default[nguon_tt_rule.lower()] = kenh_mkt_rule

        if cat:
            if prod and prod != "Product": category_map[prod.lower()] = cat
            if khts and khts != "Loại KHTS NE": category_map[khts.lower()] = cat

        if sale:
            low_sale = sale.lower()
            if low_sale not in sales_norm_map:
                sales_norm_map[low_sale] = sale
                sales_list.append(sale)
                room_map[low_sale] = phong or 'Khác'

    if 'khác' not in sales_norm_map:
        sales_norm_map['khác'] = 'Khác'
        sales_list.append('Khác')
        room_map['khác'] = 'Khác'

    def get_dong_sp(course, khts):
        raw = (khts or course or '').strip()
        if not raw: return 'Other'
        if 'branding' in raw.lower(): return 'Branding IT'
        low = raw.lower()
        if low in category_map:
            c = category_map[low]
            if c in ['P0', 'P1', 'P2', 'P3', 'P4']: return c
            if c == 'Bán chéo': return 'Other'
            return c
        if 'robotics' in low or 'wings' in low: return 'P0'
        if 'se' in raw.upper() or 'software engineering' in low or raw.startswith('P1'): return 'P1'
        if 'xup' in low or 'p2' in raw.upper(): return 'P2'
        if 'p3' in raw.upper(): return 'P3'
        if 'p4' in raw.upper(): return 'P4'
        return 'Other'

    def norm_sale(s):
        if not s: return 'Khác'
        low = str(s).strip().lower()
        return sales_norm_map.get(low, 'Khác')

    def get_room(sale):
        return room_map.get(sale.lower(), 'Khác')

    def get_mkt_channel(nguon_tt, mid):
        n_low = (nguon_tt or '').strip().lower()
        m_low = (mid or '').strip().lower()
        role_low = mid_role_map.get(m_low, '').lower()
        if m_low and (n_low, m_low) in channel_rules_specific:
            return channel_rules_specific[(n_low, m_low)]
        if role_low and (n_low, role_low) in channel_rules_specific:
            return channel_rules_specific[(n_low, role_low)]
        if n_low in channel_rules_default:
            return channel_rules_default[n_low]
        return 'Organic'

    print(f"      -> Nạp thành công {len(category_map)} quy tắc mapping Category.")
    print(f"      -> Danh sách {len(sales_list)} Sales chuẩn từ Cột G: {sales_list}")

    # 2. Fetch Lead upto date (Menu 2)
    print(f"\n[3/6] Đang tải dữ liệu sheet 'Lead upto date' (Menu 2)...")
    mkt_rows = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "Lead upto date!A1:FM1000")
    mkt_data_by_month = {}
    mkt_data_by_day = {}
    for r in mkt_rows:
        label = (r[0] if len(r) > 0 else '').strip()
        def gc(idx): return parse_num(r[idx] if idx < len(r) else 0)

        # 1. Parse monthly summary rows (TỔNG YYYY-MM)
        if label and label.startswith('TỔNG 202'):
            parts = label.split(' ')
            mKey = parts[1]
            tot_lead = gc(13)
            p1_lead = gc(52)
            p3_lead = gc(65) + gc(78)
            p0_lead = gc(104)
            p2_lead = gc(130)
            p4_lead = gc(143) + gc(156)
            other_lead = gc(91)

            mkt_data_by_month[mKey] = {
                "month": mKey,
                "totalLead": tot_lead,
                "seedingLead": gc(14),
                "qcLead": gc(15),
                "orgLead": gc(16),
                "leadCL": gc(17),
                "leadCLQC": gc(19),
                "cost": gc(21),
                "revenueDate": gc(24),
                "revenueAll": gc(25),
                "p0Lead": p0_lead, "p0LeadCL": gc(108), "p0Cost": gc(112), "p0Rev": gc(116),
                "p1Lead": p1_lead, "p1LeadCL": gc(56), "p1Cost": gc(60), "p1Rev": gc(64),
                "p2Lead": p2_lead, "p2LeadCL": gc(134), "p2Cost": gc(138), "p2Rev": gc(142),
                "p3Lead": p3_lead, "p3LeadCL": gc(69) + gc(82), "p3Cost": gc(73) + gc(86), "p3Rev": gc(77) + gc(90),
                "p4Lead": p4_lead, "p4LeadCL": gc(147) + gc(160), "p4Cost": gc(151) + gc(164), "p4Rev": gc(155) + gc(168),
                "otherLead": other_lead, "otherLeadCL": gc(95), "otherCost": gc(99), "otherRev": gc(103),
                "seLead": p1_lead, "seLeadCL": gc(56), "seCost": gc(60), "seRev": gc(64),
                "daLead": p3_lead, "daLeadCL": gc(69) + gc(82), "daCost": gc(73) + gc(86), "daRev": gc(77) + gc(90),
                "xupLead": p2_lead, "xupLeadCL": gc(134), "xupCost": gc(138), "xupRev": gc(142)
            }

        # 2. Parse daily rows (DD/MM/YYYY)
        elif label and '/' in label:
            pts = label.split('/')
            if len(pts) == 3:
                try:
                    d_iso = f"{pts[2].zfill(4)}-{pts[1].zfill(2)}-{pts[0].zfill(2)}"
                    m_key = f"{pts[2].zfill(4)}-{pts[1].zfill(2)}"
                    mkt_data_by_day[d_iso] = {
                        "date": d_iso,
                        "month": m_key,
                        "totalLead": gc(13),
                        "seedingLead": gc(14),
                        "qcLead": gc(15),
                        "orgLead": gc(16),
                        "leadCL": gc(17),
                        "leadCLQC": gc(19),
                        "cost": gc(21),
                        "revenueDate": gc(24),
                        "revenueAll": gc(25),
                        "p0Lead": gc(104), "p0LeadCL": gc(108), "p0Cost": gc(112), "p0Rev": gc(116),
                        "p1Lead": gc(52), "p1LeadCL": gc(56), "p1Cost": gc(60), "p1Rev": gc(64),
                        "p2Lead": gc(130), "p2LeadCL": gc(134), "p2Cost": gc(138), "p2Rev": gc(142),
                        "p3Lead": gc(65) + gc(78), "p3LeadCL": gc(69) + gc(82), "p3Cost": gc(73) + gc(86), "p3Rev": gc(77) + gc(90),
                        "p4Lead": gc(143) + gc(156), "p4LeadCL": gc(147) + gc(160), "p4Cost": gc(151) + gc(164), "p4Rev": gc(155) + gc(168),
                        "otherLead": gc(91), "otherLeadCL": gc(95), "otherCost": gc(99), "otherRev": gc(103)
                    }
                except Exception:
                    pass
    print(f"      -> Phân tích thành công {len(mkt_data_by_month)} tháng và {len(mkt_data_by_day)} ngày dữ liệu Marketing.")

    # 3. Fetch hannix upto date (Menu 3)
    print(f"\n[4/6] Đang tải dữ liệu sheet 'hannix upto date' (Menu 3)...")
    sales_rows = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "hannix upto date!A1:AZ12000")
    sales_data_by_month = {}
    currentDateStr = ''
    for r in sales_rows[1:]:
        d = (r[0] if len(r) > 0 else '').strip() or (r[38] if len(r) > 38 else '').strip()
        if d: currentDateStr = d
        raw_name = (r[1] if len(r) > 1 else '').strip()
        if not raw_name: continue

        mKey = ''
        if '/' in currentDateStr:
            pts = currentDateStr.split('/')
            if len(pts) >= 2:
                m = int(pts[1]) if pts[1].isdigit() else 0
                if 1 <= m <= 12:
                    y = pts[2].zfill(4) if len(pts) >= 3 and pts[2].isdigit() else ('2025' if m == 12 else '2026')
                    mKey = f"{y}-{str(m).zfill(2)}"
        if not mKey: mKey = '2026-10'

        name = norm_sale(raw_name)
        room = get_room(name)

        if mKey not in sales_data_by_month:
            sales_data_by_month[mKey] = {}
        target = sales_data_by_month[mKey]
        if name not in target:
            target[name] = {
                "name": name, "room": room,
                "leadTouch": 0, "clientTouch": 0, "leadMKT": 0, "leadSeeding": 0, "leadKhac": 0,
                "dtTong": 0, "dtFW": 0, "dtCross": 0, "teTotal": 0, "teFW": 0, "teMKT": 0, "teSeeding": 0,
                "crHotleadSum": 0, "crCount": 0
            }

        dt_tong_str = (r[15] if len(r) > 15 else '').strip()
        if dt_tong_str == '':
            dt_tong_str = (r[39] if len(r) > 39 else '0').strip()
        dt_fw_str = (r[16] if len(r) > 16 else '').strip()
        if dt_fw_str == '':
            dt_fw_str = (r[40] if len(r) > 40 else '0').strip()
        dt_cross_str = (r[19] if len(r) > 19 else '').strip()
        if dt_cross_str == '':
            dt_cross_str = (r[41] if len(r) > 41 else '0').strip()

        cr_raw = parse_num((r[26] if len(r) > 26 else (r[24] if len(r) > 24 else 0)))
        target[name]["leadTouch"] += parse_num(r[4] if len(r) > 4 else 0)
        target[name]["clientTouch"] += parse_num(r[5] if len(r) > 5 else 0)
        target[name]["leadMKT"] += parse_num(r[8] if len(r) > 8 else 0)
        target[name]["leadSeeding"] += parse_num(r[9] if len(r) > 9 else 0)
        target[name]["leadKhac"] += parse_num(r[10] if len(r) > 10 else 0)
        dt_tong_val = parse_num(dt_tong_str)
        dt_fw_val = parse_num(dt_fw_str)
        dt_cross_val = parse_num(dt_cross_str)
        if dt_tong_val < (dt_fw_val + dt_cross_val):
            dt_tong_val = dt_fw_val + dt_cross_val

        target[name]["dtTong"] += dt_tong_val
        target[name]["dtFW"] += dt_fw_val
        target[name]["dtCross"] += dt_cross_val
        target[name]["teTotal"] += parse_num(r[20] if len(r) > 20 else 0)
        target[name]["teFW"] += parse_num(r[21] if len(r) > 21 else 0)
        target[name]["teMKT"] += parse_num(r[22] if len(r) > 22 else 0)
        target[name]["teSeeding"] += parse_num(r[23] if len(r) > 23 else 0)
        if cr_raw > 0:
            target[name]["crHotleadSum"] += cr_raw
            target[name]["crCount"] += 1
    print(f"      -> Phân loại thành công {len(sales_data_by_month)} tháng dữ liệu Sales.")

    # 4. Fetch Doanh thu (Menu 4 & OLAP)
    print(f"\n[5/6] Đang tải dữ liệu sheet 'Doanh thu' (Menu 4 & OLAP)...")
    dt_rows = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "Doanh thu!A1:AC10000")
    dt_transactions_by_month = {}
    mkt_lead_type_rev_by_day = {}
    mkt_lead_type_rev_by_month = {}
    mkt_lead_source_rev_by_day = {}
    mkt_lead_source_rev_by_month = {}
    mkt_channel_rev_by_day = {}
    mkt_channel_rev_by_month = {}
    seen_nguon_tt = {}
    seen_mids = {}
    total_valid_tx = 0
    for i in range(1, len(dt_rows)):
        row = dt_rows[i]
        if len(row) < 6: continue
        ngay_khop = (row[5] if len(row) > 5 else '').strip()
        if not ngay_khop: continue
        parts = ngay_khop.split('/')
        if len(parts) < 3: continue
        month_key = f"{parts[2].zfill(4)}-{parts[1].zfill(2)}"

        course = (row[2] if len(row) > 2 else '').strip()
        khts = (row[15] if len(row) > 15 else '').strip()
        raw_money = (row[4] if len(row) > 4 else '0').replace(',', '').replace('.', '')
        try: so_tien = float(raw_money) if raw_money else 0
        except ValueError: so_tien = 0

        dong_sp_val = get_dong_sp(course, khts)
        dong_sp_formatted = f"Dòng SP {dong_sp_val}" if dong_sp_val.startswith('P') else dong_sp_val
        hannix = norm_sale(row[7] if len(row) > 7 else '')
        phong = get_room(hannix)
        
        raw_cycle = (row[28] if len(row) > 28 else '0').strip()
        try: chu_ky = int(raw_cycle)
        except ValueError: chu_ky = 0

        tx = {
            "maNhapHoc": (row[0] if len(row) > 0 else '').strip(),
            "maThuPhi": (row[1] if len(row) > 1 else '').strip(),
            "khoaHoc": course,
            "mssv": (row[3] if len(row) > 3 else '').strip(),
            "soTien": so_tien,
            "ngayKhop": ngay_khop,
            "loaiNhapHoc": (row[6] if len(row) > 6 else '').strip(),
            "hannix": hannix,
            "phongHannix": phong,
            "nguonLead": (row[12] if len(row) > 12 else '').strip(),
            "nguoiChayQC": (row[13] if len(row) > 13 else '').strip(),
            "loaiKHTSLead": (row[14] if len(row) > 14 else '').strip(),
            "dongSPLead": get_dong_sp('', (row[14] if len(row) > 14 else '').strip()),
            "loaiKHTSNE": khts,
            "dongSP": dong_sp_formatted,
            "khoiNganh": (row[20] if len(row) > 20 else '').strip(),
            "sanPham": (row[17] if len(row) > 17 else '').strip(),
            "chuKyBanHang": chu_ky
        }
        if month_key not in dt_transactions_by_month:
            dt_transactions_by_month[month_key] = []
        dt_transactions_by_month[month_key].append(tx)
        total_valid_tx += 1

        if (row[17] if len(row) > 17 else '').strip() == 'FUNiX Way':
            raw_ntt = (row[11] if len(row) > 11 else '').strip()
            if raw_ntt and raw_ntt.lower() not in seen_nguon_tt:
                seen_nguon_tt[raw_ntt.lower()] = raw_ntt
            raw_mid_dt = (row[13] if len(row) > 13 else '').strip()
            if raw_mid_dt and raw_mid_dt.lower() not in ('khác', 'other') and raw_mid_dt.lower() not in seen_mids:
                seen_mids[raw_mid_dt.lower()] = raw_mid_dt

        if (row[17] if len(row) > 17 else '').strip() == 'FUNiX Way' and so_tien != 0:
            day_key = f"{parts[2].zfill(4)}-{parts[1].zfill(2)}-{parts[0].zfill(2)}"
            nguon_tt = (row[11] if len(row) > 11 else '').strip() or 'Other'
            nguon_lead = (row[12] if len(row) > 12 else '').strip() or 'Other'

            mkt_lead_type_rev_by_day.setdefault(day_key, {})
            mkt_lead_type_rev_by_day[day_key][nguon_lead] = mkt_lead_type_rev_by_day[day_key].get(nguon_lead, 0) + so_tien
            mkt_lead_type_rev_by_month.setdefault(month_key, {})
            mkt_lead_type_rev_by_month[month_key][nguon_lead] = mkt_lead_type_rev_by_month[month_key].get(nguon_lead, 0) + so_tien

            mkt_lead_source_rev_by_day.setdefault(day_key, {})
            mkt_lead_source_rev_by_day[day_key][nguon_tt] = mkt_lead_source_rev_by_day[day_key].get(nguon_tt, 0) + so_tien
            mkt_lead_source_rev_by_month.setdefault(month_key, {})
            mkt_lead_source_rev_by_month[month_key][nguon_tt] = mkt_lead_source_rev_by_month[month_key].get(nguon_tt, 0) + so_tien

            mid_dt = (row[13] if len(row) > 13 else '').strip()
            kenh_ch = get_mkt_channel(nguon_tt, mid_dt)
            mkt_channel_rev_by_day.setdefault(day_key, {})
            mkt_channel_rev_by_day[day_key][kenh_ch] = mkt_channel_rev_by_day[day_key].get(kenh_ch, 0) + so_tien
            mkt_channel_rev_by_month.setdefault(month_key, {})
            mkt_channel_rev_by_month[month_key][kenh_ch] = mkt_channel_rev_by_month[month_key].get(kenh_ch, 0) + so_tien
    print(f"      -> Nạp và chuẩn hóa thành công {total_valid_tx} giao dịch.")

    # 5. Fetch Raw Lead & Build OLAP Bundle (override Lead & Rev metrics on Menu 2 & Menu 3 from Raw Lead + Doanh thu)
    def ensure_mkt_bucket(d_dict, key, is_day=False):
        if key not in d_dict:
            d_dict[key] = {
                ("date" if is_day else "month"): key,
                "totalLead": 0, "seedingLead": 0, "qcLead": 0, "orgLead": 0, "referLead": 0,
                "leadCL": 0, "leadCLQC": 0, "cost": 0, "revenueDate": 0, "revenueAll": 0,
                "p0Lead": 0, "p0LeadCL": 0, "p0Cost": 0, "p0Rev": 0,
                "p1Lead": 0, "p1LeadCL": 0, "p1Cost": 0, "p1Rev": 0,
                "p2Lead": 0, "p2LeadCL": 0, "p2Cost": 0, "p2Rev": 0,
                "p3Lead": 0, "p3LeadCL": 0, "p3Cost": 0, "p3Rev": 0,
                "p4Lead": 0, "p4LeadCL": 0, "p4Cost": 0, "p4Rev": 0,
                "otherLead": 0, "otherLeadCL": 0, "otherCost": 0, "otherRev": 0,
                "seLead": 0, "seLeadCL": 0, "seCost": 0, "seRev": 0,
                "daLead": 0, "daLeadCL": 0, "daCost": 0, "daRev": 0,
                "xupLead": 0, "xupLeadCL": 0, "xupCost": 0, "xupRev": 0
            }
        return d_dict[key]

    # Reset Lead & Rev fields in mkt_data_by_month and mkt_data_by_day (keep leadCL, cost, revenueDate from Lead upto date)
    lead_rev_reset_keys = [
        "totalLead", "seedingLead", "qcLead", "orgLead", "referLead", "revenueAll",
        "p0Lead", "p0Rev", "p1Lead", "p1Rev", "p2Lead", "p2Rev",
        "p3Lead", "p3Rev", "p4Lead", "p4Rev", "otherLead", "otherRev",
        "seLead", "seRev", "daLead", "daRev", "xupLead", "xupRev"
    ]
    for bucket_map in (mkt_data_by_month, mkt_data_by_day):
        for b in bucket_map.values():
            b.setdefault("referLead", 0)
            for rk in lead_rev_reset_keys:
                b[rk] = 0

    def dsp_to_prefix(dsp_val):
        if dsp_val in ('P0', 'P1', 'P2', 'P3', 'P4'):
            return dsp_val.lower()
        return 'other'

    # Aggregate Doanh thu (FUNiX Way) into mkt_data_by_month, mkt_data_by_day & sales_data_by_month
    sales_dt_agg = {}
    for row in dt_rows[1:]:
        if len(row) < 6: continue
        ngay_khop = (row[5] if len(row) > 5 else '').strip()
        d_khop_obj = parse_vn_date(ngay_khop)
        if not d_khop_obj: continue
        m_key = d_khop_obj.strftime('%Y-%m')
        d_key = d_khop_obj.strftime('%Y-%m-%d')

        course = (row[2] if len(row) > 2 else '').strip()
        khts = (row[15] if len(row) > 15 else '').strip()
        raw_money = (row[4] if len(row) > 4 else '0').replace(',', '').replace('.', '')
        try: so_tien = float(raw_money) if raw_money else 0
        except ValueError: so_tien = 0

        sp_ne = (row[17] if len(row) > 17 else '').strip()
        hannix = norm_sale(row[7] if len(row) > 7 else '')
        loai_nh = (row[6] if len(row) > 6 else '').strip().lower()

        # Sales aggregation (all products: dtFW vs dtCross)
        s_bucket = sales_dt_agg.setdefault(m_key, {}).setdefault(hannix, {
            "dtFW": 0, "dtCross": 0, "dtTong": 0, "teTotal": 0, "teFW": 0
        })
        if sp_ne == 'FUNiX Way':
            s_bucket["dtFW"] += so_tien
            if so_tien > 0 and ('new' in loai_nh or 'upsell' in loai_nh):
                s_bucket["teFW"] += 1
        else:
            s_bucket["dtCross"] += so_tien
        s_bucket["dtTong"] += so_tien
        is_excluded_te = ('refund' in loai_nh) or ('branding' in khts.lower()) or ('branding' in course.lower())
        if not is_excluded_te:
            s_bucket["teTotal"] += 1

        # Marketing revenue aggregation (FUNiX Way only)
        if sp_ne == 'FUNiX Way':
            pref = dsp_to_prefix(get_dong_sp(course, khts))
            mb = ensure_mkt_bucket(mkt_data_by_month, m_key, is_day=False)
            db = ensure_mkt_bucket(mkt_data_by_day, d_key, is_day=True)
            for b in (mb, db):
                b["revenueAll"] += so_tien
                b[f"{pref}Rev"] += so_tien
                b["seRev"] = b["p1Rev"]
                b["xupRev"] = b["p2Rev"]
                b["daRev"] = b["p3Rev"]

    # Reset Sales leadMKT/leadSeeding/leadKhac/dt*/teTotal/teFW before overriding from Raw Lead + Doanh thu
    sales_lead_agg = {}
    print(f"\n[6/6] Đang tải dữ liệu sheet 'Raw Lead' & xây dựng OLAP Bundle...")
    raw_lead_rows = fetch_sheet_values(token, SPREADSHEET_DOANH_THU, "Raw Lead!A:X")

    bundle_path = os.path.join(CURRENT_DIR, "olap_data_bundle.js")
    if not os.path.exists(bundle_path):
        bundle_path = os.path.join(GITHUB_REPO_DIR, "olap_data_bundle.js")
    with open(bundle_path, 'r', encoding='utf-8') as f:
        txt = f.read()
        old_bundle = json.loads(txt[txt.find('{'):txt.rfind('}')+1])

    lookups = old_bundle['lookups']
    lookups['h'] = sales_list
    lookups['dept'] = ['GiangLTT', 'LanNH1', 'Khác']

    def get_idx(lst, val):
        val_str = str(val).strip()
        if not val_str: return 0
        if val_str in lst: return lst.index(val_str)
        lst.append(val_str)
        return len(lst) - 1

    new_lead_records = []
    mkt_lead_types_by_day = {}
    mkt_lead_types_by_month = {}
    mkt_lead_sources_by_day = {}
    mkt_lead_sources_by_month = {}
    mkt_channel_lead_by_day = {}
    mkt_channel_lead_by_month = {}
    for r in raw_lead_rows[1:]:
        if len(r) <= 10: continue
        if r[10].strip() != 'FUNiX Way': continue  # Col K strictly == 'FUNiX Way'
        created_date = (r[23] if len(r) > 23 else '').strip()
        d_obj = parse_vn_date(created_date)
        if not d_obj: continue
        m_key = d_obj.strftime('%Y-%m')
        d_key = d_obj.strftime('%Y-%m-%d')

        ch = (r[19] if len(r) > 19 else '').strip() or 'Other'
        ls = (r[20] if len(r) > 20 else '').strip() or 'Other'
        course = (r[8] if len(r) > 8 else '').strip()
        dsp = get_dong_sp(course, '')
        mid = (r[17] if len(r) > 17 else '').strip() or 'Khác'

        if ch and ch.lower() not in seen_nguon_tt:
            seen_nguon_tt[ch.lower()] = ch
        if mid and mid.lower() not in ('khác', 'other') and mid.lower() not in seen_mids:
            seen_mids[mid.lower()] = mid
        h = norm_sale(r[3] if len(r) > 3 else '')
        tg = (r[11] if len(r) > 11 else '').strip() or '(Hannix chưa chọn Đối tượng)'
        st = (r[18] if len(r) > 18 else '').strip() or 'L1 - Lead mới'

        date_idx = get_idx(lookups.setdefault('date', []), d_key)

        new_lead_records.append([
            get_idx(lookups['m'], m_key),
            get_idx(lookups['ch'], ch),
            get_idx(lookups['ls'], ls),
            get_idx(lookups['dsp'], dsp),
            get_idx(lookups['c'], course),
            get_idx(lookups['mid'], mid),
            lookups['h'].index(h),
            get_idx(lookups['tg'], tg),
            get_idx(lookups['st'], st),
            date_idx
        ])

        if d_key not in mkt_lead_types_by_day:
            mkt_lead_types_by_day[d_key] = {}
        mkt_lead_types_by_day[d_key][ls] = mkt_lead_types_by_day[d_key].get(ls, 0) + 1

        if m_key not in mkt_lead_types_by_month:
            mkt_lead_types_by_month[m_key] = {}
        mkt_lead_types_by_month[m_key][ls] = mkt_lead_types_by_month[m_key].get(ls, 0) + 1

        if d_key not in mkt_lead_sources_by_day:
            mkt_lead_sources_by_day[d_key] = {}
        mkt_lead_sources_by_day[d_key][ch] = mkt_lead_sources_by_day[d_key].get(ch, 0) + 1

        if m_key not in mkt_lead_sources_by_month:
            mkt_lead_sources_by_month[m_key] = {}
        mkt_lead_sources_by_month[m_key][ch] = mkt_lead_sources_by_month[m_key].get(ch, 0) + 1

        kenh_lead = get_mkt_channel(ch, mid)
        mkt_channel_lead_by_day.setdefault(d_key, {})
        mkt_channel_lead_by_day[d_key][kenh_lead] = mkt_channel_lead_by_day[d_key].get(kenh_lead, 0) + 1
        mkt_channel_lead_by_month.setdefault(m_key, {})
        mkt_channel_lead_by_month[m_key][kenh_lead] = mkt_channel_lead_by_month[m_key].get(kenh_lead, 0) + 1

        # Override Menu 2 Lead metrics from Raw Lead + Category
        pref_lead = dsp_to_prefix(dsp)
        mb = ensure_mkt_bucket(mkt_data_by_month, m_key, is_day=False)
        db = ensure_mkt_bucket(mkt_data_by_day, d_key, is_day=True)
        chan_field_map = {'QC': 'qcLead', 'Seeding': 'seedingLead', 'Organic': 'orgLead', 'Refer': 'referLead'}
        c_field = chan_field_map.get(kenh_lead, 'orgLead')
        for b in (mb, db):
            b["totalLead"] += 1
            b[c_field] += 1
            b[f"{pref_lead}Lead"] += 1
            b["seLead"] = b["p1Lead"]
            b["xupLead"] = b["p2Lead"]
            b["daLead"] = b["p3Lead"]

        # Aggregate Sales Lead metrics from Raw Lead + Category
        sl_b = sales_lead_agg.setdefault(m_key, {}).setdefault(h, {"leadMKT": 0, "leadSeeding": 0, "leadKhac": 0, "leadRefer": 0})
        if kenh_lead == 'QC':
            sl_b["leadMKT"] += 1
        elif kenh_lead == 'Seeding':
            sl_b["leadSeeding"] += 1
        elif kenh_lead == 'Refer':
            sl_b["leadRefer"] += 1
        else:
            sl_b["leadKhac"] += 1

    print(f"      -> Tổng hợp cơ cấu Loại Lead: {len(mkt_lead_types_by_month)} tháng và {len(mkt_lead_types_by_day)} ngày.")
    print(f"      -> Tổng hợp cơ cấu Nguồn Lead: {len(mkt_lead_sources_by_month)} tháng và {len(mkt_lead_sources_by_day)} ngày.")

    # Merge Raw Lead + Doanh thu into sales_data_by_month (keeping clientTouch & crHotlead from hannix upto date)
    all_sales_months = set(sales_data_by_month.keys()) | set(sales_dt_agg.keys()) | set(sales_lead_agg.keys())
    for m_key in all_sales_months:
        target = sales_data_by_month.setdefault(m_key, {})
        dt_m = sales_dt_agg.get(m_key, {})
        sl_m = sales_lead_agg.get(m_key, {})
        all_names = set(target.keys()) | set(dt_m.keys()) | set(sl_m.keys())
        for name in all_names:
            if name not in target:
                target[name] = {
                    "name": name, "room": get_room(name),
                    "leadTouch": 0, "clientTouch": 0, "leadMKT": 0, "leadSeeding": 0, "leadKhac": 0, "leadRefer": 0,
                    "dtTong": 0, "dtFW": 0, "dtCross": 0, "teTotal": 0, "teFW": 0, "teMKT": 0, "teSeeding": 0,
                    "crHotleadSum": 0, "crCount": 0
                }
            rec = target[name]
            if name in sl_m:
                rec["leadMKT"] = sl_m[name]["leadMKT"]
                rec["leadSeeding"] = sl_m[name]["leadSeeding"]
                rec["leadKhac"] = sl_m[name]["leadKhac"]
                rec["leadRefer"] = sl_m[name]["leadRefer"]
                if rec["leadTouch"] == 0:
                    rec["leadTouch"] = rec["leadMKT"] + rec["leadSeeding"] + rec["leadKhac"] + rec["leadRefer"]
            if name in dt_m:
                rec["dtFW"] = dt_m[name]["dtFW"]
                if rec.get("dtCross", 0) == 0:
                    rec["dtCross"] = dt_m[name]["dtCross"]
                rec["dtTong"] = rec["dtFW"] + rec.get("dtCross", 0)
                rec["teTotal"] = dt_m[name]["teTotal"]
                rec["teFW"] = dt_m[name]["teFW"]

    # Auto-append unseen Nguồn thông tin (Col J) & MID (Col N) into Category sheet
    try:
        new_j_vals = [[orig] for low, orig in seen_nguon_tt.items() if low not in existing_j_set]
        if new_j_vals:
            s_j = last_j_row + 1
            e_j = s_j + len(new_j_vals) - 1
            append_sheet_values(token, SPREADSHEET_DOANH_THU, f"Category!J{s_j}:J{e_j}", new_j_vals)
            print(f"      -> Đã bổ sung {len(new_j_vals)} Nguồn thông tin mới vào Category!J{s_j}:J{e_j}")

        new_n_vals = [[orig] for low, orig in seen_mids.items() if low not in existing_n_set]
        if new_n_vals:
            s_n = last_n_row + 1
            e_n = s_n + len(new_n_vals) - 1
            append_sheet_values(token, SPREADSHEET_DOANH_THU, f"Category!N{s_n}:N{e_n}", new_n_vals)
            print(f"      -> Đã bổ sung {len(new_n_vals)} MID mới vào Category!N{s_n}:N{e_n}")
    except Exception as ex:
        print(f"      -> [Cảnh báo] Không thể tự động bổ sung Nguồn/MID mới vào Category: {ex}")

    new_dt_records = []
    # Build complete dt records covering all rows of sheet Doanh thu (including 2024 and beyond)
    total_dt_data_rows = len(dt_rows) - 1
    for idx_dt in range(total_dt_data_rows):
        sheet_row_idx = idx_dt + 1
        dt_r = dt_rows[sheet_row_idx]

        if idx_dt < len(old_bundle.get('dt', [])):
            r_copy = list(old_bundle['dt'][idx_dt])
            if len(dt_r) > 7:
                norm_h = norm_sale(dt_r[7])
                if norm_h in lookups['h']:
                    r_copy[6] = lookups['h'].index(norm_h)
                else:
                    r_copy[6] = lookups['h'].index('Khác')
            if len(dt_r) > 28:
                try:
                    cycle_val = int(str(dt_r[28]).strip())
                    r_copy[10] = cycle_val
                    loai_nh = (dt_r[6] if len(dt_r) > 6 else '').strip().lower()
                    loai_khts = (dt_r[15] if len(dt_r) > 15 else '').strip().lower()
                    course_name = (dt_r[2] if len(dt_r) > 2 else '').strip().lower()
                    is_excluded = ('refund' in loai_nh) or ('branding' in loai_khts) or ('branding' in course_name)
                    is_eligible = 1 if (cycle_val > 0 and not is_excluded) else 0
                    if len(r_copy) > 13:
                        r_copy[13] = is_eligible
                    else:
                        r_copy.append(is_eligible)
                except (ValueError, TypeError):
                    pass
            lead_m = None
            if len(dt_r) > 25 and dt_r[25].strip():
                p = dt_r[25].strip().split(' ')[0].split('/')
                if len(p) == 3:
                    lead_m = f"{p[2]}-{p[1].zfill(2)}"
            if not lead_m:
                dt_date_str = lookups['date'][r_copy[12]] if 'date' in lookups and r_copy[12] < len(lookups['date']) else '2026-01-01'
                days = r_copy[10] if len(r_copy) > 10 else 0
                try:
                    dt_d = datetime.date.fromisoformat(dt_date_str)
                    lead_d = dt_d - datetime.timedelta(days=days)
                    lead_m = lead_d.strftime('%Y-%m')
                except Exception:
                    lead_m = lookups['m'][r_copy[0]]
            if 'lm' not in lookups:
                lookups['lm'] = list(lookups['m'])
            if lead_m not in lookups['lm']:
                lookups['lm'].append(lead_m)
            lm_idx = lookups['lm'].index(lead_m)
            if len(r_copy) > 14:
                r_copy[14] = lm_idx
            else:
                r_copy.append(lm_idx)
            lead_khts = (dt_r[14] if len(dt_r) > 14 else '').strip()
            dsp_lead = get_dong_sp('', lead_khts)
            khts_lead_idx = get_idx(lookups['c'], lead_khts)
            dsp_lead_idx = get_idx(lookups['dsp'], dsp_lead)
            if len(r_copy) > 15:
                r_copy[15] = khts_lead_idx
            else:
                r_copy.append(khts_lead_idx)
            if len(r_copy) > 16:
                r_copy[16] = dsp_lead_idx
            else:
                r_copy.append(dsp_lead_idx)
        else:
            # Construct new record for row >= len(old_bundle['dt']) (e.g. 2024 data)
            id_str = (dt_r[0] if len(dt_r) > 0 else '').strip()
            id_idx = get_idx(lookups.setdefault('id', []), id_str)

            ngay_khop = (dt_r[5] if len(dt_r) > 5 else '').strip()
            pts = ngay_khop.split('/')
            if len(pts) == 3:
                m_key = f"{pts[2]}-{pts[1].zfill(2)}"
                d_key = f"{pts[2]}-{pts[1].zfill(2)}-{pts[0].zfill(2)}"
            else:
                m_key = '2024-01'
                d_key = '2024-01-01'
            m_idx = get_idx(lookups['m'], m_key)
            date_idx = get_idx(lookups.setdefault('date', []), d_key)

            ch = (dt_r[11] if len(dt_r) > 11 else '').strip() or 'Other'
            ch_idx = get_idx(lookups['ch'], ch)

            ls = (dt_r[12] if len(dt_r) > 12 else '').strip() or 'Other'
            ls_idx = get_idx(lookups['ls'], ls)

            course = (dt_r[2] if len(dt_r) > 2 else '').strip()
            khts_ne = (dt_r[15] if len(dt_r) > 15 else '').strip() or course
            dsp = get_dong_sp(course, khts_ne)
            dsp_idx = get_idx(lookups['dsp'], dsp)
            c_idx = get_idx(lookups['c'], khts_ne)

            mid = (dt_r[17] if len(dt_r) > 17 else (dt_r[13] if len(dt_r) > 13 else '')).strip() or 'Khác'
            mid_idx = get_idx(lookups['mid'], mid)

            h = norm_sale(dt_r[7] if len(dt_r) > 7 else '')
            h_idx = lookups['h'].index(h)

            tg = (dt_r[19] if len(dt_r) > 19 else '').strip() or 'Người đi làm'
            tg_idx = get_idx(lookups['tg'], tg)

            rv = (dt_r[6] if len(dt_r) > 6 else '').strip() or 'New'
            rv_idx = get_idx(lookups['rv'], rv)

            rev = parse_num(dt_r[4] if len(dt_r) > 4 else 0)

            raw_cycle = (dt_r[26] if len(dt_r) > 26 and dt_r[26] else (dt_r[28] if len(dt_r) > 28 else '0')).strip()
            try: cycle_val = int(raw_cycle)
            except Exception: cycle_val = 0

            loai_nh = rv.lower()
            loai_khts = khts_ne.lower()
            course_name = course.lower()
            is_excluded = ('refund' in loai_nh) or ('branding' in loai_khts) or ('branding' in course_name)
            is_eligible = 1 if (cycle_val > 0 and not is_excluded) else 0

            lead_m = None
            if len(dt_r) > 27 and dt_r[27].strip():
                p = dt_r[27].strip().split(' ')[0].split('/')
                if len(p) == 3:
                    lead_m = f"{p[2]}-{p[1].zfill(2)}"
            if not lead_m:
                try:
                    dt_d = datetime.date.fromisoformat(d_key)
                    lead_d = dt_d - datetime.timedelta(days=cycle_val)
                    lead_m = lead_d.strftime('%Y-%m')
                except Exception:
                    lead_m = m_key
            if 'lm' not in lookups: lookups['lm'] = list(lookups['m'])
            if lead_m not in lookups['lm']: lookups['lm'].append(lead_m)
            lm_idx = lookups['lm'].index(lead_m)

            lead_khts = (dt_r[14] if len(dt_r) > 14 else '').strip()
            dsp_lead = get_dong_sp('', lead_khts)
            khts_lead_idx = get_idx(lookups['c'], lead_khts)
            dsp_lead_idx = get_idx(lookups['dsp'], dsp_lead)

            r_copy = [
                m_idx, ch_idx, ls_idx, dsp_idx, c_idx, mid_idx, h_idx, tg_idx,
                rv_idx, rev, cycle_val, id_idx, date_idx, is_eligible, lm_idx,
                khts_lead_idx, dsp_lead_idx
            ]
        new_dt_records.append(r_copy)

    # Sort lookups['m'] chronologically, remove any invalid month keys (>12), and re-index r[0]
    valid_m_set = {m for m in lookups['m'] if re.match(r'^\d{4}-(0[1-9]|1[0-2])$', m)}
    sorted_m = sorted(list(valid_m_set))
    old_to_new_m = {old_idx: sorted_m.index(m_val) for old_idx, m_val in enumerate(lookups['m']) if m_val in valid_m_set}
    new_lead_records = [r for r in new_lead_records if r[0] in old_to_new_m]
    for r in new_lead_records:
        r[0] = old_to_new_m[r[0]]
    new_dt_records = [r for r in new_dt_records if r[0] in old_to_new_m]
    for r in new_dt_records:
        r[0] = old_to_new_m[r[0]]
    lookups['m'] = sorted_m

    olap_bundle_obj = {
        "lookups": lookups,
        "dt": new_dt_records,
        "lead": new_lead_records
    }
    olap_js_content = 'window.OLAP_BUNDLE = ' + json.dumps(olap_bundle_obj, ensure_ascii=False) + ';\n'
    olap_json_content = json.dumps(olap_bundle_obj, ensure_ascii=False)

    for target_dir in [CURRENT_DIR, GITHUB_REPO_DIR]:
        if os.path.exists(target_dir):
            with open(os.path.join(target_dir, "olap_data_bundle.js"), 'w', encoding='utf-8') as f:
                f.write(olap_js_content)
            with open(os.path.join(target_dir, "olap_data_bundle.json"), 'w', encoding='utf-8') as f:
                f.write(olap_json_content)

    print(f"      -> Ghi nhận thành công OLAP Bundle: {len(new_lead_records):,} leads và {len(new_dt_records):,} GD!")

    # 6. Fetch P1-SE report
    p1_rows = fetch_sheet_values(token, SPREADSHEET_P1_REPORT, "báo cáo P1!A1:AZ35")
    def parse_p1_report_rows(rows):
        monthly_data = []
        for i in range(4, len(rows)):
            r = rows[i]
            if len(r) < 2: continue
            month = (r[1] if len(r) > 1 else '').strip()
            if not month or '/' not in month: continue
            parts = month.split('/')
            m_num = int(parts[0]) if len(parts) > 0 and parts[0].isdigit() else 0
            y_num = int(parts[1]) if len(parts) > 1 and parts[1].isdigit() else 0
            def gc(idx): return parse_num(r[idx] if idx < len(r) else 0)
            item = {
                "month": month, "year": y_num, "monthNum": m_num,
                "tongQuan": {
                    "chiPhi": gc(2), "lead": gc(3), "doanhThu": gc(4), "teNew": gc(5), "cr": gc(6)
                },
                "leadTheoNguon": {
                    "facebook": gc(7), "google": gc(8), "other": gc(9), "seo": gc(10), "prGioiThieu": gc(11), "gioiThieu": gc(12), "qcKhac": gc(13), "organicKhac": gc(14), "facebook2": gc(15)
                },
                "doanhThuTheoKhoa": {
                    "p1": gc(16), "p3": gc(17), "brandingIt": gc(18), "xup": gc(19), "funixWings": gc(20), "coding": gc(21), "tutor": gc(22), "mentor": gc(23)
                },
                "doanhThuTheoLoaiLead": {
                    "p1": gc(24), "p3": gc(25), "brandingIt": gc(26), "xup": gc(27), "funixWings": gc(28), "coding": gc(29)
                },
                "doanhThuTheoNguon": {
                    "facebook": gc(30), "google": gc(31), "other": gc(32), "seo": gc(33), "prGioiThieu": gc(34), "gioiThieu": gc(35), "qcKhac": gc(36), "organicKhac": gc(37), "facebook2": gc(38)
                }
            }
            monthly_data.append(item)
        return monthly_data
    p1_data = parse_p1_report_rows(p1_rows)

    # 7. Update HTML files in both directories
    html_targets = [
        DASHBOARD_DEV_HTML,
        os.path.join(GITHUB_REPO_DIR, "index.html")
    ]
    for h_path in html_targets:
        if not os.path.exists(h_path): continue
        with open(h_path, 'r', encoding='utf-8') as f:
            content = f.read()

        app_data_start = content.find('const APP_DATA = {')
        if app_data_start != -1:
            app_data_end = content.find(';\n', app_data_start)
            old_json_str = content[app_data_start + len('const APP_DATA = '):app_data_end]
            app_data_obj = json.loads(old_json_str)
            app_data_obj['mktDataByMonth'] = mkt_data_by_month
            app_data_obj['mktDataByDay'] = mkt_data_by_day
            app_data_obj['mktLeadTypesByDay'] = mkt_lead_types_by_day
            app_data_obj['mktLeadTypesByMonth'] = mkt_lead_types_by_month
            app_data_obj['mktLeadSourcesByDay'] = mkt_lead_sources_by_day
            app_data_obj['mktLeadSourcesByMonth'] = mkt_lead_sources_by_month
            app_data_obj['mktLeadTypeRevByDay'] = mkt_lead_type_rev_by_day
            app_data_obj['mktLeadTypeRevByMonth'] = mkt_lead_type_rev_by_month
            app_data_obj['mktLeadSourceRevByDay'] = mkt_lead_source_rev_by_day
            app_data_obj['mktLeadSourceRevByMonth'] = mkt_lead_source_rev_by_month
            app_data_obj['mktChannelRevByDay'] = mkt_channel_rev_by_day
            app_data_obj['mktChannelRevByMonth'] = mkt_channel_rev_by_month
            app_data_obj['mktChannelLeadByDay'] = mkt_channel_lead_by_day
            app_data_obj['mktChannelLeadByMonth'] = mkt_channel_lead_by_month
            app_data_obj['mktChannelConfig'] = {
                'midRoleMap': mid_role_map,
                'specific': {f"{k[0]}||{k[1]}": v for k, v in channel_rules_specific.items()},
                'default': channel_rules_default
            }
            app_data_obj['salesDataByMonth'] = sales_data_by_month
            app_data_obj['dtTransactionsByMonth'] = dt_transactions_by_month
            app_data_obj['p1ReportData'] = p1_data
            app_data_obj['standardSales'] = sales_list
            app_data_obj['roomMap'] = room_map
            new_json_str = json.dumps(app_data_obj, ensure_ascii=False)
            content = content[:app_data_start + len('const APP_DATA = ')] + new_json_str + content[app_data_end:]

        # Auto-update month dropdown text & report period sync badge to latest active day dynamically
        active_days = sorted([d for d, v in mkt_data_by_day.items() if ((v.get('totalLead') or 0) > 0 or (v.get('cost') or 0) > 0)])
        if active_days:
            latest_day = active_days[-1]
            pts = latest_day.split('-')
            latest_day_str = f"{pts[2]}/{pts[1]}"
            latest_m_key = f"{pts[0]}-{pts[1]}"
            latest_m_num = int(pts[1])
            latest_y_num = pts[0]

            content = re.sub(
                r'<span id="reportPeriodLatestSyncDate"[^>]*>.*?</span>',
                f'<span id="reportPeriodLatestSyncDate" class="mr-2 px-2 py-0.5 text-[11px] font-bold font-mono text-emerald-400 bg-emerald-500/10 rounded-md border border-emerald-500/30 whitespace-nowrap shadow-sm" title="Dữ liệu đồng bộ lũy kế đến ngày này">đến {latest_day_str}</span>',
                content
            )
            content = re.sub(
                rf'Cả Năm {latest_y_num} \(Từ T1 - T\d{{1,2}}/{latest_y_num}\)',
                f'Cả Năm {latest_y_num} (Từ T1 - T{latest_m_num}/{latest_y_num})',
                content
            )
            if f'value="{latest_m_key}"' not in content:
                repl_opt = f'\\1\n                                <option value="{latest_m_key}" selected class="bg-slate-900 font-bold text-sky-400">Tháng {latest_m_num:02d}/{latest_y_num} (Lũy kế đến {latest_day_str} - Hiện tại)</option>'
                content = re.sub(
                    rf'(<optgroup label="--- THÁNG NĂM {latest_y_num} ---"[^>]*>)',
                    repl_opt,
                    content
                )
            else:
                # Clear stale 'selected' inside globalMonthSelect before setting current month
                g_start = content.find('<select id="globalMonthSelect"')
                g_end = content.find('</select>', g_start)
                if g_start != -1 and g_end != -1:
                    g_block = content[g_start:g_end].replace(' selected ', ' ').replace(' selected>', '>')
                    content = content[:g_start] + g_block + content[g_end:]
                content = re.sub(
                    rf'<option value="{latest_m_key}"[^>]*>.*?</option>',
                    f'<option value="{latest_m_key}" selected class="bg-slate-900 font-bold text-sky-400">Tháng {latest_m_num:02d}/{latest_y_num} (Lũy kế đến {latest_day_str} - Hiện tại)</option>',
                    content
                )

        with open(h_path, 'w', encoding='utf-8') as f:
            f.write(content)
        print(f"      -> Cập nhật HTML: {h_path}")

    print("\n" + "=" * 70)
    print("  HOÀN TẤT ĐỒNG BỘ TOÀN DIỆN!")
    print("=" * 70)

if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        print(f"\n[LỖI]: {e}", file=sys.stderr)
        sys.exit(1)
