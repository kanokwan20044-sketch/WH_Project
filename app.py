import os
import json
import datetime
from functools import wraps
from flask import Flask, render_template, request, redirect, url_for, jsonify, session
import gspread
from google.oauth2.service_account import Credentials

app = Flask(__name__)
app.secret_key = os.environ.get('FLASK_SECRET_KEY', 'chacha_wms_secret_key_2026')

VALID_USERS = {
    'WHchacha': 'chacha01'
}

SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive'
]


def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('logged_in'):
            if request.path.startswith((
                '/recalc_balance',
                '/fix_sheet_history',
                '/backfill_pallets',
                '/check_location_stock',
                '/get_product_info',
                '/search_outbound'
            )):
                return jsonify({'success': False, 'message': 'กรุณาเข้าสู่ระบบก่อนใช้งาน'}), 401
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function


@app.route('/login', methods=['GET', 'POST'])
def login():
    if session.get('logged_in'):
        return redirect(url_for('index'))

    error = None
    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        if username in VALID_USERS and VALID_USERS[username] == password:
            session['logged_in'] = True
            session['username'] = username
            return redirect(url_for('index'))
        error = 'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง'

    return render_template('login.html', error=error)


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


def get_google_sheet(sheet_name='DATA_WH'):
    if os.path.exists('credentials.json'):
        creds = Credentials.from_service_account_file('credentials.json', scopes=SCOPES)
    else:
        creds_json = os.environ.get('CREDENTIALS_JSON')
        if creds_json:
            creds_info = json.loads(creds_json)
            creds = Credentials.from_service_account_info(creds_info, scopes=SCOPES)
        else:
            raise Exception("ไม่พบไฟล์หรือข้อมูล Credentials สำหรับเชื่อมต่อ Google Sheets")

    client = gspread.authorize(creds)
    return client.open('Warehouse_Chacha').worksheet(sheet_name)


def parse_qty(val):
    try:
        return float(str(val).replace(',', '').strip())
    except Exception:
        return 0.0


def format_qty(num):
    return int(num) if float(num).is_integer() else round(float(num), 2)


def clean_txt(val):
    return ' '.join(str(val or '').replace('\u00a0', ' ').split()).strip()


def norm_unit(val):
    u = clean_txt(val).lower()
    if u in ('catons', 'carton', 'cartons'):
        return 'cartons'
    if u in ('pack', 'packs'):
        return 'pack'
    if u in ('pc', 'pcs', 'piece', 'pieces'):
        return 'pcs'
    return u


def display_unit(val, fallback='Pack'):
    raw = clean_txt(val)
    if not raw:
        return fallback
    if raw.lower() in ('catons', 'carton', 'cartons'):
        return 'Cartons'
    if raw.lower() in ('pack', 'packs'):
        return 'Pack'
    if raw.lower() in ('pc', 'pcs', 'piece', 'pieces'):
        return 'pcs'
    return raw


def product_lot_key(product_name, lot_serial):
    """คีย์คำนวณยอดคงเหลือ: สินค้าเดียวกัน + Lot Serial ตรงกัน"""
    name_low = clean_txt(product_name).lower()
    lot_low = (clean_txt(lot_serial) or '-').lower()
    return (name_low, lot_low)


# โครงสร้างคอลัมน์ชีต DATA_WH (11 คอลัมน์: A ถึง K)
# 0:A Date-Time | 1:B Location | 2:C Status | 3:D Item code | 4:E Product Name.
# 5:F Pallet No. | 6:G Lot Serial | 7:H Qty. | 8:I Unit | 9:J Balance | 10:K Unit

def compute_enriched_rows(all_rows):
    """คำนวณยอดคงเหลือสะสมรายบรรทัดจาก สินค้าเดียวกัน + Lot Serial ตรงกัน"""
    if len(all_rows) <= 1:
        return []

    running_balance = {}
    enriched_rows = []

    for row in all_rows[1:]:
        if len(row) >= 9:
            row_time = clean_txt(row[0])
            row_location = clean_txt(row[1]) or '-'
            status = clean_txt(row[2])
            item_code = clean_txt(row[3])
            product_name = clean_txt(row[4])
            pallet_no = clean_txt(row[5]) or '-'
            lot_serial = clean_txt(row[6])
            qty = clean_txt(row[7])
            raw_unit = clean_txt(row[8])

            st_low = status.lower()
            u_disp = display_unit(raw_unit, 'Pack')
            qty_num = parse_qty(qty)
            key = product_lot_key(product_name, lot_serial)

            if st_low == 'inbound':
                running_balance[key] = running_balance.get(key, 0.0) + qty_num
            elif st_low == 'outbound':
                running_balance[key] = running_balance.get(key, 0.0) - qty_num

            bal_val = format_qty(running_balance.get(key, 0.0))
            bal_str = str(bal_val)

            enriched_rows.append({
                'timestamp': row_time,
                'location': row_location,
                'status': status,
                'item_code': item_code,
                'product_name': product_name,
                'pallet_no': pallet_no,
                'lot_serial': lot_serial,
                'quantity': qty,
                'unit': u_disp,
                'balance': bal_str,
                'balance_val': bal_val,
                'balance_unit': u_disp
            })

    return enriched_rows


def sync_all_balances_in_sheet(sheet, all_rows=None, normalize_existing_units=True):
    """เขียนยอดคงเหลือสะสมรายบรรทัดลงคอลัมน์ J (Balance) และ K (Unit) บน Google Sheets"""
    if all_rows is None:
        all_rows = sheet.get_all_values()

    if len(all_rows) <= 1:
        return []

    enriched_rows = compute_enriched_rows(all_rows)
    jk_updates = []
    unit_col_updates = []

    for idx, item in enumerate(enriched_rows, start=2):
        row = all_rows[idx - 1]
        raw_unit = clean_txt(row[8]) if len(row) >= 9 else ''
        u_disp = item['balance_unit']
        bal_val = item['balance_val']
        bal_str = item['balance']

        if normalize_existing_units and raw_unit and raw_unit != u_disp:
            unit_col_updates.append({
                'range': f'I{idx}',
                'values': [[u_disp]]
            })

        current_j = clean_txt(row[9]) if len(row) >= 10 else ''
        current_k = clean_txt(row[10]) if len(row) >= 11 else ''
        if current_j != bal_str or current_k != u_disp:
            jk_updates.append({
                'range': f'J{idx}:K{idx}',
                'values': [[bal_val, u_disp]]
            })

    if unit_col_updates:
        sheet.batch_update(unit_col_updates, value_input_option='USER_ENTERED')
    if jk_updates:
        sheet.batch_update(jk_updates, value_input_option='USER_ENTERED')

    return enriched_rows


def backfill_missing_pallets(sheet):
    """เติมเลขพาเลทอัตโนมัติให้แถวเก่าที่คอลัมน์ F ยังว่างอยู่ โดยจับคู่ Inbound/Outbound ตามล็อกและสินค้า"""
    all_rows = sheet.get_all_values()
    if len(all_rows) <= 1:
        return 0

    # หาเลขพาเลทสูงสุดที่มีอยู่แล้วในชีต (รูปแบบ PL01, PL02, ...)
    max_num = 0
    for row in all_rows[1:]:
        if len(row) >= 6:
            p_val = clean_txt(row[5]).upper()
            if p_val.startswith('PL') and p_val[2:].isdigit():
                max_num = max(max_num, int(p_val[2:]))

    active_pallet_by_slot = {}
    pallet_updates = []

    for idx, row in enumerate(all_rows[1:], start=2):
        if len(row) < 9:
            continue
        loc = clean_txt(row[1]).lower()
        status = clean_txt(row[2]).lower()
        code = clean_txt(row[3]).lower()
        lot = (clean_txt(row[6]) or '-').lower()
        existing_pallet = clean_txt(row[5])
        slot_key = (loc, code, lot)

        if existing_pallet:
            if status == 'inbound':
                active_pallet_by_slot[slot_key] = existing_pallet
            continue

        if status == 'inbound':
            max_num += 1
            assigned_pallet = f"PL{max_num:02d}"
            active_pallet_by_slot[slot_key] = assigned_pallet
        elif status == 'outbound':
            assigned_pallet = active_pallet_by_slot.get(slot_key)
            if not assigned_pallet:
                max_num += 1
                assigned_pallet = f"PL{max_num:02d}"
        else:
            max_num += 1
            assigned_pallet = f"PL{max_num:02d}"

        pallet_updates.append({
            'range': f'F{idx}',
            'values': [[assigned_pallet]]
        })

    if pallet_updates:
        sheet.batch_update(pallet_updates, value_input_option='USER_ENTERED')

    return len(pallet_updates)


@app.route('/')
@login_required
def index():
    location = request.args.get('location', '').strip()
    success = request.args.get('success', '').strip()
    search_query = request.args.get('q', '').strip()
    start_date = request.args.get('start_date', '').strip()
    end_date = request.args.get('end_date', '').strip()
    search_results = []

    dashboard_stats = {
        'total_inbound': 0,
        'total_outbound': 0,
        'total_balance': 0,
        'active_skus': 0,
        'occupied_locations': 0
    }
    dashboard_items = []
    location_summary = []
    recent_movements = []
    occupied_location_details = {}

    try:
        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()

        enriched_rows = compute_enriched_rows(all_rows)

        lot_map = {}
        loc_stock_map = {}
        sum_in = 0.0
        sum_out = 0.0

        for item in enriched_rows:
            row_location = item['location']
            status = item['status']
            item_code = item['item_code']
            product_name = item['product_name']
            pallet_no = item['pallet_no']
            lot_serial = item['lot_serial']
            qty = item['quantity']
            unit = item['unit']
            u_disp = display_unit(unit, 'Pack')

            st_low = status.lower()
            qty_num = parse_qty(qty)
            key = product_lot_key(product_name, lot_serial)

            if st_low == 'inbound':
                sum_in += qty_num
            elif st_low == 'outbound':
                sum_out += qty_num

            if product_name or item_code:
                lot_label = lot_serial or '-'
                if key not in lot_map:
                    lot_map[key] = {
                        'item_code': item_code or '-',
                        'product_name': product_name or '-',
                        'lot_serial': lot_label,
                        'unit': u_disp,
                        'inbound': 0.0,
                        'outbound': 0.0,
                        'balance': 0.0,
                        'locations': set(),
                        'pallets': set()
                    }
                if pallet_no and pallet_no != '-':
                    lot_map[key]['pallets'].add(pallet_no)
                if st_low == 'inbound':
                    lot_map[key]['inbound'] += qty_num
                    lot_map[key]['balance'] += qty_num
                    if row_location and row_location != '-':
                        lot_map[key]['locations'].add(row_location)
                elif st_low == 'outbound':
                    lot_map[key]['outbound'] += qty_num
                    lot_map[key]['balance'] -= qty_num

            if row_location and row_location not in ('-', 'ไม่ได้ระบุพิกัด'):
                l_key = (row_location.lower(), product_name.lower(), (lot_serial or '-').lower(), (pallet_no or '-').lower())
                if l_key not in loc_stock_map:
                    loc_stock_map[l_key] = {
                        'location': row_location,
                        'item_code': item_code or '-',
                        'product_name': product_name or '-',
                        'pallet_no': pallet_no or '-',
                        'lot_serial': lot_serial or '-',
                        'unit': u_disp,
                        'balance': 0.0
                    }
                if st_low == 'inbound':
                    loc_stock_map[l_key]['balance'] += qty_num
                elif st_low == 'outbound':
                    loc_stock_map[l_key]['balance'] -= qty_num

        total_bal_sum = 0.0
        active_sku_count = 0
        for info in lot_map.values():
            bal_clean = max(info['balance'], 0.0)
            total_bal_sum += bal_clean
            if bal_clean > 0:
                active_sku_count += 1
            dashboard_items.append({
                'item_code': info['item_code'],
                'product_name': info['product_name'],
                'pallet_no': ', '.join(sorted(info['pallets'])) if info['pallets'] else '-',
                'lot_serial': info['lot_serial'],
                'inbound': format_qty(info['inbound']),
                'outbound': format_qty(info['outbound']),
                'balance': format_qty(info['balance']),
                'unit': info['unit'],
                'locations': ', '.join(sorted(info['locations'])) if info['locations'] else '-'
            })

        occupied_locs = set()
        for l_info in loc_stock_map.values():
            if l_info['balance'] > 0:
                occupied_locs.add(l_info['location'])
                bal_fmt = format_qty(l_info['balance'])
                loc_entry = {
                    'location': l_info['location'],
                    'item_code': l_info['item_code'],
                    'product_name': l_info['product_name'],
                    'pallet_no': l_info['pallet_no'],
                    'lot_serial': l_info['lot_serial'],
                    'balance': bal_fmt,
                    'unit': l_info['unit']
                }
                location_summary.append(loc_entry)
                loc_upper = l_info['location'].strip().upper()
                occupied_location_details.setdefault(loc_upper, []).append(loc_entry)

        dashboard_stats = {
            'total_inbound': format_qty(sum_in),
            'total_outbound': format_qty(sum_out),
            'total_balance': format_qty(total_bal_sum),
            'active_skus': active_sku_count,
            'occupied_locations': len(occupied_locs)
        }

        recent_movements = list(reversed(enriched_rows[-10:]))

        for item in enriched_rows:
            row_time = item['timestamp']
            row_location = item['location']
            status = item['status']
            item_code = item['item_code']
            product_name = item['product_name']
            pallet_no = item['pallet_no']
            lot_serial = item['lot_serial']

            row_date = row_time.split(' ')[0] if ' ' in row_time else ''

            match_query = True
            match_date = True

            if search_query:
                q_lower = search_query.lower()
                if (
                    q_lower not in item_code.lower()
                    and q_lower not in product_name.lower()
                    and q_lower not in pallet_no.lower()
                    and q_lower not in lot_serial.lower()
                    and q_lower not in row_location.lower()
                    and q_lower not in status.lower()
                ):
                    match_query = False

            if start_date and end_date and row_date:
                if not (start_date <= row_date <= end_date):
                    match_date = False
            elif start_date and row_date:
                if row_date < start_date:
                    match_date = False
            elif end_date and row_date:
                if row_date > end_date:
                    match_date = False

            if (search_query or start_date or end_date) and match_query and match_date:
                search_results.append(item)
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการค้นหา: {e}")

    return render_template(
        'index.html',
        location=location,
        success=success,
        search_results=search_results,
        search_query=search_query,
        start_date=start_date,
        end_date=end_date,
        dashboard_stats=dashboard_stats,
        dashboard_items=dashboard_items,
        location_summary=location_summary,
        recent_movements=recent_movements,
        occupied_location_details=occupied_location_details
    )


@app.route('/recalc_balance')
@login_required
def recalc_balance():
    try:
        sheet = get_google_sheet('DATA_WH')
        rows = sync_all_balances_in_sheet(sheet, normalize_existing_units=True)
        return jsonify({'success': True, 'updated_rows': len(rows)})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/backfill_pallets')
@login_required
def backfill_pallets_route():
    try:
        sheet = get_google_sheet('DATA_WH')
        updated_count = backfill_missing_pallets(sheet)
        rows = sync_all_balances_in_sheet(sheet, normalize_existing_units=True)
        return jsonify({
            'success': True,
            'updated_pallets': updated_count,
            'updated_rows': len(rows),
            'message': f'เติมเลขพาเลทให้ข้อมูลเก่าเรียบร้อยแล้ว ({updated_count} แถว)'
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/fix_sheet_history')
@login_required
def fix_sheet_history():
    try:
        sheet = get_google_sheet('DATA_WH')
        updated_pallets = backfill_missing_pallets(sheet)
        all_rows = sheet.get_all_values()
        if len(all_rows) > 1:
            sheet.update('F1', [['Pallet No.']], value_input_option='USER_ENTERED')
            sheet.update('J1:K1', [['Balance', 'Unit']], value_input_option='USER_ENTERED')
        rows = sync_all_balances_in_sheet(sheet, all_rows=all_rows, normalize_existing_units=True)
        return jsonify({
            'success': True,
            'fixed_rows': len(rows),
            'updated_pallets': updated_pallets,
            'message': f'อัปเดตเลขพาเลท ({updated_pallets} แถว) และ Balance ในชีต DATA_WH เรียบร้อยแล้ว'
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/check_location_stock')
@login_required
def check_location_stock():
    loc = request.args.get('location', '').strip()
    if not loc:
        return jsonify({'success': False, 'items': []})

    try:
        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()

        stock_map = {}
        for row in all_rows[1:]:
            if len(row) >= 9:
                row_loc = clean_txt(row[1])
                if row_loc.lower() != loc.lower():
                    continue

                status = clean_txt(row[2]).lower()
                item_code = clean_txt(row[3])
                product_name = clean_txt(row[4])
                pallet_no = clean_txt(row[5]) or '-'
                lot_serial = clean_txt(row[6])
                qty = parse_qty(row[7])
                unit = display_unit(row[8], 'Pack')

                key = (item_code.lower(), product_name.lower(), pallet_no.lower(), lot_serial.lower(), norm_unit(unit))
                if key not in stock_map:
                    stock_map[key] = {
                        'item_code': item_code,
                        'product_name': product_name,
                        'pallet_no': pallet_no,
                        'lot_serial': lot_serial,
                        'unit': unit,
                        'balance': 0.0
                    }

                if status == 'inbound':
                    stock_map[key]['balance'] += qty
                elif status == 'outbound':
                    stock_map[key]['balance'] -= qty

        active_items = []
        for item in stock_map.values():
            if item['balance'] > 0:
                active_items.append({
                    'item_code': item['item_code'],
                    'product_name': item['product_name'],
                    'pallet_no': item['pallet_no'],
                    'lot_serial': item['lot_serial'],
                    'quantity': format_qty(item['balance']),
                    'unit': item['unit']
                })

        return jsonify({
            'success': True,
            'location': loc,
            'has_stock': len(active_items) > 0,
            'items': active_items
        })
    except Exception as e:
        print(f"Error check_location_stock: {e}")
        return jsonify({'success': False, 'items': []})


@app.route('/get_product_info')
@login_required
def get_product_info():
    raw_code = request.args.get('code', '').strip()
    code = raw_code.lower()
    if not code:
        return jsonify({'success': False, 'message': 'ไม่ได้ระบุรหัสสินค้า'})

    try:
        master_sheet = get_google_sheet('Master_code')
        rows = master_sheet.get_all_values()
        for row in rows[1:]:
            if not row or len(row) < 3:
                continue
            row_code = clean_txt(row[0]).lower()
            if row_code == code:
                fg_name = clean_txt(row[1])
                unit = display_unit(row[2], 'Pack')
                kg_per_unit = clean_txt(row[3]) if len(row) > 3 and clean_txt(row[3]) else '1'
                return jsonify({
                    'success': True,
                    'item_code': clean_txt(row[0]),
                    'product_name': fg_name,
                    'description': fg_name,
                    'unit': unit,
                    'quantity': kg_per_unit
                })
    except Exception as e:
        print(f"Error fetching Master_code from Google Sheets: {e}")
        return jsonify({'success': False, 'message': f'เกิดข้อผิดพลาดในการดึงข้อมูลจาก Google Sheets: {e}'})

    return jsonify({'success': False, 'message': f'ไม่พบรหัส {raw_code} ในชีต Master_code'})


@app.route('/search_outbound')
@login_required
def search_outbound():
    code = request.args.get('code', '').strip()
    if not code:
        return jsonify({'success': False, 'has_stock': False, 'options': [], 'message': 'กรุณาระบุรหัสสินค้า'})

    try:
        master_sheet = get_google_sheet('Master_code')
        master_rows = master_sheet.get_all_values()
        master_found = False
        master_name = ""
        master_unit = "Pack"

        for row in master_rows[1:]:
            if len(row) >= 3 and clean_txt(row[0]).lower() == code.lower():
                master_found = True
                master_name = clean_txt(row[1])
                master_unit = display_unit(row[2], 'Pack')
                break

        data_sheet = get_google_sheet('DATA_WH')
        data_rows = data_sheet.get_all_values()

        stock_by_loc = {}
        ordered_keys = []
        has_any_data_row = False

        for row in data_rows[1:]:
            if len(row) >= 9 and clean_txt(row[3]).lower() == code.lower():
                has_any_data_row = True
                row_loc = clean_txt(row[1]) or 'ไม่ระบุพิกัด'
                status = clean_txt(row[2]).lower()
                prod_name = clean_txt(row[4]) or master_name or 'ไม่ระบุชื่อสินค้า'
                pallet_no = clean_txt(row[5]) or '-'
                lot_serial = clean_txt(row[6]) or '-'
                qty = parse_qty(row[7])
                row_unit_disp = display_unit(row[8], master_unit)

                key = (lot_serial.lower(), pallet_no.lower(), row_loc.lower(), norm_unit(row_unit_disp))
                if key not in stock_by_loc:
                    stock_by_loc[key] = {
                        'product_name': prod_name,
                        'pallet_no': pallet_no,
                        'lot_serial': lot_serial,
                        'location': row_loc,
                        'unit': row_unit_disp,
                        'balance': 0.0
                    }
                    ordered_keys.append(key)

                if status == 'inbound':
                    stock_by_loc[key]['balance'] += qty
                elif status == 'outbound':
                    stock_by_loc[key]['balance'] -= qty

        options = []
        for key in ordered_keys:
            info = stock_by_loc[key]
            if info['balance'] > 0:
                options.append({
                    'product_name': info['product_name'] or master_name,
                    'pallet_no': info['pallet_no'],
                    'lot_serial': info['lot_serial'],
                    'location': info['location'],
                    'balance': format_qty(info['balance']),
                    'unit': info['unit']
                })

        if options:
            return jsonify({
                'success': True,
                'has_stock': True,
                'item_code': code,
                'product_name': master_name or options[0]['product_name'],
                'unit': options[0]['unit'],
                'options': options
            })

        if has_any_data_row:
            return jsonify({
                'success': True,
                'has_stock': False,
                'reason': 'out_of_stock',
                'item_code': code,
                'product_name': master_name or 'ไม่ระบุชื่อสินค้า',
                'unit': master_unit,
                'options': [],
                'message': f'⚠️ รหัสสินค้า {code} ถูกเบิกจ่ายออกไปหมดแล้ว ไม่มีสต็อกคงเหลือให้เบิก'
            })

        if master_found:
            return jsonify({
                'success': True,
                'has_stock': False,
                'reason': 'no_inbound',
                'item_code': code,
                'product_name': master_name,
                'unit': master_unit,
                'options': [],
                'message': f'⚠️ ไม่พบยอดรับเข้าคงเหลือของรหัส {code} ({master_name}) ในคลังสินค้า'
            })

        return jsonify({
            'success': False,
            'has_stock': False,
            'reason': 'not_found',
            'item_code': code,
            'options': [],
            'message': f'❌ ไม่พบข้อมูลสินค้ารหัส {code} ในระบบ'
        })
    except Exception as e:
        print(f"Error search_outbound: {e}")

    return jsonify({'success': False, 'has_stock': False, 'options': [], 'message': 'เกิดข้อผิดพลาดในการค้นหาข้อมูล'})


@app.route('/submit', methods=['POST'])
@login_required
def submit():
    try:
        location = clean_txt(request.form.get('location', '')) or 'ไม่ได้ระบุพิกัด'
        status = clean_txt(request.form.get('status', ''))
        item_code = clean_txt(request.form.get('item_code', ''))
        product_name = clean_txt(request.form.get('product_name', ''))
        pallet_no = clean_txt(request.form.get('pallet_no', '')) or '-'
        lot_serial = clean_txt(request.form.get('lot_serial', ''))
        quantity = clean_txt(request.form.get('quantity', '1')) or '1'
        unit = display_unit(request.form.get('unit', ''), 'Pack')

        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()

        target_code = item_code.lower()
        target_lot = (lot_serial or '-').lower()
        target_pallet = (pallet_no or '-').lower()
        target_unit = norm_unit(unit)
        target_loc = clean_txt(location).lower()
        req_qty = parse_qty(quantity)

        if req_qty <= 0:
            return "จำนวนสินค้าต้องมากกว่า 0", 400

        if status.lower() == 'outbound':
            avail_qty = 0.0
            for row in all_rows[1:]:
                if len(row) >= 9 and clean_txt(row[3]).lower() == target_code:
                    r_loc = (clean_txt(row[1]) or 'ไม่ระบุพิกัด').lower()
                    r_st = clean_txt(row[2]).lower()
                    r_pallet = (clean_txt(row[5]) or '-').lower()
                    r_lot = (clean_txt(row[6]) or '-').lower()
                    r_qty = parse_qty(row[7])
                    r_unit = norm_unit(row[8])

                    same_loc_and_lot = (r_loc == target_loc and r_lot == target_lot)
                    same_pallet = (target_pallet == '-' or r_pallet == '-' or r_pallet == target_pallet)
                    same_unit = (not target_unit or not r_unit or r_unit == target_unit)
                    if same_loc_and_lot and same_pallet and same_unit:
                        if r_st == 'inbound':
                            avail_qty += r_qty
                        elif r_st == 'outbound':
                            avail_qty -= r_qty

            if avail_qty <= 0 or req_qty > avail_qty:
                return f"สินค้าไม่เพียงพอต่อการเบิก (คงเหลือ {format_qty(max(avail_qty, 0.0))} {unit})", 400

        lot_bal = 0.0
        target_key = product_lot_key(product_name, lot_serial)
        for row in all_rows[1:]:
            if len(row) >= 9:
                r_st = clean_txt(row[2]).lower()
                r_key = product_lot_key(row[4], row[6])
                r_qty = parse_qty(row[7])

                if r_key == target_key:
                    if r_st == 'inbound':
                        lot_bal += r_qty
                    elif r_st == 'outbound':
                        lot_bal -= r_qty

        if status.lower() == 'inbound':
            lot_bal += req_qty
        elif status.lower() == 'outbound':
            lot_bal -= req_qty

        new_balance_val = format_qty(lot_bal)

        utc_now = datetime.datetime.utcnow()
        th_now = utc_now + datetime.timedelta(hours=7)
        now = th_now.strftime('%Y-%m-%d %H:%M:%S')

        # บันทึกเรียงตามคอลัมน์ A ถึง K (คอลัมน์ F = Pallet No.)
        sheet.append_row([
            now,
            location,
            status,
            item_code,
            product_name,
            pallet_no,
            lot_serial,
            quantity,
            unit,
            new_balance_val,
            unit
        ])

        updated_all = sheet.get_all_values()
        sync_all_balances_in_sheet(sheet, updated_all, normalize_existing_units=True)

        return redirect(url_for('index', success='1'))
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการบันทึกข้อมูล: {e}")
        return f"เกิดข้อผิดพลาดในการบันทึกข้อมูลลง Google Sheets: {e}", 500


if __name__ == '__main__':
    app.run(debug=True)