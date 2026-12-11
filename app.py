import os
import re
import json
import datetime
from flask import Flask, render_template, request, redirect, url_for, jsonify
import gspread
from google.oauth2.service_account import Credentials

app = Flask(__name__)

SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets',
    'https://www.googleapis.com/auth/drive'
]

TH_TZ = datetime.timezone(datetime.timedelta(hours=7))


def get_google_sheet(sheet_name='DATA_WH'):
    if os.path.exists('credentials.json'):
        creds = Credentials.from_service_account_file('credentials.json', scopes=SCOPES)
    else:
        creds_json = os.environ.get('CREDENTIALS_JSON')
        if creds_json:
            creds_info = json.loads(creds_json)
            creds = Credentials.from_service_account_info(creds_info, scopes=SCOPES)
        else:
            raise Exception("ไม่พบไฟล์ credentials.json หรือตัวแปรสภาพแวดล้อม CREDENTIALS_JSON")

    client = gspread.authorize(creds)
    return client.open('Warehouse_Chacha').worksheet(sheet_name)


def parse_qty(val):
    try:
        return float(str(val).replace(',', '').strip())
    except Exception:
        return 0.0


def format_qty(num):
    val = round(float(num), 2)
    return int(val) if val.is_integer() else val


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
    low = raw.lower()
    if low in ('catons', 'carton', 'cartons'):
        return 'Cartons'
    if low in ('pack', 'packs'):
        return 'Pack'
    if low in ('pc', 'pcs', 'piece', 'pieces'):
        return 'pcs'
    return raw


def product_lot_key(product_name, lot_serial):
    name_low = clean_txt(product_name).lower()
    lot_low = (clean_txt(lot_serial) or '-').lower()
    return (name_low, lot_low)


def detect_column_map(header_row):
    """ตรวจจับตำแหน่งคอลัมน์จริงจากหัวตารางแถวที่ 1 ของชีต DATA_WH"""
    col_map = {
        'timestamp': 0,
        'location': 1,
        'status': 2,
        'item_code': 3,
        'product_name': 4,
        'pallet_no': 5,
        'lot_serial': 6,
        'quantity': 7,
        'unit': 8,
        'balance': 9,
        'balance_unit': 10
    }
    if not header_row:
        return col_map

    for idx, h in enumerate(header_row):
        h_low = clean_txt(h).lower()
        if 'time' in h_low or 'date' in h_low or 'วัน' in h_low:
            col_map['timestamp'] = idx
        elif 'loc' in h_low or 'พิกัด' in h_low:
            col_map['location'] = idx
        elif 'stat' in h_low or 'สถานะ' in h_low:
            col_map['status'] = idx
        elif 'code' in h_low or 'รหัส' in h_low:
            col_map['item_code'] = idx
        elif 'prod' in h_low or 'name' in h_low or 'ชื่อ' in h_low:
            col_map['product_name'] = idx
        elif 'pallet' in h_low or 'พาเลท' in h_low:
            col_map['pallet_no'] = idx
        elif 'lot' in h_low or 'serial' in h_low or 'ล็อต' in h_low:
            col_map['lot_serial'] = idx
        elif 'qty' in h_low or 'quant' in h_low or 'จำนวน' in h_low:
            col_map['quantity'] = idx
        elif h_low in ('unit', 'หน่วย') and idx <= 8:
            col_map['unit'] = idx
        elif 'bal' in h_low and 'unit' not in h_low:
            col_map['balance'] = idx
        elif ('bal' in h_low and 'unit' in h_low) or (h_low in ('unit', 'หน่วย') and idx >= 9):
            col_map['balance_unit'] = idx

    return col_map


def col_letter(idx):
    return chr(ord('A') + idx)


def get_cell(row, idx):
    return clean_txt(row[idx]) if 0 <= idx < len(row) else ''


def compute_enriched_rows(all_rows):
    if not all_rows or len(all_rows) <= 1:
        return []

    cmap = detect_column_map(all_rows[0])
    running_balance = {}
    enriched_rows = []

    for row in all_rows[1:]:
        row_time = get_cell(row, cmap['timestamp'])
        row_location = get_cell(row, cmap['location']) or '-'
        status = get_cell(row, cmap['status'])
        item_code = get_cell(row, cmap['item_code'])
        product_name = get_cell(row, cmap['product_name'])
        pallet_no = get_cell(row, cmap['pallet_no']) or '-'
        lot_serial = get_cell(row, cmap['lot_serial'])
        qty = get_cell(row, cmap['quantity'])
        raw_unit = get_cell(row, cmap['unit'])

        if not status and not item_code and not product_name:
            continue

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
    if all_rows is None:
        all_rows = sheet.get_all_values()

    if not all_rows or len(all_rows) <= 1:
        return []

    cmap = detect_column_map(all_rows[0])
    u_col = col_letter(cmap['unit'])
    b_col = col_letter(cmap['balance'])
    bu_col = col_letter(cmap['balance_unit'])

    enriched_rows = compute_enriched_rows(all_rows)
    bal_updates = []
    unit_col_updates = []

    for idx, item in enumerate(enriched_rows, start=2):
        row = all_rows[idx - 1]
        raw_unit = get_cell(row, cmap['unit'])
        u_disp = item['balance_unit']
        bal_val = item['balance_val']
        bal_str = item['balance']

        if normalize_existing_units and raw_unit and raw_unit != u_disp:
            unit_col_updates.append({
                'range': f'{u_col}{idx}',
                'values': [[u_disp]]
            })

        current_bal = get_cell(row, cmap['balance'])
        current_bu = get_cell(row, cmap['balance_unit'])
        if current_bal != bal_str or current_bu != u_disp:
            bal_updates.append({
                'range': f'{b_col}{idx}:{bu_col}{idx}',
                'values': [[bal_val, u_disp]]
            })

    if unit_col_updates:
        sheet.batch_update(unit_col_updates, value_input_option='USER_ENTERED')
    if bal_updates:
        sheet.batch_update(bal_updates, value_input_option='USER_ENTERED')

    return enriched_rows


@app.route('/')
def index():
    location = request.args.get('location', '').strip()
    success = request.args.get('success', '').strip()
    search_query = request.args.get('q', '').strip()
    start_date = request.args.get('start_date', '').strip()
    end_date = request.args.get('end_date', '').strip()
    search_results = []
    error_message = ""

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
            lot_serial = item['lot_serial']
            pallet_no = item['pallet_no']
            qty = item['quantity']
            u_disp = display_unit(item['unit'], 'Pack')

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
                        'locations': set()
                    }
                if st_low == 'inbound':
                    lot_map[key]['inbound'] += qty_num
                    lot_map[key]['balance'] += qty_num
                    if row_location and row_location != '-':
                        lot_map[key]['locations'].add(row_location)
                elif st_low == 'outbound':
                    lot_map[key]['outbound'] += qty_num
                    lot_map[key]['balance'] -= qty_num

            if row_location and row_location not in ('-', 'ไม่ได้ระบุพิกัด', 'ไม่ระบุพิกัด'):
                l_key = (row_location.lower(), product_name.lower(), (lot_serial or '-').lower(), (pallet_no or '-').lower())
                if l_key not in loc_stock_map:
                    loc_stock_map[l_key] = {
                        'location': row_location,
                        'item_code': item_code or '-',
                        'product_name': product_name or '-',
                        'lot_serial': lot_serial or '-',
                        'pallet_no': pallet_no or '-',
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
                    'lot_serial': l_info['lot_serial'],
                    'pallet_no': l_info['pallet_no'],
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

        if search_query or start_date or end_date:
            q_lower = search_query.lower()
            for item in enriched_rows:
                row_time = item['timestamp']
                row_date = row_time.split(' ')[0] if ' ' in row_time else ''

                if search_query:
                    if (
                        q_lower not in item['item_code'].lower()
                        and q_lower not in item['product_name'].lower()
                        and q_lower not in item['lot_serial'].lower()
                        and q_lower not in item['pallet_no'].lower()
                        and q_lower not in item['location'].lower()
                        and q_lower not in item['status'].lower()
                    ):
                        continue

                if start_date and row_date and row_date < start_date:
                    continue
                if end_date and row_date and row_date > end_date:
                    continue

                search_results.append(item)
    except Exception as e:
        error_message = str(e)
        print(f"เกิดข้อผิดพลาดในการโหลดข้อมูล: {e}")

    return render_template(
        'index.html',
        location=location,
        success=success,
        error_message=error_message,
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


@app.route('/next_pallet_no')
def next_pallet_no():
    today_str = datetime.datetime.now(TH_TZ).strftime('%Y%m%d')
    prefix = f"PLT-{today_str}-"
    max_seq = 0

    try:
        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()
        if all_rows:
            cmap = detect_column_map(all_rows[0])
            pattern = re.compile(rf'^PLT-{today_str}-(\d+)$', re.IGNORECASE)
            for row in all_rows[1:]:
                p_val = get_cell(row, cmap['pallet_no'])
                m = pattern.match(p_val)
                if m:
                    seq = int(m.group(1))
                    if seq > max_seq:
                        max_seq = seq
    except Exception as e:
        print(f"Error generating next pallet no: {e}")

    next_code = f"{prefix}{max_seq + 1:03d}"
    return jsonify({
        'success': True,
        'pallet_no': next_code,
        'date': today_str,
        'next_seq': max_seq + 1
    })


@app.route('/backfill_pallet_no')
def backfill_pallet_no():
    try:
        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()
        if not all_rows or len(all_rows) <= 1:
            return jsonify({'success': False, 'message': 'ไม่พบข้อมูลในชีต DATA_WH'})

        cmap = detect_column_map(all_rows[0])
        p_col = col_letter(cmap['pallet_no'])

        daily_seq = {}
        active_pallet_stack = {}
        updates = []

        for idx, row in enumerate(all_rows[1:], start=2):
            dt_str = get_cell(row, cmap['timestamp'])
            loc = get_cell(row, cmap['location'])
            status = get_cell(row, cmap['status']).lower()
            code = get_cell(row, cmap['item_code'])
            lot = get_cell(row, cmap['lot_serial']) or '-'
            existing_pallet = get_cell(row, cmap['pallet_no'])

            if not status and not code:
                continue

            date_part = dt_str.split(' ')[0].replace('-', '') if dt_str else '20261124'
            if len(date_part) != 8 or not date_part.isdigit():
                date_part = '20261124'

            match_key = (loc.lower(), code.lower(), lot.lower())

            if existing_pallet and existing_pallet != '-':
                m = re.match(rf'^PLT-{date_part}-(\d+)$', existing_pallet, re.IGNORECASE)
                if m:
                    daily_seq[date_part] = max(daily_seq.get(date_part, 0), int(m.group(1)))
                if status == 'inbound':
                    active_pallet_stack.setdefault(match_key, []).append(existing_pallet)
                continue

            assigned_pallet = ''
            if status == 'inbound':
                next_num = daily_seq.get(date_part, 0) + 1
                daily_seq[date_part] = next_num
                assigned_pallet = f"PLT-{date_part}-{next_num:03d}"
                active_pallet_stack.setdefault(match_key, []).append(assigned_pallet)
            elif status == 'outbound':
                if active_pallet_stack.get(match_key):
                    assigned_pallet = active_pallet_stack[match_key][-1]
                else:
                    next_num = daily_seq.get(date_part, 0) + 1
                    daily_seq[date_part] = next_num
                    assigned_pallet = f"PLT-{date_part}-{next_num:03d}"

            if assigned_pallet:
                updates.append({
                    'range': f'{p_col}{idx}',
                    'values': [[assigned_pallet]]
                })

        if updates:
            sheet.batch_update(updates, value_input_option='USER_ENTERED')

        sync_all_balances_in_sheet(sheet, normalize_existing_units=True)

        return jsonify({
            'success': True,
            'updated_pallets': len(updates),
            'message': f'เติมเลข Pallet No. ย้อนหลังเรียบร้อยแล้ว ({len(updates)} แถว)'
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/recalc_balance')
def recalc_balance():
    try:
        sheet = get_google_sheet('DATA_WH')
        rows = sync_all_balances_in_sheet(sheet, normalize_existing_units=True)
        return jsonify({'success': True, 'updated_rows': len(rows)})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/fix_sheet_history')
def fix_sheet_history():
    try:
        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()
        rows = sync_all_balances_in_sheet(sheet, all_rows=all_rows, normalize_existing_units=True)
        return jsonify({
            'success': True,
            'fixed_rows': len(rows),
            'message': f'คำนวณยอดคงเหลือในชีต DATA_WH เรียบร้อยแล้ว ({len(rows)} แถว)'
        })
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500


@app.route('/check_location_stock')
def check_location_stock():
    loc = request.args.get('location', '').strip()
    if not loc:
        return jsonify({'success': False, 'items': []})

    try:
        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()
        if not all_rows:
            return jsonify({'success': True, 'location': loc, 'has_stock': False, 'items': []})

        cmap = detect_column_map(all_rows[0])
        stock_map = {}

        for row in all_rows[1:]:
            row_loc = get_cell(row, cmap['location'])
            if row_loc.lower() != loc.lower():
                continue

            status = get_cell(row, cmap['status']).lower()
            item_code = get_cell(row, cmap['item_code'])
            product_name = get_cell(row, cmap['product_name'])
            pallet_no = get_cell(row, cmap['pallet_no']) or '-'
            lot_serial = get_cell(row, cmap['lot_serial'])
            qty = parse_qty(get_cell(row, cmap['quantity']))
            unit = display_unit(get_cell(row, cmap['unit']), 'Pack')

            key = (item_code.lower(), product_name.lower(), lot_serial.lower(), pallet_no.lower(), norm_unit(unit))
            if key not in stock_map:
                stock_map[key] = {
                    'item_code': item_code,
                    'product_name': product_name,
                    'lot_serial': lot_serial,
                    'pallet_no': pallet_no,
                    'unit': unit,
                    'balance': 0.0
                }

            if status == 'inbound':
                stock_map[key]['balance'] += qty
            elif status == 'outbound':
                stock_map[key]['balance'] -= qty

        active_items = [
            {
                'item_code': item['item_code'],
                'product_name': item['product_name'],
                'lot_serial': item['lot_serial'],
                'pallet_no': item['pallet_no'],
                'quantity': format_qty(item['balance']),
                'unit': item['unit']
            }
            for item in stock_map.values() if item['balance'] > 0
        ]

        return jsonify({
            'success': True,
            'location': loc,
            'has_stock': len(active_items) > 0,
            'items': active_items
        })
    except Exception as e:
        print(f"Error check_location_stock: {e}")
        return jsonify({'success': False, 'items': [], 'message': str(e)})


@app.route('/get_product_info')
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
def search_outbound():
    code = request.args.get('code', '').strip()
    if not code:
        return jsonify({'success': False, 'has_stock': False, 'options': [], 'message': 'กรุณาระบุรหัสสินค้าหรือ Pallet No.'})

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
        cmap = detect_column_map(data_rows[0]) if data_rows else detect_column_map([])

        stock_by_loc = {}
        ordered_keys = []
        has_any_data_row = False
        q_low = code.lower()

        for row in data_rows[1:]:
            r_code = get_cell(row, cmap['item_code'])
            r_pallet = get_cell(row, cmap['pallet_no']) or '-'
            if not r_code:
                continue

            if r_code.lower() == q_low or (r_pallet != '-' and r_pallet.lower() == q_low):
                has_any_data_row = True
                row_loc = get_cell(row, cmap['location']) or 'ไม่ระบุพิกัด'
                status = get_cell(row, cmap['status']).lower()
                prod_name = get_cell(row, cmap['product_name']) or master_name or 'ไม่ระบุชื่อสินค้า'
                lot_serial = get_cell(row, cmap['lot_serial']) or '-'
                qty = parse_qty(get_cell(row, cmap['quantity']))
                row_unit_disp = display_unit(get_cell(row, cmap['unit']), master_unit)

                key = (r_code.lower(), lot_serial.lower(), row_loc.lower(), r_pallet.lower(), norm_unit(row_unit_disp))
                if key not in stock_by_loc:
                    stock_by_loc[key] = {
                        'item_code': r_code,
                        'product_name': prod_name,
                        'lot_serial': lot_serial,
                        'location': row_loc,
                        'pallet_no': r_pallet,
                        'unit': row_unit_disp,
                        'balance': 0.0
                    }
                    ordered_keys.append(key)

                if status == 'inbound':
                    stock_by_loc[key]['balance'] += qty
                elif status == 'outbound':
                    stock_by_loc[key]['balance'] -= qty

        options = [
            {
                'item_code': stock_by_loc[key]['item_code'],
                'product_name': stock_by_loc[key]['product_name'] or master_name,
                'lot_serial': stock_by_loc[key]['lot_serial'],
                'location': stock_by_loc[key]['location'],
                'pallet_no': stock_by_loc[key]['pallet_no'],
                'balance': format_qty(stock_by_loc[key]['balance']),
                'unit': stock_by_loc[key]['unit']
            }
            for key in ordered_keys if stock_by_loc[key]['balance'] > 0
        ]

        if options:
            return jsonify({
                'success': True,
                'has_stock': True,
                'item_code': options[0]['item_code'],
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
                'message': f'⚠️ รหัส {code} ถูกเบิกจ่ายออกไปหมดแล้ว ไม่มีสต็อกคงเหลือให้เบิก'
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
            'message': f'❌ ไม่พบข้อมูลรหัสสินค้าหรือ Pallet No. "{code}" ในระบบ'
        })
    except Exception as e:
        print(f"Error search_outbound: {e}")
        return jsonify({'success': False, 'has_stock': False, 'options': [], 'message': f'เกิดข้อผิดพลาดในการค้นหาข้อมูล: {e}'})


@app.route('/submit', methods=['POST'])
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

        req_qty = parse_qty(quantity)
        if req_qty <= 0:
            return "จำนวนสินค้าต้องมากกว่า 0", 400

        sheet = get_google_sheet('DATA_WH')
        all_rows = sheet.get_all_values()
        cmap = detect_column_map(all_rows[0]) if all_rows else detect_column_map([])

        target_code = item_code.lower()
        target_lot = (lot_serial or '-').lower()
        target_pallet = (pallet_no or '-').lower()
        target_unit = norm_unit(unit)
        target_loc = clean_txt(location).lower()

        if status.lower() == 'outbound':
            avail_qty = 0.0
            for row in all_rows[1:]:
                if get_cell(row, cmap['item_code']).lower() == target_code:
                    r_loc = (get_cell(row, cmap['location']) or 'ไม่ระบุพิกัด').lower()
                    r_st = get_cell(row, cmap['status']).lower()
                    r_pallet = (get_cell(row, cmap['pallet_no']) or '-').lower()
                    r_lot = (get_cell(row, cmap['lot_serial']) or '-').lower()
                    r_qty = parse_qty(get_cell(row, cmap['quantity']))
                    r_unit = norm_unit(get_cell(row, cmap['unit']))

                    same_loc_lot_pallet = (r_loc == target_loc and r_lot == target_lot and r_pallet == target_pallet)
                    same_unit = (not target_unit or not r_unit or r_unit == target_unit)
                    if same_loc_lot_pallet and same_unit:
                        if r_st == 'inbound':
                            avail_qty += r_qty
                        elif r_st == 'outbound':
                            avail_qty -= r_qty

            if avail_qty <= 0 or req_qty > avail_qty:
                return f"สินค้าไม่เพียงพอต่อการเบิก (คงเหลือ {format_qty(max(avail_qty, 0.0))} {unit})", 400

        lot_bal = 0.0
        target_key = product_lot_key(product_name, lot_serial)
        for row in all_rows[1:]:
            r_st = get_cell(row, cmap['status']).lower()
            r_key = product_lot_key(get_cell(row, cmap['product_name']), get_cell(row, cmap['lot_serial']))
            r_qty = parse_qty(get_cell(row, cmap['quantity']))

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
        now = datetime.datetime.now(TH_TZ).strftime('%Y-%m-%d %H:%M:%S')

        new_row = [''] * 11
        new_row[cmap['timestamp']] = now
        new_row[cmap['location']] = location
        new_row[cmap['status']] = status
        new_row[cmap['item_code']] = item_code
        new_row[cmap['product_name']] = product_name
        new_row[cmap['pallet_no']] = pallet_no
        new_row[cmap['lot_serial']] = lot_serial
        new_row[cmap['quantity']] = quantity
        new_row[cmap['unit']] = unit
        new_row[cmap['balance']] = new_balance_val
        new_row[cmap['balance_unit']] = unit

        sheet.append_row(new_row, value_input_option='USER_ENTERED')

        all_rows.append([str(x) for x in new_row])
        sync_all_balances_in_sheet(sheet, all_rows, normalize_existing_units=True)

        return redirect(url_for('index', success='1'))
    except Exception as e:
        print(f"เกิดข้อผิดพลาดในการบันทึกข้อมูล: {e}")
        return f"เกิดข้อผิดพลาดในการบันทึกข้อมูลลง Google Sheets: {e}", 500


if __name__ == '__main__':
    app.run(debug=True)