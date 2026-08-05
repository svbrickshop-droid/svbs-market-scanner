"""
=============================================================
SV BRICK SHOP — BrickLink Market Price Scanner (v3 - resumable)
=============================================================
Created by SV BRICK SHOP
YouTube:    youtube.com/@svbrickshop
Instagram:  https://www.instagram.com/sv_brick_shop/
BrickLink:  https://store.bricklink.com/svbrickshop
BrickOwl:   https://svbrickshop.brickowl.com/
=============================================================
SETUP:
1. pip install requests requests-oauthlib openpyxl
2. Fill in API keys below (lines 38-41)
3. Set your inventory filename (line 43)
4. Run: python bricklink_market_scan.py

If interrupted, just run again — it picks up where it left off.
=============================================================

A NOTE BEFORE YOU START:
I had zero Python experience when I built this — I had it explained
to me step by step like I was five, error by error, until it worked.
If I could get this running, you probably can too. Take your time
with the setup steps, read the error messages, they usually tell you
exactly what's wrong (mine mostly did).

That said — this is a free tool I'm sharing as-is, not a supported
product. I can't offer 1:1 troubleshooting in the comments or DMs.
If you want something with a proper support team and interface
instead, BrickEconomy and Bricqer both offer similar market-pricing
tools as paid services — genuinely solid options if you'd rather pay
for polish and support than debug a Python script yourself. This is
just the free, DIY route for anyone who doesn't mind getting their
hands a little dirty.
=============================================================
"""

CONSUMER_KEY    = "PASTE_YOUR_CONSUMER_KEY_HERE"
CONSUMER_SECRET = "PASTE_YOUR_CONSUMER_SECRET_HERE"
TOKEN_VALUE     = "PASTE_YOUR_TOKEN_VALUE_HERE"
TOKEN_SECRET    = "PASTE_YOUR_TOKEN_SECRET_HERE"

INVENTORY_FILE = "invcsv_3.csv"
OUTPUT_FILE    = "market_scan_results.xlsx"
PROGRESS_FILE  = "scan_progress.json"
PAUSE_SECONDS  = 0.5

COLOR_MAP = {
    "(not applicable)": 0, "n/a": 0, "not applicable": 0,
    "aqua": 41, "black": 11, "blue": 7, "blue violet": 97,
    "bright green": 36, "bright light blue": 105,
    "bright light orange": 110, "bright light yellow": 103,
    "bright pink": 104, "brown": 8,
    "chrome antique brass": 57, "chrome black": 122,
    "chrome blue": 52, "chrome gold": 21, "chrome green": 64,
    "chrome pink": 82, "chrome silver": 22, "copper": 84,
    "coral": 220, "dark aqua": 166, "dark azure": 153,
    "dark blue": 63, "dark bluish gray": 85, "dark brown": 120,
    "dark flesh": 91, "dark gray": 10, "dark green": 80,
    "dark nougat": 225, "dark orange": 68, "dark pink": 47,
    "dark purple": 89, "dark red": 59, "dark salmon": 231,
    "dark tan": 69, "dark turquoise": 39, "dark yellow": 161,
    "earth orange": 29, "fabuland brown": 106,
    "fabuland orange": 160, "flat dark gold": 81,
    "flat silver": 95, "flesh": 28,
    "glitter trans-clear": 101, "glitter trans-dark pink": 100,
    "glitter trans-light blue": 233, "glitter trans-purple": 102,
    "glow in dark opaque": 46, "glow in dark trans": 118,
    "glow in dark white": 159, "green": 6,
    "lavender": 154, "light aqua": 152, "light blue": 62,
    "light bluish gray": 86, "light brown": 216, "light flesh": 90,
    "light gray": 9, "light green": 38, "light lime": 35,
    "light nougat": 78, "light orange": 32, "light pink": 56,
    "light purple": 93, "light salmon": 26, "light turquoise": 40,
    "light violet": 44, "light yellow": 33, "lime": 34,
    "maersk blue": 72, "magenta": 71, "medium azure": 156,
    "medium blue": 42, "medium brown": 229,
    "medium dark flesh": 150, "medium dark pink": 94,
    "medium green": 37, "medium lavender": 157,
    "medium lime": 76, "medium nougat": 168,
    "medium orange": 31, "medium tan": 241,
    "medium violet": 73, "metallic copper": 223,
    "metallic gold": 65, "metallic silver": 67,
    "milky white": 60, "neon yellow": 236, "nougat": 28,
    "ochre yellow": 233, "olive green": 155, "orange": 4,
    "pearl copper": 230, "pearl dark gray": 77, "pearl gold": 115,
    "pearl light gold": 61, "pearl light gray": 66,
    "pearl red": 235, "pearl very light gray": 119,
    "pearl white": 83, "pink": 23, "purple": 93,
    "red": 5, "reddish brown": 88, "reddish gold": 235,
    "reddish lilac": 227, "reddish orange": 237, "rust": 27,
    "royal blue (old blue-violet)": 97,
    "salmon": 25, "sand blue": 55, "sand green": 48,
    "sand purple": 54, "sand red": 58, "sand yellow": 19,
    "satin trans-black": 243, "satin trans-brown": 245,
    "satin trans-clear": 242, "satin trans-dark blue": 244,
    "satin trans-dark pink": 246, "satin trans-light blue": 247,
    "sky blue": 87, "speckle black-copper": 116,
    "speckle black-gold": 151, "speckle black-silver": 111,
    "speckle dbgray-silver": 117, "tan": 2, "teal": 173,
    "trans-black": 13, "trans-bright green": 108,
    "trans-brown": 234, "trans-clear": 12,
    "trans-dark blue": 14, "trans-dark pink": 50,
    "trans-green": 20, "trans-light blue": 15,
    "trans-light orange": 164, "trans-light purple": 114,
    "trans-medium blue": 74, "trans-neon green": 16,
    "trans-neon orange": 18, "trans-neon yellow": 121,
    "trans-orange": 98, "trans-pink": 107, "trans-purple": 51,
    "trans-red": 17, "trans-very light blue": 113,
    "trans-yellow": 19, "very light bluish gray": 99,
    "very light gray": 49, "very light orange": 96,
    "violet": 43, "warm gold": 226, "warm tan": 228,
    "white": 1, "yellow": 3, "yellowish green": 158,
}

import csv, time, json, os, sys
from collections import defaultdict

try:
    from requests_oauthlib import OAuth1Session
except ImportError:
    print("\n[ERROR] Run: pip install requests requests-oauthlib openpyxl")
    input("\nPress Enter to close..."); sys.exit(1)
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("\n[ERROR] Run: pip install openpyxl")
    input("\nPress Enter to close..."); sys.exit(1)


def parse_price(s):
    try: return float(s.replace('€','').replace(',','.').replace('$','').strip() or '0')
    except: return 0.0

def parse_sale(s):
    try: return int(s.replace('%','').strip() or '0')
    except: return 0

def get_item_type(cat):
    c = cat.lower()
    if 'minifig' in c: return 'MINIFIG'
    if 'set' in c and 'parts' not in c: return 'SET'
    return 'PART'

def get_color_id(name):
    n = name.strip().lower()
    if n in COLOR_MAP: return COLOR_MAP[n]
    for k, v in COLOR_MAP.items():
        if n in k or k in n: return v
    return None

def load_inventory(fp):
    items = []
    with open(fp, 'r', encoding='utf-8-sig') as f:
        for row in csv.DictReader(f):
            lid = row.get('Lot ID','').strip()
            if not lid: continue
            try: price = parse_price(row.get('Price','0'))
            except: price = 0
            try: qty = int(row.get('Quantity','0').strip() or '0')
            except: qty = 0
            sale = parse_sale(row.get('Sale','0'))
            cat = row.get('Category','').strip()
            items.append({
                'lot_id': lid, 'item_no': row.get('Item No','').strip(),
                'color': row.get('Color','').strip(),
                'condition': row.get('Condition','').strip(),
                'cond_code': 'N' if row.get('Condition','').strip() == 'New' else 'U',
                'category': cat, 'description': row.get('Description','').strip(),
                'price': price, 'qty': qty, 'sale': sale,
                'effective_price': price * (1 - sale / 100),
                'item_type': get_item_type(cat),
            })
    return items

def load_progress():
    if os.path.exists(PROGRESS_FILE):
        try:
            with open(PROGRESS_FILE, 'r') as f:
                return json.load(f)
        except:
            return {}
    return {}

def save_progress(data):
    with open(PROGRESS_FILE, 'w') as f:
        json.dump(data, f)

def fetch_price_guide(session, item_type, item_no, color_id, cond_code, guide_type='sold'):
    url = f"https://api.bricklink.com/api/store/v1/items/{item_type}/{item_no}/price"
    params = {
        'guide_type': guide_type, 'new_or_used': cond_code,
        'currency_code': 'EUR', 'region': 'europe',
    }
    if color_id is not None and (color_id > 0 or item_type == 'PART'):
        params['color_id'] = color_id

    try:
        resp = session.get(url, params=params, timeout=30)
        if resp.status_code == 200:
            data = resp.json()
            meta = data.get('meta', {})
            code = meta.get('code', 0)
            if code == 200 or str(code) == '200':
                return data.get('data', {})
        elif resp.status_code == 429:
            print(f"\n  [RATE LIMITED] Waiting 120 seconds...")
            time.sleep(120)
            return fetch_price_guide(session, item_type, item_no, color_id, cond_code, guide_type)
        return None
    except Exception as e:
        print(f"\n  [NETWORK ERROR] {e} — retrying in 30s...")
        time.sleep(30)
        try:
            return fetch_price_guide(session, item_type, item_no, color_id, cond_code, guide_type)
        except:
            return None


def build_spreadsheet(items, market_data, output_file):
    wb = Workbook()
    ws = wb.active
    ws.title = "Market Comparison"
    columns = [
        ('Lot ID', 12), ('Item No', 13), ('Type', 7), ('Color', 20),
        ('Condition', 6), ('Description', 40), ('Qty', 6),
        ('Your Price', 10), ('Your Disc %', 9), ('Your Eff Price', 11),
        ('Sold 6m Avg', 10), ('Sold 6m Min', 10), ('Sold 6m Max', 10),
        ('Sold 6m Units', 9), ('Sold 6m Lots', 9),
        ('Stock Avg', 10), ('Stock Min', 10), ('Stock Max', 10),
        ('Stock Units', 9), ('Stock Lots', 9),
        ('vs Sold Avg', 10), ('vs Sold Avg %', 10),
        ('vs Stock Min', 10), ('vs Stock Min %', 10),
        ('VERDICT', 18), ('Suggested Price', 12),
    ]
    hf = Font(name='Arial', bold=True, size=9, color='FFFFFF')
    hfill = PatternFill('solid', fgColor='1F4E79')
    nf = Font(name='Arial', size=9)
    brd = Border(bottom=Side(style='thin', color='D0D0D0'))
    f_over = PatternFill('solid', fgColor='F4CCCC')
    f_ok = PatternFill('solid', fgColor='C6EFCE')
    f_under = PatternFill('solid', fgColor='FFF2CC')
    f_none = PatternFill('solid', fgColor='F2F2F2')

    for i, (name, w) in enumerate(columns):
        ws.column_dimensions[get_column_letter(i+1)].width = w
        c = ws.cell(row=1, column=i+1, value=name)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal='center', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(columns))}1'

    verdicts = defaultdict(int)
    row_n = 2
    for item in items:
        key = f"{item['item_type']}|{item['item_no']}|{item['color'].lower()}|{item['cond_code']}"
        m = market_data.get(key, {})
        eff = item['effective_price']
        sa = float(m.get('sold_avg', 0)); sm_price = float(m.get('stock_min', 0))
        vs_sa = eff - sa if sa > 0 else None
        vs_sa_p = (eff / sa - 1) if sa > 0 else None
        vs_sm = eff - sm_price if sm_price > 0 else None
        vs_sm_p = (eff / sm_price - 1) if sm_price > 0 else None

        if sa == 0 and sm_price == 0:
            verdict = 'NO DATA'; sug = eff; fill = f_none
        elif vs_sa_p is not None and vs_sa_p > 0.20:
            verdict = 'OVERPRICED'; sug = round(sa * 0.95, 4); fill = f_over
        elif vs_sa_p is not None and vs_sa_p < -0.15:
            verdict = 'UNDERPRICED'; sug = eff; fill = f_under
        elif vs_sm_p is not None and vs_sm_p > 0.30:
            verdict = 'ABOVE MARKET'; sug = round(sm_price * 1.05, 4); fill = f_over
        else:
            verdict = 'COMPETITIVE'; sug = eff; fill = f_ok
        verdicts[verdict] += 1

        vals = [
            item['lot_id'], item['item_no'], item['item_type'], item['color'],
            item['condition'], item['description'], item['qty'],
            item['price'], item['sale']/100, eff,
            float(m.get('sold_avg',0)), float(m.get('sold_min',0)), float(m.get('sold_max',0)),
            int(m.get('sold_qty',0)), int(m.get('sold_lots',0)),
            float(m.get('stock_avg',0)), float(m.get('stock_min',0)), float(m.get('stock_max',0)),
            int(m.get('stock_qty',0)), int(m.get('stock_lots',0)),
            vs_sa, vs_sa_p, vs_sm, vs_sm_p, verdict, sug,
        ]
        for ci, val in enumerate(vals):
            c = ws.cell(row=row_n, column=ci+1, value=val)
            c.font = nf; c.border = brd
            if ci in (7,9,10,11,12,15,16,17,20,22,25): c.number_format = '€#,##0.000'
            elif ci in (8,21,23): c.number_format = '0.0%'
            if ci == 24: c.fill = fill; c.font = Font(name='Arial', size=9, bold=True)
        row_n += 1

    wb.save(output_file)
    return verdicts


def main():
    print("=" * 60)
    print("SV BRICK SHOP — BrickLink Market Price Scanner v3")
    print("(Resumable — saves progress every 50 items)")
    print("Created by SV BRICK SHOP | youtube.com/@svbrickshop")
    print("=" * 60)

    if "PASTE_YOUR" in CONSUMER_KEY:
        print("\n[ERROR] Fill in your API keys on lines 38-41!")
        input("\nPress Enter to close..."); return

    if not os.path.exists(INVENTORY_FILE):
        print(f"\n[ERROR] '{INVENTORY_FILE}' not found!")
        for f in os.listdir('.'):
            if f.endswith('.csv'): print(f"  → {f}")
        input("\nPress Enter to close..."); return

    print("\nConnecting to BrickLink API...")
    session = OAuth1Session(CONSUMER_KEY, client_secret=CONSUMER_SECRET,
                           resource_owner_key=TOKEN_VALUE, resource_owner_secret=TOKEN_SECRET)
    try:
        test = session.get("https://api.bricklink.com/api/store/v1/items/PART/3001/price",
                           params={'color_id': 11, 'guide_type': 'sold', 'currency_code': 'EUR', 'region': 'europe'},
                           timeout=30)
        test_ok = test.status_code == 200 and test.json().get('meta', {}).get('code') == 200
    except Exception as e:
        print(f"\n[ERROR] Could not reach BrickLink — check your internet connection and API keys.")
        print(f"  Details: {e}")
        input("\nPress Enter to close..."); return
    if not test_ok:
        print(f"\n[ERROR] API connection failed")
        try: print(f"  Response: {test.text[:300]}")
        except: pass
        input("\nPress Enter to close..."); return
    print("  Connected!")
    print(f"  Color map: {len(COLOR_MAP)} colors")

    print(f"\nLoading inventory from {INVENTORY_FILE}...")
    items = load_inventory(INVENTORY_FILE)
    print(f"  Loaded {len(items)} lots")

    unique_keys = {}
    key_order = []
    for item in items:
        key = f"{item['item_type']}|{item['item_no']}|{item['color'].lower()}|{item['cond_code']}"
        if key not in unique_keys:
            unique_keys[key] = item
            key_order.append(key)

    print(f"  Unique combos: {len(unique_keys)}")

    if len(unique_keys) == 0:
        print(f"\n[ERROR] No valid lots found in '{INVENTORY_FILE}'.")
        print(f"  Check that this is a real BrickLink inventory export with a 'Lot ID' column.")
        input("\nPress Enter to close..."); return

    # Load previous progress
    market_data = load_progress()
    already_done = len(market_data)
    remaining_keys = [k for k in key_order if k not in market_data]

    if already_done > 0:
        print(f"\n  RESUMING: {already_done} items already scanned, {len(remaining_keys)} remaining")
    
    est = len(remaining_keys) * PAUSE_SECONDS * 2 / 60
    print(f"  Estimated time: ~{est:.0f} minutes")
    print(f"\nFetching price guides...\n")

    ok = sum(1 for v in market_data.values() if float(v.get('sold_avg',0)) > 0 or float(v.get('stock_avg',0)) > 0)
    errors = already_done - ok
    total_processed = already_done
    start_time = time.time()

    for idx, key in enumerate(remaining_keys):
        item = unique_keys[key]
        parts = key.split('|')
        item_type, item_no, color_lower, cond_code = parts[0], parts[1], parts[2], parts[3]

        color_id = get_color_id(color_lower)
        if color_id is None:
            color_id = 0

        # Fetch SOLD
        sold_data = fetch_price_guide(session, item_type, item_no, color_id, cond_code, 'sold')
        time.sleep(PAUSE_SECONDS)

        # Fetch STOCK
        stock_data = fetch_price_guide(session, item_type, item_no, color_id, cond_code, 'stock')
        time.sleep(PAUSE_SECONDS)

        result = {}
        got_data = False
        if sold_data:
            result['sold_avg'] = str(sold_data.get('avg_price', '0') or '0')
            result['sold_min'] = str(sold_data.get('min_price', '0') or '0')
            result['sold_max'] = str(sold_data.get('max_price', '0') or '0')
            result['sold_qty'] = int(sold_data.get('unit_quantity', 0) or 0)
            result['sold_lots'] = int(sold_data.get('total_quantity', 0) or 0)
            got_data = True
        else:
            result['sold_avg'] = '0'; result['sold_min'] = '0'; result['sold_max'] = '0'
            result['sold_qty'] = 0; result['sold_lots'] = 0

        if stock_data:
            result['stock_avg'] = str(stock_data.get('avg_price', '0') or '0')
            result['stock_min'] = str(stock_data.get('min_price', '0') or '0')
            result['stock_max'] = str(stock_data.get('max_price', '0') or '0')
            result['stock_qty'] = int(stock_data.get('unit_quantity', 0) or 0)
            result['stock_lots'] = int(stock_data.get('total_quantity', 0) or 0)
            got_data = True
        else:
            result['stock_avg'] = '0'; result['stock_min'] = '0'; result['stock_max'] = '0'
            result['stock_qty'] = 0; result['stock_lots'] = 0

        market_data[key] = result
        total_processed += 1
        if got_data: ok += 1
        else: errors += 1

        # Save progress every 50 items
        if (idx + 1) % 50 == 0 or idx == len(remaining_keys) - 1:
            save_progress(market_data)
            elapsed = time.time() - start_time
            rate = (idx + 1) / elapsed if elapsed > 0 else 1
            rem = (len(remaining_keys) - idx - 1) / rate / 60 if rate > 0 else 0
            pct = total_processed / len(unique_keys) * 100
            print(f"  [{pct:5.1f}%] {total_processed}/{len(unique_keys)} | "
                  f"OK: {ok} | Errors: {errors} | ~{rem:.0f} min left | [progress saved]")

    print(f"\nScan complete! OK: {ok} | Errors: {errors}")
    print(f"Building spreadsheet...")

    verdicts = build_spreadsheet(items, market_data, OUTPUT_FILE)

    print(f"\n{'='*60}")
    print(f"DONE — saved to {OUTPUT_FILE}")
    print(f"{'='*60}")
    for v in ['COMPETITIVE','OVERPRICED','UNDERPRICED','ABOVE MARKET','NO DATA']:
        if verdicts.get(v, 0) > 0: print(f"  {v}: {verdicts[v]} lots")
    print(f"  Total: {len(items)} lots")

    # Clean up progress file
    try: os.remove(PROGRESS_FILE)
    except: pass

    print(f"\nUpload {OUTPUT_FILE} to Claude for market-based repricing!")
    input("\nPress Enter to close...")


if __name__ == '__main__':
    main()

