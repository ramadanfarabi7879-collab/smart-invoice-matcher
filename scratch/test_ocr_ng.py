import subprocess, json, sys, os, re
sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, '.')

from backend.invoice_parser import clean_date_str
from backend.matcher import SmartMatcher

ocr_script = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'backend', 'ocr_runner.ps1')
cmd = [
    "powershell",
    "-ExecutionPolicy", "Bypass",
    "-File", ocr_script,
    "-InputPath", "data/last_uploaded_invoice.pdf",
    "-Rotation", "0"
]

proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='ignore')
raw_blocks = json.loads(proc.stdout)

# Group words by Y coordinate (lines)
words = []
for b in raw_blocks:
    for w in b.get('words', []):
        words.append(w)
words.sort(key=lambda w: (w['y'], w['x']))

lines = []
for w in words:
    placed = False
    for l in lines:
        if abs(l[0]['y'] - w['y']) < 6.0:
            l.append(w)
            placed = True
            break
    if not placed:
        lines.append([w])

line_infos = []
for l in lines:
    y_avg = sum(w['y'] for w in l)/len(l)
    txt = " ".join(w['text'] for w in sorted(l, key=lambda x: x['x']))
    line_infos.append({'y': y_avg, 'text': txt, 'words': l})

print(f"Total structured lines: {len(line_infos)}")

# Extract invoice date from header
invoice_date = "19/09/2026"
for li in line_infos[:15]:
    m_d = re.search(r'\b\d{2}[/\-\.]\d{2}[/\-\.]20\d{2}\b', li['text'])
    if m_d:
        invoice_date = clean_date_str(m_d.group(0))
        break

# Parse invoice rows by barcode pattern
items = []
matcher = SmartMatcher()

# Look for barcode (8-14 digits) in lines between header and footer
for idx, li in enumerate(line_infos):
    txt = li['text']
    if li['y'] < 350 or li['y'] > 870:
        continue # Skip header and footer
    
    # Check if line contains a barcode (8 to 14 digits)
    m_bc = re.search(r'\b(\d{8,14})\b', txt)
    if m_bc:
        barcode = m_bc.group(1)
        # Combine with adjacent line if description spans 2 lines
        full_text = txt
        if idx + 1 < len(line_infos) and line_infos[idx+1]['y'] - li['y'] < 18.0:
            next_txt = line_infos[idx+1]['text']
            if not re.search(r'\b\d{8,14}\b', next_txt) and not any(kw in next_txt for kw in ['المجموع', 'الإجمالي']):
                full_text += " " + next_txt
        
        # Extract description (text after barcode or english/arabic words)
        # Find barcode position in full_text
        bc_pos = full_text.find(barcode)
        desc_part = full_text[bc_pos + len(barcode):].strip()
        if not desc_part or len(desc_part) < 3:
            desc_part = re.sub(r'[\d\.\,\%\/\-\:]+', ' ', full_text).strip()
            desc_part = re.sub(r'\s+', ' ', desc_part)

        # Extract quantities and prices from text before/around barcode
        nums = re.findall(r'\b\d+(?:\.\d+)?\b', full_text)
        qty = 1
        price = 0.0
        # Find floats with decimals as prices, integers as qty
        for n in nums:
            if n == barcode:
                continue
            try:
                val = float(n)
                if val in (15.0, 0.0): # VAT or discount
                    continue
                if '.' in n and price == 0.0:
                    price = val
                elif not '.' in n and int(n) in range(1, 1000) and qty == 1:
                    qty = int(n)
            except:
                pass

        item_dict = {
            "raw_name": desc_part or full_text,
            "barcode": barcode,
            "gtin": barcode if len(barcode) == 14 else "",
            "quantity": qty,
            "bonus": 0,
            "discount_1": 0.0,
            "discount_2": 0.0,
            "batch_number": "",
            "expiry_date": invoice_date,
            "invoice_price": price
        }
        items.append(item_dict)
        m = matcher.match_item(item_dict)
        print(f"Barcode: {barcode:15} | Qty: {qty:2} | Price: {price:6.2f} | Raw: {desc_part[:30]:30} ==> Matched Code: {str(m.get('matched_code')):10} | Name: {str(m.get('matched_name'))[:30]} | Score: {m.get('score')}")

print(f"\nTotal items successfully extracted and matched: {len(items)}")
