import os
import sys
import io
import subprocess
import json

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

ocr_script = os.path.join("backend", "ocr_runner.ps1")
cmd = ["powershell", "-ExecutionPolicy", "Bypass", "-File", ocr_script, "-InputPath", os.path.join("data", "last_uploaded_invoice.pdf"), "-Rotation", "0"]
proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='ignore', timeout=90)
raw_blocks = json.loads(proc.stdout)
print(f"Total raw OCR blocks: {len(raw_blocks)}")

from backend.invoice_parser import parse_scanned_invoice
from backend.matcher import SmartMatcher

items = parse_scanned_invoice(os.path.join("data", "last_uploaded_invoice.pdf"))
print(f"\n--- PARSER OUTPUT: {len(items)} items ---")
for i, it in enumerate(items, 1):
    print(f"#{i:02d}: RawName='{it.get('raw_name')}' | Qty={it.get('quantity')} | Bonus={it.get('bonus')} | Price={it.get('invoice_price')} | Disc={it.get('discount_1')}% | Batch='{it.get('batch_number')}' | Exp='{it.get('expiry_date')}'")

matcher = SmartMatcher()
print("\n--- MATCHER OUTPUT ---")
for i, it in enumerate(items, 1):
    m = matcher.match_item(it)
    print(f"#{i:02d}: {it.get('raw_name')} ==> Code={m.get('matched_code')} | NameEn='{m.get('matched_name_en')}' | Score={m.get('score')} | Selling={m.get('selling_price')} | Cost={m.get('cost_price')}")
