import sys
sys.stdout.reconfigure(encoding='utf-8')
import json, subprocess
from backend.invoice_parser import parse_scanned_invoice
from backend.matcher import SmartMatcher

proc = subprocess.run(['powershell', '-ExecutionPolicy', 'Bypass', '-File', 'backend/ocr_runner.ps1', '-InputPath', 'data/last_uploaded_invoice.pdf'], capture_output=True, text=True, encoding='utf-8')
ocr_data = json.loads(proc.stdout)

print("=== RAW OCR LINES FROM CURRENT last_uploaded_invoice.pdf ===")
for i, l in enumerate(ocr_data):
    print(f"[{i:2d}] y={l.get('y',0):5.1f} | {l.get('text')}")

print("\n=== PARSED & MATCHED ITEMS ===")
items = parse_scanned_invoice('data/last_uploaded_invoice.pdf')
matcher = SmartMatcher()
for i, it in enumerate(items):
    m = matcher.match_item(it)
    print(f"[{i+1:2d}] Raw: {it.get('raw_name')} | Qty: {it.get('quantity')} | Price: {it.get('invoice_price')} ==> MatchedCode: {m.get('matched_code')} | MatchedName: {m.get('matched_name_ar') or m.get('matched_name_en')} (Score: {m.get('score')})")
