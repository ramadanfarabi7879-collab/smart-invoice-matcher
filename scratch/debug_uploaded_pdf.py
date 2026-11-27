import sys, os
sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, '.')

from backend.invoice_parser import parse_scanned_invoice
from backend.matcher import SmartMatcher

pdf_path = 'data/last_uploaded_invoice.pdf'
print(f"Parsing scanned PDF: {pdf_path}")
items = parse_scanned_invoice(pdf_path)
print(f"OCR extracted {len(items)} items:")

matcher = SmartMatcher()
for idx, it in enumerate(items):
    m = matcher.match_item(it)
    print(f"\n--- Item #{idx+1} ---")
    print(f"  Raw Name:     {it.get('raw_name')}")
    print(f"  Barcode:      {it.get('barcode')}")
    print(f"  GTIN:         {it.get('gtin')}")
    print(f"  Batch:        {it.get('batch_number')}")
    print(f"  Exp Date:     {it.get('expiry_date')}")
    print(f"  Qty / Bonus:  {it.get('quantity')} / {it.get('bonus')}")
    print(f"  Price:        {it.get('invoice_price')}")
    print(f"  -> Match Code:{m.get('matched_code')}")
    print(f"  -> Match Name:{m.get('matched_name')}")
    print(f"  -> Match Type:{m.get('match_type')}")
    print(f"  -> Match Score:{m.get('score')}")
