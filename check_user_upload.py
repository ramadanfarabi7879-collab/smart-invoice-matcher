from backend.invoice_parser import parse_scanned_invoice
from backend.matcher import SmartMatcher
import json

matcher = SmartMatcher()
for f in ['FEDLORA تنميات 2.pdf', 'BATLOR ميادين.pdf']:
    path = 'C:/Users/PH/Downloads/' + f
    items = parse_scanned_invoice(path)
    print("=" * 60)
    print("FILE:", f)
    for it in items:
        m = matcher.match_item(it)
        print(f"Name: {m.get('matched_name')} | Quantity (العدد): {m.get('quantity')} | Bonus (البونص): {m.get('bonus')} | Price: {m.get('invoice_price')}")
