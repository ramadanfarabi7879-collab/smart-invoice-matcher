import sys, os
sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, '.')

from backend.invoice_parser import parse_excel_invoice
from backend.matcher import SmartMatcher
import openpyxl

# Create a mock Next Global excel invoice
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Invoice'

# Add top metadata
ws.append(['Next Global Distribution Co.'])
ws.append(['Tax Invoice', '', '', 'Invoice No:', 'NG-99881'])
ws.append(['Customer Name:', 'AL-AMAL PHARMACY', '', 'Date:', '2026-05-10'])
ws.append([]) # blank
# Table header
ws.append(['Item Code', 'Item Description', 'Barcode / EAN', 'Batch No', 'Exp Date', 'Quantity', 'Bonus', 'Unit Price', 'Disc %', 'Net Total'])
# Data rows
ws.append(['50441', 'ACM DEPIWHITE ADVANCE CREAM 40ML', '3760095250441', 'B5044', '05/26', 10, 2, 120.0, 15.0, 1020.0])
ws.append(['50182', 'ACM NOVOPHANE-DS SHAMPOO 125ML', '3760095250182', 'B5018', '26/05', 5, 0, 85.0, 10.0, 382.5])
ws.append(['51295', 'ACM CICASTIM.A SOOTHING CREAM 20ML', '3760095251295', 'B5129', '05-26', 6, 1, 60.0, 0.0, 360.0])
ws.append(['51929', 'ACM DEPIWHITE MOISTURISES DRY SKIN 500ML', '3760095251929', 'B5192', '1228', 4, 0, 150.0, 20.0, 480.0])
ws.append(['50274', 'ACM SEBIONEX GEL FOAMING FACE&BODY 200ML', '3760095250274', 'B5027', '2026-05-31 00:00:00', 8, 2, 75.0, 5.0, 570.0])

os.makedirs('temp', exist_ok=True)
test_file = 'temp/test_mock_next_global.xlsx'
wb.save(test_file)

parsed = parse_excel_invoice(test_file)
print(f'Parsed {len(parsed)} items from mock Next Global invoice:')
matcher = SmartMatcher()
for it in parsed:
    res = matcher.match_item(it)
    print(f"Raw: {it['raw_name'][:35]:35} | Barcode: {it['barcode']:15} | Exp: {it['expiry_date']:10} | Matched Code: {str(res.get('matched_code')):8} | Type: {str(res.get('match_type')):8} | Score: {res.get('score')}")
