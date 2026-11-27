import sys, os
sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, '.')

from backend.invoice_parser import parse_excel_invoice
from backend.matcher import SmartMatcher
import openpyxl

# Test case 2: Excel invoice with GTIN-14 (leading zeros), varied headers, Arabic text
wb2 = openpyxl.Workbook()
ws2 = wb2.active
ws2.title = 'Items'

ws2.append(['شركة نكست جلوبال للتوزيع'])
ws2.append(['فاتورة مبيعات رقم 45821'])
ws2.append(['العميل: صيدلية الأمل', '', 'التاريخ: 10-05-2026'])
ws2.append(['رقم الصنف', 'البيان', 'الرمز الشريطي', 'رقم التشغيلة', 'الصلاحية', 'الكمية', 'المجاني', 'السعر', 'الخصم', 'الإجمالي'])
# Data rows with 14-digit GTIN (with leading zero), different date formats
ws2.append(['50441', 'ACM DEPIWHITE ADVANCE CREAM 40ML', '03760095250441', 'LOT-991', '05/26', 12, 2, 120.0, 10.0, 1296.0])
ws2.append(['50182', 'ACM NOVOPHANE-DS SHAMPOO 125ML', '03760095250182', 'LOT-992', '26/05', 6, 0, 85.0, 15.0, 433.5])
ws2.append(['51295', 'ايه سي ام سيستم كريم', '03760095251295', 'LOT-993', '05-26', 4, 1, 60.0, 0.0, 240.0])
ws2.append(['51929', 'ايه سي ام مرطب 500 مل', '03760095251929', 'LOT-994', '1228', 10, 0, 150.0, 20.0, 1200.0])
ws2.append(['50274', 'ACM SEBIONEX GEL 200ML', '03760095250274', 'LOT-995', '2026-05-31', 8, 2, 75.0, 0.0, 600.0])
ws2.append(['52032', 'ACM DUOLYS 15ML', '03760095252032', 'LOT-996', 'OS/26', 3, 0, 210.0, 10.0, 567.0])
ws2.append(['54586', 'ACM NOVOPHANE SPRAY 100ML', '03760095254586', 'LOT-997', '46150', 5, 1, 180.0, 5.0, 855.0])

test_file2 = 'temp/test_mock_ng_arabic.xlsx'
wb2.save(test_file2)

parsed2 = parse_excel_invoice(test_file2)
print(f'Parsed {len(parsed2)} items from Arabic Next Global mock invoice:')
matcher = SmartMatcher()
for it in parsed2:
    res = matcher.match_item(it)
    print(f"Raw: {it['raw_name'][:32]:32} | Barcode: {it['barcode']:16} | Exp: {it['expiry_date']:10} | Code: {str(res.get('matched_code')):10} | Type: {str(res.get('match_type')):8} | Score: {res.get('score')}")
