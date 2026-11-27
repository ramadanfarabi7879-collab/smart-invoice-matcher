import sys
sys.stdout.reconfigure(encoding='utf-8')
from backend.db import get_all_products
from backend.matcher import SmartMatcher

all_p = get_all_products()
gluc_p = [p for p in all_p if 'glucophage' in (p.get('name_en') or '').lower() or 'جلوكوفاج' in (p.get('name_ar') or '') or 'glucophage' in (p.get('name') or '').lower()]

print("=== GLUCOPHAGE PRODUCTS IN DATABASE ===")
for p in gluc_p:
    print(f"Code: {p['code']} | EN: {p.get('name_en')} | AR: {p.get('name_ar')} | Sell: {p.get('selling_price')}")

matcher = SmartMatcher()
raw_test = {"raw_name": "Glucophage 1000mg Tablet", "name_en": "Glucophage 1000mg Tablet", "invoice_price": 19.85}
res = matcher.match_item(raw_test)
print(f"\nMatch for 'Glucophage 1000mg Tablet':")
print(f"Matched Code: {res.get('matched_code')} | Name: {res.get('matched_name_ar')} ({res.get('matched_name_en')}) | Score: {res.get('score')} | Type: {res.get('match_type')}")
