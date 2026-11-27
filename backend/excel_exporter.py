import os
from typing import List, Dict, Any
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# الترتيب والترويسة المعتمدة والوحيدة لتحميل وتصدير الفاتورة إكسيل
EXCEL_COLUMNS = [
    "PRODUCT",
    "BARCODE",
    "NAME ENGLIS",
    "SALES PRICE",
    "BATCH NUMBER",
    "Bonus Qty",
    "QUANTITE",
    "UNITPRICE",
    "Discount (%)",
    "Discount 2 (%)",
    "expiry-date"
]

def export_matched_items_to_excel(
    items: List[Dict[str, Any]],
    output_path: str,
    lang: str = "en",
    layout: str = "default"
) -> str:
    """
    توليد ملف إكسيل نهائي معتمد وموحد للفاتورة المطابقة بالترتيب المطلوب حصراً:
    1. PRODUCT (كود الصنف / كود المنتج)
    2. BARCODE (الباركود الدولي / GTIN)
    3. NAME ENGLIS (اسم الصنف بالإنجليزي من كرت الصنف المعتمد)
    4. SALES PRICE (سعر البيع من كرت الصنف)
    5. BATCH NUMBER (رقم التشغيلة / الباتش)
    6. Bonus Qty (كمية البونص / المجاني)
    7. QUANTITE (الكمية / العدد من الفاتورة)
    8. UNITPRICE (سعر التكلفة / سعر الوحدة من الفاتورة)
    9. Discount (%) (الخصم الأول %)
    10. Discount 2 (%) (الخصم الثاني %)
    11. expiry-date (تاريخ الصلاحية)
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Matched Invoice"
    ws.sheet_view.rightToLeft = False

    thin_border = Border(
        left=Side(style='thin', color='CBD5E1'),
        right=Side(style='thin', color='CBD5E1'),
        top=Side(style='thin', color='CBD5E1'),
        bottom=Side(style='thin', color='CBD5E1')
    )
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    header_font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    data_font = Font(name="Segoe UI", size=9)
    data_font_bold = Font(name="Segoe UI", size=9, bold=True)
    data_align_center = Alignment(horizontal="center", vertical="center")
    data_align_left = Alignment(horizontal="left", vertical="center")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    # إضافة صف الترويسة المعتمد
    ws.append(EXCEL_COLUMNS)
    ws.row_dimensions[1].height = 28

    for col_idx in range(1, len(EXCEL_COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = thin_border

    for row_idx, item in enumerate(items, start=2):
        # 1. PRODUCT (كود الصنف)
        code = str(item.get("matched_code") or item.get("item_code") or item.get("code") or item.get("barcode") or "").strip()

        # 2. BARCODE (الباركود الدولي أو GTIN من كرت الصنف أو الفاتورة)
        raw_barcode = str(item.get("matched_barcode") or item.get("barcode") or item.get("matched_gtin") or item.get("gtin") or item.get("invoice_barcode") or item.get("invoice_gtin") or "").strip()
        # إذا كان يحتوي على عدة باركودات مفصولة بفواصل نأخذ الباركود الأول النظيف
        barcode = raw_barcode.split(',')[0].strip() if ',' in raw_barcode else raw_barcode

        # 3. NAME ENGLIS (اسم الصنف الإنجليزي من كرت الصنف)
        name_en = str(item.get("matched_name_en") or item.get("matched_name") or item.get("name_en") or item.get("raw_name") or "").strip()
        
        # 4. SALES PRICE (سعر البيع من كرت الصنف)
        selling_price = float(item.get("selling_price") or 0.0)
        
        # 5. BATCH NUMBER (رقم التشغيلة من الفاتورة)
        batch_no = str(item.get("batch_number") or "").strip()
        
        # 6. Bonus Qty (كمية البونص) & 7. QUANTITE (الكمية المدفوعة)
        raw_q = item.get("quantity")
        raw_b = item.get("bonus")
        try:
            bonus = int(raw_b) if raw_b is not None and str(raw_b).strip() != '' else 0
        except:
            bonus = 0
            
        try:
            if raw_q is not None and str(raw_q).strip() != '':
                quantity = int(raw_q)
            else:
                quantity = 0 if bonus > 0 else 1
        except:
            quantity = 0 if bonus > 0 else 1

        # صمام الأمان المحاسبي للكميات:
        if bonus == 0 and quantity <= 0:
            quantity = 1
        if quantity == 0 and bonus <= 0:
            bonus = 1

        # 8. UNITPRICE (سعر التكلفة من الفاتورة المرفوعة)
        unit_price = float(item.get("cost_price") or item.get("invoice_price") or item.get("unit_price") or 0.0)
        
        # 9. Discount (%) (الخصم الأول)
        disc1 = float(item.get("discount_1") or item.get("discount_percent") or 0.0)
        
        # 10. Discount 2 (%) (الخصم الثاني)
        disc2 = float(item.get("discount_2") or 0.0)
        
        # 11. expiry-date (تاريخ الصلاحية)
        expiry_date = str(item.get("expiry_date") or "").strip()

        row_values = [
            code,
            barcode,
            name_en,
            selling_price,
            batch_no,
            bonus,
            quantity,
            unit_price,
            disc1,
            disc2,
            expiry_date
        ]
        ws.append(row_values)

        for col_idx in range(1, len(row_values) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.font = data_font
            c.border = thin_border

            if row_idx % 2 == 0:
                c.fill = zebra_fill

            if col_idx == 1:  # PRODUCT
                c.alignment = data_align_center
                c.font = data_font_bold
            elif col_idx == 2:  # BARCODE
                c.alignment = data_align_center
                c.font = data_font
                c.number_format = '@'  # تنسيق نصي للحفاظ على الأصفار في البداية وعدم التحويل للترميز العلمي
            elif col_idx == 3:  # NAME ENGLIS
                c.alignment = data_align_left
                c.font = data_font_bold
            elif col_idx in (4, 8):  # SALES PRICE, UNITPRICE
                c.alignment = data_align_center
                c.number_format = '#,##0.00'
            elif col_idx in (6, 7):  # Bonus Qty, QUANTITE
                c.alignment = data_align_center
                c.number_format = '#,##0'
            elif col_idx in (9, 10):  # Discount (%), Discount 2 (%)
                c.alignment = data_align_center
                c.number_format = '0.00'
            else:  # BATCH NUMBER, expiry-date
                c.alignment = data_align_center

        ws.row_dimensions[row_idx].height = 22

    # تثبيت الصف الأول أثناء التمرير
    ws.freeze_panes = "A2"

    # ضبط العرض التلقائي لجميع الأعمدة
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            length = len(val_str.encode('utf-8')) / 2 if any(ord(char) > 127 for char in val_str) else len(val_str)
            if length > max_len:
                max_len = int(length)
        ws.column_dimensions[col_letter].width = max(max_len + 4, 13)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    wb.save(output_path)
    return output_path
