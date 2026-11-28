import os
import sys
import re
import json
import uuid
import mimetypes
from urllib.parse import urlparse, parse_qs
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
import openpyxl

try:
    if hasattr(sys.stdout, 'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    if hasattr(sys.stderr, 'reconfigure'):
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
except:
    pass

from .db import (
    init_db, bulk_save_products, get_all_products, get_aliases,
    save_alias, get_stats, clear_catalog, get_product_by_code,
    get_product_by_gtin, get_product_by_barcode,
    get_product_aliases, save_or_update_single_product, delete_product, delete_alias,
    clean_numeric_code
)
from .normalizer import normalize_arabic, normalize_english
from .matcher import SmartMatcher
from .invoice_parser import (
    parse_excel_invoice, parse_pdf_invoice, parse_scanned_invoice, find_best_column_idx,
    NAME_KEYWORDS, NAME_AR_KEYWORDS, NAME_EN_KEYWORDS, BARCODE_KEYWORDS, EXTRA_BARCODE_KEYWORDS,
    GTIN_KEYWORDS, EXTRA_GTIN_KEYWORDS, PRICE_KEYWORDS
)
from .excel_exporter import export_matched_items_to_excel

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
FRONTEND_DIR = os.path.join(BASE_DIR, "frontend")
TEMP_DIR = os.path.join(BASE_DIR, "temp")
os.makedirs(TEMP_DIR, exist_ok=True)

# تهيئة قاعدة البيانات ومحرك المطابقة
init_db()
matcher = SmartMatcher()

def extract_boundary(content_type_header: str) -> bytes:
    """استخراج قيمة الـ boundary بأمان حتى مع وجود أقواس أو معاملات إضافية"""
    if not content_type_header:
        return b""
    m = re.search(r'boundary=(?:"([^"]+)"|([^;]+))', content_type_header, re.IGNORECASE)
    if m:
        val = m.group(1) or m.group(2)
        return val.strip().encode('utf-8')
    return b""

def parse_multipart(body_bytes: bytes, boundary: bytes):
    """محلل خفيف وسريع لملفات Multipart Form Data بدون مكتبات خارجية"""
    if not boundary:
        return {}, {}
    parts = body_bytes.split(b"--" + boundary)
    files = {}
    fields = {}

    for part in parts:
        if not part or part == b"--\r\n" or part == b"--" or part == b"\r\n":
            continue
        # فصل الترويسات عن المحتوى
        if b"\r\n\r\n" in part:
            header_data, content = part.split(b"\r\n\r\n", 1)
            # إزالة نهاية السطر من المحتوى إن وجدت
            if content.endswith(b"\r\n"):
                content = content[:-2]
            elif content.endswith(b"\r\n--"):
                content = content[:-4]
                
            header_str = header_data.decode("utf-8", errors="ignore")
            # استخراج اسم الحقل واسم الملف
            name = None
            filename = None
            
            m_name = re.search(r'name="([^"]+)"', header_str)
            if m_name:
                name = m_name.group(1)
            else:
                m_name2 = re.search(r'name=([^;\r\n]+)', header_str)
                if m_name2:
                    name = m_name2.group(1).strip('"\' ')
            
            m_file = re.search(r'filename="([^"]+)"', header_str)
            if m_file:
                filename = m_file.group(1)
            else:
                m_file2 = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^\r\n";]+)"?', header_str)
                if m_file2:
                    filename = m_file2.group(1).strip('"\' ')
                            
            if filename and name:
                files[name] = {"filename": filename, "content": content}
            elif name:
                fields[name] = content.decode("utf-8", errors="ignore")
                
    return fields, files

class AppRequestHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def address_string(self):
        # منع البحث العكسي DNS الذي يسبب بطئاً على ويندوز
        return self.client_address[0]

    def end_headers(self):
        # إتاحة CORS للأجهزة والشبكة المحلية
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Content-Length', '0')
        self.end_headers()

    def send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        accept_encoding = self.headers.get('Accept-Encoding', '')
        if 'gzip' in accept_encoding and len(body) > 300:
            import gzip
            body = gzip.compress(body)
            self.send_response(status)
            self.send_header('Content-Type', 'application/json; charset=utf-8')
            self.send_header('Content-Encoding', 'gzip')
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(body)
        else:
            self.send_response(status)
            self.send_header('Content-Type', 'application/json; charset=utf-8')
            self.send_header('Content-Length', str(len(body)))
            self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(body)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        params = parse_qs(parsed.query)

        # 0. استجابة فورية لأيقونة المتصفح لتجنب طلبات 404 المتكررة
        if path == '/favicon.ico':
            self.send_response(204)
            self.send_header('Content-Length', '0')
            self.send_header('Cache-Control', 'public, max-age=86400')
            self.end_headers()
            return

        # 1. إحصائيات النظام
        if path == '/api/stats':
            self.send_json({
                "products_count": len(matcher.products),
                "aliases_count": len(matcher.aliases),
                "invoices_count": 0
            })
            return

        # 1.1 تحميل مباشر لملف الإكسيل المصدر الأخير
        if path in ('/api/export/latest.xlsx', '/api/export/download'):
            export_path = os.path.join(TEMP_DIR, "latest_matched_export.xlsx")
            if not os.path.exists(export_path):
                self.send_json({"detail": "لا يوجد ملف إكسيل تم تصديره حتى الآن. يرجى تصدير الفاتورة أولاً."}, 404)
                return
            with open(export_path, 'rb') as f:
                xlsx_bytes = f.read()

            req_fn = params.get('name', params.get('filename', ['فاتورة_مطابقة_المشتريات.xlsx']))[0]
            if not req_fn.endswith('.xlsx'):
                req_fn += '.xlsx'
            import urllib.parse
            encoded_fn = urllib.parse.quote(req_fn.encode('utf-8'))

            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', f'attachment; filename="matched_invoice.xlsx"; filename*=UTF-8\'\'{encoded_fn}')
            self.send_header('Content-Length', str(len(xlsx_bytes)))
            self.end_headers()
            self.wfile.write(xlsx_bytes)
            return

        # 2. استعراض وبحث الأصناف (من الذاكرة مباشرة بسرعة فائقة)
        if path == '/api/catalog/products':
            q = params.get('query', [''])[0].strip()
            limit_str = params.get('limit', ['100'])[0]
            limit = int(limit_str) if limit_str.isdigit() else 100
            self.send_json(matcher.list_products(q, limit))
            return

        # 2.ب عرض كرت الصنف بالتفصيل مع مسمياته
        if path == '/api/product':
            code = params.get('code', [''])[0].strip()
            gtin = params.get('gtin', [''])[0].strip()
            barcode = params.get('barcode', [''])[0].strip()
            if not code and not gtin and not barcode:
                self.send_json({"detail": "كود الصنف أو GTIN أو الباركود مطلوب"}, 400)
                return
            prod = None
            if code:
                prod = get_product_by_code(code)
            if not prod and gtin:
                prod = get_product_by_gtin(gtin)
            if not prod and barcode:
                prod = get_product_by_barcode(barcode)
            if not prod:
                self.send_json({"detail": "الصنف غير موجود في كرت الصنف"}, 404)
                return
            aliases = get_product_aliases(prod["code"])
            prod["aliases"] = aliases
            self.send_json(prod)
            return

        # 2.ج استعراض صورة الفاتورة المرفوعة الأصلية كما هي
        if path == '/api/invoice/preview-image':
            img_id = params.get('id', [''])[0].strip()
            # البحث عن الصورة في TEMP_DIR أو data
            target_file = None
            if img_id:
                # التحقق من الأمان لمنع directory traversal
                safe_name = os.path.basename(img_id)
                cand = os.path.join(TEMP_DIR, safe_name)
                if os.path.exists(cand):
                    target_file = cand
            
            if not target_file:
                # العودة للملف الأخير في data
                data_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data")
                for ext in ('.png', '.jpg', '.jpeg', '.webp', '.pdf'):
                    cand = os.path.join(data_dir, f"last_uploaded_invoice{ext}")
                    if os.path.exists(cand):
                        target_file = cand
                        break

            if not target_file or not os.path.exists(target_file):
                self.send_json({"detail": "صورة الفاتورة غير موجودة"}, 404)
                return

            # إذا كان الملف PDF، نقوم بتصيير الصفحة المطلوبة صورة فوراً لعرضها في عنصر img
            if target_file.lower().endswith('.pdf'):
                try:
                    import pypdfium2
                    page_num_str = params.get('page', ['1'])[0]
                    page_idx = max(0, (int(page_num_str) - 1) if page_num_str.isdigit() else 0)
                    pdf = pypdfium2.PdfDocument(target_file)
                    if page_idx >= len(pdf):
                        page_idx = 0
                    page = pdf[page_idx]
                    pil_img = page.render(scale=1.6).to_pil()
                    import io
                    buf = io.BytesIO()
                    pil_img.save(buf, format='JPEG', quality=85)
                    img_bytes = buf.getvalue()
                    self.send_response(200)
                    self.send_header('Content-Type', 'image/jpeg')
                    self.send_header('Content-Length', str(len(img_bytes)))
                    self.send_header('Cache-Control', 'public, max-age=3600')
                    self.end_headers()
                    self.wfile.write(img_bytes)
                    return
                except Exception as e_pdf_render:
                    print(f"Error rendering PDF to image: {e_pdf_render}")
                    # في حال تعذر pypdfium2 نرسل ملف الـ PDF كـ application/pdf
                    with open(target_file, 'rb') as f:
                        pdf_data = f.read()
                    self.send_response(200)
                    self.send_header('Content-Type', 'application/pdf')
                    self.send_header('Content-Length', str(len(pdf_data)))
                    self.end_headers()
                    self.wfile.write(pdf_data)
                    return
            else:
                mime_type, _ = mimetypes.guess_type(target_file)
                if not mime_type:
                    mime_type = 'image/jpeg'
                with open(target_file, 'rb') as f:
                    data_bytes = f.read()
                self.send_response(200)
                self.send_header('Content-Type', mime_type)
                self.send_header('Content-Length', str(len(data_bytes)))
                self.send_header('Cache-Control', 'public, max-age=3600')
                self.end_headers()
                self.wfile.write(data_bytes)
                return

        # 3. بحث سريع لقائمة الإكمال التلقائي والبحث المباشر في كرت الصنف (من الذاكرة مباشرة)
        if path == '/api/catalog/search':
            q = params.get('q', [''])[0].strip()
            self.send_json(matcher.search_products(q, 25))
            return

        # 4. خدمة ملفات الواجهة (Frontend Static Files)
        file_path = FRONTEND_DIR
        rel_path = path.lstrip('/')
        if not rel_path or rel_path == '/':
            file_path = os.path.join(FRONTEND_DIR, 'index.html')
        else:
            file_path = os.path.join(FRONTEND_DIR, rel_path)

        if os.path.exists(file_path) and os.path.isfile(file_path):
            mime_type, _ = mimetypes.guess_type(file_path)
            if not mime_type:
                mime_type = 'application/octet-stream'
            if mime_type.startswith('text/') or mime_type in ('application/javascript', 'application/json'):
                mime_type += '; charset=utf-8'

            with open(file_path, 'rb') as f:
                content = f.read()

            accept_encoding = self.headers.get('Accept-Encoding', '')
            use_gzip = 'gzip' in accept_encoding and len(content) > 400
            if use_gzip:
                import gzip
                content = gzip.compress(content)

            self.send_response(200)
            self.send_header('Content-Type', mime_type)
            if use_gzip:
                self.send_header('Content-Encoding', 'gzip')
            self.send_header('Content-Length', str(len(content)))
            if rel_path.endswith('.js') or rel_path.endswith('.css') or rel_path.endswith('.png') or rel_path.endswith('.ico'):
                self.send_header('Cache-Control', 'public, max-age=86400')
            else:
                self.send_header('Cache-Control', 'no-cache')
            self.end_headers()
            self.wfile.write(content)
        else:
            not_found = b"404 Not Found"
            self.send_response(404)
            self.send_header('Content-Type', 'text/plain; charset=utf-8')
            self.send_header('Content-Length', str(len(not_found)))
            self.end_headers()
            self.wfile.write(not_found)

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        content_length = int(self.headers.get('Content-Length', 0))
        content_type = self.headers.get('Content-Type', '')

        # أ.0 معاينة ملف الأصناف وتحديد الأعمدة يدوياً
        if path == '/api/catalog/preview':
            if "multipart/form-data" not in content_type:
                self.send_json({"detail": "تنسيق غير مدعوم"}, 400)
                return
            boundary = extract_boundary(content_type)
            if not boundary:
                self.send_json({"detail": "فشل استخراج boundary من ترويسة الطلب"}, 400)
                return
            body_bytes = self.rfile.read(content_length)
            _, files = parse_multipart(body_bytes, boundary)
            file_info = files.get('file')
            if not file_info:
                self.send_json({"detail": "لم يتم رفع ملف"}, 400)
                return

            file_id = f"cat_prev_{uuid.uuid4().hex}_{os.path.basename(file_info['filename'])}"
            temp_path = os.path.join(TEMP_DIR, file_id)
            try:
                with open(temp_path, 'wb') as f:
                    f.write(file_info['content'])

                wb = openpyxl.load_workbook(temp_path, data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    if os.path.exists(temp_path):
                        os.remove(temp_path)
                    self.send_json({"detail": "الملف فارغ لا يحتوي على بيانات"}, 400)
                    return

                # البحث عن سطر الترويسة الأنسب
                header_idx = 0
                for r_i, r in enumerate(rows[:10]):
                    txt = " ".join([str(x or '').lower() for x in r])
                    if any(k in txt for k in NAME_KEYWORDS + ['كود', 'code', 'barcode', 'باركود', 'سعر', 'price']):
                        header_idx = r_i
                        break

                raw_header = rows[header_idx]
                seen = {}
                headers = []
                for idx, col in enumerate(raw_header):
                    col_str = str(col or '').strip()
                    if not col_str:
                        col_str = f"عمود {idx+1}"
                    if col_str in seen:
                        seen[col_str] += 1
                        unique_name = f"{col_str} ({seen[col_str]})"
                    else:
                        seen[col_str] = 1
                        unique_name = col_str
                    headers.append(unique_name)

                # استخراج عينة من أول 5 صفوف تلي الترويسة
                sample_rows = []
                for r in rows[header_idx + 1: header_idx + 6]:
                    if not r or all(x is None or str(x).strip() == '' for x in r):
                        continue
                    row_dict = {}
                    for col_i, col_name in enumerate(headers):
                        val = r[col_i] if col_i < len(r) and r[col_i] is not None else ""
                        row_dict[col_name] = str(val).strip()
                    sample_rows.append(row_dict)

                total_data_rows = max(0, len(rows) - header_idx - 1)

                # التخمين المبدئي الذكي لمساعدة المستخدم
                c_name_ar = find_best_column_idx(headers, NAME_AR_KEYWORDS)
                c_name_en = find_best_column_idx(headers, NAME_EN_KEYWORDS)
                c_name = find_best_column_idx(headers, NAME_KEYWORDS)
                c_gtin = find_best_column_idx(headers, GTIN_KEYWORDS)
                c_extra_gtin = find_best_column_idx(headers, EXTRA_GTIN_KEYWORDS)
                if c_extra_gtin == c_gtin:
                    c_extra_gtin = None

                c_barcode = find_best_column_idx(headers, BARCODE_KEYWORDS, exclude_keywords=['gtin'])
                
                # البحث عن أعمدة باركود إضافية
                c_extra_b1 = find_best_column_idx(headers, EXTRA_BARCODE_KEYWORDS)
                if c_extra_b1 == c_barcode:
                    c_extra_b1 = None
                
                # إذا لم يتم العثور بالكلمات الدلالية المخصصة، ابحث عن أي عمود آخر يحتوي اسمه على باركود
                if c_extra_b1 is None and c_barcode is not None:
                    for idx, h in enumerate(headers):
                        if idx != c_barcode and idx != c_gtin and any(k in h.lower() for k in ['باركود', 'barcode', 'ean', 'upc']):
                            c_extra_b1 = idx
                            break

                c_extra_b2 = None
                for idx, h in enumerate(headers):
                    if idx not in (c_barcode, c_extra_b1, c_gtin, c_extra_gtin) and any(k in h.lower() for k in ['باركود', 'barcode', 'ean', 'upc']):
                        c_extra_b2 = idx
                        break

                c_selling = find_best_column_idx(headers, ['سعر البيع', 'البيع', 'سعر بيع', 'selling price', 'sale price', 'retail', 'سعر'])
                c_cost = find_best_column_idx(headers, ['سعر التكلفة', 'التكلفة', 'سعر الشراء', 'cost price', 'cost', 'purchase', 'تكلفة'])
                c_cat = find_best_column_idx(headers, ['تصنيف', 'التصنيف', 'فئة', 'الفئة', 'category'])
                
                c_code = None
                for idx, h in enumerate(headers):
                    hl = h.lower()
                    if any(k in hl for k in ['كود', 'code', 'رقم الصنف', 'الرقم التعريفي']) and not any(ex in hl for ex in ['باركود', 'barcode', 'gtin']):
                        c_code = idx
                        break

                suggested = {
                    "code_col": headers[c_code] if c_code is not None else "",
                    "gtin_col": headers[c_gtin] if c_gtin is not None else "",
                    "extra_gtin_1_col": headers[c_extra_gtin] if c_extra_gtin is not None else "",
                    "barcode_col": headers[c_barcode] if c_barcode is not None else "",
                    "extra_barcode_1_col": headers[c_extra_b1] if c_extra_b1 is not None else "",
                    "extra_barcode_2_col": headers[c_extra_b2] if c_extra_b2 is not None else "",
                    "name_ar_col": headers[c_name_ar] if c_name_ar is not None else (headers[c_name] if c_name is not None else ""),
                    "name_en_col": headers[c_name_en] if c_name_en is not None else "",
                    "selling_price_col": headers[c_selling] if c_selling is not None else "",
                    "cost_price_col": headers[c_cost] if c_cost is not None else "",
                    "category_col": headers[c_cat] if c_cat is not None else "",
                }

                self.send_json({
                    "success": True,
                    "temp_file_id": file_id,
                    "filename": file_info['filename'],
                    "total_rows": total_data_rows,
                    "header_idx": header_idx,
                    "columns": headers,
                    "preview_rows": sample_rows,
                    "suggested_mapping": suggested
                })
            except Exception as e:
                if os.path.exists(temp_path):
                    try:
                        os.remove(temp_path)
                    except:
                        pass
                self.send_json({"detail": f"خطأ أثناء قراءة ملف الإكسيل: {str(e)}"}, 500)
            return

        # أ.1 استيراد ملف الأصناف بعد تحديد وتعيين الأعمدة يدوياً
        if path == '/api/catalog/upload-mapped':
            body = self.rfile.read(content_length)
            try:
                req_data = json.loads(body.decode('utf-8'))
            except:
                self.send_json({"detail": "بيانات JSON غير صالحة"}, 400)
                return

            temp_file_id = os.path.basename(req_data.get('temp_file_id', ''))
            mapping = req_data.get('mapping', {})
            mode = req_data.get('mode', 'append')

            temp_path = os.path.join(TEMP_DIR, temp_file_id)
            if not temp_file_id or not os.path.exists(temp_path):
                self.send_json({"detail": "الملف المؤقت غير موجود أو انتهت صلاحيته، يرجى إعادة اختيار الملف"}, 400)
                return

            try:
                wb = openpyxl.load_workbook(temp_path, data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    self.send_json({"detail": "الملف فارغ"}, 400)
                    return

                header_idx = int(req_data.get('header_idx', 0))
                if header_idx >= len(rows):
                    header_idx = 0
                
                raw_header = rows[header_idx]
                seen = {}
                headers = []
                for idx, col in enumerate(raw_header):
                    col_str = str(col or '').strip()
                    if not col_str:
                        col_str = f"عمود {idx+1}"
                    if col_str in seen:
                        seen[col_str] += 1
                        unique_name = f"{col_str} ({seen[col_str]})"
                    else:
                        seen[col_str] = 1
                        unique_name = col_str
                    headers.append(unique_name)

                col_to_idx = {h: idx for idx, h in enumerate(headers)}

                def get_idx(field_key):
                    chosen_col = str(mapping.get(field_key, '')).strip()
                    if not chosen_col or chosen_col not in col_to_idx:
                        return None
                    return col_to_idx[chosen_col]

                idx_code = get_idx('code_col')
                idx_gtin = get_idx('gtin_col')
                idx_extra_gtin = get_idx('extra_gtin_1_col') or get_idx('extra_gtin_col')
                idx_barcode = get_idx('barcode_col')
                idx_extra_b1 = get_idx('extra_barcode_1_col')
                idx_extra_b2 = get_idx('extra_barcode_2_col')
                idx_name_ar = get_idx('name_ar_col')
                idx_name_en = get_idx('name_en_col')
                idx_selling = get_idx('selling_price_col')
                idx_cost = get_idx('cost_price_col')
                idx_category = get_idx('category_col')

                # جمع أي أعمدة باركود إضافية تم تمريرها كمصفوفة
                extra_barcode_col_indices = []
                for k, v in mapping.items():
                    if k.startswith('extra_barcode_') and v:
                        c_i = get_idx(k)
                        if c_i is not None and c_i not in (idx_barcode, idx_extra_b1, idx_extra_b2):
                            extra_barcode_col_indices.append(c_i)

                if idx_name_ar is None and idx_name_en is None:
                    self.send_json({"detail": "يجب تحديد عمود اسم الصنف (عربي أو انجليزي) على الأقل"}, 400)
                    return

                if mode == 'replace':
                    clear_catalog()

                products = []
                for r_idx, row_data in enumerate(rows[header_idx + 1:], start=1):
                    if not row_data or all(x is None or str(x).strip() == '' for x in row_data):
                        continue

                    name_ar = str(row_data[idx_name_ar] or '').strip() if idx_name_ar is not None and idx_name_ar < len(row_data) else ""
                    name_en = str(row_data[idx_name_en] or '').strip() if idx_name_en is not None and idx_name_en < len(row_data) else ""
                    raw_code = str(row_data[idx_code] or '').strip() if idx_code is not None and idx_code < len(row_data) else ""

                    # GTIN الأساسي والإضافي
                    gtin_list = []
                    if idx_gtin is not None and idx_gtin < len(row_data) and row_data[idx_gtin]:
                        gtin_list.append(str(row_data[idx_gtin]))
                    if idx_extra_gtin is not None and idx_extra_gtin < len(row_data) and row_data[idx_extra_gtin]:
                        gtin_list.append(str(row_data[idx_extra_gtin]))

                    # الباركود الأساسي والإضافي
                    barcode_list = []
                    if idx_barcode is not None and idx_barcode < len(row_data) and row_data[idx_barcode]:
                        barcode_list.append(str(row_data[idx_barcode]))
                    if idx_extra_b1 is not None and idx_extra_b1 < len(row_data) and row_data[idx_extra_b1]:
                        barcode_list.append(str(row_data[idx_extra_b1]))
                    if idx_extra_b2 is not None and idx_extra_b2 < len(row_data) and row_data[idx_extra_b2]:
                        barcode_list.append(str(row_data[idx_extra_b2]))
                    for e_idx in extra_barcode_col_indices:
                        if e_idx < len(row_data) and row_data[e_idx]:
                            barcode_list.append(str(row_data[e_idx]))

                    # دعم الصفوف التابعة (Odoo multi-barcode rows)
                    if not name_ar and not name_en and not raw_code:
                        if products and (barcode_list or gtin_list):
                            prev_p = products[-1]
                            prev_p["extra_barcodes"].extend(barcode_list)
                            prev_p["extra_gtins"].extend(gtin_list)
                            if barcode_list:
                                prev_p["barcode"] = (prev_p["barcode"] + ", " + ", ".join(barcode_list)).strip(", ")
                            if gtin_list:
                                prev_p["gtin"] = (prev_p["gtin"] + ", " + ", ".join(gtin_list)).strip(", ")
                        continue

                    if not name_ar and not name_en:
                        continue

                    primary_name = name_ar or name_en

                    # كود الصنف (أرقام فقط)
                    code = clean_numeric_code(raw_code)
                    if not code:
                        code = str(10000 + r_idx)

                    # سعر البيع
                    selling_price = 0.0
                    if idx_selling is not None and idx_selling < len(row_data) and row_data[idx_selling]:
                        try:
                            selling_price = float(str(row_data[idx_selling]).replace(',', '').strip())
                        except:
                            selling_price = 0.0

                    # سعر التكلفة
                    cost_price = 0.0
                    if idx_cost is not None and idx_cost < len(row_data) and row_data[idx_cost]:
                        try:
                            cost_price = float(str(row_data[idx_cost]).replace(',', '').strip())
                        except:
                            cost_price = 0.0

                    # التصنيف
                    category = str(row_data[idx_category] or '').strip() if idx_category is not None and idx_category < len(row_data) else ""

                    products.append({
                        "code": code,
                        "gtin": ", ".join(gtin_list),
                        "barcode": ", ".join(barcode_list),
                        "extra_barcodes": barcode_list,
                        "extra_gtins": gtin_list,
                        "name_ar": name_ar,
                        "name_en": name_en,
                        "name": primary_name,
                        "normalized_name_ar": normalize_arabic(name_ar or primary_name),
                        "normalized_name_en": normalize_english(name_en or primary_name),
                        "selling_price": selling_price,
                        "cost_price": cost_price,
                        "category": category
                    })

                count = bulk_save_products(products, merge_with_existing=(mode == 'append'))
                matcher.reload_catalog()
                self.send_json({
                    "success": True,
                    "message": f"تم استيراد وحفظ {count} صنف بنجاح ودمج كافة الباركودات و GTINs المسجلة.",
                    "count": count
                })
            except Exception as e:
                self.send_json({"detail": f"حدث خطأ أثناء معالجة البيانات: {str(e)}"}, 500)
            finally:
                if os.path.exists(temp_path):
                    try:
                        os.remove(temp_path)
                    except:
                        pass
            return

        # أ.2 رفع ملف قاعدة الأصناف الأساسية المباشر (تلقائي)
        if path == '/api/catalog/upload':
            if "multipart/form-data" not in content_type:
                self.send_json({"detail": "تنسيق غير مدعوم"}, 400)
                return
            boundary = extract_boundary(content_type)
            if not boundary:
                self.send_json({"detail": "فشل استخراج boundary من ترويسة الطلب"}, 400)
                return
            body_bytes = self.rfile.read(content_length)
            _, files = parse_multipart(body_bytes, boundary)
            file_info = files.get('file')

            if not file_info:
                self.send_json({"detail": "لم يتم رفع ملف"}, 400)
                return

            params = parse_qs(parsed.query)
            mode = params.get('mode', ['append'])[0]
            if mode == 'replace':
                clear_catalog()

            filename = file_info['filename']
            temp_path = os.path.join(TEMP_DIR, f"cat_{uuid.uuid4().hex}_{filename}")
            try:
                with open(temp_path, 'wb') as f:
                    f.write(file_info['content'])

                wb = openpyxl.load_workbook(temp_path, data_only=True)
                ws = wb.active
                rows = list(ws.iter_rows(values_only=True))
                if not rows:
                    self.send_json({"detail": "الملف فارغ"}, 400)
                    return

                header_idx = 0
                for r_i, r in enumerate(rows[:10]):
                    txt = " ".join([str(x or '').lower() for x in r])
                    if any(k in txt for k in NAME_KEYWORDS):
                        header_idx = r_i
                        break

                headers = [str(x or '').strip() for x in rows[header_idx]]
                c_name_ar = find_best_column_idx(headers, NAME_AR_KEYWORDS)
                c_name_en = find_best_column_idx(headers, NAME_EN_KEYWORDS)
                c_name = find_best_column_idx(headers, NAME_KEYWORDS)
                
                # جمع كل أعمدة GTIN والباركود التلقائية
                all_gtin_indices = [idx for idx, h in enumerate(headers) if any(k in h.lower() for k in GTIN_KEYWORDS + EXTRA_GTIN_KEYWORDS)]
                all_barcode_indices = [idx for idx, h in enumerate(headers) if idx not in all_gtin_indices and any(k in h.lower() for k in BARCODE_KEYWORDS + EXTRA_BARCODE_KEYWORDS)]
                
                c_gtin = all_gtin_indices[0] if all_gtin_indices else None
                c_barcode = all_barcode_indices[0] if all_barcode_indices else None
                
                # البحث عن أسعار البيع والتكلفة
                c_selling = find_best_column_idx(headers, ['سعر البيع', 'البيع', 'سعر بيع', 'selling price', 'sale price', 'retail'])
                if c_selling is None:
                    c_selling = find_best_column_idx(headers, PRICE_KEYWORDS)
                    
                c_cost = find_best_column_idx(headers, ['سعر التكلفة', 'التكلفة', 'سعر الشراء', 'cost price', 'cost', 'purchase'])
                c_cat = find_best_column_idx(headers, ['تصنيف', 'التصنيف', 'فئة', 'الفئة', 'category'])

                # البحث عن كود صنف (أرقام فقط)
                c_code = None
                for idx, h in enumerate(headers):
                    hl = h.lower()
                    if any(k in hl for k in ['كود', 'code', 'رقم الصنف', 'الرقم التعريفي']) and not any(ex in hl for ex in ['باركود', 'barcode', 'gtin']):
                        c_code = idx
                        break
                if c_code is None and c_barcode is not None:
                    c_code = c_barcode

                products = []
                for r_idx, row_data in enumerate(rows[header_idx + 1:], start=1):
                    if not row_data or all(x is None or str(x).strip() == '' for x in row_data):
                        continue

                    # استخراج الأسماء
                    name_ar = str(row_data[c_name_ar] or '').strip() if c_name_ar is not None and c_name_ar < len(row_data) else ""
                    name_en = str(row_data[c_name_en] or '').strip() if c_name_en is not None and c_name_en < len(row_data) else ""
                    gen_name = str(row_data[c_name] or '').strip() if c_name is not None and c_name < len(row_data) else ""
                    raw_code = str(row_data[c_code] or '').strip() if c_code is not None and c_code < len(row_data) else ""

                    # جمع كافة أرقام GTIN والباركود من جميع الأعمدة المكتشفة في الصف الحالي
                    gtin_vals = [str(row_data[gi]) for gi in all_gtin_indices if gi < len(row_data) and row_data[gi]]
                    barcode_vals = [str(row_data[bi]) for bi in all_barcode_indices if bi < len(row_data) and row_data[bi]]

                    # دعم الصفوف التابعة (Odoo relational rows where name and code are None)
                    if not name_ar and not name_en and not gen_name and not raw_code:
                        if products and (barcode_vals or gtin_vals):
                            prev_p = products[-1]
                            prev_p["extra_barcodes"].extend(barcode_vals)
                            prev_p["extra_gtins"].extend(gtin_vals)
                            if barcode_vals:
                                prev_p["barcode"] = (prev_p["barcode"] + ", " + ", ".join(barcode_vals)).strip(", ")
                            if gtin_vals:
                                prev_p["gtin"] = (prev_p["gtin"] + ", " + ", ".join(gtin_vals)).strip(", ")
                        continue

                    if not name_ar and not name_en and not gen_name:
                        continue

                    if not name_ar and gen_name:
                        if any('\u0600' <= ch <= '\u06FF' for ch in gen_name):
                            name_ar = gen_name
                        else:
                            name_en = gen_name
                    elif not name_en and gen_name and gen_name != name_ar:
                        name_en = gen_name

                    primary_name = name_ar or name_en or gen_name

                    # كود الصنف (أرقام فقط!)
                    code = clean_numeric_code(raw_code)
                    if not code:
                        code = str(10000 + r_idx)

                    selling_price = 0.0
                    if c_selling is not None and c_selling < len(row_data) and row_data[c_selling]:
                        try:
                            selling_price = float(str(row_data[c_selling]).replace(',', '').strip())
                        except:
                            selling_price = 0.0

                    cost_price = 0.0
                    if c_cost is not None and c_cost < len(row_data) and row_data[c_cost]:
                        try:
                            cost_price = float(str(row_data[c_cost]).replace(',', '').strip())
                        except:
                            cost_price = 0.0

                    category = str(row_data[c_cat] or '').strip() if c_cat is not None and c_cat < len(row_data) else ""

                    products.append({
                        "code": code,
                        "gtin": ", ".join(gtin_vals),
                        "barcode": ", ".join(barcode_vals),
                        "extra_barcodes": barcode_vals,
                        "extra_gtins": gtin_vals,
                        "name_ar": name_ar,
                        "name_en": name_en,
                        "name": primary_name,
                        "normalized_name_ar": normalize_arabic(name_ar or primary_name),
                        "normalized_name_en": normalize_english(name_en or primary_name),
                        "selling_price": selling_price,
                        "cost_price": cost_price,
                        "category": category
                    })

                count = bulk_save_products(products, merge_with_existing=(mode == 'append'))
                matcher.reload_catalog()
                self.send_json({"success": True, "message": f"تم استيراد {count} صنف بنجاح مع دمج جميع الباركودات و GTINs.", "count": count})
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_json({"detail": f"حدث خطأ أثناء قراءة ملف الأصناف: {str(e)}"}, 500)
            finally:
                if os.path.exists(temp_path):
                    try:
                        os.remove(temp_path)
                    except:
                        pass
            return

        # ب. رفع فاتورة المورد ومطابقتها
        if path == '/api/invoice/upload':
            if "multipart/form-data" not in content_type:
                self.send_json({"detail": "تنسيق غير مدعوم"}, 400)
                return
            boundary = extract_boundary(content_type)
            if not boundary:
                self.send_json({"detail": "فشل استخراج boundary من ترويسة الطلب"}, 400)
                return
            body_bytes = self.rfile.read(content_length)
            _, files = parse_multipart(body_bytes, boundary)
            file_info = files.get('file')

            if not file_info:
                self.send_json({"detail": "لم يتم رفع ملف"}, 400)
                return

            filename = os.path.basename(file_info['filename']).lower()
            _, ext = os.path.splitext(filename)
            temp_path = os.path.join(TEMP_DIR, f"inv_{uuid.uuid4().hex}{ext}")
            perm_debug_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", f"last_uploaded_invoice{ext}")
            try:
                with open(temp_path, 'wb') as f:
                    f.write(file_info['content'])
                try:
                    with open(perm_debug_path, 'wb') as f:
                        f.write(file_info['content'])
                except:
                    pass

                print(f"\n[INVOICE UPLOAD] Received invoice file: {filename} (Size: {len(file_info['content'])} bytes)")

                # فحص نوع الملف المرفوع: صورة ممسوحة (OCR)، ملف PDF، أو ملف إكسيل
                image_extensions = ('.png', '.jpg', '.jpeg', '.bmp', '.webp', '.tiff')
                raw_items = []
                if any(filename.endswith(ext) for ext in image_extensions):
                    raw_items = parse_scanned_invoice(temp_path)
                elif filename.endswith('.pdf'):
                    # 1. أولوية قصوى لملفات PDF الرقمية (أسرع 50 ضعف ودقة 100% لجميع الصفحات بدون أخطاء OCR)
                    try:
                        raw_items = parse_pdf_invoice(temp_path)
                    except Exception as e_pdf:
                        print(f"Digital PDF parsing exception: {e_pdf}")
                        raw_items = []

                    # 2. إذا كان الـ PDF مصوّراً (سكان بدون نص رقمي) ننتقل تلقائياً لمحرك OCR
                    if not raw_items:
                        try:
                            raw_items = parse_scanned_invoice(temp_path)
                        except Exception as e_scan:
                            print(f"Scanned PDF OCR attempt exception: {e_scan}")
                            raw_items = []
                else:
                    try:
                        raw_items = parse_excel_invoice(temp_path)
                    except Exception as e_xl:
                        print(f"Excel invoice parsing exception: {e_xl}")
                        raw_items = []

                print(f"[INVOICE UPLOAD] Extracted {len(raw_items)} raw items from {filename}")
                if not raw_items:
                    self.send_json({"detail": "لم يتم العثور على بنود قابلة للقراءة في الفاتورة"}, 400)
                    return

                matched_items = []
                for idx, item in enumerate(raw_items):
                    m = matcher.match_item(item)
                    if '_page_idx' in item:
                        m['_page_idx'] = item['_page_idx']
                    if '_y_ratio' in item:
                        m['_y_ratio'] = item['_y_ratio']
                    matched_items.append(m)
                    print(f"  Item #{idx+1}: RawName={item.get('raw_name')!r} | Barcode={item.get('barcode')!r} | GTIN={item.get('gtin')!r} | Code={item.get('item_code')!r} | Exp={item.get('expiry_date')!r} ==> MatchedCode={m.get('matched_code')!r} | MatchType={m.get('match_type')!r} | Score={m.get('score')}")

                filtered_items = []
                for m in matched_items:
                    raw_n_orig = str(m.get("raw_name") or "").strip()
                    raw_n = raw_n_orig.lower()

                    # استبعاد سطور أرقام الصفحات الوهمية مثل "صنف 1/14" أو "1/14" أو "8/14"
                    if re.match(r'^(?:صنف\s*)?\d{1,3}\s*/\s*\d{1,3}$', raw_n_orig):
                        continue
                    bc_raw_check = str(m.get("invoice_barcode") or m.get("barcode") or m.get("gtin") or "").strip()
                    if re.match(r'^\d{1,3}\s*/\s*\d{1,3}$', bc_raw_check):
                        continue
                    # استبعاد السطور التي فيها السعر رقم حساب بنكي أو سجل تجاري (>= 100,000)
                    if float(m.get("cost_price") or 0) >= 100000:
                        continue

                    # إذا كان الصنف مطابقاً فعلياً بالباركود أو GTIN أو الكود في قاعدة الأصناف فلا نستبعده أبداً
                    if m.get("match_type") in ("gtin", "barcode", "code", "alias"):
                        filtered_items.append(m)
                        continue

                    bc_val = bc_raw_check
                    is_valid_bc = (
                        bc_val.isdigit() and 7 <= len(bc_val) <= 14
                        and not re.match(r'^(05\d{8}|01[1-7]\d{7}|800\d{7}|9200\d{5}|966\d{8,9})$', bc_val)
                        and not (len(bc_val) == 10 and re.match(r'^(70[0-5]|1010|4030|2050|5850|3550|1131|4650)', bc_val))
                    )
                    if is_valid_bc:
                        filtered_items.append(m)
                        continue

                    if any(kw in raw_n for kw in [
                        'tax invoice', 'simplified tax', 'فاتورة ضريبية', 'فاتورة مبسطة', 'فاتورة مبيعات',
                        'customer po', 'salesman', 'مندوب', 'بيانات المورد', 'اسم المورد', 'بيانات العميل', 'اسم العميل',
                        'supplier name', 'vendor name', 'bill to', 'ship to', 'sold to', 'trade company', 'trading company',
                        'receiver signature', 'توقيع المستلم', 'camscanner', 'grand total', 'net total', 'invoice total',
                        'total before vat', 'total after vat', 'sub total', 'subtotal', 'balance due', 'amount due',
                        'terms of payment', 'سجل تجاري', 'السجل التجاري', 'الرقم الضريبي', 'رقم ضريبي', 'رقم موحد',
                        'vat no', 'vat number', 'vat id', 'tax no', 'tax id', 'c.r.', 'c.r:', 'cr no', 'cr:', 'commercial reg',
                        'address:', 'العنوان:', 'المملكة العربية السعودية', 'saudi arabia',
                        'tel.', 'tel:', 'phone:', 'mobile:', 'fax:', 'هاتف:', 'جوال:', 'فاكس:', 'email:', 'www.', 'http',
                        'gln:', 'invoico', 'invoice no', 'invoice date', 'رقم الفاتورة', 'تاريخ الفاتورة',
                        'payment date', 'امر شراء', 'أمر شراء', 'شروط السداد', 'تاريخ السداد',
                        'bank details', 'iban', 'swift', 'account name', 'الحساب البنكي', 'بيانات البنك', 'ايبان', 'رقم الحساب',
                        'فقط لا غير', 'إجمالي الرصيد', 'الرصيد المستحق', 'itan name', 'item name', '%vat'
                    ]):
                        continue
                    filtered_items.append(m)

                # تنقية الباتش من القيم الوهمية (التواريخ، كلمة "صنف"، اسم الصنف/التركيز، أو الأرقام التسلسلية 1,2,3...)
                num_batches = []
                for idx_b, m in enumerate(filtered_items):
                    b_val = str(m.get("batch_number") or "").strip()
                    if not b_val:
                        continue
                    raw_upper = (str(m.get("raw_name") or "") + " " + str(m.get("matched_name_en") or "")).upper()
                    if (
                        b_val in ('صنف', '-', '—', 'Name', 'name', 'VAT')
                        or len(b_val) < 3
                        or '/' in b_val
                        or re.match(r'^\d{2,4}[-/]\d{1,2}[-/]\d{2,4}$', b_val)
                        or re.match(r'^\d+(?:\.\d+)?(ML|MG|MCG|GM|G|KG|L|OZ|TAB|TABS|CAP|CAPS|PC|PCS|S|H|HR|HRS|MM|CM|IU)$', b_val, re.I)
                        or re.match(r'^(SPF\d+|UV\d+|TYPE\d+|NO\d+|VIT\d+|B\d{1,2}|D\d|COQ10)$', b_val, re.I)
                        or (b_val.isalpha() and len(b_val) >= 4)
                        or (len(b_val) >= 4 and b_val.upper() in raw_upper.replace(' ', ''))
                    ):
                        m["batch_number"] = ""
                        continue
                    if b_val.isdigit():
                        num_batches.append((idx_b, int(b_val)))
                if len(num_batches) >= 3:
                    seq_steps = sum(1 for k in range(1, len(num_batches)) if num_batches[k][1] == num_batches[k - 1][1] + 1)
                    if seq_steps / (len(num_batches) - 1) >= 0.65:
                        for idx_b, _ in num_batches:
                            filtered_items[idx_b]["batch_number"] = ""

                print(f"[INVOICE UPLOAD] Total filtered items to return: {len(filtered_items)}\n")

                raw_columns = [
                    {"id": "col_code", "header": "كود الصنف", "role": "code", "values": [it.get('matched_code') or it.get('item_code') or it.get('barcode') or '' for it in filtered_items]},
                    {"id": "col_name", "header": "اسم وبيان الصنف", "role": "name", "values": [it.get('raw_name') or '' for it in filtered_items]},
                    {"id": "col_qty", "header": "الكمية / العدد", "role": "qty", "values": [str(it.get('quantity') or 1) for it in filtered_items]},
                    {"id": "col_bonus", "header": "البونص / المجاني", "role": "bonus", "values": [str(it.get('bonus') or 0) for it in filtered_items]},
                    {"id": "col_cost", "header": "سعر التكلفة (الفاتورة)", "role": "cost_price", "values": [str(it.get('cost_price') or it.get('invoice_price') or 0.0) for it in filtered_items]},
                    {"id": "col_disc1", "header": "الخصم 1 %", "role": "discount_1", "values": [str(it.get('discount_1') or 0.0) for it in filtered_items]},
                    {"id": "col_disc2", "header": "الخصم 2 %", "role": "discount_2", "values": [str(it.get('discount_2') or 0.0) for it in filtered_items]},
                    {"id": "col_batch", "header": "رقم التشغيلة (الباتش)", "role": "batch", "values": [it.get('batch_number') or '' for it in filtered_items]},
                    {"id": "col_exp", "header": "تاريخ الصلاحية (اكسباير)", "role": "expiry", "values": [it.get('expiry_date') or '' for it in filtered_items]}
                ]

                inv_file_id = os.path.basename(temp_path)
                preview_url = f"/api/invoice/preview-image?id={inv_file_id}"
                preview_pages = []
                total_pages = 1

                # تصيير جميع صفحات الـ PDF مع طباعة أرقام الأصناف (#1, #2, #3...) مباشرة على هامش كل صفحة بتطابق 1-لـ-1 بلا أي تخطي
                if temp_path.lower().endswith('.pdf'):
                    try:
                        import pypdfium2
                        import pdfplumber
                        from PIL import ImageDraw

                        pdf_doc = pypdfium2.PdfDocument(temp_path)
                        total_pages = len(pdf_doc)
                        render_scale = 1.25 if total_pages > 8 else 1.5

                        # استخدام الإحداثيات الحقيقية المباشرة (_page_idx, _y_ratio) لكل صنف مستخرج أولاً (دقة 100% بلا أي قفز أو تخطي!)
                        item_positions = {}  # page_idx -> list of (num, y_ratio)
                        missing_pos_items = []
                        for item_num, it in enumerate(filtered_items, start=1):
                            p_direct = it.get("_page_idx")
                            y_direct = it.get("_y_ratio")
                            if p_direct is not None and y_direct is not None:
                                p_clamped = max(0, min(total_pages - 1, int(p_direct)))
                                y_clamped = max(0.02, min(0.98, float(y_direct)))
                                item_positions.setdefault(p_clamped, []).append((item_num, y_clamped))
                            else:
                                missing_pos_items.append((item_num, it))

                        # محرك احتياطي فقط للأصناف التي لم تحفظ إحداثياتها مباشرة (مثل الجداول القديمة) مع منع القفز لأكثر من صفحة للأمام
                        if missing_pos_items:
                            try:
                                with pdfplumber.open(temp_path) as pl_pdf:
                                    page_words_cache = []
                                    for pl_page in pl_pdf.pages:
                                        w_list = pl_page.extract_words() or []
                                        ph = float(pl_page.height or 842.0)
                                        page_words_cache.append((ph, w_list))

                                    cursor_page = 0
                                    cursor_y = -1.0
                                    for item_num, it in missing_pos_items:
                                        bc_cand = str(it.get("invoice_barcode") or it.get("barcode") or it.get("invoice_gtin") or "").split(',')[0].strip()
                                        code_cand = str(it.get("item_code") or it.get("matched_code") or "").strip()
                                        name_tokens = [tok.lower() for tok in re.findall(r'[A-Za-z0-9]{4,}', str(it.get("raw_name") or ""))][:3]

                                        found_p = None
                                        found_y = None
                                        max_p = min(len(page_words_cache), cursor_page + 2)
                                        for p_i in range(cursor_page, max_p):
                                            ph, w_list = page_words_cache[p_i]
                                            min_y = cursor_y - 2.0 if p_i == cursor_page else -1.0
                                            for w in w_list:
                                                wt = str(w.get('text') or '')
                                                wy = float(w.get('top') or 0.0)
                                                if wy < min_y:
                                                    continue
                                                if bc_cand and len(bc_cand) >= 7 and bc_cand in wt:
                                                    found_p, found_y = p_i, wy / ph
                                                    cursor_page, cursor_y = p_i, wy + 1.0
                                                    break
                                                if not bc_cand and code_cand and len(code_cand) >= 4 and (f"[{code_cand}]" in wt or wt == code_cand):
                                                    found_p, found_y = p_i, wy / ph
                                                    cursor_page, cursor_y = p_i, wy + 1.0
                                                    break
                                            if found_p is not None:
                                                break
                                            if name_tokens:
                                                wt_lower = [(float(w.get('top') or 0.0), str(w.get('text') or '').lower()) for w in w_list if float(w.get('top') or 0.0) >= min_y]
                                                for wy, wtl in wt_lower:
                                                    if name_tokens[0] in wtl:
                                                        found_p, found_y = p_i, wy / ph
                                                        cursor_page, cursor_y = p_i, wy + 1.0
                                                        break
                                            if found_p is not None:
                                                break

                                        if found_p is not None:
                                            item_positions.setdefault(found_p, []).append((item_num, found_y))
                            except Exception as pos_err:
                                print(f"Warning locating PDF item positions: {pos_err}")

                        for p_i in range(total_pages):
                            pil_img = pdf_doc[p_i].render(scale=render_scale).to_pil()
                            draw = ImageDraw.Draw(pil_img, 'RGBA')
                            iw, ih = pil_img.size
                            p_entries = sorted(item_positions.get(p_i, []), key=lambda x: x[0])

                            for num_val, y_ratio in p_entries:
                                cy = max(12, min(ih - 12, int(y_ratio * ih) + 6))
                                # خط إرشادي خفيف
                                draw.line([(4, cy), (iw - 4, cy)], fill=(79, 70, 229, 45), width=1)
                                # شارة ترقيم واضحة على الهامش الأيمن
                                lbl = str(num_val)
                                bw = max(24, len(lbl) * 8 + 10)
                                bh = 16
                                bx = iw - bw - 3
                                by = cy - bh // 2
                                draw.rounded_rectangle([(bx, by), (bx + bw, by + bh)], radius=4, fill=(67, 56, 202, 235))
                                draw.text((bx + bw // 2, by + bh // 2), lbl, fill=(255, 255, 255, 255), anchor="mm")

                            page_img_name = f"{inv_file_id}_p{p_i + 1}.jpg"
                            page_img_path = os.path.join(TEMP_DIR, page_img_name)
                            pil_img.convert('RGB').save(page_img_path, format='JPEG', quality=80)
                            preview_pages.append({
                                "page": p_i + 1,
                                "total_pages": total_pages,
                                "url": f"/api/invoice/preview-image?id={page_img_name}",
                                "items_count": len(p_entries),
                                "start_num": p_entries[0][0] if p_entries else None,
                                "end_num": p_entries[-1][0] if p_entries else None
                            })
                        if preview_pages:
                            preview_url = preview_pages[0]["url"]
                    except Exception as mp_err:
                        print(f"Warning rendering multi-page PDF previews: {mp_err}")

                # إزالة الحقول الداخلية الخاصة بالإحداثيات قبل إرسال JSON للواجهة
                for m in filtered_items:
                    m.pop("_page_idx", None)
                    m.pop("_y_ratio", None)

                self.send_json({
                    "success": True,
                    "filename": file_info['filename'],
                    "temp_file_id": inv_file_id,
                    "preview_url": preview_url,
                    "preview_pages": preview_pages if preview_pages else None,
                    "total_pages": total_pages,
                    "total_items": len(filtered_items),
                    "items": filtered_items,
                    "raw_columns": raw_columns
                })
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_json({"detail": f"حدث خطأ أثناء معالجة الفاتورة: {str(e)}"}, 500)
            return

        # ب.1 تطبيق تعيين الأعمدة اليدوي وإعادة المطابقة
        if path == '/api/invoice/apply-mapping':
            body = self.rfile.read(content_length)
            try:
                data = json.loads(body.decode('utf-8'))
                mapping = data.get('mapping', {})
                rows = data.get('rows', [])

                if not rows:
                    self.send_json({"detail": "لا توجد أسطر بيانات لتطبيق التعيين عليها"}, 400)
                    return

                role_to_col = {}
                for col_id, role in mapping.items():
                    if role and role != 'ignore':
                        role_to_col[role] = col_id

                new_raw_items = []
                for r in rows:
                    name_val = str(r.get(role_to_col.get('name', ''), '')).strip()
                    code_val = str(r.get(role_to_col.get('code', ''), '')).strip()
                    qty_val = str(r.get(role_to_col.get('qty', ''), '1')).strip()
                    bonus_val = str(r.get(role_to_col.get('bonus', ''), '0')).strip()
                    cost_val = str(r.get(role_to_col.get('cost_price', ''), '0.0')).strip()
                    disc1_val = str(r.get(role_to_col.get('discount_1', ''), '0.0')).strip()
                    disc2_val = str(r.get(role_to_col.get('discount_2', ''), '0.0')).strip()
                    batch_val = str(r.get(role_to_col.get('batch', ''), '')).strip()
                    exp_val = str(r.get(role_to_col.get('expiry', ''), '')).strip()

                    try:
                        q_int = int(float(qty_val)) if qty_val else 1
                    except:
                        q_int = 1

                    try:
                        b_int = int(float(bonus_val)) if bonus_val else 0
                    except:
                        b_int = 0

                    try:
                        c_float = float(cost_val) if cost_val else 0.0
                    except:
                        c_float = 0.0

                    try:
                        d1_float = float(disc1_val.replace('%', '')) if disc1_val else 0.0
                    except:
                        d1_float = 0.0

                    try:
                        d2_float = float(disc2_val.replace('%', '')) if disc2_val else 0.0
                    except:
                        d2_float = 0.0

                    new_raw_items.append({
                        "raw_name": name_val,
                        "item_code": code_val,
                        "barcode": code_val,
                        "quantity": q_int,
                        "bonus": b_int,
                        "invoice_price": c_float,
                        "discount_1": d1_float,
                        "discount_2": d2_float,
                        "discount_percent": d1_float,
                        "batch_number": batch_val,
                        "expiry_date": exp_val
                    })

                matched_items = [matcher.match_item(it) for it in new_raw_items]
                self.send_json({
                    "success": True,
                    "total_items": len(matched_items),
                    "items": matched_items
                })
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_json({"detail": f"خطأ أثناء تطبيق التعيين: {str(e)}"}, 500)
            return

        # ج. حفظ ربط صنف (Alias)
        if path == '/api/aliases/save':
            body = self.rfile.read(content_length)
            data = json.loads(body.decode('utf-8'))
            inv_name = data.get('invoice_name')
            prd_code = data.get('product_code')
            if inv_name and prd_code:
                save_alias(inv_name, prd_code)
                matcher.reload_catalog()
                self.send_json({"success": True, "message": "تم حفظ الربط بنجاح"})
            else:
                self.send_json({"detail": "بيانات غير مكتملة"}, 400)
            return

        # ج.2 حفظ أو تعديل كرت صنف
        if path == '/api/product/save':
            body = self.rfile.read(content_length)
            data = json.loads(body.decode('utf-8'))
            success = save_or_update_single_product(data)
            if success:
                matcher.reload_catalog()
                self.send_json({"success": True, "message": "تم حفظ كرت الصنف بنجاح"})
            else:
                self.send_json({"detail": "بيانات الصنف غير مكتملة (الكود والاسم مطلوبان)"}, 400)
            return

        # ج.3 حذف كرت صنف
        if path == '/api/product/delete':
            body = self.rfile.read(content_length)
            data = json.loads(body.decode('utf-8'))
            code = data.get('code')
            if code:
                delete_product(code)
                matcher.reload_catalog()
                self.send_json({"success": True, "message": "تم حذف الصنف بنجاح"})
            else:
                self.send_json({"detail": "كود الصنف مطلوب"}, 400)
            return

        # ج.4 حذف ربط مسمى
        if path == '/api/alias/delete':
            body = self.rfile.read(content_length)
            data = json.loads(body.decode('utf-8'))
            inv_name = data.get('invoice_name')
            if inv_name:
                delete_alias(inv_name)
                matcher.reload_catalog()
                self.send_json({"success": True, "message": "تم حذف الربط"})
            else:
                self.send_json({"detail": "اسم الفاتورة مطلوب"}, 400)
            return

        # د. إفراغ قاعدة الأصناف
        if path == '/api/catalog/clear':
            clear_catalog()
            matcher.reload_catalog()
            self.send_json({"success": True, "message": "تم إفراغ قاعدة الأصناف"})
            return

        # هـ. تصدير ملف الإكسيل النهائي
        if path == '/api/export/excel':
            try:
                body = self.rfile.read(content_length)
                data = json.loads(body.decode('utf-8'))
                items = data.get('items', [])
                if not items:
                    self.send_json({"detail": "لا توجد بنود لتصديرها"}, 400)
                    return

                lang = str(data.get('lang') or 'ar').lower()
                layout = str(data.get('layout') or 'standard_6col').lower()
                default_fn = "matched_invoice_ar.xlsx" if lang == "ar" else "matched_invoice_en.xlsx"
                filename = data.get('filename') or default_fn

                out_file = os.path.join(TEMP_DIR, f"export_{uuid.uuid4().hex}.xlsx")
                export_matched_items_to_excel(items, out_file, lang=lang, layout=layout)

                with open(out_file, 'rb') as f:
                    xlsx_bytes = f.read()

                # حفظ نسخة ثابتة لتسهيل التحميل المباشر GET
                try:
                    latest_path = os.path.join(TEMP_DIR, "latest_matched_export.xlsx")
                    with open(latest_path, 'wb') as lf:
                        lf.write(xlsx_bytes)
                except Exception as save_err:
                    print(f"Warning: failed to save latest export copy: {save_err}")

                try:
                    os.remove(out_file)
                except:
                    pass

                self.send_response(200)
                self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                
                # ترميز آمن للترويسة لمنع أي UnicodeEncodeError مع الحروف العربية
                import urllib.parse
                encoded_fn = urllib.parse.quote(filename.encode('utf-8'))
                self.send_header('Content-Disposition', f'attachment; filename="matched_invoice.xlsx"; filename*=UTF-8\'\'{encoded_fn}')
                self.send_header('Content-Length', str(len(xlsx_bytes)))
                self.end_headers()
                self.wfile.write(xlsx_bytes)
                return
            except Exception as e:
                import traceback
                traceback.print_exc()
                self.send_json({"detail": f"حدث خطأ أثناء تصدير ملف الإكسيل: {str(e)}"}, 500)
                return

        # 9.1 فتح ملف الإكسيل المصدر مباشرة في برنامج Excel
        if path == '/api/export/open-excel':
            export_path = os.path.join(TEMP_DIR, "latest_matched_export.xlsx")
            if not os.path.exists(export_path):
                self.send_json({"detail": "لا يوجد ملف إكسيل تم تصديره حتى الآن. يرجى تصدير الفاتورة أولاً."}, 400)
                return
            try:
                os.startfile(export_path)
                self.send_json({"success": True, "message": "تم فتح ملف الإكسيل بنجاح في برنامج Excel."})
                return
            except Exception as e:
                self.send_json({"detail": f"تعذر فتح برنامج Excel: {str(e)}"}, 500)
                return

        self.send_response(404)
        self.send_header('Content-Length', '0')
        self.end_headers()

def run_server(port=8080):
    server_address = ('0.0.0.0', port)
    httpd = ThreadingHTTPServer(server_address, AppRequestHandler)
    print(f"===========================================================")
    print(f"  نظام مطابقة الفواتير الذكي وإدارة كروت الأصناف")
    print(f"  يعمل الآن على الرابط: http://127.0.0.1:{port}")
    print(f"===========================================================")
    httpd.serve_forever()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', '8080'))
    if len(sys.argv) > 1 and sys.argv[1].isdigit():
        port = int(sys.argv[1])
    run_server(port)
