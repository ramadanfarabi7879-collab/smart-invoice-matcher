import sqlite3
import os
import re
from typing import List, Dict, Any, Optional

DB_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "data")
DB_PATH = os.path.join(DB_DIR, "inventory.db")

def get_connection():
    os.makedirs(DB_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def clean_numeric_code(val: Any) -> str:
    """تنظيف واستخراج الأرقام فقط لكود الصنف"""
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        try:
            return f"{int(val)}"
        except:
            pass
    s = str(val).strip()
    if re.match(r'^[0-9]+(\.[0-9]+)?[eE]\+[0-9]+$', s):
        try:
            return f"{int(float(s))}"
        except:
            pass
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    digits = re.sub(r'\D', '', s)
    return digits

def split_barcodes(val: Any) -> List[str]:
    """استخراج جميع أرقام الباركود أو GTIN من النصوص أو القوائم وتنقيتها بدقة"""
    if val is None:
        return []
        
    raw_strings = []
    if isinstance(val, (list, tuple, set)):
        for x in val:
            if x is not None:
                raw_strings.append(x)
    else:
        raw_strings.append(val)

    tokens = []
    for raw in raw_strings:
        if raw is None:
            continue
        if isinstance(raw, (int, float)):
            try:
                tokens.append(f"{int(raw)}")
                continue
            except:
                pass
        s = str(raw).strip()
        if not s or s.lower() in ('none', 'nan', 'null', '-'):
            continue
        if re.match(r'^[0-9]+(\.[0-9]+)?[eE]\+[0-9]+$', s):
            try:
                tokens.append(f"{int(float(s))}")
                continue
            except:
                pass
        if s.endswith('.0') and s[:-2].isdigit():
            s = s[:-2]
        for part in re.split(r'[,;\/\n\|\s]+', s):
            if part:
                tokens.append(part)

    res = []
    seen = set()
    for it in tokens:
        clean = re.sub(r'[^0-9a-zA-Z]', '', str(it).strip())
        if clean and clean.lower() not in ('none', 'nan', 'null') and clean not in seen:
            seen.add(clean)
            res.append(clean)
    return res

def init_db():
    conn = get_connection()
    cursor = conn.cursor()
    
    # إنشاء أو تحديث جدول الأصناف الأساسية لدعم GTIN والاسمين عربي وانجليزي
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT NOT NULL UNIQUE,
        gtin TEXT DEFAULT '',
        barcode TEXT DEFAULT '',
        name_ar TEXT DEFAULT '',
        name_en TEXT DEFAULT '',
        name TEXT NOT NULL,
        normalized_name TEXT DEFAULT '',
        normalized_name_ar TEXT DEFAULT '',
        normalized_name_en TEXT DEFAULT '',
        selling_price REAL DEFAULT 0.0,
        cost_price REAL DEFAULT 0.0,
        category TEXT DEFAULT '',
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    );
    """)

    # ترحيل الأعمدة الجديدة لقواعد البيانات السابقة تلقائياً
    cursor.execute("PRAGMA table_info(products);")
    cols = [col[1] for col in cursor.fetchall()]
    if cols:
        if "gtin" not in cols:
            cursor.execute("ALTER TABLE products ADD COLUMN gtin TEXT DEFAULT '';")
        if "name_ar" not in cols:
            cursor.execute("ALTER TABLE products ADD COLUMN name_ar TEXT DEFAULT '';")
        if "name_en" not in cols:
            cursor.execute("ALTER TABLE products ADD COLUMN name_en TEXT DEFAULT '';")
        if "normalized_name" not in cols:
            cursor.execute("ALTER TABLE products ADD COLUMN normalized_name TEXT DEFAULT '';")
        if "normalized_name_ar" not in cols:
            cursor.execute("ALTER TABLE products ADD COLUMN normalized_name_ar TEXT DEFAULT '';")
        if "normalized_name_en" not in cols:
            cursor.execute("ALTER TABLE products ADD COLUMN normalized_name_en TEXT DEFAULT '';")
    
    # جدول الباركودات والـ GTINs المتعددة للصنف الواحد
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS product_barcodes (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_code TEXT NOT NULL,
        barcode TEXT NOT NULL,
        barcode_type TEXT DEFAULT 'barcode',
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(product_code) REFERENCES products(code) ON DELETE CASCADE
    );
    """)

    # فهارس للبحث السريع
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_code ON products(code);")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_gtin ON products(gtin);")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_barcode ON products(barcode);")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_norm_ar ON products(normalized_name_ar);")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_products_norm_en ON products(normalized_name_en);")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_prod_barcodes_val ON product_barcodes(barcode);")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_prod_barcodes_code ON product_barcodes(product_code);")
    
    # جدول الربط والتعلّم (تذكر الربط المسبق لمسميات الموردين)
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS product_aliases (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_name TEXT NOT NULL UNIQUE,
        product_code TEXT NOT NULL,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(product_code) REFERENCES products(code) ON DELETE CASCADE
    );
    """)
    
    # جدول سجل الفواتير
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS processed_invoices (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        filename TEXT NOT NULL,
        total_items INTEGER DEFAULT 0,
        matched_items INTEGER DEFAULT 0,
        processed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    );
    """)
    
    conn.commit()
    conn.close()

def bulk_save_products(products: List[Dict[str, Any]], merge_with_existing: bool = True) -> int:
    """إضافة أو تحديث قائمة الأصناف في قاعدة البيانات مع دعم الباركودات والـ GTINs المتعددة ودمج الصفوف المتكررة"""
    if not products:
        return 0

    from .normalizer import normalize_arabic, normalize_english

    conn = get_connection()
    cursor = conn.cursor()

    # 1. تجميع ودمج الأصناف المتكررة بنفس الكود في ملف الإكسيل لجمع كل باركوداتها
    aggregated: Dict[str, Dict[str, Any]] = {}
    for p in products:
        code = clean_numeric_code(p.get("code"))
        if not code:
            continue

        # جمع كافة الباركودات و GTINs من كل الحقول الأساسية والإضافية
        raw_b_list = [p.get("barcode"), p.get("extra_barcode"), p.get("extra_barcode_1"), p.get("extra_barcode_2"), p.get("extra_barcodes"), p.get("barcode_2"), p.get("barcode_3")]
        raw_g_list = [p.get("gtin"), p.get("extra_gtin"), p.get("extra_gtin_1"), p.get("extra_gtins"), p.get("gtin_2")]

        b_items = split_barcodes(raw_b_list)
        g_items = split_barcodes(raw_g_list)

        name_ar = str(p.get("name_ar") or "").strip()
        name_en = str(p.get("name_en") or "").strip()
        name = str(p.get("name") or name_ar or name_en).strip()
        selling_price = float(p.get("selling_price") or 0.0)
        cost_price = float(p.get("cost_price") or 0.0)
        category = str(p.get("category") or "").strip()

        if code not in aggregated:
            aggregated[code] = {
                "code": code,
                "gtin_list": g_items,
                "barcode_list": b_items,
                "name_ar": name_ar,
                "name_en": name_en,
                "name": name,
                "selling_price": selling_price,
                "cost_price": cost_price,
                "category": category
            }
        else:
            # دمج الباركودات والـ GTINs بدون تكرار
            target = aggregated[code]
            for b in b_items:
                if b not in target["barcode_list"]:
                    target["barcode_list"].append(b)
            for g in g_items:
                if g not in target["gtin_list"]:
                    target["gtin_list"].append(g)

            # استكمال الحقول الناقصة إن وجدت
            if not target["name_ar"] and name_ar:
                target["name_ar"] = name_ar
            if not target["name_en"] and name_en:
                target["name_en"] = name_en
            if not target["name"] and name:
                target["name"] = name
            if target["selling_price"] == 0.0 and selling_price > 0.0:
                target["selling_price"] = selling_price
            if target["cost_price"] == 0.0 and cost_price > 0.0:
                target["cost_price"] = cost_price
            if not target["category"] and category:
                target["category"] = category

    # 2. في حال الدمج مع الأصناف الموجودة مسبقاً في قاعدة البيانات
    if merge_with_existing and aggregated:
        all_codes = list(aggregated.keys())
        chunk_size = 500
        for i in range(0, len(all_codes), chunk_size):
            chunk = all_codes[i:i + chunk_size]
            placeholders = ','.join(['?'] * len(chunk))
            cursor.execute(f"SELECT code, gtin, barcode, name_ar, name_en, name, selling_price, cost_price, category FROM products WHERE code IN ({placeholders})", chunk)
            for row in cursor.fetchall():
                c = row['code']
                if c in aggregated:
                    item = aggregated[c]
                    # دمج الباركودات والـ GTINs المسجلة في القاعدة
                    db_gtins = split_barcodes(row['gtin'])
                    db_barcodes = split_barcodes(row['barcode'])
                    for g in db_gtins:
                        if g not in item["gtin_list"]:
                            item["gtin_list"].append(g)
                    for b in db_barcodes:
                        if b not in item["barcode_list"]:
                            item["barcode_list"].append(b)

                    if not item["name_ar"] and row['name_ar']:
                        item["name_ar"] = row['name_ar']
                    if not item["name_en"] and row['name_en']:
                        item["name_en"] = row['name_en']
                    if not item["name"] and row['name']:
                        item["name"] = row['name']
                    if item["selling_price"] == 0.0 and row['selling_price']:
                        item["selling_price"] = float(row['selling_price'])
                    if item["cost_price"] == 0.0 and row['cost_price']:
                        item["cost_price"] = float(row['cost_price'])
                    if not item["category"] and row['category']:
                        item["category"] = row['category']

    product_rows = []
    barcodes_to_delete = []
    barcode_rows = []

    for code, p in aggregated.items():
        name_ar = p["name_ar"]
        name_en = p["name_en"]
        name = p["name"] or name_ar or name_en
        if not name:
            name = f"صنف {code}"

        norm_ar = normalize_arabic(name_ar or name)
        norm_en = normalize_english(name_en or name)
        norm_name = norm_ar or norm_en or name

        gtin_str = ", ".join(p["gtin_list"])
        barcode_str = ", ".join(p["barcode_list"])
        selling_price = p["selling_price"]
        cost_price = p["cost_price"]
        category = p["category"]

        product_rows.append((code, gtin_str, barcode_str, name_ar, name_en, name, norm_name, norm_ar, norm_en, selling_price, cost_price, category))
        barcodes_to_delete.append((code,))

        for g in p["gtin_list"]:
            barcode_rows.append((code, g, 'gtin'))
        for b in p["barcode_list"]:
            if b not in p["gtin_list"]:
                barcode_rows.append((code, b, 'barcode'))

    cursor.executemany("""
    INSERT INTO products (code, gtin, barcode, name_ar, name_en, name, normalized_name, normalized_name_ar, normalized_name_en, selling_price, cost_price, category)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(code) DO UPDATE SET
        gtin = excluded.gtin,
        barcode = excluded.barcode,
        name_ar = excluded.name_ar,
        name_en = excluded.name_en,
        name = excluded.name,
        normalized_name = excluded.normalized_name,
        normalized_name_ar = excluded.normalized_name_ar,
        normalized_name_en = excluded.normalized_name_en,
        selling_price = excluded.selling_price,
        cost_price = excluded.cost_price,
        category = excluded.category
    """, product_rows)

    cursor.executemany("DELETE FROM product_barcodes WHERE product_code = ?", barcodes_to_delete)
    if barcode_rows:
        cursor.executemany("INSERT INTO product_barcodes (product_code, barcode, barcode_type) VALUES (?, ?, ?)", barcode_rows)

    conn.commit()
    conn.close()
    return len(aggregated)

def save_or_update_single_product(p: Dict[str, Any]) -> bool:
    """إضافة أو تحديث كرت صنف واحد بالتفصيل (كود أرقام فقط، GTIN متعدد، باركودات متعددة، واسمين عربي وانجليزي)"""
    code = clean_numeric_code(p.get("code"))
    name_ar = str(p.get("name_ar") or "").strip()
    name_en = str(p.get("name_en") or "").strip()
    name = str(p.get("name") or name_ar or name_en).strip()
    
    if not code or not name:
        return False
        
    from .normalizer import normalize_arabic, normalize_english
    raw_b_list = [p.get("barcode"), p.get("extra_barcode"), p.get("extra_barcodes")]
    raw_g_list = [p.get("gtin"), p.get("extra_gtin"), p.get("extra_gtins")]

    raw_gtins = split_barcodes(raw_g_list)
    raw_barcodes = split_barcodes(raw_b_list)
    
    gtin_str = ", ".join(raw_gtins)
    barcode_str = ", ".join(raw_barcodes)

    norm_ar = normalize_arabic(name_ar or name)
    norm_en = normalize_english(name_en or name)
    norm_name = norm_ar or norm_en or name
    selling_price = float(p.get("selling_price") or 0.0)
    cost_price = float(p.get("cost_price") or 0.0)
    category = str(p.get("category", "")).strip()
    
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
    INSERT INTO products (code, gtin, barcode, name_ar, name_en, name, normalized_name, normalized_name_ar, normalized_name_en, selling_price, cost_price, category)
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(code) DO UPDATE SET
        gtin = excluded.gtin,
        barcode = excluded.barcode,
        name_ar = excluded.name_ar,
        name_en = excluded.name_en,
        name = excluded.name,
        normalized_name = excluded.normalized_name,
        normalized_name_ar = excluded.normalized_name_ar,
        normalized_name_en = excluded.normalized_name_en,
        selling_price = excluded.selling_price,
        cost_price = excluded.cost_price,
        category = excluded.category
    """, (code, gtin_str, barcode_str, name_ar, name_en, name, norm_name, norm_ar, norm_en, selling_price, cost_price, category))

    # تحديث جدول الباركودات والـ GTINs المتعددة للصنف
    cursor.execute("DELETE FROM product_barcodes WHERE product_code = ?", (code,))
    for g in raw_gtins:
        cursor.execute("INSERT INTO product_barcodes (product_code, barcode, barcode_type) VALUES (?, ?, ?)", (code, g, 'gtin'))
    for b in raw_barcodes:
        if b not in raw_gtins:
            cursor.execute("INSERT INTO product_barcodes (product_code, barcode, barcode_type) VALUES (?, ?, ?)", (code, b, 'barcode'))

    conn.commit()
    conn.close()
    return True

def get_all_product_barcodes() -> List[Dict[str, str]]:
    """استرجاع جميع الباركودات والـ GTINs المسجلة في النظام للأصناف"""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT product_code, barcode, barcode_type FROM product_barcodes")
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]

def get_all_products() -> List[Dict[str, Any]]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT code, gtin, barcode, name_ar, name_en, name, 
               normalized_name, normalized_name_ar, normalized_name_en, selling_price, cost_price, category 
        FROM products ORDER BY id DESC
    """)
    rows = cursor.fetchall()
    conn.close()
    return [dict(r) for r in rows]

def _enrich_product_barcodes(cursor, prod: Dict[str, Any]) -> Dict[str, Any]:
    if not prod or not prod.get("code"):
        return prod
    code = prod["code"]
    cursor.execute("SELECT barcode, barcode_type FROM product_barcodes WHERE product_code = ?", (code,))
    bc_rows = cursor.fetchall()
    
    all_bcs = set(split_barcodes(prod.get("barcode")))
    all_gtins = set(split_barcodes(prod.get("gtin")))
    
    for br in bc_rows:
        val = str(br['barcode']).strip()
        b_type = str(br['barcode_type']).strip().lower()
        if b_type == 'gtin' or len(val) == 14:
            all_gtins.add(val)
        else:
            all_bcs.add(val)
            
    prod["barcode"] = ", ".join(sorted(all_bcs))
    prod["gtin"] = ", ".join(sorted(all_gtins))
    prod["all_barcodes"] = sorted(all_bcs)
    prod["all_gtins"] = sorted(all_gtins)
    return prod

def get_product_by_code(code: str) -> Optional[Dict[str, Any]]:
    clean_code = clean_numeric_code(code)
    if not clean_code:
        return None
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT code, gtin, barcode, name_ar, name_en, name, 
               normalized_name, normalized_name_ar, normalized_name_en, selling_price, cost_price, category 
        FROM products WHERE code = ? LIMIT 1
    """, (clean_code,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return None
    prod = _enrich_product_barcodes(cursor, dict(row))
    conn.close()
    return prod

def get_product_by_gtin(gtin: str) -> Optional[Dict[str, Any]]:
    if not gtin:
        return None
    clean_gtin = re.sub(r'[^0-9a-zA-Z]', '', str(gtin).strip())
    if not clean_gtin:
        return None
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT p.* FROM products p 
        LEFT JOIN product_barcodes pb ON p.code = pb.product_code 
        WHERE p.gtin LIKE ? OR pb.barcode = ? 
        LIMIT 1
    """, (f"%{clean_gtin}%", clean_gtin))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return None
    prod = _enrich_product_barcodes(cursor, dict(row))
    conn.close()
    return prod

def get_product_by_barcode(barcode: str) -> Optional[Dict[str, Any]]:
    if not barcode:
        return None
    clean_bc = re.sub(r'[^0-9a-zA-Z]', '', str(barcode).strip())
    if not clean_bc:
        return None
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
        SELECT p.* FROM products p 
        LEFT JOIN product_barcodes pb ON p.code = pb.product_code 
        WHERE p.barcode LIKE ? OR pb.barcode = ? 
        LIMIT 1
    """, (f"%{clean_bc}%", clean_bc))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return None
    prod = _enrich_product_barcodes(cursor, dict(row))
    conn.close()
    return prod

def delete_product(code: str) -> bool:
    clean_code = clean_numeric_code(code)
    if not clean_code:
        return False
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM products WHERE code = ?", (clean_code,))
    cursor.execute("DELETE FROM product_aliases WHERE product_code = ?", (clean_code,))
    conn.commit()
    conn.close()
    return True

def get_aliases() -> Dict[str, str]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT invoice_name, product_code FROM product_aliases")
    rows = cursor.fetchall()
    conn.close()
    return {r["invoice_name"]: r["product_code"] for r in rows}

def get_product_aliases(code: str) -> List[str]:
    clean_code = clean_numeric_code(code)
    if not clean_code:
        return []
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT invoice_name FROM product_aliases WHERE product_code = ?", (clean_code,))
    rows = cursor.fetchall()
    conn.close()
    return [r["invoice_name"] for r in rows]

def save_alias(invoice_name: str, product_code: str):
    clean_code = clean_numeric_code(product_code)
    if not invoice_name or not clean_code:
        return
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("""
    INSERT INTO product_aliases (invoice_name, product_code)
    VALUES (?, ?)
    ON CONFLICT(invoice_name) DO UPDATE SET product_code = excluded.product_code
    """, (invoice_name.strip(), clean_code))
    conn.commit()
    conn.close()

def delete_alias(invoice_name: str) -> bool:
    if not invoice_name:
        return False
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM product_aliases WHERE invoice_name = ?", (invoice_name.strip(),))
    conn.commit()
    conn.close()
    return True

def get_stats() -> Dict[str, int]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM products")
    products_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM product_aliases")
    aliases_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM processed_invoices")
    invoices_count = cursor.fetchone()[0]
    conn.close()
    return {
        "products_count": products_count,
        "aliases_count": aliases_count,
        "invoices_count": invoices_count
    }

def clear_catalog():
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM products")
    cursor.execute("DELETE FROM product_aliases")
    conn.commit()
    conn.close()
