/**
 * Smart Invoice Matcher - Pure Client-Side Browser Engine (GitHub Pages Static Edition)
 * Intercepts /api/* requests and runs the full 30,308+ catalog, smart matcher,
 * Excel/PDF/OCR invoice parser, IndexedDB persistence, and Excel exporter directly in the browser!
 */
(function () {
    'use strict';

    window.__STATIC_MODE__ = true;
    window.__LAST_EXPORT_URL__ = null;

    const DB_NAME = 'SmartInvoiceMatcherDB_v1';
    const DB_VERSION = 1;
    const STORE_META = 'meta';

    // ================= 1. Normalizers & Text Helpers =================
    const TASHKEEL_RE = /[\u064B-\u065F\u0670\u06D6-\u06ED]/g;

    function normalizeArabic(text) {
        if (!text) return '';
        let s = String(text).trim().toLowerCase();
        s = s.replace(TASHKEEL_RE, '');
        s = s.replace(/ـ/g, '');
        s = s.replace(/[إأآاٱ]/g, 'ا');
        s = s.replace(/[ىي]/g, 'ي');
        s = s.replace(/ة(?=\s|$)/g, 'ه');
        s = s.replace(/[ؤئ]/g, 'ء');
        s = s.replace(/[^\w\s\d\u0600-\u06FF]/g, ' ');
        return s.replace(/\s+/g, ' ').trim();
    }

    function normalizeEnglish(text) {
        if (!text) return '';
        let s = String(text).trim();
        s = s.replace(/([a-zA-Z]+)io\s*%/gi, '$1 10%');
        s = s.replace(/\bio\s*%/gi, '10%');
        s = s.replace(/(\d+)\s*mu(\d+)/gi, '$1ml/$2');
        s = s.replace(/(\d+)\s*mu\b/gi, '$1ml');
        s = s.replace(/\b[Il]OO\s*(ML|MG|MCG|GM|TAB|CAP)/gi, '100$1');
        s = s.replace(/\b[Il]MG\b/gi, '1MG');
        s = s.replace(/\b2SO(?:MG|VG)?\b/gi, '250MG');
        s = s.replace(/solutlon/gi, 'solution');
        s = s.replace(/sachi\b/gi, 'sachets');
        s = s.replace(/\bw\/n\b/gi, 'women');
        s = s.replace(/\bb&w\b/gi, 'black white');
        s = s.toLowerCase();
        s = s.replace(/[^a-z0-9\s]/g, ' ');
        // فصل الحروف الملتصقة بالأرقام (مثل tenoryl10 -> tenoryl 10 و 3ovls -> 3 ovls و 5mg -> 5 mg)
        s = s.replace(/([a-z]{3,})(\d)/g, '$1 $2');
        s = s.replace(/(\d)(mg|mcg|gm|g|ml|l|iu|fctabs?|tabs?|tablets?|caps?|capsules?|pcs|sachets?|sach|drps?|drops|spr|spy|spray|ovls?|ovules?|s)\b/g, '$1 $2');
        // توحيد 1000 mg <-> 1 gm و 500 mg وغيرها
        s = s.replace(/\b1000\s*mg\b/g, '1 gm').replace(/\b1\s*g\b/g, '1 gm');
        // توحيد اختصارات الأدوية والمستحضرات الشائعة لدى مختلف الموردين لمطابقة مستقلة عن الترتيب
        s = s
            .replace(/\b(?:fctabs?|tabs?|tablets?)\b/g, 'tablet')
            .replace(/\b(?:caps?|capsules?)\b/g, 'capsule')
            .replace(/\b(?:syrps?|syr|syp|syrups?)\b/g, 'syrup')
            .replace(/\bsusp\b/g, 'suspension')
            .replace(/\bcrm\b/g, 'cream')
            .replace(/\boint\b/g, 'ointment')
            .replace(/\b(?:spy|spr)\b/g, 'spray')
            .replace(/\bsoln\b/g, 'solution')
            .replace(/\bdrps?\b/g, 'drops')
            .replace(/\bamp\b/g, 'ampoule')
            .replace(/\binj\b/g, 'injection')
            .replace(/\b(?:supp|ovls?|ovules?)\b/g, 'suppository')
            .replace(/\bemulgel\b/g, 'gel')
            .replace(/\bsach\b/g, 'sachets')
            .replace(/\b(?:eff|effervescent)\b/g, 'soluble')
            .replace(/\b(?:nub|neb)\b/g, 'neb')
            .replace(/\bshamp\b/g, 'shampoo')
            .replace(/\bfrsh\b/g, 'fresh')
            .replace(/\borgnl\b/g, 'original')
            .replace(/\bcondum\b/g, 'condom');
        return s.replace(/\s+/g, ' ').trim();
    }

    function cleanNumericCode(val) {
        if (val === null || val === undefined) return '';
        if (typeof val === 'number' && !isNaN(val)) {
            return String(Math.trunc(val));
        }
        let s = String(val).trim();
        if (/^[0-9]+(\.[0-9]+)?[eE]\+[0-9]+$/.test(s)) {
            const n = Number(s);
            if (!isNaN(n)) return String(Math.trunc(n));
        }
        if (s.endsWith('.0') && /^\d+$/.test(s.slice(0, -2))) {
            s = s.slice(0, -2);
        }
        return s.replace(/\D/g, '');
    }

    function splitBarcodes(val) {
        if (val === null || val === undefined) return [];
        const rawList = Array.isArray(val) ? val : [val];
        const tokens = [];
        for (const raw of rawList) {
            if (raw === null || raw === undefined) continue;
            if (typeof raw === 'number' && !isNaN(raw)) {
                tokens.push(String(Math.trunc(raw)));
                continue;
            }
            let s = String(raw).trim();
            if (!s || ['none', 'nan', 'null', '-'].includes(s.toLowerCase())) continue;
            if (/^[0-9]+(\.[0-9]+)?[eE]\+[0-9]+$/.test(s)) {
                const n = Number(s);
                if (!isNaN(n)) { tokens.push(String(Math.trunc(n))); continue; }
            }
            if (s.endsWith('.0') && /^\d+$/.test(s.slice(0, -2))) {
                s = s.slice(0, -2);
            }
            for (const part of s.split(/[,;\/\n\|\s]+/)) {
                if (part) tokens.push(part);
            }
        }
        const seen = new Set();
        const res = [];
        for (const it of tokens) {
            const clean = String(it).trim().replace(/[^0-9a-zA-Z]/g, '');
            if (clean && !['none', 'nan', 'null'].includes(clean.toLowerCase()) && !seen.has(clean)) {
                seen.add(clean);
                res.push(clean);
            }
        }
        return res;
    }

    function getBarcodeVariants(bc) {
        const bcClean = String(bc || '').trim().replace(/[^0-9a-zA-Z]/g, '');
        if (!bcClean) return [];
        const out = [bcClean];
        const stripped = bcClean.replace(/^0+/, '');
        if (stripped && stripped !== bcClean) out.push(stripped);
        if (stripped.length === 12) {
            out.push('0' + stripped);
            out.push(stripped.padStart(14, '0'));
        } else if (stripped.length === 13) {
            out.push('0' + stripped);
            out.push(stripped.padStart(14, '0'));
        } else if (stripped.length === 14) {
            out.push(stripped);
        }
        return Array.from(new Set(out));
    }

    function parseFloatSafe(v) {
        if (typeof v === 'number') return isNaN(v) ? 0 : v;
        if (!v) return 0;
        const m = String(v).match(/-?\d+(?:,\d{3})*(?:\.\d+)?/);
        if (!m) return 0;
        const n = parseFloat(m[0].replace(/,/g, ''));
        return isNaN(n) ? 0 : n;
    }

    function parseIntSafe(v, fallback = 0) {
        if (typeof v === 'number') return isNaN(v) ? fallback : Math.trunc(v);
        if (v === null || v === undefined || String(v).trim() === '') return fallback;
        const m = String(v).match(/-?\d+(?:,\d{3})*(?:\.\d+)?/);
        if (!m) return fallback;
        const n = parseFloat(m[0].replace(/,/g, ''));
        return isNaN(n) ? fallback : Math.trunc(n);
    }

    // Fast Dice / bigram + LCS approximation for fuzzy string similarity (0-100)
    function sequenceRatio(a, b) {
        if (!a || !b) return 0;
        if (a === b) return 100;
        const lenA = a.length, lenB = b.length;
        if (lenA < 2 || lenB < 2) {
            return a.includes(b) || b.includes(a) ? Math.round((2 * Math.min(lenA, lenB)) / (lenA + lenB) * 100) : 0;
        }
        // Bigram similarity (very fast & closely matches SequenceMatcher for drug names)
        const map = new Map();
        for (let i = 0; i < lenA - 1; i++) {
            const bg = a.slice(i, i + 2);
            map.set(bg, (map.get(bg) || 0) + 1);
        }
        let matches = 0;
        for (let i = 0; i < lenB - 1; i++) {
            const bg = b.slice(i, i + 2);
            const cnt = map.get(bg) || 0;
            if (cnt > 0) {
                matches++;
                map.set(bg, cnt - 1);
            }
        }
        return Math.round((2 * matches) / (lenA + lenB - 2) * 100);
    }

    function tokenSortRatio(s1, s2) {
        if (!s1 || !s2) return 0;
        const t1 = s1.split(' ').filter(Boolean).sort().join(' ');
        const t2 = s2.split(' ').filter(Boolean).sort().join(' ');
        return sequenceRatio(t1, t2);
    }

    function tokenSetRatio(s1, s2) {
        if (!s1 || !s2) return 0;
        const set1 = new Set(s1.split(' ').filter(Boolean));
        const set2 = new Set(s2.split(' ').filter(Boolean));
        if (!set1.size || !set2.size) return 0;
        const inter = [], diff1 = [], diff2 = [];
        for (const w of set1) {
            if (set2.has(w)) inter.push(w);
            else diff1.push(w);
        }
        for (const w of set2) {
            if (!set1.has(w)) diff2.push(w);
        }
        inter.sort(); diff1.sort(); diff2.sort();
        const t0 = inter.join(' ').trim();
        const t1 = (t0 + ' ' + diff1.join(' ')).trim();
        const t2 = (t0 + ' ' + diff2.join(' ')).trim();
        return Math.max(
            sequenceRatio(t1, t2),
            t0 ? sequenceRatio(t0, t1) : 0,
            t0 ? sequenceRatio(t0, t2) : 0
        );
    }

    // ================= 2. IndexedDB Persistence =================
    function openIDB() {
        return new Promise((resolve, reject) => {
            if (!window.indexedDB) return resolve(null);
            const req = indexedDB.open(DB_NAME, DB_VERSION);
            req.onupgradeneeded = (e) => {
                const db = e.target.result;
                if (!db.objectStoreNames.contains(STORE_META)) {
                    db.createObjectStore(STORE_META, { keyPath: 'key' });
                }
            };
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => resolve(null);
        });
    }

    async function idbGet(key) {
        try {
            const db = await openIDB();
            if (!db) return null;
            return await new Promise((resolve) => {
                const tx = db.transaction(STORE_META, 'readonly');
                const req = tx.objectStore(STORE_META).get(key);
                req.onsuccess = () => resolve(req.result ? req.result.value : null);
                req.onerror = () => resolve(null);
            });
        } catch { return null; }
    }

    async function idbSet(key, value) {
        try {
            const db = await openIDB();
            if (!db) return;
            await new Promise((resolve) => {
                const tx = db.transaction(STORE_META, 'readwrite');
                tx.objectStore(STORE_META).put({ key, value });
                tx.oncomplete = () => resolve();
                tx.onerror = () => resolve();
            });
        } catch { /* ignore quota errors */ }
    }

    // ================= 3. In-Memory Catalog & Smart Matcher =================
    const state = {
        products: [],
        aliases: {}, // invoice_name -> product_code
        byCode: new Map(),
        byGtin: new Map(),
        byBarcode: new Map(),
        searchEntries: [],
        tokenToIndices: new Map(),
        tempFiles: new Map(), // temp_file_id -> { filename, rows, headers, headerIdx }
        lastPreviewUrl: null,
        ready: false
    };

    function expandCompactRow(r) {
        const code = String(r[0] || '').trim();
        const gtin = String(r[1] || '').trim();
        const barcode = String(r[2] || '').trim();
        const name_ar = String(r[3] || '').trim();
        const name_en = String(r[4] || '').trim();
        const name = String(r[5] || '').trim() || name_ar || name_en;
        const selling_price = Number(r[6]) || 0;
        const cost_price = Number(r[7]) || 0;
        const category = String(r[8] || '').trim();
        return {
            code, gtin, barcode, name_ar, name_en, name,
            normalized_name: normalizeArabic(name_ar || name) || normalizeEnglish(name_en || name),
            normalized_name_ar: normalizeArabic(name_ar || name),
            normalized_name_en: normalizeEnglish(name_en || name),
            selling_price, cost_price, category
        };
    }

    function compactProduct(p) {
        const nameStored = (p.name === p.name_ar || p.name === p.name_en) ? '' : (p.name || '');
        return [
            p.code || '', p.gtin || '', p.barcode || '',
            p.name_ar || '', p.name_en || '', nameStored,
            Number(p.selling_price) || 0, Number(p.cost_price) || 0, p.category || ''
        ];
    }

    function rebuildIndexes() {
        state.byCode.clear();
        state.byGtin.clear();
        state.byBarcode.clear();
        state.tokenToIndices.clear();
        state.searchEntries = new Array(state.products.length);

        const tokenRe = /[a-zA-Z0-9\u0600-\u06FF]+/g;

        for (let idx = 0; idx < state.products.length; idx++) {
            const p = state.products[idx];
            const rawCode = String(p.code || '').trim();
            const cleanCode = cleanNumericCode(rawCode);
            if (cleanCode) state.byCode.set(cleanCode, p);
            if (rawCode) {
                state.byCode.set(rawCode, p);
                state.byCode.set(rawCode.toLowerCase(), p);
            }

            for (const g of splitBarcodes(p.gtin)) {
                for (const v of getBarcodeVariants(g)) {
                    state.byGtin.set(v, p);
                    state.byGtin.set(v.toLowerCase(), p);
                    state.byBarcode.set(v, p);
                    state.byBarcode.set(v.toLowerCase(), p);
                }
            }
            for (const b of splitBarcodes(p.barcode)) {
                for (const v of getBarcodeVariants(b)) {
                    state.byBarcode.set(v, p);
                    state.byBarcode.set(v.toLowerCase(), p);
                    if (v.length === 14) {
                        state.byGtin.set(v, p);
                        state.byGtin.set(v.toLowerCase(), p);
                    }
                }
            }

            const normAr = p.normalized_name_ar || normalizeArabic(p.name_ar || p.name);
            const normEn = p.normalized_name_en || normalizeEnglish(p.name_en || p.name);
            p.normalized_name_ar = normAr;
            p.normalized_name_en = normEn;

            state.searchEntries[idx] = {
                code: rawCode.toLowerCase(),
                gtin: String(p.gtin || '').toLowerCase(),
                barcode: String(p.barcode || '').toLowerCase(),
                name_ar: String(p.name_ar || '').toLowerCase(),
                name_en: String(p.name_en || '').toLowerCase(),
                name: String(p.name || '').toLowerCase(),
                norm_ar: normAr.toLowerCase(),
                norm_en: normEn.toLowerCase(),
                cat: String(p.category || '').toLowerCase(),
                p
            };

            const combinedText = normAr + ' ' + normEn;
            const toks = combinedText.match(tokenRe);
            if (toks) {
                const seenTok = new Set();
                for (const t of toks) {
                    const tl = t.toLowerCase();
                    if (tl.length >= 3 && !seenTok.has(tl)) {
                        seenTok.add(tl);
                        let arr = state.tokenToIndices.get(tl);
                        if (!arr) {
                            arr = [];
                            state.tokenToIndices.set(tl, arr);
                        }
                        arr.push(idx);
                    }
                }
            }
        }
    }

    async function persistState() {
        await idbSet('products_compact', state.products.map(compactProduct));
        await idbSet('aliases', state.aliases);
    }

    const nativeFetch = window.fetch.bind(window);

    const readyPromise = (async function bootCatalog() {
        try {
            const [savedProducts, savedAliases] = await Promise.all([
                idbGet('products_compact'),
                idbGet('aliases')
            ]);

            if (savedAliases && typeof savedAliases === 'object') {
                state.aliases = savedAliases;
            }

            if (Array.isArray(savedProducts) && savedProducts.length > 0) {
                state.products = savedProducts.map(expandCompactRow);
            } else {
                const res = await nativeFetch('./catalog_data.json');
                if (res.ok) {
                    const rawCompact = await res.json();
                    state.products = rawCompact.map(expandCompactRow);
                }
            }
            rebuildIndexes();
        } catch (e) {
            console.error('[StaticEngine] Failed loading catalog:', e);
        } finally {
            state.ready = true;
        }
    })();

    // ================= 4. Catalog Search & List =================
    function listProducts(q, limit = 100) {
        q = String(q || '').trim();
        if (!q) return state.products.slice(0, limit);

        const normQ = normalizeArabic(q);
        const normEnQ = normalizeEnglish(q);
        const qLower = q.toLowerCase();
        const qDigits = q.replace(/\D/g, '');
        const hasDigits = qDigits.length >= 2;
        const tokensAr = normQ ? normQ.split(' ').filter(Boolean) : [];
        const tokensEn = normEnQ ? normEnQ.split(' ').filter(Boolean) : [];
        const multiAr = tokensAr.length > 1;
        const multiEn = tokensEn.length > 1;

        const out = [];
        for (let i = 0; i < state.searchEntries.length; i++) {
            const e = state.searchEntries[i];
            if (e.code.includes(qLower) || e.barcode.includes(qLower) || e.gtin.includes(qLower)) {
                out.push(e.p);
            } else if (hasDigits && (e.code.includes(qDigits) || e.barcode.includes(qDigits) || e.gtin.includes(qDigits))) {
                out.push(e.p);
            } else if (normQ && (e.norm_ar.includes(normQ) || e.name_ar.includes(normQ) || e.name.includes(normQ))) {
                out.push(e.p);
            } else if (normEnQ && (e.norm_en.includes(normEnQ) || e.name_en.includes(normEnQ) || e.name.includes(normEnQ))) {
                out.push(e.p);
            } else if (multiAr && tokensAr.every(t => e.norm_ar.includes(t) || e.name_ar.includes(t) || e.name.includes(t))) {
                out.push(e.p);
            } else if (multiEn && tokensEn.every(t => e.norm_en.includes(t) || e.name_en.includes(t) || e.name.includes(t))) {
                out.push(e.p);
            } else if (e.cat.includes(qLower)) {
                out.push(e.p);
            } else {
                continue;
            }
            if (out.length >= limit) break;
        }
        return out;
    }

    function searchProducts(q, limit = 25) {
        q = String(q || '').trim();
        if (!q) return [];

        const normQ = normalizeArabic(q);
        const normEnQ = normalizeEnglish(q);
        const qLower = q.toLowerCase();
        const qDigits = q.replace(/\D/g, '');
        const hasDigits3 = qDigits.length >= 3;
        const partsAr = normQ ? normQ.split(' ').filter(x => x.length >= 2) : [];
        const partsEn = normEnQ ? normEnQ.split(' ').filter(x => x.length >= 2) : [];

        const exactHits = [], highHits = [], medHits = [], lowHits = [];

        for (let i = 0; i < state.searchEntries.length; i++) {
            const e = state.searchEntries[i];
            let score = 0;
            if (qLower === e.code || qLower === e.barcode || qLower === e.gtin) score = 100;
            else if (qDigits && (qDigits === e.gtin || qDigits === e.barcode || qDigits === e.code)) score = 100;
            else if (e.code.includes(qLower) || e.barcode.includes(qLower) || e.gtin.includes(qLower)) score = 95;
            else if (hasDigits3 && (e.gtin.includes(qDigits) || e.barcode.includes(qDigits) || e.code.includes(qDigits))) score = 95;
            else if (normQ && e.norm_ar.includes(normQ)) score = 90;
            else if (normEnQ && e.norm_en.includes(normEnQ)) score = 85;
            else if (partsAr.length && partsAr.every(pt => e.norm_ar.includes(pt))) score = 80;
            else if (partsEn.length && partsEn.every(pt => e.norm_en.includes(pt))) score = 78;
            else if (partsAr.length && lowHits.length < 40 && partsAr.some(pt => e.norm_ar.includes(pt))) score = 70;
            else if (partsEn.length && lowHits.length < 40 && partsEn.some(pt => e.norm_en.includes(pt))) score = 65;

            if (!score) continue;

            const p = e.p;
            const entry = {
                code: p.code,
                gtin: p.gtin || '',
                barcode: p.barcode || '',
                name: p.name_ar || p.name || p.name_en || '',
                name_ar: p.name_ar || '',
                name_en: p.name_en || '',
                selling_price: p.selling_price || 0,
                cost_price: p.cost_price || 0,
                category: p.category || '',
                score
            };

            if (score >= 95) {
                exactHits.push(entry);
                if (exactHits.length >= limit) break;
            } else if (score >= 85) highHits.push(entry);
            else if (score >= 78) medHits.push(entry);
            else lowHits.push(entry);
        }

        const combined = [...exactHits, ...highHits, ...medHits, ...lowHits];
        combined.sort((a, b) => b.score - a.score);
        return combined.slice(0, limit);
    }

    // ================= 5. Smart Matcher (Strict Brand Gate — Never Fake-Matches Unrelated Products) =================
    const GENERIC_TERMS = new Set([
        'cream', 'ointment', 'solution', 'spray', 'tablet', 'tab', 'tablets', 'capsule', 'cap', 'capsules',
        'drops', 'drop', 'suspension', 'susp', 'syrup', 'sachet', 'sachets', 'sach', 'vial', 'ampoule', 'injection',
        'suppository', 'lotion', 'gel', 'shampoo', 'wash', 'soap', 'bar', 'powder', 'strips', 'strip', 'patch',
        'mouthwash', 'toothbrush', 'toothpaste', 'deodorant', 'oil', 'oils', 'balm', 'foam', 'mask', 'serum',
        'extra', 'forte', 'plus', 'adult', 'adults', 'infant', 'child', 'children', 'kids', 'baby', 'pediatric',
        'nasal', 'oral', 'topical', 'eye', 'ear', 'skin', 'hair', 'body', 'face', 'hand', 'foot', 'lip', 'lips',
        'care', 'daily', 'total', 'pure', 'natural', 'original', 'fresh', 'soft', 'gentle', 'mild', 'sensitive',
        'normal', 'dry', 'oily', 'moisturizing', 'cleansing', 'whitening', 'anti', 'with', 'for', 'and', 'the',
        'pack', 'box', 'bottle', 'tube', 'jar', 'dozen', 'piece', 'pieces', 'pcs', 'size', 'large', 'medium', 'small',
        'cough', 'cold', 'flu', 'pain', 'relief', 'protect', 'soluble', 'neb', 'exp', 'vit', 'vitamin', 'vitamins',
        'fish', 'menthol', 'mint', 'lemon', 'honey', 'green', 'blue', 'white', 'black', 'red', 'pink', 'gold',
        'شامبو', 'كريم', 'شراب', 'اقراص', 'قرص', 'كبسول', 'كبسوله', 'نقط', 'قطره', 'بخاخ', 'مرهم', 'جل', 'غسول',
        'لوشن', 'صابون', 'بودره', 'لصقات', 'فرشاه', 'معجون', 'زيت', 'مرطب', 'ملطف', 'للاطفال', 'للكبار', 'الاصلي'
    ]);
    const FORM_FAMILIES = [
        ['tablet', ['tablet']],
        ['capsule', ['capsule']],
        ['syrup', ['syrup', 'suspension', 'elixir']],
        ['spray', ['spray']],
        ['drops', ['drops', 'drop']],
        ['cream', ['cream', 'ointment', 'gel', 'lotion', 'balm']],
        ['injection', ['injection', 'ampoule', 'vial']],
        ['sachets', ['sachets', 'sachet']],
        ['suppository', ['suppository']],
        ['shampoo', ['shampoo']],
        ['mouthwash', ['mouthwash']],
        ['toothbrush', ['toothbrush']]
    ];
    const RELEASE_MODS_EN = ['xr', 'sr', 'mr', 'er', 'cr', 'retard', 'la', 'xl', 'plus', 'forte', 'extra', 'max', 'hct', 'comp', 'duo', 'advance'];
    const RELEASE_MODS_AR = {
        'اكس ار': 'xr', 'اس ار': 'sr', 'ام ار': 'mr', 'اي ار': 'er', 'سي ار': 'cr',
        'بلس': 'plus', 'فورت': 'forte', 'اكسترا': 'extra', 'ماكس': 'max', 'مركب': 'comp'
    };

    function detectFormFamilies(normStr) {
        const toks = new Set(String(normStr || '').split(/\s+/).filter(Boolean));
        const forms = new Set();
        for (const [fam, words] of FORM_FAMILIES) {
            if (words.some(w => toks.has(w))) forms.add(fam);
        }
        return forms;
    }

    function extractBrandTokens(normEn, normAr) {
        const out = [];
        for (const w of String(normEn || '').split(/\s+/)) {
            if (/^[a-z]{4,}$/.test(w) && !GENERIC_TERMS.has(w)) out.push(w);
        }
        for (const w of String(normAr || '').split(/\s+/)) {
            if (/^[\u0600-\u06FF]{3,}$/.test(w) && !GENERIC_TERMS.has(w)) out.push(w);
        }
        return Array.from(new Set(out));
    }

    function editDistance(a, b) {
        const m = a.length, n = b.length;
        if (Math.abs(m - n) > 2) return 99;
        let prev = Array.from({ length: n + 1 }, (_, j) => j);
        for (let i = 1; i <= m; i++) {
            const cur = [i];
            for (let j = 1; j <= n; j++) {
                cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
            }
            prev = cur;
        }
        return prev[n];
    }

    function tokenMatchesCatalog(brandTok, catTokenList) {
        for (const ct of catTokenList) {
            if (ct === brandTok) return 100;
            if (brandTok.length >= 5 && ct.length >= 5 && (ct.startsWith(brandTok) || brandTok.startsWith(ct))) return 92;
            // دعم الأسماء الملتصقة في OCR مثل GYNOMIKOZAL <-> MIKOZAL
            if (brandTok.length >= 7 && ct.length >= 5 && brandTok.includes(ct)) return 90;
            if (ct.length >= 7 && brandTok.length >= 5 && ct.includes(brandTok)) return 90;
            if (Math.abs(ct.length - brandTok.length) <= 2) {
                const ed = editDistance(brandTok, ct);
                // حرف واحد مختلف في كلمة >= 6 حروف (مثل ATROSQL <-> ATROSOL أو ASPIRIN <-> ASPRIN)
                if (brandTok.length >= 6 && ed === 1) return 88;
                // حرفان مختلفان في كلمة طويلة >= 8 حروف (مثل OEXTROKUS <-> DEXTROKUF)
                if (brandTok.length >= 8 && ed <= 2) return 82;
                if (ct[0] === brandTok[0]) {
                    const sim = sequenceRatio(brandTok, ct);
                    const minSim = (brandTok.length >= 6 && Math.abs(ct.length - brandTok.length) <= 1) ? 70 : 78;
                    if (sim >= minSim) return Math.max(sim, 80);
                }
            }
        }
        return 0;
    }

    function buildMatchResult(item, matched, score, confidence, matchType, suggestions = []) {
        let invPrice = parseFloatSafe(item.invoice_price);
        let invCost = parseFloatSafe(item.cost_price);
        const invEffectiveCost = invCost > 0 ? invCost : invPrice;
        if (invPrice <= 0 && invCost > 0) invPrice = invCost;
        const invSelling = parseFloatSafe(item.selling_price);

        let sellingPrice = 0;
        if (matched && parseFloatSafe(matched.selling_price) > 0) sellingPrice = parseFloatSafe(matched.selling_price);
        else if (invSelling > 0) sellingPrice = invSelling;
        else if (invEffectiveCost > 0) sellingPrice = invEffectiveCost;

        let costPrice = 0;
        const d1 = parseFloatSafe(item.discount_1 ?? item.discount_percent);
        const d2 = parseFloatSafe(item.discount_2);
        const discFactor = Math.max(0.05, (1 - d1 / 100) * (1 - d2 / 100));
        if (invEffectiveCost > 0) costPrice = invEffectiveCost;
        else if (invPrice > 0) costPrice = invPrice;
        else if (invSelling > 0) {
            // قاعدة ثابتة: السعر الموجود في الفاتورة هو سعر التكلفة (مع تطبيق الخصم إن وُجد)
            costPrice = (d1 > 0 || d2 > 0) ? Number((invSelling * discFactor).toFixed(2)) : invSelling;
        } else if (item._subDiscAmt > 0 && sellingPrice > item._subDiscAmt) {
            costPrice = Number((sellingPrice - item._subDiscAmt).toFixed(2));
        } else if (sellingPrice > 0 && (d1 > 0 || d2 > 0)) {
            costPrice = Number((sellingPrice * discFactor).toFixed(2));
        } else if (matched && parseFloatSafe(matched.cost_price) > 0) {
            costPrice = parseFloatSafe(matched.cost_price);
        }
        // صمام أمان محاسبي للفواتير المصورة (OCR) فقط: لو كان السعر المستخرج من السكان أكبر بكثير من سعر بيع الصنف وكان لدينا خصم على السطر -> استخدم السعر الصافي الصحيح!
        if (item._isScanned && !item._verifiedAccounting) {
            if (item._subDiscAmt > 0 && sellingPrice > item._subDiscAmt && (costPrice <= 0 || costPrice > sellingPrice * 1.12)) {
                costPrice = Number((sellingPrice - item._subDiscAmt).toFixed(2));
            } else if (sellingPrice > 0 && d1 > 0 && d1 < 95 && costPrice > sellingPrice * 1.12) {
                costPrice = Number((sellingPrice * discFactor).toFixed(2));
            }
        }

        let bVal = parseIntSafe(item.bonus, 0);
        let qVal = (item.quantity !== undefined && item.quantity !== null && String(item.quantity).trim() !== '')
            ? parseIntSafe(item.quantity, bVal > 0 ? 0 : 1)
            : (bVal > 0 ? 0 : 1);

        if (bVal === 0 && qVal <= 0) qVal = 1;
        if (qVal === 0 && bVal <= 0) bVal = 1;

        return {
            raw_name: item.raw_name || '',
            invoice_barcode: item.barcode || '',
            invoice_gtin: item.gtin || '',
            quantity: qVal,
            bonus: bVal,
            discount_1: d1,
            discount_2: d2,
            discount_percent: d1,
            batch_number: item.batch_number || '',
            expiry_date: item.expiry_date || '',
            invoice_price: invPrice,
            item_code: String(item.item_code || '').trim(),
            invoice_code: String(item.item_code || '').trim(),

            matched_code: matched ? String(matched.code || '').trim() : '',
            matched_gtin: matched ? (matched.gtin || '') : (item.gtin || ''),
            matched_barcode: matched ? (matched.barcode || '') : (item.barcode || ''),
            matched_name_ar: matched ? (matched.name_ar || '') : '',
            matched_name_en: matched ? (matched.name_en || '') : '',
            matched_name: matched ? (matched.name_en || matched.name || matched.name_ar || '') : (item.raw_name || ''),
            selling_price: sellingPrice,
            cost_price: costPrice,

            score,
            confidence,
            match_type: matchType,
            suggestions
        };
    }

    function matchItem(item) {
        const rawName = String(item.raw_name || '').trim();
        const candidatesBc = [];
        for (const c of splitBarcodes(item.gtin)) candidatesBc.push(c);
        for (const c of splitBarcodes(item.barcode)) candidatesBc.push(c);
        for (const c of splitBarcodes(item.candidate_barcodes)) candidatesBc.push(c);
        for (const c of splitBarcodes(item.item_code)) candidatesBc.push(c);
        if (rawName) {
            const emb = rawName.match(/\b\d{8,14}\b/g);
            if (emb) for (const e of emb) candidatesBc.push(e);
        }

        // دالة أمان عالمية: أكواد الموردين الداخلية (3-7 أرقام مثل 1226 أو 1010402) تختلف من شركة لأخرى، فلا نقبل تطابقها إلا إذا توافق الاسم!
        const isCodeMatchCompatibleWithName = (prod, codeStr) => {
            if (!prod || !rawName) return true;
            if (String(codeStr || '').length >= 8) return true; // باركود دولي طويل (>= 8 أرقام: EAN-8 / UPC-12 / EAN-13 / GTIN-14)
            const inWords = (normalizeEnglish(rawName) + ' ' + normalizeArabic(rawName))
                .split(/\s+/).filter(w => w.length >= 4 && !/^\d+$/.test(w) && !GENERIC_TERMS.has(w));
            if (inWords.length === 0) return true;
            const prodText = (normalizeEnglish(prod.name_en || prod.name || '') + ' ' + normalizeArabic(prod.name_ar || prod.name || '')).toLowerCase();
            return inWords.some(w => prodText.includes(w.slice(0, 4)));
        };

        // Priority 1: GTIN / Barcode / Code
        for (const bcVal of candidatesBc) {
            for (const v of getBarcodeVariants(bcVal)) {
                if (!v) continue;
                const vl = v.toLowerCase();
                if (state.byGtin.has(v) && isCodeMatchCompatibleWithName(state.byGtin.get(v), v)) return buildMatchResult(item, state.byGtin.get(v), 100, 'high', 'gtin');
                if (state.byGtin.has(vl) && isCodeMatchCompatibleWithName(state.byGtin.get(vl), vl)) return buildMatchResult(item, state.byGtin.get(vl), 100, 'high', 'gtin');
                if (state.byBarcode.has(v) && isCodeMatchCompatibleWithName(state.byBarcode.get(v), v)) return buildMatchResult(item, state.byBarcode.get(v), 100, 'high', 'barcode');
                if (state.byBarcode.has(vl) && isCodeMatchCompatibleWithName(state.byBarcode.get(vl), vl)) return buildMatchResult(item, state.byBarcode.get(vl), 100, 'high', 'barcode');
                const cc = cleanNumericCode(v);
                if (cc && state.byCode.has(cc) && isCodeMatchCompatibleWithName(state.byCode.get(cc), cc)) {
                    return buildMatchResult(item, state.byCode.get(cc), 100, 'high', 'code');
                }
                if (state.byCode.has(v) && isCodeMatchCompatibleWithName(state.byCode.get(v), v)) {
                    return buildMatchResult(item, state.byCode.get(v), 100, 'high', 'code');
                }
            }
        }

        // Priority 2: Saved Aliases (مع دعم العربي المعكوس أو المتباعد المستخرج من ملفات PDF)
        let normAr = normalizeArabic(rawName);
        if (/[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF]/.test(rawName)) {
            const { normAr: variantsAr } = buildSearchableVariants(rawName);
            if (variantsAr && variantsAr.length > normAr.length) {
                normAr = variantsAr;
            }
        }
        const normEn = normalizeEnglish(rawName);
        const aliasCode = state.aliases[rawName] || state.aliases[normAr] || state.aliases[normEn];
        if (aliasCode && state.byCode.has(aliasCode)) {
            return buildMatchResult(item, state.byCode.get(aliasCode), 100, 'high', 'alias');
        }

        // Priority 3: Exact normalized name
        for (let i = 0; i < state.searchEntries.length; i++) {
            const e = state.searchEntries[i];
            if (normAr && e.norm_ar && normAr === e.norm_ar) {
                return buildMatchResult(item, e.p, 100, 'high', 'exact_name');
            }
            if (normEn && e.norm_en && normEn === e.norm_en) {
                return buildMatchResult(item, e.p, 100, 'high', 'exact_name');
            }
        }

        // Priority 4: Strict Brand-Gated Inverted Index Match (NEVER matches an unrelated brand!)
        if (!state.searchEntries.length) return buildMatchResult(item, null, 0, 'low', 'none');

        const brandTokens = extractBrandTokens(normEn, normAr);
        const rawToks = (normAr + ' ' + normEn).match(/[a-zA-Z0-9\u0600-\u06FF]+/g) || [];
        const inputTokens = rawToks.map(t => t.toLowerCase()).filter(t => t.length >= 3);
        const searchToks = brandTokens.length > 0 ? brandTokens : inputTokens;
        const candidateIndices = new Set();

        for (const t of searchToks) {
            const idxs = state.tokenToIndices.get(t);
            if (idxs) {
                for (let k = 0; k < idxs.length && k < 200; k++) candidateIndices.add(idxs[k]);
            }
        }
        // البحث بالبوادئ والتشابه الإملائي للعلامة التجارية (لالتقاط أخطاء الإملاء في الكتالوج أو الـ OCR مثل ASPIRIN<->ASPRIN و ATROSQL<->ATROSOL و OEXTROKUS<->DEXTROKUF و GYNOMIKOZAL<->MIKOZAL)
        const fuzzyLookupToks = candidateIndices.size < 15 ? searchToks : (brandTokens.length > 0 ? brandTokens.slice(0, 2) : []);
        for (const t of fuzzyLookupToks) {
            const pref = t.slice(0, 4);
            if (pref.length >= 3) {
                for (const [k, idxs] of state.tokenToIndices.entries()) {
                    if (k === t) continue;
                    const hit = k.startsWith(pref)
                        || (t.length >= 7 && k.length >= 5 && t.includes(k))
                        || (t.length >= 6 && k.length >= 6 && Math.abs(t.length - k.length) <= 1 && editDistance(t, k) === 1)
                        || (t.length >= 8 && k.length >= 8 && Math.abs(t.length - k.length) <= 2 && editDistance(t, k) <= 2)
                        || (t.length >= 5 && k.length >= 5 && k[0] === t[0] && sequenceRatio(t, k) >= 70);
                    if (hit) {
                        for (let j = 0; j < Math.min(idxs.length, 20); j++) candidateIndices.add(idxs[j]);
                        if (candidateIndices.size > 450) break;
                    }
                }
            }
        }

        // إذا لم نجد أي مرشح يشترك في العلامة التجارية -> أعد الصنف فوراً كما هو من الفاتورة بحالة "غير مطابق"!
        if (candidateIndices.size === 0) {
            return buildMatchResult(item, null, 0, 'low', 'none', []);
        }

        const candList = Array.from(candidateIndices).map(i => state.searchEntries[i]);
        const invPrice = parseFloatSafe(item.invoice_price);
        // استخراج أرقام التركيز وحجم العبوة فقط (1..5000) وتجاهل أكواد الباركود الطويلة (>= 5 أرقام مثل 108613 أو 0000094161 داخل أسماء الكتالوج!)
        const extractDoseNums = (ns) => new Set((String(ns || '').match(/\b\d+\b/g) || []).filter(n => n.length <= 4 && Number(n) >= 1 && Number(n) <= 5000));
        const inputNums = extractDoseNums(normEn + ' ' + normAr);
        const inputForms = detectFormFamilies(normEn);

        const inputMods = new Set();
        for (const m of RELEASE_MODS_EN) {
            if (new RegExp('\\b' + m + '\\b').test(normEn)) inputMods.add(m);
        }
        for (const [arM, code] of Object.entries(RELEASE_MODS_AR)) {
            if (normAr.includes(arM)) inputMods.add(code);
        }

        const scored = [];
        for (const e of candList) {
            const catTokens = ((e.norm_en || '') + ' ' + (e.norm_ar || '')).split(/\s+/).filter(Boolean);

            // بوابة صارمة للعلامة التجارية (Brand Gate): يجب أن يطابق الاسم التجاري الأساسي للصنف بدقة >= 78%!
            let matchedBrands = 0;
            let bestBrandSim = 0;
            if (brandTokens.length > 0) {
                for (const bt of brandTokens) {
                    const sim = tokenMatchesCatalog(bt, catTokens);
                    if (sim >= 78) {
                        matchedBrands++;
                        if (sim > bestBrandSim) bestBrandSim = sim;
                    }
                }
                if (matchedBrands === 0) continue; // رفض قاطع لأي صنف لا يطابق الاسم التجاري (مثل PROSPAN != SAVY و RELAXON != CONVENTIN)
                // التأكد أن العلامة التجارية الأساسية الأولى (أول كلمة مميزة) متطابقة ما لم تكن كلمة فرعية مثل "av"
                const primarySim = tokenMatchesCatalog(brandTokens[0], catTokens);
                if (primarySim < 78 && brandTokens.length >= 2 && tokenMatchesCatalog(brandTokens[1], catTokens) < 82) {
                    continue;
                }
            }

            const scEn = e.norm_en ? Math.max(tokenSortRatio(normEn, e.norm_en), tokenSetRatio(normEn, e.norm_en)) : 0;
            const scAr = e.norm_ar ? Math.max(tokenSortRatio(normAr, e.norm_ar), tokenSetRatio(normAr, e.norm_ar)) : 0;
            let sc = Math.max(scEn, scAr);

            if (matchedBrands > 0) {
                sc += Math.min(18, matchedBrands * 10);
            }

            // فحص تطابق الشكل الصيدلاني (أقراص مقابل كبسول مقابل شراب مقابل بخاخ)
            const catForms = detectFormFamilies(e.norm_en);
            let formConflict = false;
            if (inputForms.size > 0 && catForms.size > 0) {
                const sameForm = [...inputForms].some(f => catForms.has(f));
                if (!sameForm) {
                    sc -= 35;
                    formConflict = true;
                } else {
                    sc += 8;
                }
            }

            const catMods = new Set();
            for (const m of RELEASE_MODS_EN) {
                if (new RegExp('\\b' + m + '\\b').test(e.norm_en)) catMods.add(m);
            }
            for (const [arM, code] of Object.entries(RELEASE_MODS_AR)) {
                if (e.norm_ar.includes(arM)) catMods.add(code);
            }

            const sameMods = inputMods.size === catMods.size && [...inputMods].every(x => catMods.has(x));
            if (!sameMods) sc -= 30;
            else if (inputMods.size > 0) sc += 15;

            // فحص تطابق التركيز وحجم العبوة (الأرقام 1..5000 فقط — بدون أكواد 5+ أرقام مثل 108613 الموجودة في أسماء الكتالوج!)
            const catNums = extractDoseNums(e.norm_en + ' ' + e.norm_ar);
            let numConflict = false;
            if (inputNums.size > 0 && catNums.size > 0) {
                let commonNums = 0;
                for (const n of inputNums) if (catNums.has(n)) commonNums++;
                const missingInCat = [...inputNums].filter(n => !catNums.has(n));
                const extraInCat = [...catNums].filter(n => !inputNums.has(n));
                if (commonNums === 0) {
                    sc -= 28;
                    numConflict = true;
                } else if (missingInCat.length > 0 && extraInCat.length > 0) {
                    // تعارض فعلي فقط إذا كان الرقم المختلف كبيراً/تركيزاً حقيقياً (ليس رقم 1 أو 0 مثل 1MG أو 0.3%)
                    const sigMiss = missingInCat.filter(n => Number(n) >= 2);
                    const sigExtra = extraInCat.filter(n => Number(n) >= 2);
                    if (sigMiss.length > 0 && sigExtra.length > 0 && commonNums === 1 && sigMiss.some(m => sigExtra.some(x => Number(m) !== Number(x)))) {
                        sc -= 22;
                        numConflict = true;
                    } else {
                        sc += Math.min(10, commonNums * 5);
                    }
                } else {
                    sc += Math.min(12, commonNums * 6);
                }
            }

            // فحص عكسي: إذا كان لاسم الصنف بالكتالوج علامة تجارية أولى مختلفة تماماً وغير موجودة بالفاتورة (مثل STROMEGA مقابل JP OMEGA) -> خصم حاسم!
            const catBrands = extractBrandTokens(e.norm_en, e.norm_ar);
            if (catBrands.length > 0 && brandTokens.length > 0) {
                const catPrimaryInInput = tokenMatchesCatalog(catBrands[0], brandTokens) >= 75 || (normEn && normEn.includes(catBrands[0]));
                if (!catPrimaryInInput && !catBrands.some(cb => brandTokens.includes(cb) && cb !== 'omega')) {
                    sc -= 30;
                }
            }

            if (invPrice > 0 && e.p.selling_price > 0 && !formConflict && !numConflict) {
                const sellP = e.p.selling_price;
                const costP = e.p.cost_price || 0;
                if (Math.abs(invPrice - sellP) < 0.05) sc += 20;
                else if (Math.abs(invPrice - sellP) < 0.5) sc += 10;
                else if (costP > 0 && Math.abs(invPrice - costP) < 0.05) sc += 15;
            }

            const finalSc = Math.max(0, Math.min(100, Math.round(sc)));
            if (finalSc >= 40) {
                scored.push({ sc: finalSc, prod: e.p, formConflict, numConflict, sameMods });
            }
        }

        scored.sort((a, b) => b.sc - a.sc);

        if (scored.length > 0) {
            const best = scored[0];
            const isConfidentMatch = best.sc >= 82 && !best.formConflict && !best.numConflict && best.sameMods;
            const suggSource = isConfidentMatch ? scored.slice(1, 4) : scored.slice(0, 4);
            const suggestions = suggSource.map(({ sc, prod: alt }) => ({
                code: alt.code,
                gtin: alt.gtin || '',
                barcode: alt.barcode || '',
                name_ar: alt.name_ar || '',
                name_en: alt.name_en || '',
                name: alt.name || '',
                selling_price: alt.selling_price || 0,
                cost_price: alt.cost_price || 0,
                score: sc
            }));

            if (isConfidentMatch) {
                return buildMatchResult(item, best.prod, best.sc, 'high', 'fuzzy_high', suggestions);
            }
            // غير متأكد من التطابق -> لا تضع صنفاً خاطئاً! أبقِ مسمى الفاتورة كما هو وبحالة "غير مطابق" مع حفظ المقترحات لنفس البراند فقط
            return buildMatchResult(item, null, 0, 'low', 'none', suggestions);
        }

        return buildMatchResult(item, null, 0, 'low', 'none', []);
    }

    // ================= 6. Invoice & Catalog Parsers (Excel, PDF, Image OCR) =================
    const NAME_KW = ['اسم الصنف', 'الصنف', 'البيان', 'اسم المنتج', 'المنتج', 'الوصف', 'description', 'item name', 'product name', 'product', 'item', 'drug', 'medicine', 'name', 'البند'];
    const NAME_AR_KW = ['اسم الصنف عربي', 'الاسم عربي', 'الاسم العربي', 'عربي', 'arabic name', 'name ar', 'name_ar'];
    const NAME_EN_KW = ['اسم الصنف انجليزي', 'الاسم انجليزي', 'انجليزي', 'إنجليزي', 'english name', 'name en', 'name_en', 'name englis'];
    const BARCODE_KW = ['باركود', 'الباركود', 'barcode', 'bar code', 'ean', 'upc'];
    const EXTRA_BARCODE_KW = ['باركود 2', 'باركود إضافي', 'باركود اضافي', 'barcode 2', 'barcode2', 'extra barcode'];
    const GTIN_KW = ['gtin', 'جتين', 'الباركود الدولي', 'global trade'];
    const EXTRA_GTIN_KW = ['gtin 2', 'gtin2', 'extra gtin'];
    const CODE_KW = ['كود الصنف', 'الكود', 'كود', 'رقم الصنف', 'item code', 'product code', 'sku', 'code'];
    const QTY_KW = ['الكمية', 'الكميه', 'العدد', 'كمية', 'كميه', 'qty', 'quantity', 'quantite', 'paid qty', 'pcs'];
    const BONUS_KW = ['بونص', 'البونص', 'مجاني', 'مجانية', 'bonus', 'free', 'foc', 'bonus qty'];
    const PRICE_KW = ['سعر التكلفة', 'سعر الوحدة', 'السعر', 'سعر', 'التكلفة', 'unit price', 'unitprice', 'price', 'cost', 'rate', 'سعر الشراء'];
    const SELLING_KW = ['سعر البيع', 'البيع', 'selling price', 'sale price', 'sales price', 'retail', 'public price'];
    const DISC1_KW = ['خصم 1', 'الخصم 1', 'خصم%', 'نسبة الخصم', 'خصم', 'الخصم', 'discount 1', 'discount (%)', 'discount', 'disc1', 'disc'];
    const DISC2_KW = ['خصم 2', 'الخصم 2', 'خصم إضافي', 'discount 2', 'disc2', 'extra discount'];
    const BATCH_KW = ['باتش', 'الباتش', 'التشغيلة', 'رقم التشغيلة', 'batch', 'lot', 'batch number', 'batch no'];
    const EXPIRY_KW = ['الصلاحية', 'تاريخ الصلاحية', 'انتهاء', 'اكسباير', 'expiry', 'exp', 'expire', 'expiry-date', 'expiry date'];
    const TOTAL_KW = ['الاجمالي', 'الإجمالي', 'اجمالي', 'المجموع', 'الصافي', 'القيمة', 'صافي القيمة', 'اجمالي الصنف', 'line total', 'net total', 'total price', 'ext price', 'total amount', 'subtotal', 'sub total', 'amount', 'total', 'net'];

    // قراءة صيغة "10+5" أو "10 + 5" أو "10/5" في خانة العدد/البونص
    function parseCombinedQtyBonus(rawStr) {
        const s = String(rawStr ?? '').trim();
        const m = s.match(/^(\d{1,4})\s*\+\s*(\d{1,4})$/);
        if (m) return { a: parseInt(m[1], 10), b: parseInt(m[2], 10), combined: true };
        const m2 = s.match(/^(\d{1,4})\s*\/\s*(\d{1,4})$/);
        if (m2 && !(Number(m2[2]) >= 2020)) return { a: parseInt(m2[1], 10), b: parseInt(m2[2], 10), combined: true };
        return null;
    }

    function findBestCol(headers, keywords, exclude = new Set()) {
        const lowerH = headers.map(h => String(h || '').trim().toLowerCase());
        for (const kw of keywords) {
            const idx = lowerH.findIndex((h, i) => !exclude.has(i) && h === kw);
            if (idx !== -1) return idx;
        }
        for (const kw of keywords) {
            const idx = lowerH.findIndex((h, i) => !exclude.has(i) && h.includes(kw));
            if (idx !== -1) return idx;
        }
        return -1;
    }

    function readWorkbookRows(arrayBuffer) {
        if (typeof XLSX === 'undefined') throw new Error('مكتبة قراءة الإكسيل (SheetJS) غير محمّلة. تأكد من الاتصال بالإنترنت.');
        const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
    }

    function detectHeaderRowIndex(rows) {
        const headerCategories = [
            NAME_KW, NAME_AR_KW, NAME_EN_KW,
            BARCODE_KW, GTIN_KW, CODE_KW,
            QTY_KW, BONUS_KW, PRICE_KW, SELLING_KW,
            DISC1_KW, BATCH_KW, EXPIRY_KW
        ];
        const supplierMetaRe = /(supplier\s*name|vendor\s*name|customer\s*name|client\s*name|bill\s*to|ship\s*to|tax\s*invoice|vat\s*no|cr\s*no|invoice\s*date|invoice\s*no|اسم\s*المورد|اسم\s*العميل|فاتورة\s*ضريبية|الرقم\s*الضريبي|سجل\s*تجاري|تاريخ\s*الفاتورة|رقم\s*الفاتورة)/i;

        let bestIdx = 0;
        let bestScore = -1;
        for (let r = 0; r < Math.min(rows.length, 30); r++) {
            const row = rows[r] || [];
            const nonEmptyCells = row.map(x => String(x || '').trim()).filter(Boolean);
            if (nonEmptyCells.length < 2) continue;
            const joined = nonEmptyCells.join(' | ').toLowerCase();
            if (supplierMetaRe.test(joined) && nonEmptyCells.length <= 4) continue;

            // Count how many DISTINCT column cells match table header categories
            let matchedCats = 0;
            let matchedCells = 0;
            for (const cell of nonEmptyCells) {
                const cl = cell.toLowerCase();
                if (cl.length > 45) continue; // Header labels are concise, not full addresses/company headers
                let cellHit = false;
                for (const cat of headerCategories) {
                    if (cat.some(k => cl === k || cl.includes(k))) {
                        matchedCats++;
                        cellHit = true;
                        break;
                    }
                }
                if (cellHit) matchedCells++;
            }

            if (matchedCells >= 2) {
                const score = matchedCells * 10 + matchedCats;
                if (score > bestScore) {
                    bestScore = score;
                    bestIdx = r;
                }
            }
        }
        return bestIdx;
    }

    function buildUniqueHeaders(rawHeader) {
        const seen = {};
        return (rawHeader || []).map((col, idx) => {
            let s = String(col ?? '').trim() || `عمود ${idx + 1}`;
            if (seen[s]) {
                seen[s]++;
                return `${s} (${seen[s]})`;
            }
            seen[s] = 1;
            return s;
        });
    }

    function parseExcelInvoiceRows(rows) {
        if (!rows || !rows.length) return [];
        const hIdx = detectHeaderRowIndex(rows);
        const headers = buildUniqueHeaders(rows[hIdx]);
        const used = new Set();

        const cNameEn = findBestCol(headers, NAME_EN_KW, used);
        const cNameAr = findBestCol(headers, NAME_AR_KW, used);
        let cName = findBestCol(headers, NAME_KW, used);
        if (cName === -1) cName = cNameEn !== -1 ? cNameEn : cNameAr;
        if (cName !== -1) used.add(cName);

        const cGtin = findBestCol(headers, GTIN_KW, used);
        if (cGtin !== -1) used.add(cGtin);
        const cBarcode = findBestCol(headers, BARCODE_KW, used);
        if (cBarcode !== -1) used.add(cBarcode);
        const cCode = findBestCol(headers, CODE_KW, used);
        if (cCode !== -1) used.add(cCode);
        const cQty = findBestCol(headers, QTY_KW, used);
        if (cQty !== -1) used.add(cQty);
        const cBonus = findBestCol(headers, BONUS_KW, used);
        if (cBonus !== -1) used.add(cBonus);
        const cPrice = findBestCol(headers, PRICE_KW, used);
        if (cPrice !== -1) used.add(cPrice);
        const cSell = findBestCol(headers, SELLING_KW, used);
        if (cSell !== -1) used.add(cSell);
        const cDisc2 = findBestCol(headers, DISC2_KW, used);
        if (cDisc2 !== -1) used.add(cDisc2);
        const cDisc1 = findBestCol(headers, DISC1_KW, used);
        if (cDisc1 !== -1) used.add(cDisc1);
        const cBatch = findBestCol(headers, BATCH_KW, used);
        if (cBatch !== -1) used.add(cBatch);
        const cExp = findBestCol(headers, EXPIRY_KW, used);
        if (cExp !== -1) used.add(cExp);
        const cTotal = findBestCol(headers, TOTAL_KW, used);
        if (cTotal !== -1) used.add(cTotal);

        const items = [];
        const skipRe = /^(total|grand total|net total|sub\s*total|vat|tax|الإجمالي|الاجمالي|المجموع|صافي|ضريبة|الضريبة|المستحق)/i;

        for (let r = hIdx + 1; r < rows.length; r++) {
            const row = rows[r] || [];
            const rowJoined = row.map(x => String(x ?? '').trim()).filter(Boolean).join(' ');
            if (!rowJoined) continue;
            if (items.length > 0 && isTableFooterStopLine(rowJoined)) break;
            if (isSupplierOrMetadataLine(rowJoined)) continue;

            const rawName = String((cName !== -1 ? row[cName] : (cNameEn !== -1 ? row[cNameEn] : (cNameAr !== -1 ? row[cNameAr] : ''))) ?? '').trim();
            const gtin = cGtin !== -1 ? String(row[cGtin] ?? '').trim() : '';
            const barcode = cBarcode !== -1 ? String(row[cBarcode] ?? '').trim() : '';
            const itemCode = cCode !== -1 ? String(row[cCode] ?? '').trim() : '';

            if (!rawName && !barcode && !gtin && !itemCode) continue;
            if (rawName && skipRe.test(rawName)) continue;

            const qtyRaw = cQty !== -1 ? row[cQty] : '';
            const bonusRaw = cBonus !== -1 ? row[cBonus] : '';
            const totalRaw = cTotal !== -1 ? String(row[cTotal] ?? '').trim() : '';
            const price = cPrice !== -1 ? parseFloatSafe(row[cPrice]) : 0;
            const sell = cSell !== -1 ? parseFloatSafe(row[cSell]) : 0;
            const d1 = cDisc1 !== -1 ? parseFloatSafe(row[cDisc1]) : 0;
            const d2 = cDisc2 !== -1 ? parseFloatSafe(row[cDisc2]) : 0;
            const batch = cBatch !== -1 ? String(row[cBatch] ?? '').trim() : '';
            let exp = cExp !== -1 ? row[cExp] : '';
            if (typeof exp === 'number' && exp > 25000 && exp < 70000) {
                const dt = new Date(Math.round((exp - 25569) * 86400 * 1000));
                exp = `${String(dt.getUTCDate()).padStart(2, '0')}/${String(dt.getUTCMonth() + 1).padStart(2, '0')}/${dt.getUTCFullYear()}`;
            } else {
                exp = String(exp ?? '').trim();
            }

            // تطبيق معادلة العدد والبونص والإجمالي بعد الخصم على فواتير الإكسيل أيضاً!
            const combQB = parseCombinedQtyBonus(qtyRaw);
            const initQ = combQB ? combQB.a : (String(qtyRaw ?? '').trim() === '' ? 1 : parseIntSafe(qtyRaw, 1));
            const initB = combQB ? combQB.b : (String(bonusRaw ?? '').trim() === '' ? 0 : parseIntSafe(bonusRaw, 0));
            const extraCells = row.filter((_, idx) => ![cName, cNameEn, cNameAr, cGtin, cBarcode, cCode, cQty, cBonus, cPrice, cSell, cDisc1, cDisc2, cBatch, cExp, cTotal].includes(idx))
                .map(x => String(x ?? '').trim()).filter(Boolean).join(' ');
            const resolvedXl = resolveAccountingRow({
                qty: initQ,
                hasQtyCol: String(qtyRaw ?? '').trim() !== '',
                bonus: initB,
                hasBonusCol: combQB ? true : (cBonus !== -1 && String(bonusRaw ?? '').trim() !== ''),
                costPrice: price,
                hasCostCol: cPrice !== -1 && price > 0,
                sellPrice: sell,
                disc1: d1,
                disc2: d2,
                totalTxt: totalRaw,
                qtyTxt: String(qtyRaw ?? ''),
                bonusTxt: String(bonusRaw ?? ''),
                extraTxt: extraCells,
                rowText: [qtyRaw, bonusRaw, price, sell, d1, d2, totalRaw, extraCells].join(' '),
                excludeNums: [itemCode, barcode, gtin]
            });
            let finalCost = resolvedXl.costPrice;
            if (finalCost <= 0 && sell > 0) {
                const df = Math.max(0.05, (1 - d1 / 100) * (1 - d2 / 100));
                finalCost = (d1 > 0 || d2 > 0) ? Number((sell * df).toFixed(2)) : sell;
            }

            items.push({
                raw_name: rawName || barcode || gtin || itemCode,
                item_code: itemCode,
                barcode,
                gtin,
                quantity: resolvedXl.qty,
                bonus: resolvedXl.bonus,
                invoice_price: finalCost,
                cost_price: finalCost,
                selling_price: sell,
                discount_1: d1,
                discount_2: d2,
                batch_number: batch,
                expiry_date: exp
            });
        }
        return items;
    }

    // تحويل أشكال الحروف العربية المعكوسة أو المتباعدة أو الـ Presentation Forms في ملفات PDF إلى عربي طبيعي قابل للفحص
    function buildSearchableVariants(line) {
        const raw = String(line || '');
        const nfkc = raw.normalize('NFKC');
        const reversedWords = nfkc.split(/\s+/).map(w => /[\u0600-\u06FF]/.test(w) ? Array.from(w).reverse().join('') : w).reverse().join(' ');
        // معالجة الحروف العربية المتباعدة في PDF مثل: "ي ر ا ج ت ل ا  ل ج س ل ا" -> "يراجتلا لجسلا" -> "السجل التجاري"
        const collapsedAr = nfkc
            .replace(/\s{2,}/g, ' | ')
            .replace(/([\u0600-\u06FF])\s+(?=[\u0600-\u06FF](?:\s|$|\|))/g, '$1')
            .replace(/\s*\|\s*/g, ' ');
        const collapsedRev = collapsedAr.split(/\s+/).map(w => /[\u0600-\u06FF]/.test(w) ? Array.from(w).reverse().join('') : w).reverse().join(' ');
        const combined = (raw + ' ' + nfkc + ' ' + reversedWords + ' ' + collapsedAr + ' ' + collapsedRev).toLowerCase();
        const normAr = normalizeArabic(nfkc) + ' ' + normalizeArabic(reversedWords) + ' ' + normalizeArabic(collapsedAr) + ' ' + normalizeArabic(collapsedRev);
        return { combined, normAr };
    }

    function isKnownCatalogBarcode(digits) {
        if (!digits) return false;
        for (const v of getBarcodeVariants(digits)) {
            if (state.byBarcode.has(v) || state.byGtin.has(v) || state.byCode.has(v)) return true;
        }
        return false;
    }

    function isLikelyProductBarcode(digits, lineContext = '') {
        if (!digits || digits.length < 7 || digits.length > 14) return false;
        // إذا كان الباركود موجوداً فعلياً في قاعدة الـ 30,308 صنف فهو 100% باركود صنف حقيقي
        if (isKnownCatalogBarcode(digits)) return true;

        // استبعاد الأرقام الضريبية (15 رقم فقط)، والرقم الوطني الموحد (10 أرقام تبدأ بـ 700-705)، والهواتف (10 أرقام)، والسجلات التجارية (10 أرقام)
        // ملاحظة مهمة: لا نرفض أبداً باركودات المنتجات الأوروبية 12-14 رقماً التي تبدأ بـ 800 (إيطاليا) أو 300-314 (فرنسا)
        if (digits.length === 15) return false;
        if (/^05\d{8}$/.test(digits) || /^966\d{8,9}$/.test(digits) || /^01[1-7]\d{7}$/.test(digits)) return false;
        if (/^(9200\d{5}|800\d{7})$/.test(digits)) return false;
        if (/^70[0-5]\d{7}$/.test(digits)) return false; // الرقم الوطني الموحد السعودي (10 أرقام فقط)
        if (/^(1010|4030|2050|5850|3550|1131|4650)\d{6}$/.test(digits)) return false; // أرقام السجل التجاري السعودي (10 أرقام فقط)
        if (/^(19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$/.test(digits)) return false; // تواريخ YYYYMMDD
        if (/^(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])(19|20)\d{2}$/.test(digits)) return false; // تواريخ DDMMYYYY (مثل 19102027)
        if (digits.length === 7 && /^(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])20\d$/.test(digits)) return false; // تاريخ مبتور من OCR مثل 0103202

        // استبعاد الرقم إذا كان ملاصقاً لكلمة ضريبي / سجل / هاتف / فاتورة / GLN / IBAN
        if (lineContext) {
            const { combined, normAr } = buildSearchableVariants(lineContext);
            const nearMetaRe = /(vat|tax\s*no|trn|c\.?r\.?\s*(no|#|:)?|gln|iban|swift|tel\.?|phone|mob|mobile|fax|inv\.?\s*(no|#)|invoice\s*(no|#)|p\.?o\.?\s*(no|#)|order\s*(no|#)|account\s*(no|#)|ضريب|سجل\s*تجار|رقم\s*موحد|هاتف|جوال|فاكس|تلفون|تليفون|ايبان|حساب\s*بنك|رقم\s*الفاتور)/i;
            if (nearMetaRe.test(combined) || nearMetaRe.test(normAr)) return false;
        }
        return true;
    }

    // قاعدة ثابتة: رفض أي سطر يخص بيانات المورد أو العميل أو الترويسة العلوية أو التذييل أو البنك
    function isSupplierOrMetadataLine(line) {
        if (!line) return true;
        const { combined, normAr } = buildSearchableVariants(line);

        // لو السطر يحتوي على باركود مسجل فعلياً في قاعدة الـ 30,308 صنف -> لا تحذفه أبداً (حماية للأصناف الحقيقية)
        const dTokens = String(line).match(/\b\d{7,14}\b/g) || [];
        if (dTokens.some(isKnownCatalogBarcode)) return false;

        const metaKeywords = [
            // ترويسة الفاتورة والمورد والعميل (إنجليزي — بدون كلمات عامة قد تظهر داخل أسماء الأصناف مثل original أو only أو co.)
            'tax invoice', 'simplified tax', 'vat invoice', 'credit note', 'debit note',
            'supplier name', 'vendor name', 'customer name', 'client name', 'bill to', 'billed to', 'ship to', 'sold to',
            'next global trade', 'trade company', 'trading company', 'medical company', 'pharma co.',
            'l.l.c', 'establishment', 'drug store',
            'vat no', 'vat number', 'vat id', 'vat reg', 'tax no', 'tax id', 'tax number', 'trn:',
            'c.r.', 'c.r:', 'cr no', 'cr:', 'commercial reg', 'unified no', 'gln:', 'gln ',
            'invoice no', 'invoice #', 'invoice number', 'inv no', 'inv #', 'invoice date', 'inv date',
            'due date', 'payment date', 'payment terms', 'terms of payment', 'delivery note', 'customer po',
            'p.o. no', 'po no', 'po number', 'order no', 'salesman', 'sales rep', 'created by', 'printed by',
            'address:', 'p.o. box', 'po box', 'postal code', 'zip code', 'building no',
            'riyadh', 'jeddah', 'dammam', 'makkah', 'madinah', 'khobar', 'saudi arabia', 'kingdom of saudi',
            'tel.', 'tel:', 'phone:', 'mobile:', 'mob:', 'fax:', 'email:', 'e-mail:', 'www.', 'http://', 'https://',
            'bank details', 'bank name', 'iban', 'swift code', 'account name', 'account no', 'beneficiary',
            'receiver signature', 'authorized signature', 'received by', 'approved by', 'camscanner', 'powered by',
            // ترويسة الفاتورة والمورد والعميل (عربي مطبّع)
            'فاتوره ضريبيه', 'فاتوره مبسطه', 'فاتوره مبيعات', 'اشعار داين', 'اشعار مدين',
            'بيانات المورد', 'اسم المورد', 'المورد:', 'بيانات العميل', 'اسم العميل', 'العميل:', 'فاتوره الي', 'الي:',
            'الرقم الضريبي', 'رقم ضريبي', 'سجل تجاري', 'السجل التجاري', 'رقم موحد', 'الرقم الموحد',
            'رقم الفاتوره', 'تاريخ الفاتوره', 'تاريخ الاستحقاق', 'امر شراء', 'رقم الطلب', 'شروط السداد', 'تاريخ السداد', 'طريقه الدفع',
            'مندوب المبيعات', 'المندوب', 'توقيع المستلم', 'الختم الرسمي',
            'تفاصيل البنك', 'بيانات البنك', 'الحساب البنكي', 'ايبان', 'رقم الحساب', 'مصرف الراجحي', 'البنك الاهلي',
            'شركه صيدليه', 'شركه نيكست', 'نيكست غلوبال', 'شركه تجاره', 'مستودع ادويه',
            'العنوان:', 'المملكه العربيه السعوديه',
            'هاتف:', 'جوال:', 'فاكس:', 'تليفون:', 'تلفون:', 'ص.ب', 'الرمز البريدي',
            'اجمالي الرصيد', 'الرصيد المستحق', 'المبلغ المستحق', 'فقط لا غير', 'ريال سعودي فقط'
        ];

        for (const k of metaKeywords) {
            if (combined.includes(k) || normAr.includes(k)) return true;
        }

        // سطور ترقيم الصفحة المستقلة فقط مثل "Page 1 of 4" أو "صفحة 1 من 4"
        if (/^\s*(page|صفح[ةه])\s*\d+(\s*(of|من|\/)\s*\d+)?\s*$/i.test(combined)) return true;

        // عناوين بريد إلكتروني أو روابط أو كود عنوان وطني سعودي مثل RIUB2482 أو أرقام ضريبية/سجلات تجارية سعودية
        if (/\b[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}\b/i.test(combined)) return true;
        if (/\b[A-Z]{4}\d{4}\b/.test(line) && !/\d+\.\d{2}/.test(line)) return true;
        if (/\b(30\d|31\d)\d{12}\b/.test(line)) return true; // رقم ضريبي سعودي (15 رقم)
        if (/\b(1010|4030|2050|5850|3550|1131|4650)\d{6}\b/.test(line) && !/\b\d+\.\d{2,3}\b/.test(line)) return true; // سجل تجاري سعودي بدون أسعار

        return false;
    }

    // اكتشاف سطر عناوين جدول الأصناف (الحد الفاصل بين بيانات المورد العلوية وجدول الأصناف)
    function countTableHeaderCategories(line) {
        if (!line) return 0;
        const { combined, normAr } = buildSearchableVariants(line);
        const text = combined + ' ' + normAr;

        const categories = [
            ['البند', 'الصنف', 'اسم الصنف', 'البيان', 'الوصف', 'المنتج', 'الماده', 'description', 'item name', 'item desc', 'product', 'particulars', 'drug', 'medicine', 'item'],
            ['الكميه', 'العدد', 'الوحد', 'qty', 'quantity', 'quantite', 'units', 'pcs', 'qnty'],
            ['السعر', 'سعر', 'التكلفه', 'price', 'unit price', 'rate', 'cost', 'u.price', 'u/p'],
            ['باركود', 'كود', 'رقم الصنف', 'الرمز', 'barcode', 'gtin', 'code', 'sku', 'item no'],
            ['باتش', 'التشغيله', 'الصلاحيه', 'انتهاء', 'بونص', 'مجاني', 'خصم', 'المجموع', 'الضريبه', 'الاجمالي', 'batch', 'lot', 'exp', 'expiry', 'bonus', 'free', 'foc', 'disc', 'discount', 'vat', 'tax', 'total', 'amount', 'net']
        ];

        let count = 0;
        for (const cat of categories) {
            if (cat.some(k => text.includes(k))) count++;
        }
        return count;
    }

    // اكتشاف بداية تذييل الفاتورة (الإجماليات النهائية / البنك / التوقيع) لإيقاف الاستخراج بعد انتهاء جدول الأصناف
    function isTableFooterStopLine(line) {
        if (!line) return false;
        const { combined, normAr } = buildSearchableVariants(line);
        // لو السطر فيه باركود صنف حقيقي -> ليس تذييلاً
        const dTokens = String(line).match(/\b\d{7,14}\b/g) || [];
        if (dTokens.some(isKnownCatalogBarcode)) return false;

        const footerStop = [
            'grand total', 'net total', 'invoice total', 'total amount', 'total payable', 'amount due', 'balance due',
            'total before vat', 'total after vat', 'total vat', 'total (excluding vat)', 'total taxable', 'sub total', 'subtotal', 'amount in words',
            'bank details', 'iban number', 'receiver signature', 'authorized signature', 'terms and conditions', 'powered by',
            'الاجمالي النهاءي', 'اجمالي الفاتوره', 'صافي الفاتوره', 'المجموع الفرعي', 'اجمالي قبل الضريبه',
            'اجمالي بعد الضريبه', 'اجمالي الضريبه', 'المبلغ المستحق', 'الرصيد المستحق', 'فقط لا غير',
            'توقيع المستلم', 'بيانات البنك', 'تفاصيل البنك', 'الحساب البنكي', 'مجموع الخصومات', 'مجموع ضريبه', 'اجمالي المبلغ المستحق'
        ];
        return footerStop.some(k => combined.includes(k) || normAr.includes(k));
    }

    // تصنيف دور أي عمود في ترويسة جدول أي شركة (عربي، إنجليزي، أو عربي PDF معكوس)
    function classifyColumnRole(label) {
        const { combined, normAr } = buildSearchableVariants(label);
        const t = (combined + ' ' + normAr).replace(/\s+/g, ' ').trim();
        if (!t) return null;

        // 1. الخصم الثاني قبل الأول
        if (/(discount\s*2|disc\s*2|disc2|extra\s*disc|خصم\s*2|خصم\s*اضافي|اضافي\s*%|اضافي)/.test(t)) return 'discount_2';
        if (/(discount|disc\b|خصم|الخصم|مخصوم)/.test(t)) return 'discount_1';

        // 2. البونص / المجاني
        if (/(bonus|free|foc\b|بونص|البونص|مجاني|مجانيه|كميه البونص)/.test(t)) return 'bonus';

        // 3. الضريبة (نسبة وقيمة) والإجمالي الصريح (قبل فحص price حتى لا يُصنّف "Total Price" أو "Ext. Price" كسعر وحدة!)
        if (/(tax\s*rate|vat\s*rate|vat\s*%|tax\s*%|نسبه\s*الضريبه|نسبه)/.test(t)) return 'vat_pct';
        if (/(tax\s*amount|vat\s*amount|قيمه\s*الضريبه|اجمالي\s*الضريبه|الضريبه|\bvat\b|\btax\b)/.test(t) && !/(taxable|subtotal|before|قبل|خاضع|بدون)/.test(t)) return 'vat_amt';
        if (/(line\s*total|total\s*price|ext\.?\s*price|extended|net\s*value|net\s*amount|total\s*value|total\s*amount|gross\s*amount|taxable|subtotal|sub\s*total|اجمالي\s*السعر|قيمه\s*الصنف|اجمالي\s*الصنف|صافي\s*القيمه|المجموع|الاجمالي|اجمالي|القيمه)/.test(t)) return 'total';

        // 4. سعر البيع مقابل سعر الوحدة/التكلفة (يشمل كل مسميات سعر المورد لدى مختلف الشركات)
        if (/(retail\s*price|selling\s*price|sale\s*price|sales\s*price|public\s*price|consumer\s*price|سعر\s*البيع|سعر\s*بيع|سعر\s*الجمهور|البيع)/.test(t)) return 'selling_price';
        if (/(unit\s*price|u\.?\s*price|u\.?p\b|u\/p|cost\s*price|unit\s*cost|purchase\s*price|trade\s*price|t\.?p\b|p\.?price|net\s*price|wholesale|\bcost\b|\brate\b|\bprice\b|سعر\s*الوحده|سعر\s*التكلفه|سعر\s*الشراء|سعر\s*الصنف|سعر\s*القطعه|سعر\s*المورد|سعر\s*الجمله|صافي\s*السعر|السعر|سعر|التكلفه)/.test(t)) return 'cost_price';

        // 5. الإجماليات العامة
        if (/(total|amount|value|\bnet\b|الصافي)/.test(t)) return 'total';

        // 5. الكمية / العدد
        if (/(quantity|quantite|qty|qnty|units|pcs|الكميه|كميه|العدد|عدد)/.test(t)) return 'qty';

        // 6. الباركود / GTIN / الكود
        if (/(gtin|جتين)/.test(t)) return 'gtin';
        if (/(barcode|bar\s*code|ean|upc|باركود|الباركود)/.test(t)) return 'barcode';
        if (/(item\s*code|product\s*code|sku|item\s*no|كود|الكود|رقم\s*الصنف|الرمز)/.test(t)) return 'code';

        // 7. الباتش والصلاحية
        if (/(batch|lot\b|باتش|الباتش|التشغيله|تشغيله)/.test(t)) return 'batch';
        if (/(expiry|expire|exp\b|الصلاحيه|صلاحيه|انتهاء|تاريخ\s*الانتهاء|اكسباير)/.test(t)) return 'expiry';

        // 8. اسم / وصف الصنف
        if (/(items?\b|description|product|particulars|drug|medicine|name\b|البند|بند|الصنف|صنف|وصف\s*المنتج|المنتج|البيان|الوصف|الماده)/.test(t)) return 'name';

        // 9. رقم التسلسل #
        if (/^(#|no\.?|sr\.?|s\/n|seq|م)$/.test(t.trim()) || /\b#\b/.test(combined)) return 'row_num';

        return null;
    }

    // المحرك العالمي الأول (ENGINE 1): استخراج تلقائي حسب إحداثيات X للأعمدة لأي شركة (نكست جلوبال، مسك تابلت/جوليب، أودو، ساب، سيجالة، تامر، إلخ)
    function detectVisualHeaderAndColumns(visualRows) {
        const maxScan = Math.min(visualRows.length, 45);
        let anchorIdx = -1;

        for (let i = 0; i < maxScan; i++) {
            const r1 = visualRows[i];
            if (!r1 || !r1.text) continue;
            if (isSupplierOrMetadataLine(r1.text)) continue;
            if (/\b\d+\.\d{2,3}\b/.test(r1.text)) continue; // لا يمكن أن يحتوي سطر الترويسة على أسعار مثل 10.00 أو 80.280

            const c1 = countTableHeaderCategories(r1.text);
            if (c1 >= 3) {
                anchorIdx = i;
                break;
            }
            if (c1 >= 1 && i + 1 < maxScan) {
                const r2 = visualRows[i + 1];
                if (r2 && !isSupplierOrMetadataLine(r2.text) && !/\b\d+\.\d{2,3}\b/.test(r2.text)) {
                    const c12 = countTableHeaderCategories(r1.text + ' ' + r2.text);
                    if (c12 >= 3) {
                        anchorIdx = i;
                        break;
                    }
                }
            }
        }

        if (anchorIdx === -1) return null;

        // توسيع نطاق الترويسة لأعلى ولأسفل لالتقاط الترويسات المكونة من عدة أسطر فوق بعضها (مثل Juleb 5 أسطر أو Next Global 3 أسطر)
        let bandStart = anchorIdx;
        let bandEnd = anchorIdx;

        while (bandStart > 0 && (anchorIdx - bandStart) < 4) {
            const prev = visualRows[bandStart - 1];
            const curr = visualRows[bandStart];
            if (!prev || isSupplierOrMetadataLine(prev.text) || /\b\d+\.\d{2,3}\b/.test(prev.text)) break;
            if (Math.abs(prev.y - curr.y) > 26) break;
            if (countTableHeaderCategories(prev.text) >= 1 || prev.spans.some(s => classifyColumnRole(s.str))) {
                bandStart--;
            } else {
                break;
            }
        }

        while (bandEnd + 1 < visualRows.length && (bandEnd - bandStart) < 6) {
            const next = visualRows[bandEnd + 1];
            const curr = visualRows[bandEnd];
            if (!next || isSupplierOrMetadataLine(next.text) || /\b\d+\.\d{2,3}\b/.test(next.text)) break;
            if ((next.text.match(/\b\d{7,14}\b/g) || []).some(d => isLikelyProductBarcode(d, next.text))) break;
            if (Math.abs(curr.y - next.y) > 26) break;
            if (countTableHeaderCategories(next.text) >= 1 || next.spans.some(s => classifyColumnRole(s.str))) {
                bandEnd++;
            } else {
                break;
            }
        }

        const headerRows = visualRows.slice(bandStart, bandEnd + 1);

        // دمج الكلمات المتلاصقة أفقياً داخل نفس السطر فقط (فجوة صغيرة <= 3.5px حتى لا تلتصق أعمدة ERP الضيقة ببعضها)
        const headerTokens = [];
        for (const hr of headerRows) {
            const sorted = [...hr.spans].sort((a, b) => a.x - b.x);
            let cur = null;
            for (const sp of sorted) {
                if (!cur) {
                    cur = { str: sp.str, x: sp.x, xEnd: sp.xEnd, y: hr.y };
                } else {
                    const gap = sp.x - cur.xEnd;
                    if (gap <= 3.5) {
                        cur.str += ' ' + sp.str;
                        cur.xEnd = Math.max(cur.xEnd, sp.xEnd);
                    } else {
                        headerTokens.push({ ...cur, xCenter: (cur.x + cur.xEnd) / 2 });
                        cur = { str: sp.str, x: sp.x, xEnd: sp.xEnd, y: hr.y };
                    }
                }
            }
            if (cur) headerTokens.push({ ...cur, xCenter: (cur.x + cur.xEnd) / 2 });
        }

        // تجميع الكلمات رأسياً في أعمدة فقط عند وجود تقاطع فعلي على محور X (overlap > 0) لمنع دمج أعمدة متجاورة
        headerTokens.sort((a, b) => a.xCenter - b.xCenter);
        const colClusters = [];
        for (const tok of headerTokens) {
            let bestCol = null;
            let bestOverlap = 0;
            for (const col of colClusters) {
                const overlap = Math.min(col.xEnd, tok.xEnd) - Math.max(col.x, tok.x);
                if (overlap > bestOverlap) {
                    bestOverlap = overlap;
                    bestCol = col;
                }
            }
            if (bestCol) {
                bestCol.tokens.push(tok);
                bestCol.x = Math.min(bestCol.x, tok.x);
                bestCol.xEnd = Math.max(bestCol.xEnd, tok.xEnd);
                bestCol.xCenter = (bestCol.x + bestCol.xEnd) / 2;
            } else {
                colClusters.push({ x: tok.x, xEnd: tok.xEnd, xCenter: tok.xCenter, tokens: [tok] });
            }
        }

        // ترتيب الأعمدة من اليسار لليمين وتحديد دور كل عمود
        colClusters.sort((a, b) => a.xCenter - b.xCenter);
        const columns = [];
        for (const col of colClusters) {
            // ترتيب كلمات العمود من الأعلى للأسفل
            col.tokens.sort((a, b) => b.y - a.y || a.x - b.x);
            const label = col.tokens.map(t => t.str).join(' ');
            const role = classifyColumnRole(label);
            columns.push({
                x: col.x,
                xEnd: col.xEnd,
                xCenter: col.xCenter,
                label,
                role: role || 'unknown'
            });
        }

        // التحقق من أننا اكتشفنا جدول أصناف حقيقي (على الأقل 3 أعمدة معروفة تشمل الاسم أو الباركود + كمية أو سعر أو إجمالي)
        const rolesFound = new Set(columns.map(c => c.role).filter(r => r !== 'unknown'));
        const hasIdentity = rolesFound.has('name') || rolesFound.has('barcode') || rolesFound.has('gtin') || rolesFound.has('code');
        const hasNumbers = rolesFound.has('qty') || rolesFound.has('cost_price') || rolesFound.has('total');
        if (rolesFound.size < 3 || !hasIdentity || !hasNumbers) {
            return null;
        }

        // حساب الحدود الأفقية الدقيقة [leftBound, rightBound] لكل عمود باستخدام منتصف المسافة بين الأعمدة المتجاورة
        for (let i = 0; i < columns.length; i++) {
            columns[i].leftBound = i === 0 ? -Infinity : (columns[i - 1].xEnd + columns[i].x) / 2;
            columns[i].rightBound = i === columns.length - 1 ? Infinity : (columns[i].xEnd + columns[i + 1].x) / 2;
        }

        return {
            headerStartIdx: bandStart,
            headerEndIdx: bandEnd,
            columns
        };
    }

    function extractItemsUsingVisualColumns(pagesVisualRows) {
        let activeColumns = null;
        const allItems = [];

        for (let pIdx = 0; pIdx < pagesVisualRows.length; pIdx++) {
            const vRows = pagesVisualRows[pIdx] || [];
            if (!vRows.length) continue;

            const detected = detectVisualHeaderAndColumns(vRows);
            let startIdx = 0;
            if (detected) {
                activeColumns = detected.columns;
                startIdx = detected.headerEndIdx + 1;
            } else if (!activeColumns) {
                continue;
            } else {
                // صفحة تالية بدون ترويسة مكررة: نتخطى أي سطور ترويسة علوية للمورد/الصفحة
                startIdx = 0;
            }

            let lastItem = null;
            let pageItemCount = 0;

            for (let r = startIdx; r < vRows.length; r++) {
                const vRow = vRows[r];
                const rowText = vRow.text;
                if (!rowText || rowText.length < 1) continue;

                // 1. إيقاف الاستخراج عند الوصول لتذييل الإجماليات/البنك/التوقيع (بما في ذلك صفحات الملخص مثل صفحة 3 في Juleb)
                if (isTableFooterStopLine(rowText)) {
                    lastItem = null;
                    break;
                }

                // 2. رفض صارم لبيانات المورد/العميل/الضريبة/السجل التجاري
                if (isSupplierOrMetadataLine(rowText)) {
                    lastItem = null;
                    continue;
                }

                // 3. تجاهل أي ترويسة جدول مكررة
                if (countTableHeaderCategories(rowText) >= 3 && !/\b\d+\.\d{2,3}\b/.test(rowText)) {
                    lastItem = null;
                    continue;
                }

                // توزيع كل عنصر نصي في السطر على العمود المطابق لإحداثياته الأفقية X
                const buckets = {};
                for (const sp of vRow.spans) {
                    let chosenCol = activeColumns[0];
                    let bestDist = Infinity;
                    for (const col of activeColumns) {
                        if (sp.xCenter >= col.leftBound && sp.xCenter <= col.rightBound) {
                            chosenCol = col;
                            bestDist = 0;
                            break;
                        }
                        const d = Math.abs(sp.xCenter - col.xCenter);
                        if (d < bestDist) {
                            bestDist = d;
                            chosenCol = col;
                        }
                    }
                    const key = chosenCol.role !== 'unknown' ? chosenCol.role : 'extra';
                    if (!buckets[key]) buckets[key] = [];
                    buckets[key].push(sp.str);
                }

                const getColText = (role) => (buckets[role] || []).join(' ').replace(/\s+/g, ' ').trim();

                const nameTxt = getColText('name');
                const barcodeTxt = getColText('barcode');
                const gtinTxt = getColText('gtin');
                const codeTxt = getColText('code');
                const qtyTxt = getColText('qty');
                const bonusTxt = getColText('bonus');
                const costTxt = getColText('cost_price');
                const sellTxt = getColText('selling_price');
                const disc1Txt = getColText('discount_1');
                const disc2Txt = getColText('discount_2');
                const batchTxt = getColText('batch');
                const expTxt = getColText('expiry');
                const totalTxt = getColText('total');
                const rowNumTxt = getColText('row_num');

                const hasQtyNum = qtyTxt && /\d/.test(qtyTxt);
                const hasCostNum = costTxt && /\d/.test(costTxt);
                const hasTotalNum = totalTxt && /\d/.test(totalTxt);
                const hasRowNum = rowNumTxt && /^\d{1,4}$/.test(rowNumTxt.trim());
                const rowBarcodes = (rowText.match(/\b\d{7,15}\b/g) || []).filter(d => isLikelyProductBarcode(d, rowText));
                const bcFromCol = splitBarcodes(barcodeTxt).filter(d => isLikelyProductBarcode(d, rowText));
                const gtinFromCol = splitBarcodes(gtinTxt).filter(d => isLikelyProductBarcode(d, rowText));
                const hasAnyBarcode = bcFromCol.length > 0 || gtinFromCol.length > 0 || rowBarcodes.length > 0;

                // هل هذا السطر هو سطر تفاصيل فرعي (باركود / باتش / صلاحية فقط تحت الصنف السابق)؟
                if (lastItem && !hasQtyNum && !hasCostNum && !hasTotalNum && !hasRowNum) {
                    const subExt = extractDateAndBatch(rowText, [lastItem.item_code, lastItem.barcode, lastItem.gtin]);
                    if (subExt.expiry && !lastItem.expiry_date) lastItem.expiry_date = subExt.expiry;
                    if (subExt.batch && !lastItem.batch_number) lastItem.batch_number = subExt.batch;
                    if (hasAnyBarcode && !nameTxt) {
                        const bcVal = bcFromCol[0] || rowBarcodes[0] || '';
                        const gtinVal = gtinFromCol[0] || rowBarcodes.find(x => x.length === 14) || '';
                        if (bcVal && !lastItem.barcode) lastItem.barcode = bcVal;
                        if (gtinVal && !lastItem.gtin) lastItem.gtin = gtinVal;
                        continue;
                    }
                    // هل هذا السطر تكملة لاسم الصنف السابق (مثل سطور Juleb متعددة الأسطر أو Next Global)؟
                    if (nameTxt || (!hasAnyBarcode && /[A-Za-z\u0600-\u06FF]{2,}/.test(rowText))) {
                        const contText = (nameTxt || rowText).trim();
                        // تجاهل سطور العربي المعكوس المكررة إذا كان الصنف له اسم إنجليزي واضح + كود (مثل Juleb)
                        const isPureArabic = /^[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF\s0-9.,\-/]+$/.test(contText);
                        const lastHasEnglish = /[A-Za-z]{3,}/.test(lastItem.raw_name || '');
                        if (contText.length <= 75 && !(isPureArabic && lastHasEnglish && lastItem.item_code) && !subExt.expiry) {
                            lastItem.raw_name = (lastItem.raw_name + ' ' + contText).replace(/\s+/g, ' ').trim();
                        }
                        continue;
                    }
                }

                // يجب أن يحتوي سطر الصنف الجديد على (سعر أو كمية أو إجمالي أو باركود)
                if (!hasQtyNum && !hasCostNum && !hasTotalNum && !hasAnyBarcode) {
                    continue;
                }

                // استخراج الكود داخل الأقواس مثل JULLYDERM [27965]
                let cleanName = nameTxt;
                let extractedCode = cleanNumericCode(codeTxt);
                const bracketMatch = cleanName.match(/\[(\d{3,10})\]/);
                if (bracketMatch) {
                    if (!extractedCode) extractedCode = bracketMatch[1];
                    cleanName = cleanName.replace(bracketMatch[0], ' ').replace(/\s+/g, ' ').trim();
                }

                // استخراج الباركود والـ GTIN
                const primaryBc = bcFromCol[0] || rowBarcodes[0] || '';
                const primaryGtin = gtinFromCol[0] || rowBarcodes.find(x => x.length === 14) || (primaryBc.length === 14 ? primaryBc : '');

                if (!cleanName && !primaryBc && !primaryGtin && !extractedCode) continue;

                // إخراج السعر والخصومات والكمية والبونص عبر المحلل المحاسبي العالمي الموحّد (يدعم صيغة 10+5 أو عمودين أو استنتاج البونص من الإجمالي بعد الخصم!)
                const combQB = parseCombinedQtyBonus(qtyTxt);
                const initQty = combQB ? combQB.a : (hasQtyNum ? parseIntSafe(qtyTxt, 1) : 1);
                const initBonus = combQB ? combQB.b : (bonusTxt ? parseIntSafe(bonusTxt, 0) : 0);
                const cleanCostTxt = costTxt.replace(/\d+(?:\.\d+)?%/g, ' ').trim();
                const initCost = cleanCostTxt ? parseFloatSafe(cleanCostTxt) : 0;
                const sellPrice = sellTxt ? parseFloatSafe(sellTxt) : 0;
                const disc1 = disc1Txt ? parseFloatSafe(disc1Txt) : 0;
                const disc2 = disc2Txt ? parseFloatSafe(disc2Txt) : 0;

                const extraTxt = getColText('extra');
                const numericColsText = [qtyTxt, bonusTxt, costTxt, sellTxt, disc1Txt, disc2Txt, totalTxt, extraTxt].filter(Boolean).join(' ');
                const resolved = resolveAccountingRow({
                    qty: initQty,
                    hasQtyCol: Boolean(hasQtyNum),
                    bonus: initBonus,
                    hasBonusCol: Boolean(combQB || (bonusTxt && /\d/.test(bonusTxt))),
                    costPrice: initCost,
                    hasCostCol: Boolean(cleanCostTxt),
                    sellPrice,
                    disc1,
                    disc2,
                    totalTxt,
                    qtyTxt,
                    bonusTxt,
                    extraTxt,
                    rowText: numericColsText,
                    excludeNums: [extractedCode, primaryBc, primaryGtin, rowNumTxt]
                });

                const qty = resolved.qty;
                const bonus = resolved.bonus;
                // قاعدة ثابتة: السعر في الفاتورة هو سعر التكلفة دائماً (إذا لم يوجد عمود تكلفة منفصل نأخذ سعر الفاتورة بعد الخصم!)
                let costPrice = resolved.costPrice;
                if (costPrice <= 0 && sellPrice > 0) {
                    const df = Math.max(0.05, (1 - disc1 / 100) * (1 - disc2 / 100));
                    costPrice = (disc1 > 0 || disc2 > 0) ? Number((sellPrice * df).toFixed(2)) : sellPrice;
                }

                // رفض السطور الوهمية التي يكون فيها السعر أو الإجمالي رقم سجل تجاري أو رقم ضريبي (>= 100,000)
                if (costPrice >= 100000 || sellPrice >= 100000) {
                    continue;
                }

                // استخراج الباتش والصلاحية من أعمدتهما أو بالمحرك الذكي (حروف+أرقام غير تسلسلية)
                let batch = batchTxt.trim();
                const fromExplicitBatchCol = Boolean(batch && batch !== '-');
                if (batch === '-') batch = '';
                let expiry = expTxt.trim();
                if (!batch || !expiry) {
                    const textWithoutNameAndCodes = rowText
                        .replace(primaryBc || '___X___', ' ')
                        .replace(primaryGtin || '___X___', ' ')
                        .replace(extractedCode ? ('[' + extractedCode + ']') : '___X___', ' ');
                    const ext = extractDateAndBatch(textWithoutNameAndCodes, [extractedCode, primaryBc, primaryGtin, rowNumTxt]);
                    if (!expiry && ext.expiry) expiry = ext.expiry;
                    if (!batch && ext.batch) batch = ext.batch;
                }

                const itemObj = {
                    raw_name: cleanName || primaryBc || primaryGtin || extractedCode,
                    item_code: extractedCode,
                    barcode: primaryBc,
                    gtin: primaryGtin,
                    candidate_barcodes: rowBarcodes,
                    quantity: qty,
                    bonus,
                    invoice_price: costPrice,
                    cost_price: costPrice,
                    selling_price: sellPrice,
                    discount_1: disc1,
                    discount_2: disc2,
                    batch_number: batch,
                    expiry_date: expiry,
                    _fromExplicitBatchCol: fromExplicitBatchCol,
                    _pageIndex: pIdx,
                    _y: vRow.y
                };

                allItems.push(itemObj);
                lastItem = itemObj;
                pageItemCount++;
            }

            // صمام أمان للصفحات متعددة الأنماط: إذا لم تستخرج الصفحة أي صنف بالأعمدة البصرية لكنها تحتوي أصنافاً نصية -> جرّب المحرك النصي لهذه الصفحة
            if (pageItemCount === 0 && vRows.length >= 3) {
                const fallbackItems = parseInvoicePages([vRows.map(vr => vr.text)]);
                for (const fi of fallbackItems) {
                    fi._pageIndex = pIdx;
                    allItems.push(fi);
                }
            }
        }

        return allItems;
    }

    // المحلل المحاسبي العالمي الموحّد (قاعدة #4 و #5):
    // 1. يمنع وضع الإجمالي في خانة التكلفة إذا وُجد سعر وحدة حقيقي على السطر
    // 2. يفرق رياضياً بين العدد المدفوع والبونص (مثال: 10 عليهم 5) باستخدام معادلة الإجمالي بعد الخصم:
    //    العدد المدفوع × سعر الوحدة × (1 - خصم1%) × (1 - خصم2%) ≈ الإجمالي (سواء كان السعر قبل أو بعد الخصم، والإجمالي قبل أو بعد 15% ضريبة!)
    //    ويدعم: عمودين منفصلين أو معكوسين (5 و 10)، صيغة مدمجة (10+5)، رقمين غير معنونين، أو كمية إجمالية (15) مفوتر منها (10) فقط!
    function resolveAccountingRow({ qty, hasQtyCol, bonus, hasBonusCol, costPrice, hasCostCol, sellPrice, disc1, disc2, totalTxt, qtyTxt = '', bonusTxt = '', extraTxt = '', rowText, excludeNums = [] }) {
        const exclSet = new Set(excludeNums.map(x => String(x || '').trim()).filter(Boolean));
        const strippedText = String(rowText || '')
            .replace(/\b\d{7,15}\b/g, ' ') // استبعاد الباركودات
            .replace(/\b\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}\b/g, ' ') // استبعاد التواريخ
            .replace(/\b\d{4}[\/\-]\d{1,2}(?:[\/\-]\d{1,2})?\b/g, ' ');

        const rawTokens = strippedText.match(/\b\d+(?:,\d{3})*(?:\.\d+)?%?/g) || [];
        const decCandidates = [];
        const intCandidates = [];

        for (const t of rawTokens) {
            if (t.endsWith('%')) continue;
            const clean = t.replace(/,/g, '');
            if (exclSet.has(clean)) continue;
            const val = parseFloat(clean);
            if (isNaN(val) || val < 0 || val >= 100000) continue;
            if (t.includes('.')) {
                decCandidates.push(val);
            } else if (val >= 0 && val <= 5000) {
                intCandidates.push(val);
            }
        }

        // استخراج كل الأعداد الصحيحة المرشحة للعدد والبونص من خانات (العدد، البونص، الإضافي) بما فيها صيغة 10.0 و 5.0!
        const qbSource = [qtyTxt, bonusTxt, extraTxt].filter(Boolean).join(' ');
        const qbInts = [];
        for (const t of (qbSource.match(/\b\d+(?:\.0+)?\b/g) || [])) {
            if (exclSet.has(t)) continue;
            const v = Math.round(parseFloat(t));
            if (v >= 1 && v <= 5000) qbInts.push(v);
        }

        const totalCandidates = (String(totalTxt || '').match(/\d+(?:,\d{3})*(?:\.\d+)?/g) || [])
            .map(parseFloatSafe)
            .filter(v => v >= 0 && v < 100000);

        const is100PctFree = (disc1 || 0) >= 99.9 || (disc2 || 0) >= 99.9;
        const discFactor = Math.max(0.05, (1 - (disc1 || 0) / 100) * (1 - (disc2 || 0) / 100));

        // فحص المعادلة المحاسبية بجميع صورها (السعر قبل الخصم × الخصم، أو السعر الصافي بعد الخصم، قبل أو بعد 15% ضريبة)
        const matchesTotal = (q, p, totals) => {
            if (q <= 0 || p <= 0 || !totals.length) return { ok: false, err: 1 };
            const candidatesUnit = [p * discFactor, p];
            let bestErr = 1;
            for (const u of candidatesUnit) {
                const expNet = q * u;
                const expVat = expNet * 1.15;
                for (const tv of totals) {
                    if (tv <= 0) continue;
                    const e1 = Math.abs(expNet - tv) / Math.max(tv, 0.01);
                    const e2 = Math.abs(expVat - tv) / Math.max(tv, 0.01);
                    const e = Math.min(e1, e2);
                    if (e < bestErr) bestErr = e;
                }
            }
            return { ok: bestErr <= 0.035, err: bestErr };
        };

        // 0. بند بونص مجاني 100% (خصم 100% أو إجمالي صريح = 0.00 مع كمية موجبة)
        if ((is100PctFree || (totalCandidates.length > 0 && totalCandidates.every(v => v === 0))) && qty > 0 && bonus === 0) {
            return { qty: 0, bonus: qty, costPrice };
        }

        // 1. حماية قاعدة #4: إذا أُخذ الإجمالي عن طريق الخطأ كسعر تكلفة، والكمية > 1، ويوجد رقم عشري أصغر يحقق المعادلة -> استخدم سعر الوحدة الحقيقي!
        if (costPrice > 0 && qty > 1) {
            const smallerPrices = decCandidates.filter(p => p > 0.1 && p < costPrice * 0.92);
            for (const p of smallerPrices) {
                const chk = matchesTotal(qty, p, [costPrice]);
                if (chk.ok) {
                    costPrice = p;
                    break;
                }
            }
        }

        // 2. إذا لم نجد سعر التكلفة بعد، لكن يوجد إجمالي وكمية -> ابحث أولاً عن خانة سعر وحدة صريحة على السطر تحقق المعادلة قبل القسمة!
        if (costPrice <= 0 && totalCandidates.length > 0 && qty > 0) {
            let foundUnit = 0;
            for (const p of decCandidates) {
                if (p <= 0) continue;
                if (matchesTotal(qty, p, totalCandidates).ok) {
                    if (qty === 1 || p < Math.max(...totalCandidates) * 0.98) {
                        foundUnit = p;
                        break;
                    }
                }
            }
            if (foundUnit > 0) {
                costPrice = foundUnit;
            } else {
                const nonZeroTot = totalCandidates.find(v => v > 0) || 0;
                if (nonZeroTot > 0) costPrice = Number((nonZeroTot / (qty * discFactor)).toFixed(2));
            }
        }

        // 3. استنتاج الكمية من الإجمالي إذا لم تُقرأ من عمودها
        if (!hasQtyCol && costPrice > 0 && totalCandidates.length > 0) {
            const unitOpts = [costPrice * discFactor, costPrice];
            let foundQ = false;
            for (const u of unitOpts) {
                if (foundQ) break;
                for (const tv of totalCandidates) {
                    if (tv <= 0) continue;
                    for (const r of [tv / u, tv / (u * 1.15)]) {
                        if (r >= 1 && r <= 5000 && Math.abs(r - Math.round(r)) < 0.025) {
                            qty = Math.round(r);
                            foundQ = true;
                            break;
                        }
                    }
                    if (foundQ) break;
                }
            }
        }

        // 4. قاعدة #5 الذكية الشاملة: التفريق الرياضي بين العدد المدفوع والبونص (مثال: 10 عليهم 5) عبر الإجمالي بعد الخصم!
        const refPrice = costPrice > 0 ? costPrice : sellPrice;
        const allTotals = totalCandidates.length ? totalCandidates : decCandidates.filter(v => refPrice > 0 && v > refPrice * 1.05);
        if (refPrice > 0 && allTotals.length > 0) {
            // حالة أ: يوجد عددان (العدد والبونص) كلاهما > 0 ومختلفان -> تحقق رياضياً أيهما العدد المدفوع وأيهما البونص!
            if (qty > 0 && bonus > 0 && qty !== bonus) {
                const chkAsIs = matchesTotal(qty, refPrice, allTotals);
                const chkSwapped = matchesTotal(bonus, refPrice, allTotals);
                if (chkSwapped.ok && (!chkAsIs.ok || chkSwapped.err < chkAsIs.err * 0.35)) {
                    const tmp = qty;
                    qty = bonus;
                    bonus = tmp;
                }
            }
            // حالة ب: لم يكن هناك بونص مستخرج بعد، لكن يوجد عددان صحيحان في خانات العدد/البونص/السطر (مثل 10 و 5 أو 10.0 و 5.0)
            else if (bonus === 0) {
                const skipVals = new Set([Math.round(disc1 || 0), Math.round(disc2 || 0), 15].filter(v => v > 0));
                const rawPool = qbInts.length >= 2 ? qbInts : intCandidates.filter(n => !skipVals.has(n));
                const uniquePosInts = Array.from(new Set(rawPool.filter(n => n >= 1 && n <= 2000)));
                let solvedPair = false;

                if (uniquePosInts.length >= 2 && uniquePosInts.length <= 4) {
                    // اختبر الأزواج: أي عدد يحقق (العدد × السعر بعد الخصم ≈ الإجمالي) والعدد الآخر لا يحققه؟
                    for (let i = 0; i < uniquePosInts.length && !solvedPair; i++) {
                        const a = uniquePosInts[i];
                        const chkA = matchesTotal(a, refPrice, allTotals);
                        if (!chkA.ok) continue;
                        for (let j = 0; j < uniquePosInts.length; j++) {
                            if (i === j) continue;
                            const b = uniquePosInts[j];
                            if (b === Math.round(refPrice) || b === Math.round(sellPrice)) continue;
                            const chkB = matchesTotal(b, refPrice, allTotals);
                            if (!chkB.ok && chkA.err < 0.025) {
                                // حالة فرعية: إذا كان b يساوي المجموع الكلي (مثل a=10 مدفوع، b=15 إجمالي الكمية -> البونص = b - a = 5!)
                                if (b > a && uniquePosInts.includes(b - a)) {
                                    qty = a;
                                    bonus = b - a;
                                } else {
                                    qty = a;
                                    bonus = b;
                                }
                                solvedPair = true;
                                break;
                            }
                        }
                    }
                }

                // حالة ج: عمود الكمية يحتوي إجمالي الكمية المسلمة (مثلاً 15 = 10 مدفوع + 5 بونص) بينما الإجمالي المالي يخص 10 فقط!
                if (!solvedPair && qty > 1) {
                    const chkFullQty = matchesTotal(qty, refPrice, allTotals);
                    if (!chkFullQty.ok && chkFullQty.err > 0.06) {
                        const unitOpts = [refPrice * discFactor, refPrice];
                        for (const u of unitOpts) {
                            let foundSplit = false;
                            for (const tv of allTotals) {
                                if (tv <= 0) continue;
                                for (const ratio of [tv / u, tv / (u * 1.15)]) {
                                    const rq = Math.round(ratio);
                                    if (rq >= 1 && rq < qty && Math.abs(ratio - rq) <= 0.02) {
                                        bonus = qty - rq;
                                        qty = rq;
                                        foundSplit = true;
                                        break;
                                    }
                                }
                                if (foundSplit) break;
                            }
                            if (foundSplit) break;
                        }
                    }
                }
            }
        }

        // 5. بند بونص مجاني 100%: الإجمالي الصريح = 0.00 مع وجود كمية موجبة
        if (totalCandidates.length > 0 && totalCandidates.every(v => v === 0) && qty > 0 && bonus === 0) {
            bonus = qty;
            qty = 0;
        }

        return { qty, bonus, costPrice };
    }

    // تنقية وتدقيق أرقام الباتش على مستوى الفاتورة كاملة (منع الأرقام التسلسلية 1,2,3 ومنع الكلمات الموجودة داخل اسم الصنف!)
    function sanitizeBatchNumbersAcrossInvoice(matchedItems) {
        if (!matchedItems || !matchedItems.length) return;

        // 1. إزالة أي باتش وهمي يظهر أصلاً كجزء من اسم الصنف المطابق (مثل 150ML أو 72H أو COQ10 أو TYPE2)
        for (const it of matchedItems) {
            const b = String(it.batch_number || '').trim();
            if (!b) continue;
            const upperB = b.toUpperCase();
            const prodNames = ((it.matched_name_en || '') + ' ' + (it.matched_name || '') + ' ' + (it.raw_name || '')).toUpperCase();
            // لو الباتش مجرد وحدة/تركيز/فيتامين
            if (/^\d+(?:\.\d+)?(ML|MG|MCG|GM|G|KG|L|OZ|TAB|TABS|CAP|CAPS|PC|PCS|S|H|HR|HRS|MM|CM|IU|W|V|CC)$/i.test(upperB)) {
                it.batch_number = '';
                continue;
            }
            if (/^(SPF\d+|UV\d+|TYPE\d+|NO\d+|VIT\d+|B\d{1,2}|D\d|K\d|Q10|COQ10|H2O|PH\d+|STEP\d+|STAGE\d+|SIZE\d+|AGE\d+|PACK\d+|PRO\d+|MEN\d+)$/i.test(upperB)) {
                it.batch_number = '';
                continue;
            }
            // لو الباتش موجود حرفياً داخل اسم الصنف في الكتالوج المرجعي (وليس من عمود باتش صريح) -> هذا جزء من الاسم وليس باتش!
            if (!it._fromExplicitBatchCol && it.matched_name_en && it.matched_name_en.toUpperCase().includes(upperB)) {
                it.batch_number = '';
                continue;
            }
        }

        // 2. كشف ومنع الأرقام التسلسلية (مثل 1, 2, 3, 4... أو 101, 102, 103...) من أن تُحسب كباتش!
        const numericBatches = matchedItems
            .map((it, idx) => ({ it, idx, val: /^\d+$/.test(String(it.batch_number || '').trim()) ? parseInt(it.batch_number, 10) : null }))
            .filter(x => x.val !== null);

        if (numericBatches.length >= 3) {
            let seqSteps = 0;
            for (let i = 1; i < numericBatches.length; i++) {
                if (numericBatches[i].val === numericBatches[i - 1].val + 1) seqSteps++;
            }
            if (seqSteps / (numericBatches.length - 1) >= 0.65) {
                for (const x of numericBatches) x.it.batch_number = '';
            }
        }
    }
    function parseMultiLinePharmaBlocks(pagesLines) {
        const items = [];
        for (const lines of pagesLines) {
            if (!lines || lines.length < 3) continue;
            let startIdx = findTableStartIndex(lines);
            if (startIdx === -1) startIdx = 0;

            const bodyLines = [];
            for (let i = startIdx; i < lines.length; i++) {
                const l = String(lines[i] || '').replace(/\s+/g, ' ').trim();
                if (!l) continue;
                if (bodyLines.length > 0 && isTableFooterStopLine(l)) break;
                if (isSupplierOrMetadataLine(l)) continue;
                if (countTableHeaderCategories(l) >= 3 && !/\d+\.\d{2}/.test(l)) continue;
                bodyLines.push(l);
            }

            // فحص هل هذه الصفحة فعلاً بنظام بلوك (سطور باركود/تاريخ مستقلة أسفل سطور الاسم والأسعار)
            const bcDetailIndices = [];
            for (let i = 0; i < bodyLines.length; i++) {
                const l = bodyLines[i];
                const bcs = (l.match(/\b\d{7,14}\b/g) || []).filter(d => isLikelyProductBarcode(d, l));
                const letters = (l.match(/[A-Za-z\u0600-\u06FF]/g) || []).length;
                // سطر تفاصيل باركود/GTIN/باتش/صلاحية: يحتوي باركود (أو عدة باركودات) وقليل من الحروف (ليس اسم دواء طويل)
                if (bcs.length >= 1 && letters <= 10 && !/\b\d+\.\d{2}\b/.test(l)) {
                    bcDetailIndices.push(i);
                }
            }

            if (bcDetailIndices.length < 2) continue; // ليست فاتورة متعددة الأسطر من هذا النوع

            let prevEnd = -1;
            for (const bcIdx of bcDetailIndices) {
                const blockStart = Math.max(prevEnd + 1, bcIdx - 2);
                const blockLines = bodyLines.slice(blockStart, bcIdx + 1);
                prevEnd = bcIdx;
                if (!blockLines.length) continue;

                const detailLine = blockLines[blockLines.length - 1];
                const upperLines = blockLines.slice(0, -1);
                const fullText = blockLines.join(' ');

                // استخراج الباركودات والـ GTIN والكود من سطر التفاصيل
                const allNumsDetail = detailLine.match(/\b\d{6,14}\b/g) || [];
                const validBcs = allNumsDetail.filter(d => isLikelyProductBarcode(d, detailLine));
                const gtin = validBcs.find(d => d.length === 14) || '';
                const barcode = validBcs.find(d => d !== gtin) || validBcs[0] || '';
                const shortCode = allNumsDetail.find(d => d.length >= 5 && d.length <= 8 && d !== barcode && d !== gtin) || '';

                const { expiry, batch } = extractDateAndBatch(detailLine.replace(barcode, ' ').replace(gtin, ' '));

                // استخراج الاسم من السطر الأول في البلوك (إزالة الأرقام والخصومات من نهايته)
                let rawName = (upperLines[0] || '')
                    .replace(/\b\d+(?:\.\d+)?%\b/g, ' ')
                    .replace(/\b\d+\.\d{2,3}\b/g, ' ')
                    .replace(/\s+\d+\s*$/g, ' ')
                    .replace(/\s+/g, ' ').trim();
                if (!rawName && upperLines[1]) rawName = upperLines[1];
                if (!rawName) rawName = barcode || gtin || shortCode;

                // استخراج الأسعار والكمية والبونص والخصومات من سطور البلوك العلوية
                const upperText = upperLines.join(' ');
                const pctVals = (upperText.match(/\d+(?:\.\d+)?%/g) || []).map(p => parseFloatSafe(p)).filter(v => v !== 15);
                const disc1 = pctVals.find(v => v > 0 && v < 100) || 0;
                const disc2 = pctVals.filter(v => v > 0 && v < 100)[1] || 0;

                const decVals = (upperText.match(/\b\d+\.\d{2,3}\b/g) || []).map(parseFloatSafe).filter(v => v > 0);
                // في فواتير 3 أسطر غالباً يتكرر سعر الوحدة في السطرين 1 و 2 (مثل 16.25 و 16.25 أو 75.00 و 75.00)
                let unitPrice = 0;
                const freq = new Map();
                for (const v of decVals) freq.set(v, (freq.get(v) || 0) + 1);
                for (const [v, cnt] of freq.entries()) {
                    if (cnt >= 2) { unitPrice = v; break; }
                }
                if (!unitPrice && decVals.length) unitPrice = decVals[0];

                // الكمية المدفوعة من السطر الثاني والبونص من السطر الأول
                let qty = 1, bonus = 0;
                if (upperLines.length >= 2) {
                    const intsL1 = (upperLines[0].match(/(?:^|\s)(\d{1,4})(?=\s+\d+\.\d{2})/g) || []).map(x => parseIntSafe(x, 0)).filter(n => n > 0 && n <= 1000);
                    const intsL2 = (upperLines[1].match(/(?:^|\s)(\d{1,4})(?=\s+\d+[\.\-]\d{2}|\s+\d{2,}\.\d)/g) || []).map(x => parseIntSafe(x, 0)).filter(n => n > 0 && n <= 5000);
                    if (intsL2.length) qty = intsL2[intsL2.length - 1];
                    if (intsL1.length) {
                        const bCand = intsL1[intsL1.length - 1];
                        if (qty > 1 && bCand < qty) bonus = bCand;
                        else if (qty === 1) qty = bCand;
                    }
                }

                items.push({
                    raw_name: rawName,
                    item_code: shortCode,
                    barcode,
                    gtin,
                    candidate_barcodes: validBcs,
                    quantity: qty,
                    bonus,
                    invoice_price: unitPrice,
                    cost_price: unitPrice,
                    discount_1: disc1,
                    discount_2: disc2,
                    batch_number: batch,
                    expiry_date: expiry
                });
            }
        }
        return items;
    }

    // العثور على نهاية سطر عناوين جدول الأصناف في الصفحة (تجاهل كل ما فوقه من بيانات المورد!)
    function findTableStartIndex(lines) {
        for (let i = 0; i < Math.min(lines.length, 40); i++) {
            const l1 = String(lines[i] || '').trim();
            const l2 = String(lines[i + 1] || '').trim();
            const l3 = String(lines[i + 2] || '').trim();

            // لا نعتبر سطر بيانات مورد/ضريبة/تاريخ عنواناً للجدول
            if (isSupplierOrMetadataLine(l1)) continue;

            const c1 = countTableHeaderCategories(l1);
            if (c1 >= 3) {
                // تخطي سطر تكملة الترويسة إن وجد (مثل "الضريبة الضريبة الضريبة" تحت عناوين نكست جلوبال)
                let endIdx = i + 1;
                if (endIdx < lines.length && countTableHeaderCategories(l2) >= 1 && !/\d+\.\d{2}/.test(l2) && !(l2.match(/\b\d{7,14}\b/) || []).some(d => isLikelyProductBarcode(d, l2))) {
                    endIdx++;
                }
                return endIdx;
            }

            // ترويسات ملفوفة على سطرين (مثل نكست جلوبال: سطر 1 "المجموع قبل نسبة قيمة المجموع مع" + سطر 2 "الكمية السعر باركود البند")
            if (c1 >= 1 && !isSupplierOrMetadataLine(l2)) {
                const c12 = countTableHeaderCategories(l1 + ' ' + l2);
                if (c12 >= 3 && !/\d+\.\d{2}/.test(l1) && !/\d+\.\d{2}/.test(l2)) {
                    let endIdx = i + 2;
                    if (endIdx < lines.length && countTableHeaderCategories(l3) >= 1 && !/\d+\.\d{2}/.test(l3) && !(l3.match(/\b\d{7,14}\b/) || []).some(d => isLikelyProductBarcode(d, l3))) {
                        endIdx++;
                    }
                    return endIdx;
                }
            }
        }
        return -1;
    }

    // مستخرج تاريخ الصلاحية العالمي (يعمل مع أي مورد وأي صيغة تاريخ: DD/MM/YYYY, YYYY-MM-DD, MM/YYYY, MM/YY, MON-YYYY + إصلاح أخطاء OCR)
    function parseUniversalExpiryDate(text, allowOcrRepair = false) {
        if (!text) return '';
        const cleaned = String(text).replace(/[|¦\[\]{}()]/g, ' ').replace(/\s+/g, ' ').trim();
        const MON_MAP = { JAN:'01', FEB:'02', MAR:'03', APR:'04', MAY:'05', JUN:'06', JUL:'07', AUG:'08', SEP:'09', OCT:'10', NOV:'11', DEC:'12' };
        const pad2 = n => String(n).padStart(2, '0');
        const validDMY = (d, m, y) => {
            const dn = Number(d), mn = Number(m), yn = Number(y);
            return dn >= 1 && dn <= 31 && mn >= 1 && mn <= 12 && yn >= 2025 && yn <= 2036;
        };

        // 1. صيغة DD/MM/YYYY أو DD-MM-YYYY أو DD.MM.YYYY (تشمل حتى الملتصق بكود الصنف من اليسار مثل 567001/02/2028)
        const mDMY = cleaned.match(/(0[1-9]|[12]\d|3[01])[\/\-.](0[1-9]|1[0-2])[\/\-.](202[5-9]|203[0-6])\b/);
        if (mDMY && validDMY(mDMY[1], mDMY[2], mDMY[3])) return `${mDMY[1]}/${mDMY[2]}/${mDMY[3]}`;

        // 2. صيغة YYYY-MM-DD أو YYYY/MM/DD
        const mYMD = cleaned.match(/\b(202[5-9]|203[0-6])[\/\-.](0?[1-9]|1[0-2])[\/\-.](0?[1-9]|[12]\d|3[01])\b/);
        if (mYMD && validDMY(mYMD[3], mYMD[2], mYMD[1])) return `${pad2(mYMD[3])}/${pad2(mYMD[2])}/${mYMD[1]}`;

        // 3. صيغة شهر نصي: 31-JUL-2028 أو JUL-2028 أو OCT 2027
        const mMon1 = cleaned.match(/\b(0?[1-9]|[12]\d|3[01])[\-\/\s]+(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[\-\/\s]+(202[5-9]|203[0-6])\b/i);
        if (mMon1) return `${pad2(mMon1[1])}/${MON_MAP[mMon1[2].toUpperCase()]}/${mMon1[3]}`;
        const mMon2 = cleaned.match(/\b(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[\-\/\s]+(202[5-9]|203[0-6]|2[5-9]|3[0-6])\b/i);
        if (mMon2) {
            const yr = mMon2[2].length === 2 ? ('20' + mMon2[2]) : mMon2[2];
            return `${MON_MAP[mMon2[1].toUpperCase()]}/${yr}`;
        }

        // 4. صيغة DD/MM/YY أو MM/YYYY أو YYYY-MM أو MM/YY
        const mDMY2 = cleaned.match(/\b(0?[1-9]|[12]\d|3[01])[\/\-.](0?[1-9]|1[0-2])[\/\-.](2[5-9]|3[0-6])\b/);
        if (mDMY2) return `${pad2(mDMY2[1])}/${pad2(mDMY2[2])}/20${mDMY2[3]}`;
        const mMY = cleaned.match(/\b(0?[1-9]|1[0-2])[\/\-.](202[5-9]|203[0-6])\b/);
        if (mMY) return `${pad2(mMY[1])}/${mMY[2]}`;
        const mYM = cleaned.match(/\b(202[5-9]|203[0-6])[\/\-.](0?[1-9]|1[0-2])\b/);
        if (mYM) return `${pad2(mYM[2])}/${mYM[1]}`;
        const mMY2 = cleaned.match(/\b(0[1-9]|1[0-2])[\/\-](2[5-9]|3[0-6])\b/);
        if (mMY2) return `${mMY2[1]}/20${mMY2[2]}`;

        // 5. إصلاح أخطاء المسح الضوئي OCR الشائعة في التواريخ (سقوط الفاصل '/' أو قراءته '1' أو '7' مثل 07/0712027 أو 3007/2029 أو 191102027 أو 300672028)
        if (allowOcrRepair) {
            const noSpaces = cleaned.replace(/\s+/g, ' ');
            // أ. DD/MM[17]YYYY (مثل 122507/0712027 أو 26/0472028)
            const r1 = noSpaces.match(/(0[1-9]|[12]\d|3[01])[\/\-.](0[1-9]|1[0-2])[17iIl](202[5-9]|203[0-6])/);
            if (r1 && validDMY(r1[1], r1[2], r1[3])) return `${r1[1]}/${r1[2]}/${r1[3]}`;
            // ب. DDMM/YYYY (مثل 2802/2029 أو 3110/2029 أو 55413107/2027)
            const r2 = noSpaces.match(/(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])[\/\-.](202[5-9]|203[0-6])/);
            if (r2 && validDMY(r2[1], r2[2], r2[3])) return `${r2[1]}/${r2[2]}/${r2[3]}`;
            // ج. DD[17]MM[17]YYYY أو DDMM[17]YYYY أو DD[17]MMYYYY (مثل 5312191102027 أو 805300672028 أو 1627210172028)
            const r3 = noSpaces.match(/(0[1-9]|[12]\d|3[01])[17iIl]?(0[1-9]|1[0-2])[17iIl]?(202[5-9]|203[0-6])/);
            if (r3 && validDMY(r3[1], r3[2], r3[3])) return `${r3[1]}/${r3[2]}/${r3[3]}`;
            // د. MMYYYY الملتصق بكود مثل 5302072028 -> 07/2028
            const r4 = noSpaces.match(/(0[1-9]|1[0-2])(202[5-9]|203[0-6])/);
            if (r4) return `${r4[1]}/${r4[2]}`;
        }
        return '';
    }

    function extractDateAndBatch(text, excludeTokens = []) {
        const expiry = parseUniversalExpiryDate(text, false);
        let batch = '';
        let cleaned = String(text || '');
        const exclSet = new Set((excludeTokens || []).map(x => String(x || '').trim().toUpperCase()).filter(Boolean));

        // إزالة التاريخ المكتشف فقط من النص قبل البحث عن الباتش (بدون استبدال الأسعار العشرية مثل 6.53 أو 12.50!)
        if (expiry) {
            cleaned = cleaned.replace(expiry, ' ');
        }
        const mDate = cleaned.match(/\b((?:202[5-9]|203[0-6])[\/\-](?:0?[1-9]|1[0-2])(?:[\/\-](?:0?[1-9]|[12]\d|3[01]))?|(?:0?[1-9]|[12]\d|3[01])[\/\-](?:0?[1-9]|1[0-2])[\/\-](?:20)?(?:2[5-9]|3[0-6])|(?:0?[1-9]|1[0-2])[\/\-](?:202[5-9]|203[0-6])|(?:JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)[\-\/\s]+(?:20)?(?:2[5-9]|3[0-6]))\b/i);
        if (mDate) {
            cleaned = cleaned.replace(mDate[0], ' ');
        }

        // 2. التعرف التلقائي على الباتش (قاعدة #6): حروف + أرقام مختلطة داخل نفس الكلمة (4 إلى 14 خانة)، مع استبعاد الوحدات والتركيزات والفيتامينات
        const nonBatchRe = /^(\d+(?:\.\d+)?(ML|MG|MCG|GM|G|KG|L|OZ|TAB|TABS|CAP|CAPS|PC|PCS|S|H|HR|HRS|MM|CM|IU|W|V|CC|AMP|VIAL|SYR|DRP|CRM|GEL|LOT|SPRAY|SOL)|SPF\d+|UV\d+|TYPE\d+|NO\d+|VIT\d+|B\d{1,2}|D\d|K\d|Q10|COQ10|H2O|PH\d+|STEP\d+|STAGE\d+|SIZE\d+|AGE\d+|PACK\d+|PLUS\d+|EXTRA\d+|MAX\d+|PRO\d+|MEN\d+|W\/N\d*|RIUB\d+|ESPRESSO\d+M?)$/i;

        // أولوية 1: كود مختلط (حرف واحد على الأقل + رقمين على الأقل داخل نفس الكلمة)
        const mixedMatches = cleaned.match(/\b(?=[A-Za-z0-9\-]{4,14}\b)(?=[A-Za-z0-9\-]*\d{2})(?=[A-Za-z0-9\-]*[A-Za-z])[A-Za-z0-9\-]+\b/g) || [];
        for (const bm of mixedMatches) {
            const up = bm.toUpperCase();
            if (exclSet.has(up) || nonBatchRe.test(up)) continue;
            // استبعاد الكلمات الإنجليزية الطويلة التي ينتهي بها رقم مثل ESPRESSO150M أو W/N150ML
            if (/^[A-Z]{5,}\d+[A-Z]{0,2}$/.test(up) && /\d+(M|ML|G|GM|MG|L)$/i.test(up)) continue;
            batch = up;
            break;
        }

        // أولوية 2: كود مختلط (حرفان + رقم واحد على الأقل مثل A12B أو K92X) إذا كان على السطر تاريخ صلاحية
        if (!batch && expiry) {
            const mixedAlt = cleaned.match(/\b(?=[A-Za-z0-9\-]{4,12}\b)(?=[A-Za-z0-9\-]*\d)(?=[A-Za-z0-9\-]*[A-Za-z])[A-Za-z0-9\-]+\b/g) || [];
            for (const bm of mixedAlt) {
                const up = bm.toUpperCase();
                if (exclSet.has(up) || nonBatchRe.test(up)) continue;
                batch = up;
                break;
            }
        }

        // أولوية 3: باتش رقمي غير تسلسلي (5 إلى 8 أرقام فقط) بشرط وجود تاريخ صلاحية على نفس السطر وألا يكون باركود أو كود صنف أو سنة
        if (!batch && expiry) {
            const numMatches = cleaned.match(/\b\d{5,8}\b/g) || [];
            for (const nm of numMatches) {
                if (exclSet.has(nm)) continue;
                if (isKnownCatalogBarcode(nm)) continue;
                if (/^(19|20)\d{6}$/.test(nm)) continue;
                batch = nm;
                break;
            }
        }

        return { expiry, batch };
    }

    function parseInvoicePages(pagesLines) {
        const allItems = [];
        let foundTableOnPrevPage = false;

        for (let pIdx = 0; pIdx < pagesLines.length; pIdx++) {
            const lines = pagesLines[pIdx] || [];
            if (!lines.length) continue;

            // القاعدة الثابتة: ابحث عن رأس جدول الأصناف وتجاهل كل بيانات المورد التي فوقه تماماً!
            let startIdx = findTableStartIndex(lines);
            const hasExplicitHeader = startIdx !== -1;
            if (hasExplicitHeader) {
                foundTableOnPrevPage = true;
            } else {
                startIdx = 0;
            }

            let lastItem = null;
            let pageItemsCount = 0;

            for (let i = startIdx; i < lines.length; i++) {
                const line = String(lines[i] || '').replace(/\s+/g, ' ').trim();
                if (!line || line.length < 2) continue;

                // 1. إيقاف الاستخراج فور الوصول لتذييل الإجماليات / البنك / التوقيع بعد انتهاء الأصناف
                if ((pageItemsCount > 0 || allItems.length > 0) && isTableFooterStopLine(line)) {
                    lastItem = null;
                    break;
                }

                // 2. رفض صارم لأي سطر بيانات مورد / عميل / ضريبة / عنوان / هاتف (حتى قبل فحص الباركود!)
                if (isSupplierOrMetadataLine(line)) {
                    lastItem = null;
                    continue;
                }

                // 3. تجاهل سطور تكرار عناوين الجدول
                if (countTableHeaderCategories(line) >= 3 && !/\d+\.\d{2}/.test(line)) {
                    lastItem = null;
                    continue;
                }

                // Detect barcode on this line (7 to 14 digits)
                const allDigitTokens = line.match(/\b\d{7,15}\b/g) || [];
                const validBarcodes = allDigitTokens.filter(d => isLikelyProductBarcode(d, line));

                // Check if line is a continuation of the previous item's product name
                if (validBarcodes.length === 0) {
                    const hasMoney = /\d+\.\d{2}/.test(line);
                    if (lastItem && !hasMoney && /[A-Za-z\u0600-\u06FF]{2,}/.test(line) && line.length <= 65 && !/^\d+(\s+\d+)*$/.test(line)) {
                        if (countTableHeaderCategories(line) < 2) {
                            lastItem.raw_name = (lastItem.raw_name + ' ' + line).trim();
                        }
                        continue;
                    }
                }

                if (validBarcodes.length > 0) {
                    const bc = validBarcodes[0];
                    const isKnownInCatalog = isKnownCatalogBarcode(bc);
                    const bcIdx = line.indexOf(bc);
                    const beforeBc = line.slice(0, bcIdx).trim();
                    const afterBc = line.slice(bcIdx + bc.length).trim();

                    const beforeLetters = (beforeBc.match(/[A-Za-z\u0600-\u06FF]/g) || []).length;
                    const afterLetters = (afterBc.match(/[A-Za-z\u0600-\u06FF]/g) || []).length;

                    let namePart = afterLetters >= beforeLetters ? afterBc : beforeBc;
                    let numPart = afterLetters >= beforeLetters ? beforeBc : afterBc;

                    let rawName = namePart.replace(/\b\d+\.\d{2}\b/g, ' ').replace(/\b15%\b/g, ' ').replace(/\s+/g, ' ').trim();
                    if (!rawName) rawName = bc;

                    const numTokens = (numPart.match(/\d+(?:,\d{3})*(?:\.\d+)?%?/g) || []);
                    const rawNonPct = numTokens.filter(t => !t.endsWith('%'));
                    const parsedNums = rawNonPct.map(t => ({
                        raw: t,
                        val: parseFloatSafe(t),
                        hasDecimal: t.includes('.')
                    }));
                    const cleanNums = parsedNums.map(x => x.val);
                    const pctTokens = numTokens.filter(t => t.endsWith('%')).map(t => parseFloatSafe(t));

                    // حماية إضافية: إذا لم نكن متأكدين من بداية الجدول والباركود غير موجود بالقاعدة ولا يوجد أي سعر/مبلغ على السطر -> تجاهله (رقم مستند/رخصة)
                    const hasAnyMoney = parsedNums.some(x => x.hasDecimal && x.val > 0);
                    if (!isKnownInCatalog && !hasAnyMoney && (!hasExplicitHeader && !foundTableOnPrevPage)) {
                        continue;
                    }

                    let qty = 1, bonus = 0, unitPrice = 0, disc1 = 0, disc2 = 0;

                    if (parsedNums.length >= 4 && pctTokens.includes(15)) {
                        let bestTriple = null;
                        let bestRank = -1;
                        for (let a = 0; a < parsedNums.length; a++) {
                            for (let b = 0; b < parsedNums.length; b++) {
                                if (b === a) continue;
                                for (let c = 0; c < parsedNums.length; c++) {
                                    if (c === a || c === b) continue;
                                    const qObj = parsedNums[b];
                                    const pObj = parsedNums[c];
                                    const subObj = parsedNums[a];
                                    if (Number.isInteger(qObj.val) && qObj.val >= 1 && qObj.val <= 10000 && pObj.val > 0 && subObj.val > 0) {
                                        if (Math.abs(qObj.val * pObj.val - subObj.val) <= Math.max(0.05, subObj.val * 0.01)) {
                                            let rank = 0;
                                            if (!qObj.hasDecimal) rank += 10;
                                            if (pObj.hasDecimal) rank += 8;
                                            if (subObj.hasDecimal) rank += 4;
                                            if (b < c) rank += 2;
                                            if (rank > bestRank) {
                                                bestRank = rank;
                                                bestTriple = { qty: qObj.val, unitPrice: pObj.val };
                                            }
                                        }
                                    }
                                }
                            }
                        }
                        if (bestTriple) {
                            qty = bestTriple.qty;
                            unitPrice = bestTriple.unitPrice;
                        } else {
                            unitPrice = cleanNums[cleanNums.length - 1] || 0;
                            const qObj = parsedNums.find(x => !x.hasDecimal && Number.isInteger(x.val) && x.val >= 1);
                            if (qObj) qty = qObj.val;
                        }
                    } else if (parsedNums.length >= 2) {
                        const ints = parsedNums.filter(x => !x.hasDecimal && Number.isInteger(x.val) && x.val >= 1 && x.val <= 5000);
                        const decimals = parsedNums.filter(x => x.hasDecimal && x.val > 0);
                        if (ints.length) qty = ints[0].val;
                        if (decimals.length) unitPrice = decimals[0].val;
                        else if (cleanNums.length >= 2) unitPrice = cleanNums[1];
                    } else if (cleanNums.length === 1) {
                        if (!parsedNums[0].hasDecimal && Number.isInteger(cleanNums[0]) && cleanNums[0] < 500) qty = cleanNums[0];
                        else unitPrice = cleanNums[0];
                    }

                    const nonVatPcts = pctTokens.filter(p => p !== 15 && p > 0 && p < 100);
                    if (nonVatPcts.length >= 1) disc1 = nonVatPcts[0];
                    if (nonVatPcts.length >= 2) disc2 = nonVatPcts[1];

                    const { expiry, batch } = extractDateAndBatch(line.replace(bc, ' '));

                    const itemObj = {
                        raw_name: rawName,
                        barcode: bc,
                        gtin: bc.length === 14 ? bc : '',
                        item_code: '',
                        quantity: qty,
                        bonus,
                        invoice_price: unitPrice,
                        cost_price: unitPrice,
                        discount_1: disc1,
                        discount_2: disc2,
                        batch_number: batch,
                        expiry_date: expiry
                    };
                    allItems.push(itemObj);
                    lastItem = itemObj;
                    pageItemsCount++;
                    continue;
                }

                // No barcode on line: ONLY accept inside the detected items table (or if page 2+ continuing table) AND never from top supplier header!
                if (!hasExplicitHeader && !foundTableOnPrevPage && i < Math.min(10, Math.floor(lines.length * 0.35))) {
                    continue;
                }
                const decMatches = line.match(/\b\d+\.\d{2}\b/g) || [];
                const hasDrugName = /[A-Za-z]{3,}|[\u0621-\u064A]{3,}/.test(line);
                if (decMatches.length >= 2 && hasDrugName && !/(total|vat|tax|subtotal|balance|credit|إجمالي|ضريبة|المجموع|رصيد|خصم إجمالي)/i.test(line)) {
                    const { expiry, batch } = extractDateAndBatch(line);
                    const stripped = line
                        .replace(/\b\d+(?:,\d{3})*\.\d{2}\b/g, ' ')
                        .replace(/\b\d+%\b/g, ' ')
                        .replace(expiry || '___NONE___', ' ')
                        .replace(/^\d{1,3}\s+/, '')
                        .replace(/\s+/g, ' ').trim();
                    if (stripped.length >= 3 && !isSupplierOrMetadataLine(stripped)) {
                        const nums = (line.match(/\b\d+(?:\.\d+)?\b/g) || []).map(parseFloatSafe);
                        const qty = nums.find(n => Number.isInteger(n) && n >= 1 && n <= 1000) || 1;
                        const unitPrice = parseFloatSafe(decMatches[0]);
                        const itemObj = {
                            raw_name: stripped,
                            barcode: '',
                            gtin: '',
                            item_code: '',
                            quantity: qty,
                            bonus: 0,
                            invoice_price: unitPrice,
                            cost_price: unitPrice,
                            discount_1: 0,
                            discount_2: 0,
                            batch_number: batch,
                            expiry_date: expiry
                        };
                        allItems.push(itemObj);
                        lastItem = itemObj;
                        pageItemsCount++;
                    }
                }
            }
        }
        return allItems;
    }

    function parseInvoiceTextLines(lines) {
        return parseInvoicePages([lines]);
    }

    async function parsePdfInvoiceFile(file) {
        if (typeof pdfjsLib === 'undefined') {
            throw new Error('مكتبة قراءة ملفات PDF (PDF.js) غير محمّلة. تأكد من الاتصال بالإنترنت.');
        }
        const arrayBuffer = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(arrayBuffer) }).promise;

        const pagesLines = [];
        const pagesVisualRows = [];
        let totalExtractedChars = 0;

        for (let pNum = 1; pNum <= pdf.numPages; pNum++) {
            const page = await pdf.getPage(pNum);
            const textContent = await page.getTextContent();
            const spans = [];
            for (const it of textContent.items) {
                const str = String(it.str || '').trim();
                if (!str) continue;
                const tx = it.transform; // [scaleX, skewY, skewX, scaleY, x, y]
                const x = tx[4];
                const y = tx[5];
                const w = Math.max(Number(it.width) || (str.length * 4.5), 4);
                spans.push({ str, x, xEnd: x + w, xCenter: x + w / 2, y, w });
            }
            if (!spans.length) {
                pagesLines.push([]);
                pagesVisualRows.push([]);
                continue;
            }

            spans.sort((a, b) => b.y - a.y || a.x - b.x);
            const rows = [];
            for (const sp of spans) {
                let placed = false;
                for (const row of rows) {
                    // تسامح رأسي دقيق 4.0px لمنع اندماج سطرين متقاربين في الفواتير الكثيفة (120+ صنف)
                    if (Math.abs(row.y - sp.y) <= 4.0) {
                        row.spans.push(sp);
                        placed = true;
                        break;
                    }
                }
                if (!placed) rows.push({ y: sp.y, spans: [sp] });
            }
            const pLines = [];
            const vRows = [];
            for (const row of rows) {
                row.spans.sort((a, b) => a.x - b.x);
                const joined = row.spans.map(s => s.str).join(' ');
                pLines.push(joined);
                vRows.push({ y: row.y, spans: row.spans, text: joined });
                totalExtractedChars += joined.length;
            }
            pagesLines.push(pLines);
            pagesVisualRows.push(vRows);
        }

        // المحرك الشامل متعدد المراحل (يعمل على أي شركة وأي تصميم فاتورة!):
        let isOcrSource = false;
        let items = extractItemsUsingVisualColumns(pagesVisualRows);

        if (items.length === 0) {
            items = parseMultiLinePharmaBlocks(pagesLines);
        }
        if (items.length === 0) {
            items = parseInvoicePages(pagesLines);
        }

        // إذا كان ملف PDF مصوّراً (سكان بدون طبقة نصية)، نشغّل القراءة الضوئية OCR لكل الصفحات بدون حد أقصى مع فصل صارم لبيانات المورد!
        let ocrScaleUsed = 2.6;
        if (items.length === 0 && totalExtractedChars < 40) {
            isOcrSource = true;
            const ocrRes = await runBrowserOcrOnPdf(pdf);
            ocrScaleUsed = ocrRes.ocrScale || 2.6;
            // أولاً: محرك الأعمدة البصرية (إذا كانت ترويسات الأعمدة مقروءة بالكامل)
            const visualOcrItems = extractItemsUsingVisualColumns(ocrRes.pagesVisualRows);
            // ثانياً: محرك الجداول المصوّرة العمودية العالمي (يفصل بيانات المورد العلوية عند الشريط الفاصل ويقرأ الأصناف المتراصة طولياً 1-أو-2 سطر!)
            const scannedColItems = parseScannedColumnarTable(ocrRes.pagesVisualRows, ocrRes.pagesMeta);
            // إنقاذ تلقائي فائق الدقة (PSM 7) لأي صف مالي مؤكد شُوّه اسمه الإنجليزي بفعل القلم أو خط الجدول!
            if (scannedColItems.some(it => it._rescueBox)) {
                await rescueGarbledScannedItemNames(scannedColItems, ocrRes.pagesMeta);
            }
            if (scannedColItems.length >= Math.max(2, visualOcrItems.length)) {
                items = scannedColItems;
            } else if (visualOcrItems.length > 0) {
                items = visualOcrItems;
            }
            if (items.length === 0) items = parseMultiLinePharmaBlocks(ocrRes.pagesLines);
            if (items.length === 0) items = parseInvoicePages(ocrRes.pagesLines);
        }

        // ترقيم كل بند مستخرج عالمياً (1..N) وتجميعه حسب رقم صفحته لعرض وطباعة الترقيم على كل صفحات الفاتورة (قاعدة #2 و #3)
        const itemsByPage = new Map();
        items.forEach((it, idx) => {
            const pIdx = Number.isInteger(it._pageIndex) ? it._pageIndex : 0;
            if (!itemsByPage.has(pIdx)) itemsByPage.set(pIdx, []);
            itemsByPage.get(pIdx).push({ num: idx + 1, y: it._y, item: it });
        });

        // تصيير جميع صفحات الـ PDF مع طباعة أرقام الأصناف (#1, #2, #3...) مباشرة على هامش كل صفحة!
        const previewPages = [];
        const renderScale = pdf.numPages > 8 ? 1.2 : 1.45;
        for (let pNum = 1; pNum <= pdf.numPages; pNum++) {
            try {
                const page = await pdf.getPage(pNum);
                const vp = page.getViewport({ scale: renderScale });
                const canvas = document.createElement('canvas');
                canvas.width = vp.width;
                canvas.height = vp.height;
                const ctx = canvas.getContext('2d');
                await page.render({ canvasContext: ctx, viewport: vp }).promise;

                const pageEntries = itemsByPage.get(pNum - 1) || [];

                // طباعة شارة ترقيم واضحة (#1, #2, ...) بجانب كل صنف على صفحة الـ PDF لمقارنة العدد بصرياً فوراً
                if (pageEntries.length > 0) {
                    ctx.save();
                    for (const entry of pageEntries) {
                        if (typeof entry.y !== 'number' || isNaN(entry.y)) continue;
                        let cy;
                        if (isOcrSource) {
                            // في OCR كانت y = -canvasY على مقياس ocrScaleUsed
                            cy = (-entry.y) * (renderScale / ocrScaleUsed);
                        } else {
                            const pt = vp.convertToViewportPoint(0, entry.y);
                            cy = pt[1];
                        }
                        if (cy < 12 || cy > vp.height - 8) continue;

                        // خط إرشادي خفيف جداً عبر السطر لتسهيل المراجعة البصرية
                        ctx.strokeStyle = 'rgba(79, 70, 229, 0.16)';
                        ctx.lineWidth = 1;
                        ctx.beginPath();
                        ctx.moveTo(4, cy);
                        ctx.lineTo(vp.width - 4, cy);
                        ctx.stroke();

                        // شارة رقم الصنف على الهامش الأيمن (واضحة دون طمس بيانات الفاتورة)
                        const label = String(entry.num);
                        ctx.font = 'bold 11px monospace';
                        const tw = ctx.measureText(label).width;
                        const bw = Math.max(22, tw + 10);
                        const bh = 16;
                        const bx = vp.width - bw - 3;
                        const by = cy - bh / 2 - 2;

                        ctx.fillStyle = 'rgba(67, 56, 202, 0.92)';
                        ctx.beginPath();
                        if (ctx.roundRect) ctx.roundRect(bx, by, bw, bh, 4);
                        else ctx.rect(bx, by, bw, bh);
                        ctx.fill();

                        ctx.fillStyle = '#ffffff';
                        ctx.textAlign = 'center';
                        ctx.textBaseline = 'middle';
                        ctx.fillText(label, bx + bw / 2, by + bh / 2 + 0.5);
                    }
                    ctx.restore();
                }

                const dataUrl = canvas.toDataURL('image/jpeg', 0.82);
                previewPages.push({
                    page: pNum,
                    total_pages: pdf.numPages,
                    url: dataUrl,
                    items_count: pageEntries.length,
                    start_num: pageEntries.length ? pageEntries[0].num : null,
                    end_num: pageEntries.length ? pageEntries[pageEntries.length - 1].num : null
                });
            } catch (e) {
                console.warn(`[StaticEngine] PDF page ${pNum} render warning:`, e);
            }
        }

        return {
            items,
            previewUrl: previewPages.length ? previewPages[0].url : null,
            previewPages,
            totalPages: pdf.numPages
        };
    }

    async function ensureTesseract() {
        if (window.Tesseract) return window.Tesseract;
        await new Promise((resolve, reject) => {
            const s = document.createElement('script');
            s.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';
            s.onload = resolve;
            s.onerror = () => reject(new Error('تعذر تحميل محرك القراءة الضوئية (OCR) من الإنترنت.'));
            document.head.appendChild(s);
        });
        return window.Tesseract;
    }

    // تعديل ميل الصفحات الممسوحة ضوئياً تلقائياً (Auto-Deskew ±3.5°) لضمان محاذاة يمين ويسار كل صف 100%
    function estimateAndDeskewCanvas(srcCanvas) {
        const sw = 360;
        const sh = Math.round(srcCanvas.height * (sw / Math.max(srcCanvas.width, 1)));
        const sc = document.createElement('canvas');
        sc.width = sw; sc.height = sh;
        const sctx = sc.getContext('2d', { willReadFrequently: true });
        sctx.drawImage(srcCanvas, 0, 0, sw, sh);
        const sd = sctx.getImageData(0, 0, sw, sh).data;
        const pts = [];
        for (let y = Math.floor(sh * 0.22); y < Math.floor(sh * 0.90); y++) {
            for (let x = Math.floor(sw * 0.05); x < Math.floor(sw * 0.95); x++) {
                const idx = (y * sw + x) * 4;
                const r = sd[idx], g = sd[idx + 1], b = sd[idx + 2];
                if ((b - r >= 18 && b - g >= 8) || (r - b >= 28 && r - g >= 20)) continue;
                const lum = (r * 77 + g * 150 + b * 29) >> 8;
                if (lum < 175) pts.push(x - sw / 2, y - sh / 2);
            }
        }
        if (pts.length < 400) return 0;
        let bestAngle = 0, bestVar = -1;
        const bins = new Int32Array(sh + 40);
        const midY = Math.floor(sh / 2) + 20;
        for (let deg = -3.5; deg <= 3.501; deg += 0.25) {
            const rad = deg * Math.PI / 180;
            const sinA = Math.sin(rad), cosA = Math.cos(rad);
            bins.fill(0);
            for (let k = 0; k < pts.length; k += 2) {
                const ry = Math.round(pts[k] * sinA + pts[k + 1] * cosA) + midY;
                if (ry >= 0 && ry < bins.length) bins[ry]++;
            }
            let v = 0;
            for (let i = 0; i < bins.length; i++) v += bins[i] * bins[i];
            if (v > bestVar) { bestVar = v; bestAngle = deg; }
        }
        if (Math.abs(bestAngle) < 0.25) return 0;

        // تدوير الصورة بمقدار الميل المكتشف
        const tmp = document.createElement('canvas');
        tmp.width = srcCanvas.width; tmp.height = srcCanvas.height;
        tmp.getContext('2d').drawImage(srcCanvas, 0, 0);
        const ctx = srcCanvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, srcCanvas.width, srcCanvas.height);
        ctx.save();
        ctx.translate(srcCanvas.width / 2, srcCanvas.height / 2);
        ctx.rotate(bestAngle * Math.PI / 180);
        ctx.drawImage(tmp, -srcCanvas.width / 2, -srcCanvas.height / 2);
        ctx.restore();
        return bestAngle;
    }

    // تجهيز صورة الفاتورة المصورة للـ OCR:
    // 1. تعديل ميل الصفحة (Auto-Deskew)
    // 2. إزالة علامات القلم الأزرق والأحمر والأختام الملونة فوق الأسعار والأسماء!
    // 3. إزالة خطوط الجدول الرفيعة فقط (مع الحفاظ على ترويسة الجدول المظللة!) + تباين تكيّفي لكل سطر
    function preprocessCanvasForOcr(canvas) {
        estimateAndDeskewCanvas(canvas);
        const ctx = canvas.getContext('2d', { willReadFrequently: true });
        const W = canvas.width;
        const H = canvas.height;
        const imgData = ctx.getImageData(0, 0, W, H);
        const d = imgData.data;
        const gray = new Uint8Array(W * H);
        for (let i = 0, j = 0; i < d.length; i += 4, j++) {
            const r = d[i], g = d[i + 1], b = d[i + 2];
            // إزالة حبر القلم الأزرق (علامات الصح والأختام) والحبر الأحمر تماماً قبل الـ OCR!
            const isBluePen = (b - r >= 18) && (b - g >= 8);
            const isRedPen = (r - b >= 28) && (r - g >= 20);
            gray[j] = (isBluePen || isRedPen) ? 255 : ((r * 77 + g * 150 + b * 29) >> 8);
        }

        // حفظ نسخة رمادية نظيفة (مُزال منها القلم الأزرق/الأحمر فقط دون تباين حاد) لاستخدامها في الإنقاذ الدقيق لأسماء الأصناف المشوّهة
        const cleanCanvas = document.createElement('canvas');
        cleanCanvas.width = W;
        cleanCanvas.height = H;
        const cleanCtx = cleanCanvas.getContext('2d');
        const cleanImg = cleanCtx.createImageData(W, H);
        const cd = cleanImg.data;
        for (let idx = 0; idx < gray.length; idx++) {
            const v = gray[idx];
            const di = idx * 4;
            cd[di] = cd[di + 1] = cd[di + 2] = v;
            cd[di + 3] = 255;
        }
        cleanCtx.putImageData(cleanImg, 0, 0);

        // 1. كشف الشريط المظلل الفاصل لترويسة الجدول (يقع دائماً أسفل بيانات المورد في الربع العلوي 12%..45% من الصفحة)
        const rowGrayFrac = new Float32Array(H);
        for (let y = 0; y < H; y++) {
            let gr = 0;
            const off = y * W;
            for (let x = 0; x < W; x++) {
                const v = gray[off + x];
                if (v >= 145 && v <= 235) gr++;
            }
            rowGrayFrac[y] = gr / W;
        }
        let shadedBand = null;
        let sStart = -1;
        for (let y = Math.floor(H * 0.12); y <= Math.floor(H * 0.46); y++) {
            if (rowGrayFrac[y] >= 0.45) {
                if (sStart === -1) sStart = y;
            } else {
                if (sStart !== -1 && (y - sStart) >= 18) {
                    shadedBand = [sStart, y - 1];
                    break;
                }
                sStart = -1;
            }
        }

        // 2. مسح خطوط الجدول الرفيعة فقط (أفقية >= 85px ورأسية >= 65px) لمنع تشويه الحروف والأرقام مع إبقاء نص الترويسة سليماً
        const isThinLine = new Uint8Array(W * H);
        const minHRun = Math.max(70, Math.round(W * 0.055));
        const minVRun = Math.max(55, Math.round(H * 0.03));
        for (let y = 4; y < H - 4; y++) {
            const off = y * W;
            let run = -1;
            for (let x = 0; x <= W; x++) {
                const isBorder = x < W && gray[off + x] < 175 && (gray[(y - 4) * W + x] > 180 || gray[(y + 4) * W + x] > 180);
                if (isBorder) {
                    if (run === -1) run = x;
                } else {
                    if (run !== -1 && (x - run) >= minHRun) {
                        for (let k = run; k < x; k++) isThinLine[off + k] = 1;
                    }
                    run = -1;
                }
            }
        }
        for (let x = 4; x < W - 4; x++) {
            let run = -1;
            for (let y = 0; y <= H; y++) {
                const isBorder = y < H && gray[y * W + x] < 175 && (gray[y * W + (x - 4)] > 180 || gray[y * W + (x + 4)] > 180);
                if (isBorder) {
                    if (run === -1) run = y;
                } else {
                    if (run !== -1 && (y - run) >= minVRun) {
                        for (let k = run; k < y; k++) isThinLine[k * W + x] = 1;
                    }
                    run = -1;
                }
            }
        }

        // 3. تحسين التباين التكيّفي لكل سطر (يُظهر الترويسة المظللة والأسطر الباهتة أسفل الصفحة بوضوح تام)
        for (let y = 0; y < H; y++) {
            const off = y * W;
            let bgSum = 0, bgCnt = 0;
            for (let x = 20; x < W - 20; x += 8) {
                const v = gray[off + x];
                if (v > 140) { bgSum += v; bgCnt++; }
            }
            const bg = bgCnt > 10 ? (bgSum / bgCnt) : 240;
            const hiCut = Math.max(170, bg - 22);
            const loCut = Math.max(40, bg - 130);
            const span = Math.max(30, hiCut - loCut);
            for (let x = 0; x < W; x++) {
                const idx = off + x;
                let v = gray[idx];
                if (isThinLine[idx]) {
                    v = 255;
                } else {
                    v = v >= hiCut ? 255 : (v <= loCut ? 0 : Math.round((v - loCut) * 255 / span));
                }
                const di = idx * 4;
                d[di] = d[di + 1] = d[di + 2] = v;
                d[di + 3] = 255;
            }
        }
        ctx.putImageData(imgData, 0, 0);
        return { W, H, shadedBand, cleanCanvas };
    }

    function tesseractDataToVisualRows(data) {
        const linesObj = (data && Array.isArray(data.lines)) ? data.lines : [];
        if (linesObj.length > 0) {
            const vRows = [];
            const lines = [];
            for (const l of linesObj) {
                const rawWords = Array.isArray(l.words) ? l.words : [];
                const spans = [];
                for (const w of rawWords) {
                    const str = String(w.text || '').replace(/[\u200E\u200F\u202A-\u202E]/g, '').trim();
                    if (!str || !w.bbox) continue;
                    const x = w.bbox.x0;
                    const xEnd = w.bbox.x1;
                    const y = -((w.bbox.y0 + w.bbox.y1) / 2);
                    spans.push({ str, x, xEnd, xCenter: (x + xEnd) / 2, y, w: Math.max(4, xEnd - x) });
                }
                if (!spans.length) continue;
                spans.sort((a, b) => a.x - b.x);
                const rowY = l.bbox ? -((l.bbox.y0 + l.bbox.y1) / 2) : spans[0].y;
                const txt = spans.map(s => s.str).join(' ');
                vRows.push({ y: rowY, spans, text: txt });
                lines.push(txt);
            }
            vRows.sort((a, b) => b.y - a.y);
            return { lines: vRows.map(r => r.text), vRows };
        }
        const words = (data && Array.isArray(data.words)) ? data.words : [];
        if (!words.length) {
            const lines = (data && data.text) ? data.text.split(/\r?\n/) : [];
            return { lines, vRows: [] };
        }
        const spans = [];
        for (const w of words) {
            const str = String(w.text || '').replace(/[\u200E\u200F\u202A-\u202E]/g, '').trim();
            if (!str || !w.bbox) continue;
            const x = w.bbox.x0;
            const xEnd = w.bbox.x1;
            const y = -((w.bbox.y0 + w.bbox.y1) / 2);
            spans.push({ str, x, xEnd, xCenter: (x + xEnd) / 2, y, w: Math.max(4, xEnd - x) });
        }
        spans.sort((a, b) => b.y - a.y || a.x - b.x);
        const rows = [];
        for (const sp of spans) {
            let placed = false;
            for (const row of rows) {
                if (Math.abs(row.y - sp.y) <= 12) {
                    row.spans.push(sp);
                    placed = true;
                    break;
                }
            }
            if (!placed) rows.push({ y: sp.y, spans: [sp] });
        }
        const vRows = [];
        const lines = [];
        for (const row of rows) {
            row.spans.sort((a, b) => a.x - b.x);
            const txt = row.spans.map(s => s.str).join(' ');
            vRows.push({ y: row.y, spans: row.spans, text: txt });
            lines.push(txt);
        }
        return { lines, vRows };
    }

    // المحرك العالمي للفواتير المصوّرة (Scanned PDF / Image):
    // قاعدة ثابتة (طلب المستخدم #2): بيانات المورد أعلى الفاتورة -> فاصل ترويسة الجدول -> صفوف الأصناف الطولية أسفل الفاصل حتى تذييل الإجمالي!
    function parseScannedColumnarTable(pagesVisualRows, pagesMeta = []) {
        const allItems = [];
        const headerSignalRe = /(item\s*name|tem\s*[mn]ame|itan\s*name|item[\s._]*no|item\s*code|mem\s*code|exp\s*date|exppate|description|descmption|unit\s*price|unit\s*pric|public\s*price|final\s*t[oa]t|first\s*taal|total\s*price|vat\s*%|%vat|\bqty\b|quantity|disc\s*1|barcode|batch|expiry|اسم\s*الصنف|بيان\s*الصنف|الكمية|السعر|الاجمالي|الضريبة)/i;
        const footerStopRe = /(grand\s*total|net\s*total|invoice\s*total|total\s*amount|total\s*before|total\s*after|sub\s*total|subtotal|amount\s*due|balance\s*due|scanned\s*by|camera\s*scanner|camscanner|bank\s*details|iban|receiver\s*signature|store\s*manager|salesman\s*-|اجمالي\s*الفاتور|صافي\s*الفاتور|فقط\s*لا\s*غير)/i;
        const pharmaTokenRe = /\b(\d+(?:\.\d+)?\s*(?:MG|MCG|GM|G|ML|L|IU|%|TAB|TABS|CAP|CAPS|FCTAB|SACH|AMP|VIAL|PC|PCS|PACK|DROP|DROPS|OVLS?|OVULES?)|SYRUP|SYP|SUSP|SPRAY|DROPS|CREAM|GEL|EMULGEL|LOTION|OINT|SHAMPOO|WASH|SOAP|POWDER|SOLUTION|TABLET|CAPSULE|INJ|NASAL|ORAL|TOPICAL|FORTE|PLUS|EXTRA|ADULT|CHILD|OMEGA|VIT|VITAMIN|PROTECT|MENTHOL|PEPPERMINT|MELATONIN|ASPIRIN|AUGMENTIN|CLARITINE|OTRIVIN|SOLPADEINE|PANADOL|MEGAMOX|KLACID|KLAVOX|AERIUS|DISPRIN|DIZINIL|FEROGLOBIN|PROSPAN|PULMICORT|RELAXON|THIOTACID|TABOCINE|TRIOPAN|SOLVEX|NEUROVIT|MUCOSOLVAN|MENTEX|KAFOSED|PREDO|NEORIN|NEVOTIC|COXICAM|EZIPAN|EXYLIN|DRAMYLIN|FENAM|GUAPHAN|DEXTROKUF|PROPOLSAFT|AQUAMARINE|SALINOSE|ATROSOL|ATROSQL|AVALON|AVOTRENE|EZILAX|GAVISCON|MIKOZAL|GYNOMIKOZAL|HYFRESH|URIC|PROF|REPARIL|SINEO|TENORYL|FENISTIL)\b/i;

        function isFooterRow(txt, canvasY, H) {
            if (!txt) return false;
            if (footerStopRe.test(txt)) return true;
            // سطر ترقيم الصفحة أسفل الفاتورة مثل "Page 1 of 2" أو "1/3 22/11/2026"
            if (/\bpage\s*\d+\s*of\s*\d+\b/i.test(txt)) return true;
            if (/\b\d{1,2}\s*\/\s*\d{1,2}\s+\d{1,2}[\/\-1]\d{1,2}[\/\-1]20\d{2}\b/.test(txt)) return true;
            // سطر ملخص إجماليات كبير (رقمان أو أكثر بفاصلة آلاف مثل 17,076.65 و 5,699.16 بدون اسم دواء وبدون أعمدة بند فاتورة)
            const bigTotals = txt.match(/\b\d{1,3},\d{3}\.\d{2}\b/g) || [];
            const looksLikeItemRow = pharmaTokenRe.test(txt) || /\b(EA|btach|brach|buach|batch|bach)\b/i.test(txt) || /\b\d{2}[.\-\/]202\d\b/.test(txt) || /\b\d{6,8}\b/.test(txt) || /\b0\.00?\b/.test(txt);
            if (bigTotals.length >= 2 && !looksLikeItemRow) return true;
            if (bigTotals.length >= 1 && canvasY > H * 0.45 && !/[A-Z]{4,}/.test(txt) && !looksLikeItemRow) return true;
            // أسفل 91% من الصفحة بدون اسم دواء واضح
            if (H > 0 && canvasY > H * 0.91 && !pharmaTokenRe.test(txt)) return true;
            return false;
        }

        // استخراج الباتش المسبوق بكلمة Batch # / Btach # / Brach # / Buch # (مثل فواتير ميادين وشركات الأدوية السعودية)
        function extractPrefixedBatchAndCleanName(leftStr) {
            let s = String(leftStr || '').replace(/[\u200E\u200F]/g, '').replace(/[|¦\[\]{}«»“”"'`~_=\\]/g, ' ').replace(/\s+/g, ' ').trim();
            let batch = '';
            const mBatch = s.match(/\b(?:b[truao]?[a-z]{1,4}\s*#|btach|bach|brach|buach|buchs?|bwcn|wcn|tach|pach|puch|rach|ach|lotacns|omuche)\s*#?\s*([A-Za-z0-9]{4,12})[,.:;]?\s+(.*)$/i);
            if (mBatch) {
                const bCand = mBatch[1].replace(/[^A-Za-z0-9]/g, '').toUpperCase();
                if (bCand.length >= 4 && /\d/.test(bCand)) {
                    batch = bCand;
                }
                s = mBatch[2] || '';
            }
            return { batch, rest: s };
        }

        function cleanLeftName(rawLeft) {
            let s = String(rawLeft || '')
                .replace(/[\u200E\u200F]/g, '')
                .replace(/[|¦\[\]{}«»“”"'`~_=\\]/g, ' ')
                .replace(/\s+/g, ' ')
                .trim();
            // إزالة بادئة الباتش والكود الملتصق بها إن وجدت (مثل "Btach # 158285 ATROSOL..." -> "ATROSOL...")
            const pb = extractPrefixedBatchAndCleanName(s);
            if (pb.rest && pb.rest.length >= 4) s = pb.rest;
            // إزالة رقم التسلسل أو رموز تشويش الحدود اليسرى في بداية السطر (مثل "Tl ", "Z ", "ll ", "3 ", "18 ", "n ", "a ")
            for (let pass = 0; pass < 3; pass++) {
                s = s.replace(/^(?:\d{1,3}|[a-z]{1,2}|[A-Z]|[*+!?:;.,\-—•]+)\s+/, '').trim();
                s = s.replace(/^(?:Tl|ll|ii|TT|IT|Ee|ik|os|ed|hd|ec|ar|ap|a1|a2)\s+/i, '').trim();
            }
            // تصحيح فواصل الوحدات المقطوعة وأخطاء OCR الشائعة
            s = s
                .replace(/(\d)\s*M\s+G\b/g, '$1MG')
                .replace(/(\d)\s*M\s+L\b/g, '$1ML')
                .replace(/(\d{2,4})[%#]1?G\b/gi, '$1MG')
                .replace(/\b[G6][O0][O0]MG\b/gi, '600MG')
                .replace(/\b(\d{1,4})[Mm][.!]?(?=\s|$)/g, '$1ML')
                .replace(/\bOROPS\b/g, 'DROPS')
                .replace(/\bAUP\b/g, 'AMP')
                .replace(/([A-Z]{4,})(EMULGEL|GEL|CREAM|SYRUP|SYP|TABS?|CAPS?|DROPS|SPRAY|AMP|OVLS?)\b/g, '$1 $2')
                .replace(/([A-Z]{4,})(GEL)(O\.|0\.)/g, '$1 $2 0.')
                .replace(/\bO\.(\d+%)/g, '0.$1')
                .replace(/(\d)X0(\d)[sS]ML\b/g, '$1X0.$25ML')
                .replace(/([A-Z]{3,})\s+(\d+(?:\.\d+)?(?:MG|MCG|GM|ML|TAB|TABS|CAP|CAPS|OVLS?))/g, '$1 $2')
                .replace(/([A-Z]{4,})(\d+(?:\.\d+)?(?:MG|MCG))\b/g, '$1 $2')
                .replace(/\b30cA[®P]?\b/gi, '30CAP')
                .replace(/\bSML\b/g, '5ML')
                .replace(/\b15MG[\\/]5ML\b/gi, '15MG/5ML')
                .replace(/\bMEGAM\s+OX\b/g, 'MEGAMOX')
                .replace(/\bDRAM\s+YLIN\b/g, 'DRAMYLIN')
                .replace(/\bOTRIVIN0\./g, 'OTRIVIN 0.')
                .replace(/\bJPMELATONIN\b/g, 'JP MELATONIN')
                .replace(/\b3567T?MG\b/g, '3 567MG')
                .replace(/\b360CAP\b/g, '3 60CAP')
                .replace(/\bAERIUSSMG\b/g, 'AERIUS 5MG')
                .replace(/\bNEORIN\s+SMG\b/g, 'NEORIN 5MG')
                .replace(/\bATROSQL\b/g, 'ATROSOL')
                .replace(/\bOEXTROKU[FS]\b/g, 'DEXTROKUF')
                .replace(/\bJvaow\b/gi, 'AVALON')
                .replace(/\bCYNO\b/g, 'GYNO')
                .replace(/\bMIKCZAL\b/g, 'MIKOZAL')
                .replace(/\bGYNOMIKOZAL\b/g, 'GYNO MIKOZAL')
                .replace(/\b30VLS\b/g, '3 OVLS')
                .replace(/\b(?:40|HO|MO|N0)\s+URIC\b/g, 'NO URIC')
                .replace(/\b(\d{1,3})\s+TAG\b/g, '$1 TAB')
                .replace(/\bORA!\s+DROPS\b/g, 'ORAL DROPS')
                .replace(/\s*\(?f?enis[a-z!]*\)?(?:\s+[A-Z])?\s*$/gi, '')
                .replace(/\bTENORYL10\b/g, 'TENORYL 10')
                .replace(/\bTENORVL/g, 'TENORYL')
                .replace(/\s+/g, ' ')
                .trim();
            return s;
        }

        function isValidScannedItemName(cleanName) {
            if (!cleanName || cleanName.length < 5) return false;
            if (isSupplierOrMetadataLine(cleanName)) return false;
            if (headerSignalRe.test(cleanName)) return false;
            // رفض سطور التاريخ/السطور الفرعية العربية المشوّهة بالإنجليزي
            if (/^\d{3,5}\s+\d{1,2}[\/\-]/.test(cleanName)) return false;
            if (/\b\d{1,2}[\/\-]\d{1,2}[\/\-]20\d{2}\b/.test(cleanName) && !pharmaTokenRe.test(cleanName)) return false;

            const upperWords = (cleanName.match(/\b[A-Z]{3,}\b/g) || []).filter(w => !/^(THE|AND|FOR|VAT|TAX|NET|QTY|INV|GLN|NO|CO|LLC|LTD|SAR|SR|ITEM|NAME|TOTAL|FINAL|PRICE|DISC|BATCH|EXP|DATE|PAGE)$/.test(w));
            const longUpperWords = upperWords.filter(w => w.length >= 4);
            const hasPharma = pharmaTokenRe.test(cleanName);
            const alphaChars = (cleanName.match(/[A-Za-z]/g) || []).length;
            const upperChars = (cleanName.match(/[A-Z]/g) || []).length;
            // يجب أن يكون الاسم غالباً بحروف كبيرة (أسماء الأدوية الإنجليزية) أو يحتوي على دلالة دوائية/عبوة واضحة
            if (hasPharma && upperWords.length >= 1 && alphaChars >= 5) return true;
            if (longUpperWords.length >= 1 && upperWords.length >= 2 && upperChars >= 7 && (upperChars / Math.max(alphaChars, 1)) >= 0.65) return true;
            return false;
        }

        function parseScannedRightNumbers(rightSpans, W) {
            // تقسيم أرقام الجهة اليمنى إلى رموز مع موقعها الأفقي النسبي X/W
            const tokens = [];
            for (const sp of rightSpans) {
                const raw = String(sp.str || '').replace(/[|¦\[\]{}()~°©®]/g, '').replace(/,/g, '.').trim();
                if (!raw || !/\d/.test(raw)) continue;
                const m = raw.match(/^\d+(?:\.\d{1,3})?$/);
                if (!m) continue;
                const val = parseFloat(m[0]);
                if (isNaN(val) || val >= 100000) continue;
                tokens.push({
                    raw: m[0],
                    val,
                    hasDec: m[0].includes('.'),
                    xr: sp.xCenter / Math.max(W, 1)
                });
            }
            return tokens;
        }

        function extractExpiryFromSubrow(txt) {
            return parseUniversalExpiryDate(txt, true);
        }

        function extractBatchFromSubrow(spans, W, excludeTokens) {
            const excl = new Set((excludeTokens || []).map(x => String(x || '').toUpperCase()));
            const nonBatchRe = /^(?:100|200|300|500|202\d|10ML|20ML|70ML|100ML|120ML|125ML|10TAB|14TAB|18TAB|20TAB|30TAB|60TAB|10CAP|20CAP|30CAP|60CAP|5MG|10MG|50MG|81MG|100MG|228MG|300MG|312MG|457MG|500MG|625MG|1GM)$/i;
            // الباتش في الفواتير المصوّرة يقع عادة في المنطقة الوسطى-اليمنى (0.42W .. 0.70W)
            const midSpans = spans.filter(s => s.xCenter >= W * 0.36 && s.xCenter <= W * 0.72);
            for (const sp of midSpans) {
                const tok = String(sp.str || '').replace(/[^A-Za-z0-9\-]/g, '').toUpperCase();
                if (tok.length < 4 || tok.length > 12) continue;
                if (excl.has(tok) || nonBatchRe.test(tok)) continue;
                if (/^(0[1-9]|[12]\d|3[01])(0[1-9]|1[0-2])202\d$/.test(tok)) continue;
                // كود مختلط حروف+أرقام (أقوى إشارة باتش!) أو رقمي غير تسلسلي من 5-8 أرقام
                const hasL = /[A-Z]/.test(tok);
                const hasD = /\d/.test(tok);
                if (hasL && hasD && (tok.match(/\d/g) || []).length >= 1) return tok;
                if (!hasL && /^\d{5,8}$/.test(tok) && !/^202\d/.test(tok)) return tok;
            }
            return '';
        }

        for (let pIdx = 0; pIdx < pagesVisualRows.length; pIdx++) {
            const vRows = pagesVisualRows[pIdx] || [];
            if (!vRows.length) continue;
            const meta = pagesMeta[pIdx] || {};
            const W = meta.W || 1547;
            const H = meta.H || 2189;
            const shadedBand = meta.shadedBand || null;

            // 1. إيجاد الفاصل الصارم بين بيانات المورد العلوية وبداية جدول الأصناف!
            let headerEndIdx = -1;
            const maxHeaderScan = Math.min(vRows.length, 32);
            for (let i = 0; i < maxHeaderScan; i++) {
                const r = vRows[i];
                const cy = -r.y;
                if (cy > H * 0.48) break;
                if (headerSignalRe.test(r.text)) {
                    headerEndIdx = i;
                    // تخطي سطر الترويسة الفرعي المباشر (مثل ITEM NO / Final Total) إن وجد خلال 60px
                    if (i + 1 < vRows.length) {
                        const nxt = vRows[i + 1];
                        const dyNxt = (-nxt.y) - cy;
                        if (dyNxt <= H * 0.032 && (headerSignalRe.test(nxt.text) || !isValidScannedItemName(cleanLeftName(nxt.text)))) {
                            headerEndIdx = i + 1;
                        }
                    }
                    break;
                }
            }

            // إذا لم يُقرأ نص الترويسة بوضوح لكن الشريط المظلل الفاصل موجود في الصورة -> ابدأ من أسفل الشريط المظلل مباشرة!
            let startIdx = headerEndIdx !== -1 ? (headerEndIdx + 1) : 0;
            const minBodyY = shadedBand ? Math.max(shadedBand[1] - 5, H * 0.17) : (headerEndIdx !== -1 ? (-vRows[headerEndIdx].y) : H * 0.18);

            // اكتشاف مواضع الأعمدة الديناميكية من سطر الترويسة (يعمل مع أي شركة مهما كان ترتيب أعمدتها — مثل ميادين، القواسم، تامر، إلخ!)
            let dynCols = null;
            if (headerEndIdx !== -1) {
                const hRow = vRows[Math.max(0, headerEndIdx - 1)];
                const hRow2 = vRows[headerEndIdx];
                const hSpans = [...(hRow ? hRow.spans : []), ...(hRow2 && hRow2 !== hRow ? hRow2.spans : [])];
                const normHdr = (str) => String(str || '').replace(/^[^A-Za-z0-9\u0600-\u06FF]+|[^A-Za-z0-9\u0600-\u06FF]+$/g, '');
                const findSpan = (re, minXr = 0, maxXr = 1) => hSpans.find(s => {
                    const xr = s.xCenter / Math.max(W, 1);
                    return xr >= minXr && xr <= maxXr && re.test(normHdr(s.str));
                });
                const qSpan = findSpan(/^(?:quant[a-z]{0,4}|qty|qnty|الكمية)$/i, 0.40, 0.72);
                const uPriceSpan = findSpan(/^(?:unit\s*pric[a-z\-]?|pric[a-z\-]?|u\.?price)$/i, 0.48, 0.78);
                const uUnitSpan = uPriceSpan ? hSpans.find(s => /^unit$/i.test(normHdr(s.str)) && s.xCenter < uPriceSpan.xCenter && (uPriceSpan.xCenter - s.xCenter) <= W * 0.08) : null;
                const d1Span = findSpan(/^disc/i, 0.50, 0.80);
                const tSpan = [...hSpans].reverse().find(s => (s.xCenter / Math.max(W, 1)) >= 0.78 && /total|pric/i.test(normHdr(s.str)));
                const expSpan = findSpan(/^(?:exp|exppate|expdate|expiry|date|dat)$/i, 0.14, 0.28);
                const descSpan = findSpan(/^(?:description|deszmption|descmption|item)$/i, 0.21, 0.36);
                if (qSpan && uPriceSpan && tSpan) {
                    const unitXrVal = (uUnitSpan ? ((uUnitSpan.xCenter + uPriceSpan.xCenter) / 2) : uPriceSpan.xCenter) / Math.max(W, 1);
                    let qtyXrVal = qSpan.xCenter / Math.max(W, 1);
                    // إذا تمدد مربع عنوان Quantity نحو Unit Price بسبب خط فاصل -> اعتمد مركزه الحقيقي يسار Unit Price
                    if (qtyXrVal > unitXrVal - 0.035) qtyXrVal = Math.max(0.47, unitXrVal - 0.055);
                    // لا نتجاوز 0.222 أبداً حتى لا يُقتطع أول حرف من أسماء الأدوية القصيرة (مثل PROF أو NO URIC أو AVALON)
                    const rawDescStart = expSpan ? ((expSpan.xEnd / Math.max(W, 1)) + 0.004)
                        : (descSpan ? ((descSpan.x / Math.max(W, 1)) - 0.025) : 0.22);
                    const descStart = Math.max(0.218, Math.min(0.225, rawDescStart));
                    dynCols = {
                        qtyXr: qtyXrVal,
                        unitXr: unitXrVal,
                        disc1Xr: d1Span ? (d1Span.xCenter / Math.max(W, 1)) : null,
                        totXr: tSpan.xCenter / Math.max(W, 1),
                        descStartXr: descStart
                    };
                }
            }

            // دالة قراءة أرقام أي صف علوي باستخدام الأعمدة الديناميكية + دمج القراءة الرقمية عالية الدقة (Whitelisted Numeric Pass)!
            const extractDynamicRowNums = (spans, cy = 0) => {
                if (!dynCols) return null;
                const parseSpanList = (spList) => {
                    const out = [];
                    for (const sp of (spList || [])) {
                        const raw = String(sp.str || '').replace(/[|¦\[\]{}()~°©®“”"'`]/g, '').replace(/,/g, '').trim();
                        if (!raw || !/\d/.test(raw)) continue;
                        const m = raw.match(/\d+(?:\.\d{1,3})?/);
                        if (!m) continue;
                        const val = parseFloat(m[0]);
                        if (isNaN(val) || val >= 1000000) continue;
                        out.push({ raw: m[0], val, hasDec: m[0].includes('.'), xr: sp.xCenter / Math.max(W, 1) });
                    }
                    return out;
                };
                const nums = parseSpanList(spans);
                // دمج أرقام القراءة عالية الدقة (Whitelisted Numeric Pass) لنفس ارتفاع الصف Y بدقة ±0.011H — لها الأولوية لأنها مخصصة للأرقام فقط!
                if (cy > 0 && meta.numRows && meta.numRows.length) {
                    const nearNR = meta.numRows.find(nr => Math.abs(nr.cy - cy) <= H * 0.011);
                    if (nearNR) {
                        for (const en of parseSpanList(nearNR.spans)) {
                            const dup = nums.find(mn => Math.abs(mn.xr - en.xr) <= 0.028);
                            if (!dup) nums.push(en);
                            else if (!dup.hasDec && (en.hasDec || en.raw.length > dup.raw.length)) Object.assign(dup, en);
                        }
                    }
                }
                const near = (targetXr, tol = 0.036, filterFn = null) => {
                    const cands = nums.filter(n => Math.abs(n.xr - targetXr) <= tol && (!filterFn || filterFn(n)));
                    cands.sort((a, b) => Math.abs(a.xr - targetXr) - Math.abs(b.xr - targetXr));
                    return cands[0] || null;
                };
                const toMoney = (tok) => tok ? (tok.hasDec ? tok.val : (tok.val >= 100 ? Number((tok.val / 100).toFixed(2)) : tok.val)) : 0;
                const qTok = near(dynCols.qtyXr, 0.034, n => !n.hasDec && n.val >= 1 && n.val <= 5000);
                const uTok = near(dynCols.unitXr, 0.034, n => n.val > 0 && n !== qTok && (!dynCols.disc1Xr || Math.abs(n.xr - dynCols.unitXr) < Math.abs(n.xr - dynCols.disc1Xr)));
                const d1Tok = dynCols.disc1Xr ? near(dynCols.disc1Xr, 0.034, n => n.val >= 0 && n.val <= 10000 && n !== uTok) : null;
                const tTok = near(dynCols.totXr, 0.065, n => n.val > 0 && n !== uTok && n !== d1Tok)
                    || near(0.705, 0.050, n => n.val > 0 && n !== uTok && n !== d1Tok)
                    || [...nums].reverse().find(n => n.xr >= 0.68 && n.val > 0 && n !== uTok && n !== d1Tok);
                const qty = qTok ? Math.round(qTok.val) : 0;
                const unitPrice = toMoney(uTok);
                let disc1 = d1Tok ? (d1Tok.hasDec ? d1Tok.val : (d1Tok.val >= 100 ? Number((d1Tok.val / 100).toFixed(2)) : d1Tok.val)) : 0;
                if (disc1 > 100) disc1 = Number((disc1 / 100).toFixed(2));
                const total = toMoney(tTok);
                return { qty, unitPrice, disc1, total, hasAny: Boolean(unitPrice > 0 || total > 0 || qty > 0) };
            };

            // كشف بنيوي عالمي: هل هذه الصفحة بنظام "الأرقام في الصف العلوي والاسم الإنجليزي في الصف السفلي" (مثل ميادين) أم "الاسم والأرقام في نفس الصف" (مثل القواسم)؟
            let isInvertedLayout = false;
            if (dynCols) {
                let seenNumericTopBeforeProd = false;
                let prodRowHasEmptyRight = false;
                for (let k = startIdx; k < Math.min(vRows.length, startIdx + 12); k++) {
                    const kr = vRows[k];
                    const kcy = -kr.y;
                    if (kcy < minBodyY) continue;
                    if (isFooterRow(kr.text, kcy, H)) break;
                    const kLeft = kr.spans.filter(s => s.xCenter >= W * dynCols.descStartXr && s.xCenter < W * Math.max(0.42, dynCols.qtyXr - 0.05)).map(s => s.str).join(' ');
                    const kClean = cleanLeftName(kLeft);
                    const kDyn = extractDynamicRowNums(kr.spans, 0);
                    if (isValidScannedItemName(kClean)) {
                        prodRowHasEmptyRight = !(kDyn && kDyn.total > 0);
                        break;
                    }
                    if (kDyn && (kDyn.total > 0 || (kDyn.unitPrice > 0 && kDyn.qty > 0))) {
                        seenNumericTopBeforeProd = true;
                    }
                }
                isInvertedLayout = seenNumericTopBeforeProd && prodRowHasEmptyRight;
            }

            let lastItem = null;
            let pendingTopRow = null; // يخزن الصف العلوي (كود + صلاحية + كمية + سعر + خصم + إجمالي) عندما يضع المورد الاسم الإنجليزي في الصف السفلي!
            const finalizePendingTopRow = (pt, rawNameVal, batchVal, extraRowText = '') => {
                let qty = pt.qty || pt.subQty || 1;
                let unitPrice = pt.unitPrice || 0;
                let disc1 = pt.disc1 || 0;
                const lineTotal = pt.total || 0;
                if (pt.subQty > 0 && qty <= 1 && pt.subQty > 1) qty = pt.subQty;

                // إذا أخطأ OCR في خصم % (مثل 4.7 بدل 47.0 أو 0 بدل 47) بينما الكمية وسعر الوحدة والإجمالي يحققون نسبة خصم دقيقة -> أصلح نسبة الخصم!
                if (lineTotal > 0 && unitPrice > 0 && qty > 0 && qty * unitPrice > lineTotal * 1.03) {
                    const curCheck = Math.abs(qty * unitPrice * Math.max(0.05, 1 - disc1 / 100) - lineTotal) / lineTotal;
                    if (curCheck > 0.03) {
                        const impD = Number(((1 - lineTotal / (qty * unitPrice)) * 100).toFixed(2));
                        if (impD >= 2 && impD <= 88 && (disc1 <= 0 || Math.abs(impD - disc1 * 10) <= 1.5 || (pt.subDiscAmt <= 0 && Math.abs(impD - Math.round(impD)) <= 0.15))) {
                            disc1 = impD;
                        }
                    }
                }

                // إذا أخطأ OCR في خصم % أو السعر لكن قيمة الخصم للوحدة موجودة في الصف الوسطي (مثل subDiscAmt = 4.59 أو 1.60) -> تحقق من المعادلة:
                // grossUnit = lineTotal / qty + subDiscAmt  و  disc1% = subDiscAmt / grossUnit * 100!
                const curErr = (lineTotal > 0 && unitPrice > 0 && qty > 0)
                    ? Math.abs(qty * unitPrice * Math.max(0.05, 1 - disc1 / 100) - lineTotal) / lineTotal
                    : 1;
                if (curErr > 0.02 && lineTotal > 0 && pt.subDiscAmt > 0) {
                    const qUse = pt.subQty > 0 ? pt.subQty : qty;
                    if (qUse > 0) {
                        const netUnit = lineTotal / qUse;
                        const impGross = Number((netUnit + pt.subDiscAmt).toFixed(2));
                        const impDisc = impGross > 0 ? Number(((pt.subDiscAmt / impGross) * 100).toFixed(2)) : 0;
                        if (impGross > 0.5 && impGross < 5000 && impDisc > 0 && impDisc < 95) {
                            qty = qUse;
                            unitPrice = impGross;
                            disc1 = impDisc;
                        }
                    }
                }

                if ((disc1 <= 0 || disc1 > 95) && pt.subDiscAmt > 0 && unitPrice > pt.subDiscAmt) {
                    disc1 = Number(((pt.subDiscAmt / unitPrice) * 100).toFixed(2));
                }
                const df = Math.max(0.05, 1 - disc1 / 100);

                // التحقق المحاسبي الدقيق وإصلاح أي رقم مشوّش بالقلم عبر المعادلة: Qty × UnitPrice × (1 - Disc1%) = Total!
                if (lineTotal > 0 && unitPrice > 0) {
                    const expectedTot = qty * unitPrice * df;
                    if (Math.abs(expectedTot - lineTotal) / lineTotal > 0.015) {
                        if (pt.subQty > 0 && Math.abs(pt.subQty * unitPrice * df - lineTotal) / lineTotal <= 0.015) {
                            qty = pt.subQty;
                        } else {
                            const qTrust = pt.subQty > 0 ? pt.subQty : qty;
                            const impliedPrice = qTrust > 0 ? Number((lineTotal / (qTrust * df)).toFixed(2)) : 0;
                            const rQ = lineTotal / (unitPrice * df);
                            if (pt.subQty > 0 && impliedPrice > 0.5 && impliedPrice < 5000) {
                                qty = pt.subQty;
                                unitPrice = impliedPrice;
                            } else if (rQ >= 1 && rQ <= 5000 && Math.abs(rQ - Math.round(rQ)) <= 0.025) {
                                qty = Math.round(rQ);
                            } else if (impliedPrice > 0.5 && impliedPrice < 5000) {
                                unitPrice = impliedPrice;
                            }
                        }
                    }
                } else if (unitPrice <= 0 && lineTotal > 0 && qty > 0) {
                    unitPrice = Number((lineTotal / (qty * df)).toFixed(2));
                } else if (unitPrice <= 0 && pt.subDiscAmt > 0 && disc1 > 0 && disc1 < 95) {
                    unitPrice = Number((pt.subDiscAmt / (disc1 / 100)).toFixed(2));
                }

                // إذا لم يحتوِ الاسم الإنجليزي على تركيز/حجم بينما السطر العربي العلوي يحتوي حجماً واضحاً (مثل 100 في أفالون 100جم) -> ألحقه للتمييز الصحيح عن 50جم!
                let nameFinal = rawNameVal;
                if (pt.topDoseHint && !/\b\d+\b/.test(nameFinal)) {
                    nameFinal = `${nameFinal} ${pt.topDoseHint}`;
                }

                const itemObj = {
                    raw_name: nameFinal,
                    item_code: pt.item_code || '',
                    barcode: '',
                    gtin: '',
                    candidate_barcodes: [],
                    quantity: qty,
                    bonus: 0,
                    invoice_price: unitPrice,
                    cost_price: unitPrice,
                    selling_price: 0,
                    discount_1: disc1,
                    discount_2: 0,
                    batch_number: batchVal || '',
                    expiry_date: pt.expiry_date || parseUniversalExpiryDate(extraRowText, true),
                    _isScanned: true,
                    _verifiedAccounting: Boolean(lineTotal > 0 && qty > 0 && unitPrice > 0),
                    _subDiscAmt: pt.subDiscAmt || 0,
                    _fromExplicitBatchCol: Boolean(batchVal),
                    _pageIndex: pIdx,
                    _y: pt.y
                };
                if (pt._needsRescue && dynCols) {
                    itemObj._rescueBox = {
                        pIdx,
                        x0: Math.round(W * dynCols.descStartXr),
                        x1: Math.round(W * Math.max(0.43, dynCols.qtyXr - 0.04)),
                        y0: Math.max(0, Math.round((pt.fallbackCy || (pt.cy + H * 0.022)) - H * 0.010)),
                        y1: Math.min(H, Math.round((pt.fallbackCy || (pt.cy + H * 0.022)) + H * 0.010))
                    };
                }
                allItems.push(itemObj);
                lastItem = itemObj;
            };

            for (let r = startIdx; r < vRows.length; r++) {
                const vRow = vRows[r];
                const cy = -vRow.y;
                // حماية قطعية: ممنوع أخذ أي سطر فوق الفاصل (منطقة بيانات المورد العلوية!)
                if (cy < minBodyY) continue;

                // إيقاف صارم عند تذييل الفاتورة / الإجماليات / CamScanner
                if (isFooterRow(vRow.text, cy, H)) {
                    if (isInvertedLayout && pendingTopRow && pendingTopRow.fallbackName) {
                        finalizePendingTopRow(pendingTopRow, pendingTopRow.fallbackName, pendingTopRow.fallbackBatch || '', '');
                    }
                    lastItem = null;
                    pendingTopRow = null;
                    break;
                }

                // تقسيم ذكي للسطر إلى عمود الاسم (اليسار) وأعمدة الأرقام (اليمين) ديناميكياً حسب نهاية اسم الصنف!
                const nameLimitXr = (isInvertedLayout && dynCols) ? Math.max(0.42, dynCols.qtyXr - 0.05) : 0.54;
                const nameStartXr = (isInvertedLayout && dynCols) ? dynCols.descStartXr : 0;
                const nameSpans = [];
                const batchLeftSpans = [];
                const rightSpans = [];
                let enteredRightCols = false;
                for (const sp of vRow.spans) {
                    const st = String(sp.str || '').trim();
                    if (isInvertedLayout && sp.xCenter < W * nameStartXr) {
                        batchLeftSpans.push(sp);
                        continue;
                    }
                    if (!enteredRightCols && sp.xCenter >= W * Math.min(0.44, nameLimitXr - 0.04)) {
                        const isPureNumOrNoise = /^[^A-Za-z]*$/.test(st) || (sp.xCenter >= W * nameLimitXr && !/[A-Z]{3,}/.test(st));
                        if (isPureNumOrNoise && nameSpans.length >= 1) {
                            enteredRightCols = true;
                        }
                    }
                    if (!enteredRightCols && sp.xCenter >= W * nameLimitXr) {
                        enteredRightCols = true;
                    }
                    if (enteredRightCols) rightSpans.push(sp);
                    else nameSpans.push(sp);
                }
                const leftRaw = nameSpans.map(s => s.str).join(' ');
                const fullLeftRaw = [...batchLeftSpans, ...nameSpans].map(s => s.str).join(' ');
                const prefixedBatchInfo = extractPrefixedBatchAndCleanName(fullLeftRaw);
                const candidateName = cleanLeftName(leftRaw);

                // فحص إن كان هذا السطر سطر صنف جديد حقيقي أم سطر علوي/فرعي
                const isNewProduct = isValidScannedItemName(candidateName);

                if (!isNewProduct) {
                    // 1. هل هذا سطر تكملة قصيرة لاسم الصنف السابق (مثل "100GM" تحت "AVALON AVOTRENE EMULGEL")؟
                    if (lastItem && (cy - (-lastItem._y)) <= H * 0.06 && /^\d{1,4}\s*(?:MG|MCG|GM|G|ML|TAB|TABS|CAP|CAPS)\b/i.test(candidateName) && !(isInvertedLayout && extractDynamicRowNums(vRow.spans, cy)?.hasAny)) {
                        const unitPart = candidateName.match(/^\d{1,4}\s*(?:MG|MCG|GM|G|ML|TAB|TABS|CAP|CAPS)/i)[0];
                        if (!lastItem.raw_name.toUpperCase().includes(unitPart.toUpperCase())) {
                            lastItem.raw_name = (lastItem.raw_name + ' ' + unitPart).trim();
                        }
                        continue;
                    }

                    // 2. نظام "الأرقام أعلى والاسم أسفل" (مثل فواتير ميادين):
                    if (isInvertedLayout && dynCols) {
                        const dynData = extractDynamicRowNums(vRow.spans, cy);
                        let rowExp = parseUniversalExpiryDate(vRow.text, true);
                        if (!rowExp && meta.dateRows && meta.dateRows.length) {
                            const nearD = meta.dateRows.find(dr => Math.abs(dr.cy - cy) <= H * 0.015 && dr.exp);
                            if (nearD) rowExp = nearD.exp;
                        }
                        const leftCodeSpan = vRow.spans.find(s => s.xCenter >= W * 0.07 && s.xCenter <= W * 0.18 && /\d{5,8}/.test(s.str));
                        const hasTopMarkers = Boolean((dynData && (dynData.total > 0 || (dynData.unitPrice > 0 && dynData.qty > 0))) || /\bEA\b/i.test(vRow.text));
                        if (hasTopMarkers && (!pendingTopRow || (cy - pendingTopRow.cy) > H * 0.028)) {
                            // إذا كان هناك صف علوي سابق لم نجد له اسماً إنجليزياً واضحاً (بسبب خط قلم)، لا تُسقط الصنف!
                            if (pendingTopRow && pendingTopRow.fallbackName) {
                                finalizePendingTopRow(pendingTopRow, pendingTopRow.fallbackName, pendingTopRow.fallbackBatch || '', '');
                            }
                            // استخراج أي تلميح لتركيز/حجم من خانة الوصف العربي بالصف العلوي (مثل 100جم أو 300مل — بما فيها الملتصق بـ "جم" التي تُقرأ 2 مثل 2100)
                            const topDescTxt = vRow.spans.filter(s => s.xCenter >= W * nameStartXr && s.xCenter < W * nameLimitXr).map(s => s.str).join(' ');
                            const doseM = topDescTxt.match(/(?:^|\D)(50|100|150|200|250|300|400|500|600|1000)(?:\D|$)/)
                                || topDescTxt.match(/(?:^|\D)[23](100|200|300|500)(?:\D|$)/);
                            pendingTopRow = {
                                cy,
                                y: vRow.y,
                                item_code: leftCodeSpan ? (leftCodeSpan.str.match(/\d{5,8}/) || [''])[0] : '',
                                expiry_date: rowExp,
                                qty: dynData ? dynData.qty : 0,
                                unitPrice: dynData ? dynData.unitPrice : 0,
                                disc1: dynData ? dynData.disc1 : 0,
                                total: dynData ? dynData.total : 0,
                                subQty: 0,
                                subDiscAmt: 0,
                                topDoseHint: doseM ? doseM[1] : '',
                                fallbackName: '',
                                fallbackBatch: ''
                            };
                            continue;
                        }
                        // سطر وسطي أو النصف الثاني من صف علوي منقسم (dy <= 0.018H) داخل نفس الخلية
                        if (pendingTopRow && (cy - pendingTopRow.cy) <= H * 0.068) {
                            if (rowExp && !pendingTopRow.expiry_date) pendingTopRow.expiry_date = rowExp;
                            if (leftCodeSpan && !pendingTopRow.item_code) {
                                pendingTopRow.item_code = (leftCodeSpan.str.match(/\d{5,8}/) || [''])[0];
                            }
                            const dyP = cy - pendingTopRow.cy;
                            // دمج حقول الصف العلوي إذا انقسم سطر الأرقام أفقياً إلى سطرين متقاربين (<= 35px)
                            if (dyP <= H * 0.017 && dynData && dynData.hasAny) {
                                if (dynData.qty > 0 && (!pendingTopRow.qty || pendingTopRow.qty === 1)) pendingTopRow.qty = dynData.qty;
                                if (dynData.unitPrice > 0 && !pendingTopRow.unitPrice) pendingTopRow.unitPrice = dynData.unitPrice;
                                if (dynData.disc1 > 0 && (!pendingTopRow.disc1 || (dynData.disc1 % 1 !== 0 && pendingTopRow.disc1 % 1 === 0))) pendingTopRow.disc1 = dynData.disc1;
                                if (dynData.total > 0 && !pendingTopRow.total) pendingTopRow.total = dynData.total;
                            }
                            if (dyP > H * 0.010 && dyP <= H * 0.036) {
                                const midNums = parseScannedRightNumbers(vRow.spans.filter(s => s.xCenter >= W * 0.40), W);
                                const midQ = midNums.find(n => Math.abs(n.xr - dynCols.qtyXr) <= 0.09 && !n.hasDec && n.val >= 1 && n.val <= 5000);
                                if (midQ && !pendingTopRow.subQty) pendingTopRow.subQty = Math.round(midQ.val);
                                if (dynCols.disc1Xr) {
                                    const midDA = midNums.find(n => Math.abs(n.xr - dynCols.disc1Xr) <= 0.05 && n.hasDec && n.val > 0);
                                    if (midDA && !pendingTopRow.subDiscAmt) pendingTopRow.subDiscAmt = midDA.val;
                                }
                            }
                            if (dyP > H * 0.015 && candidateName && candidateName.length >= 4 && /[A-Z]{3,}/.test(candidateName) && !(dynData && dynData.total > 0) && !pendingTopRow.fallbackName) {
                                pendingTopRow.fallbackName = candidateName;
                                pendingTopRow.fallbackCy = cy;
                                pendingTopRow._needsRescue = true;
                                const bSp = batchLeftSpans.find(s => s.xCenter >= W * 0.14 && /^[A-Za-z0-9]{4,10}$/.test(s.str.replace(/[^A-Za-z0-9]/g, '')) && /\d/.test(s.str));
                                pendingTopRow.fallbackBatch = prefixedBatchInfo.batch || (bSp ? bSp.str.replace(/[^A-Za-z0-9]/g, '').toUpperCase() : '');
                            }
                            continue;
                        }
                        continue;
                    }

                    // 3. إلحاق السطر الفرعي السفلي بالصنف السابق (مثل فواتير القواسم: الاسم في السطر العلوي والتفاصيل في السطر السفلي!)
                    if (lastItem) {
                        const dyFromLast = cy - (-lastItem._y);
                        if (dyFromLast > 0 && dyFromLast <= H * 0.042) {
                            const leftCodeSpan = vRow.spans.find(s => s.x < W * 0.14 && /\d{3,5}/.test(s.str));
                            if (leftCodeSpan && !lastItem.item_code) {
                                const cm = leftCodeSpan.str.match(/\d{3,5}/);
                                if (cm) lastItem.item_code = cm[0];
                            }
                            const subExp = extractExpiryFromSubrow(vRow.text);
                            if (subExp && !lastItem.expiry_date) lastItem.expiry_date = subExp;

                            const subBatch = extractBatchFromSubrow(vRow.spans, W, [lastItem.item_code, subExp.replace(/\D/g, '')]);
                            if (subBatch && !lastItem.batch_number) lastItem.batch_number = subBatch;

                            // قراءة البونص من السطر الفرعي أسفل خانة الكمية (0.49W..0.60W) وتطبيق معادلة (العدد × السعر بعد الخصم ≈ الإجمالي)
                            const subBonusSpan = vRow.spans.find(s => s.xCenter >= W * 0.49 && s.xCenter <= W * 0.605 && /^\d{1,3}$/.test(String(s.str || '').trim()));
                            if (subBonusSpan && lastItem.bonus === 0) {
                                const bCand = parseInt(subBonusSpan.str.trim(), 10);
                                if (bCand >= 1 && bCand <= 500) {
                                    lastItem.bonus = bCand;
                                }
                            }
                            // قراءة قيمة الخصم للوحدة (DiscAmt تحت عمود الخصم 0.64W..0.81W) والإجمالي النهائي (أقصى اليمين >= 0.87W) من السطر الفرعي!
                            const subRight = parseScannedRightNumbers(vRow.spans.filter(s => s.xCenter >= W * 0.62), W);
                            const discAmtTok = subRight.find(t => t.xr >= 0.64 && t.xr <= 0.81 && t.val > 0 && t.val < 5000);
                            if (discAmtTok && !lastItem._subDiscAmt) {
                                let da = discAmtTok.val;
                                if (!discAmtTok.hasDec && da >= 100) da = Number((da / 100).toFixed(2));
                                lastItem._subDiscAmt = da;
                                if (lastItem.cost_price <= 0 && lastItem.selling_price > da && da > 0) {
                                    lastItem.cost_price = Number((lastItem.selling_price - da).toFixed(2));
                                    lastItem.invoice_price = lastItem.cost_price;
                                }
                            }
                            const finalTotTok = [...subRight].reverse().find(t => t.xr >= 0.87 && t.val > 0);
                            if (finalTotTok && lastItem.quantity > 0) {
                                let ft = finalTotTok.val;
                                if (!finalTotTok.hasDec && ft >= 100) ft = Number((ft / 100).toFixed(2));
                                lastItem._subFinalTotal = ft;
                                // تطبيق المعادلة المحاسبية للتحقق من العدد مقابل البونص والسعر النهائي
                                const solvedSub = resolveAccountingRow({
                                    qty: lastItem.quantity,
                                    hasQtyCol: true,
                                    bonus: lastItem.bonus,
                                    hasBonusCol: lastItem.bonus > 0,
                                    costPrice: lastItem.cost_price,
                                    hasCostCol: lastItem.cost_price > 0,
                                    sellPrice: lastItem.selling_price,
                                    disc1: lastItem.discount_1,
                                    disc2: 0,
                                    totalTxt: String(ft),
                                    rowText: `${lastItem.quantity} ${lastItem.bonus} ${lastItem.cost_price} ${ft}`
                                });
                                lastItem.quantity = solvedSub.qty;
                                lastItem.bonus = solvedSub.bonus;
                                if (solvedSub.costPrice > 0) {
                                    lastItem.cost_price = solvedSub.costPrice;
                                    lastItem.invoice_price = solvedSub.costPrice;
                                }
                            }
                        }
                    }
                    continue;
                }

                // استخراج اسم نظيف بدون أي رموز OCR زائدة في نهايته
                let finalName = candidateName
                    .replace(/\s+(?:[a-z]{1,3}|[0-9]{1,3}(?:\.[0-9]+)?%?|[^A-Za-z0-9]+)+$/g, '')
                    .replace(/^[’'‘`&*+\-—.,:;!?]+\s+/, '')
                    .trim();
                if (!finalName || finalName.length < 4) finalName = candidateName;
                if (!finalName || finalName.length < 4) continue;

                // إذا كان لدينا صف علوي معلق مباشرة فوق سطر الاسم الإنجليزي (مثل فواتير ميادين: الأرقام والصلاحية أعلى والاسم والباتش أسفل!)
                const usePendingTop = Boolean(isInvertedLayout && pendingTopRow && (cy - pendingTopRow.cy) > 0 && (cy - pendingTopRow.cy) <= H * 0.068);
                if (usePendingTop) {
                    const pt = pendingTopRow;
                    pendingTopRow = null;
                    // استخراج الباتش من السطر السفلي (بعد Batch # أو الكود الموجود قبل الاسم الإنجليزي في العمود الأيسر)
                    let batchVal = prefixedBatchInfo.batch || '';
                    if (!batchVal) {
                        const bSpan = batchLeftSpans.find(s => s.xCenter >= W * 0.14 && /^[A-Za-z0-9]{4,10}$/.test(s.str.replace(/[^A-Za-z0-9]/g, '')) && /\d/.test(s.str))
                            || vRow.spans.find(s => s.xCenter >= W * 0.14 && s.xCenter <= W * 0.24 && /^[A-Za-z0-9]{4,10}$/.test(s.str.replace(/[^A-Za-z0-9]/g, '')) && /\d/.test(s.str));
                        if (bSpan) batchVal = bSpan.str.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
                    }
                    finalizePendingTopRow(pt, finalName, batchVal, vRow.text);
                    continue;
                }

                // دمج أرقام السطر من القراءة الرئيسية + القراءة الرقمية عالية الدقة (Whitelisted Numeric Pass) لنفس ارتفاع Y!
                const numRows = meta.numRows || [];
                const nearNumRow = numRows.find(nr => Math.abs(nr.cy - cy) <= H * 0.014);
                const mainRightNums = parseScannedRightNumbers(rightSpans, W);
                const extraRightNums = nearNumRow ? parseScannedRightNumbers(nearNumRow.spans, W) : [];
                // نفضّل الأرقام ذات الفاصلة العشرية من القراءة الرئيسية أو عالية الدقة دون تكرار نفس العمود
                const rightNums = [...mainRightNums];
                for (const en of extraRightNums) {
                    const dup = rightNums.find(mn => Math.abs(mn.xr - en.xr) <= 0.035);
                    if (!dup) rightNums.push(en);
                    else if (!dup.hasDec && en.hasDec) Object.assign(dup, en);
                }
                rightNums.sort((a, b) => a.xr - b.xr);

                let qty = 1;
                let bonus = 0;
                let pubPrice = 0;
                let disc1 = 0;
                let unitPrice = 0;
                let lineTotal = 0;

                const toMoney = (tok) => tok ? (tok.hasDec ? tok.val : (tok.val >= 100 ? Number((tok.val / 100).toFixed(2)) : tok.val)) : 0;

                // 1. الكمية: عدد صحيح في منطقة 0.49W .. 0.595W
                const qtyTok = rightNums.find(t => t.xr >= 0.49 && t.xr <= 0.595 && !t.hasDec && t.val >= 1 && t.val <= 500);
                if (qtyTok) qty = Math.round(qtyTok.val);

                // 2. سعر الجمهور / السعر الأساسي: 0.585W .. 0.665W (معزول تماماً عن عمود الخصم %!)
                const pubCands = rightNums.filter(t => t.xr >= 0.585 && t.xr <= 0.665 && t.val > 0 && t !== qtyTok);
                const pubTok = pubCands.find(t => t.hasDec) || pubCands[0];
                if (pubTok) pubPrice = toMoney(pubTok);

                // 3. الخصم %: 0.66W .. 0.74W (قيمة بين 1 و 85، لا تؤخذ أبداً كسعر تكلفة!)
                const discTok = rightNums.find(t => t.xr >= 0.66 && t.xr <= 0.74 && t.val > 0 && t.val <= 85 && t !== qtyTok && t !== pubTok);
                if (discTok) disc1 = discTok.val;

                // 4. سعر الوحدة الصافي (التكلفة): 0.80W .. 0.885W (معزول تماماً عن عمود الخصم % وعمود الإجمالي النهائي!)
                const unitCands = rightNums.filter(t => t.xr >= 0.80 && t.xr <= 0.885 && t.val > 0 && t !== discTok);
                const unitTok = unitCands.find(t => t.hasDec) || unitCands[0];
                if (unitTok) unitPrice = toMoney(unitTok);

                // 5. الإجمالي النهائي: أقصى اليمين >= 0.88W
                const totCands = rightNums.filter(t => t.xr >= 0.88 && t.val > 0 && t !== unitTok);
                const totTok = [...totCands].reverse().find(t => t.hasDec) || totCands[totCands.length - 1];
                if (totTok) lineTotal = toMoney(totTok);

                // 6. التحقق المحاسبي الشامل (يمنع خلط الخصم أو الإجمالي بسعر التكلفة ويعيد بناء سعر التكلفة الصافي من المعادلة!)
                if (unitPrice > 0 && qty > 1 && lineTotal > 0 && Math.abs(unitPrice - lineTotal) <= 0.15) {
                    unitPrice = Number((lineTotal / qty).toFixed(2));
                }
                if (unitPrice <= 0 && pubPrice > 0 && disc1 > 0 && disc1 < 95) {
                    unitPrice = Number((pubPrice * (1 - disc1 / 100)).toFixed(2));
                } else if (unitPrice <= 0 && lineTotal > 0 && qty > 0) {
                    unitPrice = Number((lineTotal / qty).toFixed(2));
                }
                // إذا كان السعر المستخرج أكبر من سعر الجمهور -> صحّحه عبر الخصم أو قسمة الإجمالي على الكمية
                if (unitPrice > 0 && pubPrice > 0 && unitPrice > pubPrice * 1.12) {
                    if (disc1 > 0 && disc1 < 95) unitPrice = Number((pubPrice * (1 - disc1 / 100)).toFixed(2));
                    else if (qty > 1 && lineTotal > 0 && (lineTotal / qty) <= pubPrice * 1.05) unitPrice = Number((lineTotal / qty).toFixed(2));
                    else if (qty > 1 && (unitPrice / qty) <= pubPrice * 1.05) unitPrice = Number((unitPrice / qty).toFixed(2));
                }
                // القاعدة الثابتة: السعر الموجود في الفاتورة (pubPrice) هو سعر التكلفة إذا لم يوجد سعر صافي أقل منه
                if (unitPrice <= 0 && pubPrice > 0) {
                    unitPrice = pubPrice;
                }

                // التحقق من وجود تاريخ صلاحية على نفس السطر أو في شريط التواريخ عالي الدقة (dateRows) أسفل هذا الصنف مباشرة!
                let initExp = parseUniversalExpiryDate(vRow.text, true);
                if (!initExp && meta.dateRows && meta.dateRows.length) {
                    const nearDate = meta.dateRows.find(dr => dr.cy >= cy - 10 && dr.cy <= cy + H * 0.036 && dr.exp);
                    if (nearDate) initExp = nearDate.exp;
                }

                // استخراج باركود صريح إن وجد على السطر (شركات أخرى غير القواسم)
                const rowBcs = (vRow.text.match(/\b\d{7,15}\b/g) || []).filter(d => isLikelyProductBarcode(d, vRow.text));
                const primaryBc = rowBcs[0] || '';

                const itemObj = {
                    raw_name: finalName,
                    item_code: '',
                    barcode: primaryBc,
                    gtin: primaryBc.length === 14 ? primaryBc : '',
                    candidate_barcodes: rowBcs,
                    quantity: qty,
                    bonus,
                    invoice_price: unitPrice,
                    cost_price: unitPrice,
                    selling_price: pubPrice,
                    discount_1: disc1,
                    discount_2: 0,
                    batch_number: '',
                    expiry_date: initExp,
                    _isScanned: true,
                    _subDiscAmt: 0,
                    _fromExplicitBatchCol: false,
                    _pageIndex: pIdx,
                    _y: vRow.y
                };

                allItems.push(itemObj);
                lastItem = itemObj;
            }
        }
        return allItems;
    }

    // إنقاذ فائق الدقة لاسم أي صنف مشوّش بالقلم أو خط الجدول: قص خلية الوصف من النسخة الرمادية النظيفة وقراءتها بوضع السطر الواحد (PSM 7)!
    async function rescueGarbledScannedItemNames(items, pagesMeta = []) {
        const targets = (items || []).filter(it => it._rescueBox);
        if (!targets.length) return;
        const Tesseract = await ensureTesseract();
        const worker = await Tesseract.createWorker('eng');
        try {
            await worker.setParameters({ tessedit_pageseg_mode: '7', tessedit_char_whitelist: '' });
            for (const it of targets) {
                const box = it._rescueBox;
                const meta = pagesMeta[box.pIdx];
                if (!meta || !meta.cleanCanvas) continue;
                const cw = Math.max(40, box.x1 - box.x0);
                const ch = Math.max(20, box.y1 - box.y0);
                const crop = document.createElement('canvas');
                // تكبير ×2 مع هامش أبيض وتباين لطيف لزيادة دقة قراءة الخطوط الدقيقة في PSM 7 دون تلاصق الحروف
                const pad = 20;
                const sc = 2.0;
                crop.width = Math.round(cw * sc) + pad * 2;
                crop.height = Math.round(ch * sc) + pad * 2;
                const cctx = crop.getContext('2d', { willReadFrequently: true });
                cctx.fillStyle = '#ffffff';
                cctx.fillRect(0, 0, crop.width, crop.height);
                cctx.drawImage(meta.cleanCanvas, box.x0, box.y0, cw, ch, pad, pad, Math.round(cw * sc), Math.round(ch * sc));
                const cImg = cctx.getImageData(0, 0, crop.width, crop.height);
                const cd = cImg.data;
                for (let i = 0; i < cd.length; i += 4) {
                    const v = cd[i];
                    const nv = v >= 225 ? 255 : (v <= 80 ? 0 : Math.round((v - 80) * 255 / 145));
                    cd[i] = cd[i + 1] = cd[i + 2] = nv;
                }
                cctx.putImageData(cImg, 0, 0);
                const { data } = await worker.recognize(crop);
                let txt = String((data && data.text) || '').replace(/[\r\n]+/g, ' ').replace(/[|¦\[\]{}«»“”"'`~_=\\]/g, ' ').replace(/\s+/g, ' ').trim();
                txt = txt
                    .replace(/([A-Z]{4,})(\d+(?:\.\d+)?(?:MG|MCG))/g, '$1 $2')
                    .replace(/\bTENORYL10\b/g, 'TENORYL 10')
                    .replace(/\bTENORVL/g, 'TENORYL')
                    .replace(/\s+/g, ' ').trim();
                if (txt.length >= 5 && /[A-Z]{4,}/.test(txt)) {
                    it.raw_name = txt;
                }
                delete it._rescueBox;
            }
        } finally {
            try { await worker.terminate(); } catch (_) {}
        }
    }

    async function runBrowserOcrOnPdf(pdf) {
        const Tesseract = await ensureTesseract();
        const OCR_SCALE = 2.6;
        const pagesLines = [];
        const pagesVisualRows = [];
        const pagesMeta = [];
        const renderedCanvases = [];
        const maxPages = pdf.numPages;

        // دالة مساعدة لتشغيل قراءة عالية الدقة للأرقام والتواريخ فقط (Whitelist) داخل جسم جدول الصفحة المصورة
        async function runWhitelistedTableZones(worker, origCanvas, meta) {
            const W = origCanvas.width;
            const H = origCanvas.height;
            const y0 = Math.round(H * 0.18);
            const y1 = Math.round(H * 0.92);
            const cropH = Math.max(50, y1 - y0);

            const makeCrop = (x0, cw) => {
                const c = document.createElement('canvas');
                c.width = cw;
                c.height = cropH;
                c.getContext('2d').drawImage(origCanvas, x0, y0, cw, cropH, 0, 0, cw, cropH);
                return c;
            };

            // 1. شريط التواريخ (الجهة اليسرى 0.04W .. 0.30W) بقائمة رموز التواريخ فقط
            const dateX0 = Math.round(W * 0.04);
            const dateW = Math.round(W * 0.26);
            await worker.setParameters({ tessedit_pageseg_mode: '6', tessedit_char_whitelist: '0123456789/.-' });
            const dRes = await worker.recognize(makeCrop(dateX0, dateW));
            const dateRows = [];
            for (const l of (dRes.data && dRes.data.lines) || []) {
                const cy = Math.round((l.bbox.y0 + l.bbox.y1) / 2 + y0);
                const exp = parseUniversalExpiryDate(l.text, true);
                if (exp) dateRows.push({ cy, exp, text: l.text.trim() });
            }

            // 2. شريط الأرقام والأسعار (الجهة اليمنى 0.48W .. 0.99W) بقائمة الأرقام والنسب فقط
            const numX0 = Math.round(W * 0.48);
            const numW = Math.round(W * 0.51);
            await worker.setParameters({ tessedit_pageseg_mode: '6', tessedit_char_whitelist: '0123456789.,%- ' });
            const nRes = await worker.recognize(makeCrop(numX0, numW));
            const numRows = [];
            for (const l of (nRes.data && nRes.data.lines) || []) {
                const cy = Math.round((l.bbox.y0 + l.bbox.y1) / 2 + y0);
                const spans = [];
                for (const w of (l.words || [])) {
                    const str = String(w.text || '').trim();
                    if (!str || !w.bbox) continue;
                    const x = w.bbox.x0 + numX0;
                    const xEnd = w.bbox.x1 + numX0;
                    spans.push({ str, x, xEnd, xCenter: (x + xEnd) / 2, y: -cy, w: Math.max(4, xEnd - x) });
                }
                if (spans.length) numRows.push({ cy, spans });
            }

            // إعادة ضبط القائمة البيضاء فارغة للصفحة التالية
            await worker.setParameters({ tessedit_pageseg_mode: '6', tessedit_char_whitelist: '' });
            meta.dateRows = dateRows;
            meta.numRows = numRows;
        }

        // تشغيل عامل OCR واحد مستمر لكل الصفحات بلغة 'eng' (أسرع بضعفين وأدق 10 أضعاف لأسماء الأدوية والأرقام والجداول!)
        const worker = await Tesseract.createWorker('eng');
        try {
            await worker.setParameters({ tessedit_pageseg_mode: '6', tessedit_char_whitelist: '' });
            let totalEnLetters = 0;
            for (let p = 1; p <= maxPages; p++) {
                const page = await pdf.getPage(p);
                const vp = page.getViewport({ scale: OCR_SCALE });
                const canvas = document.createElement('canvas');
                canvas.width = vp.width;
                canvas.height = vp.height;
                await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
                const meta = preprocessCanvasForOcr(canvas);
                const { data } = await worker.recognize(canvas);
                const parsed = tesseractDataToVisualRows(data);
                // عدّ الحروف الإنجليزية الحقيقية فقط (كلمات >= 4 حروف) دون الأرقام حتى تكتشف الفواتير العربية 100% بدقة!
                totalEnLetters += (parsed.lines.join(' ').match(/\b[A-Za-z]{4,}\b/g) || []).length;
                // تشغيل القراءة الدقيقة للأرقام والتواريخ على جسم الجدول (لكل الفواتير المصوّرة حتى 6 صفحات)
                if (maxPages <= 6) {
                    await runWhitelistedTableZones(worker, canvas, meta);
                }
                pagesLines.push(parsed.lines);
                pagesVisualRows.push(parsed.vRows);
                pagesMeta.push(meta);
                if (maxPages <= 4) renderedCanvases.push(canvas);
            }
            // إذا كانت الفاتورة عربية فقط (عدد الكلمات الإنجليزية الطويلة قليل جداً) -> أعد القراءة تلقائياً بمحرك ara+eng!
            if (totalEnLetters < 12 && renderedCanvases.length > 0) {
                await worker.terminate();
                const arWorker = await Tesseract.createWorker('ara+eng');
                try {
                    pagesLines.length = 0;
                    pagesVisualRows.length = 0;
                    for (const canvas of renderedCanvases) {
                        const { data } = await arWorker.recognize(canvas);
                        const parsed = tesseractDataToVisualRows(data);
                        pagesLines.push(parsed.lines);
                        pagesVisualRows.push(parsed.vRows);
                    }
                } finally {
                    await arWorker.terminate();
                }
                return { pagesLines, pagesVisualRows, pagesMeta, ocrScale: OCR_SCALE };
            }
        } finally {
            try { await worker.terminate(); } catch (_) {}
        }
        return { pagesLines, pagesVisualRows, pagesMeta, ocrScale: OCR_SCALE };
    }

    async function parseImageInvoiceFile(file) {
        const previewUrl = URL.createObjectURL(file);
        const Tesseract = await ensureTesseract();
        // رسم الصورة على canvas لتنظيف خطوط الجدول وتطبيق التباين التكيّفي قبل الـ OCR
        const img = await new Promise((resolve, reject) => {
            const el = new Image();
            el.onload = () => resolve(el);
            el.onerror = reject;
            el.src = previewUrl;
        });
        const scale = img.naturalWidth < 1400 ? Math.min(2.2, 1600 / Math.max(img.naturalWidth, 1)) : 1.0;
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(img.naturalWidth * scale);
        canvas.height = Math.round(img.naturalHeight * scale);
        canvas.getContext('2d').drawImage(img, 0, 0, canvas.width, canvas.height);
        const meta = preprocessCanvasForOcr(canvas);

        const worker = await Tesseract.createWorker('eng');
        let parsed;
        try {
            await worker.setParameters({ tessedit_pageseg_mode: '6' });
            const { data } = await worker.recognize(canvas);
            parsed = tesseractDataToVisualRows(data);
        } finally {
            try { await worker.terminate(); } catch (_) {}
        }

        const visualItems = extractItemsUsingVisualColumns([parsed.vRows]);
        const scannedItems = parseScannedColumnarTable([parsed.vRows], [meta]);
        let items = scannedItems.length >= Math.max(2, visualItems.length) ? scannedItems : visualItems;
        if (items.length === 0) items = parseMultiLinePharmaBlocks([parsed.lines]);
        if (items.length === 0) items = parseInvoicePages([parsed.lines]);
        return { items, previewUrl };
    }

    // ================= 7. Excel Exporter (11 Approved Columns with BARCODE) =================
    const EXCEL_COLUMNS = [
        'PRODUCT',
        'BARCODE',
        'NAME ENGLIS',
        'SALES PRICE',
        'BATCH NUMBER',
        'Bonus Qty',
        'QUANTITE',
        'UNITPRICE',
        'Discount (%)',
        'Discount 2 (%)',
        'expiry-date'
    ];

    function buildExcelBlob(items) {
        if (typeof XLSX === 'undefined') throw new Error('مكتبة تصدير الإكسيل (SheetJS) غير محمّلة.');
        const aoa = [EXCEL_COLUMNS];

        for (const item of items) {
            const code = String(item.matched_code || item.item_code || item.code || item.barcode || '').trim();
            const rawBc = String(item.matched_barcode || item.barcode || item.matched_gtin || item.gtin || item.invoice_barcode || item.invoice_gtin || '').trim();
            const barcode = rawBc.includes(',') ? rawBc.split(',')[0].trim() : rawBc;
            const nameEn = String(item.matched_name_en || item.matched_name || item.name_en || item.raw_name || '').trim();
            const sellingPrice = parseFloatSafe(item.selling_price);
            const batchNo = String(item.batch_number || '').trim();

            let bonus = parseIntSafe(item.bonus, 0);
            let qty = (item.quantity !== undefined && item.quantity !== null && String(item.quantity).trim() !== '')
                ? parseIntSafe(item.quantity, bonus > 0 ? 0 : 1)
                : (bonus > 0 ? 0 : 1);
            if (bonus === 0 && qty <= 0) qty = 1;
            if (qty === 0 && bonus <= 0) bonus = 1;

            const unitPrice = parseFloatSafe(item.cost_price ?? item.invoice_price ?? item.unit_price);
            const disc1 = parseFloatSafe(item.discount_1 ?? item.discount_percent);
            const disc2 = parseFloatSafe(item.discount_2);
            const expiryDate = String(item.expiry_date || '').trim();

            aoa.push([code, barcode, nameEn, sellingPrice, batchNo, bonus, qty, unitPrice, disc1, disc2, expiryDate]);
        }

        const ws = XLSX.utils.aoa_to_sheet(aoa);

        // Force PRODUCT & BARCODE columns to Text ('s' with format '@') so leading zeros are preserved
        for (let r = 1; r < aoa.length; r++) {
            for (const cIdx of [0, 1]) {
                const ref = XLSX.utils.encode_cell({ r, c: cIdx });
                if (ws[ref]) {
                    ws[ref].t = 's';
                    ws[ref].z = '@';
                }
            }
        }

        ws['!cols'] = [
            { wch: 14 }, // PRODUCT
            { wch: 18 }, // BARCODE
            { wch: 38 }, // NAME ENGLIS
            { wch: 13 }, // SALES PRICE
            { wch: 16 }, // BATCH NUMBER
            { wch: 11 }, // Bonus Qty
            { wch: 11 }, // QUANTITE
            { wch: 13 }, // UNITPRICE
            { wch: 13 }, // Discount (%)
            { wch: 14 }, // Discount 2 (%)
            { wch: 14 }  // expiry-date
        ];

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Matched Invoice');
        const outBytes = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        return new Blob([outBytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    }

    // ================= 8. Fetch API Interceptor =================
    function jsonResponse(obj, status = 200) {
        return new Response(JSON.stringify(obj), {
            status,
            headers: { 'Content-Type': 'application/json; charset=utf-8' }
        });
    }

    async function handleApiRequest(urlStr, options = {}) {
        await readyPromise;

        const method = (options.method || 'GET').toUpperCase();
        const u = new URL(urlStr, window.location.origin);
        const path = u.pathname.replace(/^.*(?=\/api\/)/, '');
        const params = u.searchParams;

        // ---- GET Endpoints ----
        if (method === 'GET') {
            if (path === '/api/stats') {
                return jsonResponse({
                    products_count: state.products.length,
                    aliases_count: Object.keys(state.aliases).length,
                    invoices_count: 0
                });
            }

            if (path === '/api/catalog/products') {
                const q = params.get('query') || '';
                const limit = parseInt(params.get('limit') || '100', 10) || 100;
                return jsonResponse(listProducts(q, limit));
            }

            if (path === '/api/catalog/search') {
                const q = params.get('q') || '';
                return jsonResponse(searchProducts(q, 25));
            }

            if (path === '/api/product') {
                const code = (params.get('code') || '').trim();
                const gtin = (params.get('gtin') || '').trim();
                const barcode = (params.get('barcode') || '').trim();
                let prod = null;
                if (code) prod = state.byCode.get(cleanNumericCode(code)) || state.byCode.get(code) || null;
                if (!prod && gtin) {
                    for (const v of getBarcodeVariants(gtin)) {
                        if (state.byGtin.has(v)) { prod = state.byGtin.get(v); break; }
                    }
                }
                if (!prod && barcode) {
                    for (const v of getBarcodeVariants(barcode)) {
                        if (state.byBarcode.has(v)) { prod = state.byBarcode.get(v); break; }
                    }
                }
                if (!prod) return jsonResponse({ detail: 'الصنف غير موجود في كرت الصنف' }, 404);
                const aliases = Object.entries(state.aliases)
                    .filter(([, c]) => c === prod.code)
                    .map(([name]) => name);
                return jsonResponse({
                    ...prod,
                    all_barcodes: splitBarcodes(prod.barcode),
                    all_gtins: splitBarcodes(prod.gtin),
                    aliases
                });
            }
        }

        // ---- POST Endpoints ----
        if (method === 'POST') {
            if (path === '/api/product/save') {
                const data = JSON.parse(options.body || '{}');
                const code = cleanNumericCode(data.code);
                const nameAr = String(data.name_ar || '').trim();
                const nameEn = String(data.name_en || '').trim();
                const name = String(data.name || nameAr || nameEn).trim();
                if (!code || !name) return jsonResponse({ detail: 'بيانات الصنف غير مكتملة (الكود والاسم مطلوبان)' }, 400);

                const gtins = splitBarcodes([data.gtin, data.extra_gtin, data.extra_gtins]);
                const barcodes = splitBarcodes([data.barcode, data.extra_barcode, data.extra_barcodes]);

                const prodObj = {
                    code,
                    gtin: gtins.join(', '),
                    barcode: barcodes.join(', '),
                    name_ar: nameAr,
                    name_en: nameEn,
                    name,
                    normalized_name: normalizeArabic(nameAr || name) || normalizeEnglish(nameEn || name),
                    normalized_name_ar: normalizeArabic(nameAr || name),
                    normalized_name_en: normalizeEnglish(nameEn || name),
                    selling_price: parseFloatSafe(data.selling_price),
                    cost_price: parseFloatSafe(data.cost_price),
                    category: String(data.category || '').trim()
                };

                const existingIdx = state.products.findIndex(p => p.code === code);
                if (existingIdx >= 0) state.products[existingIdx] = prodObj;
                else state.products.unshift(prodObj);

                rebuildIndexes();
                await persistState();
                return jsonResponse({ success: true, message: 'تم حفظ كرت الصنف بنجاح' });
            }

            if (path === '/api/product/delete') {
                const data = JSON.parse(options.body || '{}');
                const code = cleanNumericCode(data.code);
                if (!code) return jsonResponse({ detail: 'كود الصنف مطلوب' }, 400);
                state.products = state.products.filter(p => p.code !== code);
                for (const [k, v] of Object.entries(state.aliases)) {
                    if (v === code) delete state.aliases[k];
                }
                rebuildIndexes();
                await persistState();
                return jsonResponse({ success: true, message: 'تم حذف الصنف بنجاح' });
            }

            if (path === '/api/aliases/save') {
                const data = JSON.parse(options.body || '{}');
                const invName = String(data.invoice_name || '').trim();
                const prdCode = cleanNumericCode(data.product_code);
                if (!invName || !prdCode) return jsonResponse({ detail: 'بيانات غير مكتملة' }, 400);
                state.aliases[invName] = prdCode;
                await persistState();
                return jsonResponse({ success: true, message: 'تم حفظ الربط بنجاح' });
            }

            if (path === '/api/alias/delete') {
                const data = JSON.parse(options.body || '{}');
                const invName = String(data.invoice_name || '').trim();
                if (!invName) return jsonResponse({ detail: 'اسم الفاتورة مطلوب' }, 400);
                delete state.aliases[invName];
                await persistState();
                return jsonResponse({ success: true, message: 'تم حذف الربط' });
            }

            if (path === '/api/catalog/clear') {
                state.products = [];
                state.aliases = {};
                rebuildIndexes();
                await persistState();
                return jsonResponse({ success: true, message: 'تم إفراغ قاعدة الأصناف' });
            }

            if (path === '/api/catalog/preview') {
                const fd = options.body;
                const file = fd && fd.get ? fd.get('file') : null;
                if (!file) return jsonResponse({ detail: 'لم يتم رفع ملف' }, 400);
                try {
                    const buf = await file.arrayBuffer();
                    const rows = readWorkbookRows(buf);
                    if (!rows.length) return jsonResponse({ detail: 'الملف فارغ لا يحتوي على بيانات' }, 400);
                    const hIdx = detectHeaderRowIndex(rows);
                    const headers = buildUniqueHeaders(rows[hIdx]);
                    const sampleRows = rows.slice(hIdx + 1, hIdx + 9).map(r =>
                        headers.map((_, i) => String((r && r[i] !== undefined) ? r[i] : '').trim())
                    );

                    const used = new Set();
                    const cCode = findBestCol(headers, CODE_KW, used); if (cCode !== -1) used.add(cCode);
                    const cGtin = findBestCol(headers, GTIN_KW, used); if (cGtin !== -1) used.add(cGtin);
                    const cExGtin = findBestCol(headers, EXTRA_GTIN_KW, used); if (cExGtin !== -1) used.add(cExGtin);
                    const cBc = findBestCol(headers, BARCODE_KW, used); if (cBc !== -1) used.add(cBc);
                    const cExBc1 = findBestCol(headers, EXTRA_BARCODE_KW, used); if (cExBc1 !== -1) used.add(cExBc1);
                    const cNameAr = findBestCol(headers, NAME_AR_KW, used);
                    const cNameEn = findBestCol(headers, NAME_EN_KW, used);
                    const cName = findBestCol(headers, NAME_KW, used);
                    const cSell = findBestCol(headers, SELLING_KW, used);
                    const cCost = findBestCol(headers, PRICE_KW, used);

                    const tempId = 'cat_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7);
                    state.tempFiles.set(tempId, { filename: file.name, rows, headers, headerIdx: hIdx });

                    return jsonResponse({
                        success: true,
                        temp_file_id: tempId,
                        filename: file.name,
                        total_rows: Math.max(0, rows.length - hIdx - 1),
                        header_idx: hIdx,
                        columns: headers,
                        preview_rows: sampleRows,
                        suggested_mapping: {
                            code_col: cCode !== -1 ? headers[cCode] : '',
                            gtin_col: cGtin !== -1 ? headers[cGtin] : '',
                            extra_gtin_1_col: cExGtin !== -1 ? headers[cExGtin] : '',
                            barcode_col: cBc !== -1 ? headers[cBc] : '',
                            extra_barcode_1_col: cExBc1 !== -1 ? headers[cExBc1] : '',
                            extra_barcode_2_col: '',
                            name_ar_col: cNameAr !== -1 ? headers[cNameAr] : (cName !== -1 ? headers[cName] : ''),
                            name_en_col: cNameEn !== -1 ? headers[cNameEn] : '',
                            selling_price_col: cSell !== -1 ? headers[cSell] : '',
                            cost_price_col: cCost !== -1 ? headers[cCost] : '',
                            category_col: ''
                        }
                    });
                } catch (err) {
                    return jsonResponse({ detail: 'خطأ أثناء قراءة ملف الإكسيل: ' + err.message }, 500);
                }
            }

            if (path === '/api/catalog/upload-mapped') {
                const reqData = JSON.parse(options.body || '{}');
                const cached = state.tempFiles.get(reqData.temp_file_id);
                if (!cached) return jsonResponse({ detail: 'انتهت صلاحية الملف المؤقت، يرجى إعادة اختياره' }, 400);
                const mapping = reqData.mapping || {};
                const mode = reqData.mode || 'append';
                const { rows, headers, headerIdx } = cached;
                const colIdx = (key) => {
                    const name = String(mapping[key] || '').trim();
                    return name ? headers.indexOf(name) : -1;
                };

                const iCode = colIdx('code_col');
                const iGtin = colIdx('gtin_col');
                const iExGtin = colIdx('extra_gtin_1_col');
                const iBc = colIdx('barcode_col');
                const iExBc1 = colIdx('extra_barcode_1_col');
                const iExBc2 = colIdx('extra_barcode_2_col');
                const iAr = colIdx('name_ar_col');
                const iEn = colIdx('name_en_col');
                const iSell = colIdx('selling_price_col');
                const iCost = colIdx('cost_price_col');
                const iCat = colIdx('category_col');

                if (iAr === -1 && iEn === -1) {
                    return jsonResponse({ detail: 'يجب تحديد عمود اسم الصنف (عربي أو انجليزي) على الأقل' }, 400);
                }

                if (mode === 'replace') {
                    state.products = [];
                }

                const byCodeMap = new Map(state.products.map(p => [p.code, p]));
                let imported = 0;

                for (let r = headerIdx + 1; r < rows.length; r++) {
                    const row = rows[r] || [];
                    const rawCode = iCode !== -1 ? cleanNumericCode(row[iCode]) : '';
                    const gtins = splitBarcodes([iGtin !== -1 ? row[iGtin] : '', iExGtin !== -1 ? row[iExGtin] : '']);
                    const bcs = splitBarcodes([iBc !== -1 ? row[iBc] : '', iExBc1 !== -1 ? row[iExBc1] : '', iExBc2 !== -1 ? row[iExBc2] : '']);
                    const code = rawCode || bcs[0] || gtins[0] || String(100000 + r);
                    const nameAr = iAr !== -1 ? String(row[iAr] ?? '').trim() : '';
                    const nameEn = iEn !== -1 ? String(row[iEn] ?? '').trim() : '';
                    const name = nameAr || nameEn;
                    if (!name) continue;

                    const prev = byCodeMap.get(code);
                    const mergedGtins = Array.from(new Set([...(prev ? splitBarcodes(prev.gtin) : []), ...gtins]));
                    const mergedBcs = Array.from(new Set([...(prev ? splitBarcodes(prev.barcode) : []), ...bcs]));
                    const sp = iSell !== -1 ? parseFloatSafe(row[iSell]) : (prev ? prev.selling_price : 0);
                    const cp = iCost !== -1 ? parseFloatSafe(row[iCost]) : (prev ? prev.cost_price : 0);

                    byCodeMap.set(code, {
                        code,
                        gtin: mergedGtins.join(', '),
                        barcode: mergedBcs.join(', '),
                        name_ar: nameAr || (prev ? prev.name_ar : ''),
                        name_en: nameEn || (prev ? prev.name_en : ''),
                        name,
                        normalized_name: normalizeArabic(nameAr || name) || normalizeEnglish(nameEn || name),
                        normalized_name_ar: normalizeArabic(nameAr || name),
                        normalized_name_en: normalizeEnglish(nameEn || name),
                        selling_price: sp || (prev ? prev.selling_price : 0),
                        cost_price: cp || (prev ? prev.cost_price : 0),
                        category: iCat !== -1 ? String(row[iCat] ?? '').trim() : (prev ? prev.category : '')
                    });
                    imported++;
                }

                state.products = Array.from(byCodeMap.values());
                state.tempFiles.delete(reqData.temp_file_id);
                rebuildIndexes();
                await persistState();
                return jsonResponse({ success: true, message: `تم استيراد ${imported} صنف بنجاح وحفظهم في المتصفح.`, count: imported });
            }

            if (path === '/api/invoice/upload') {
                const fd = options.body;
                const file = fd && fd.get ? fd.get('file') : null;
                if (!file) return jsonResponse({ detail: 'لم يتم رفع ملف الفاتورة' }, 400);

                try {
                    const ext = (file.name.split('.').pop() || '').toLowerCase();
                    let rawItems = [];
                    let previewUrl = null;
                    let previewPages = null;
                    let totalPages = 1;

                    if (['xlsx', 'xls', 'csv'].includes(ext)) {
                        const buf = await file.arrayBuffer();
                        const rows = readWorkbookRows(buf);
                        rawItems = parseExcelInvoiceRows(rows);
                    } else if (ext === 'pdf') {
                        const resPdf = await parsePdfInvoiceFile(file);
                        rawItems = resPdf.items;
                        previewUrl = resPdf.previewUrl;
                        previewPages = resPdf.previewPages;
                        totalPages = resPdf.totalPages || 1;
                    } else if (['png', 'jpg', 'jpeg', 'webp'].includes(ext)) {
                        const resImg = await parseImageInvoiceFile(file);
                        rawItems = resImg.items;
                        previewUrl = resImg.previewUrl;
                        previewPages = [{ page: 1, total_pages: 1, url: previewUrl, items_count: rawItems.length, start_num: rawItems.length ? 1 : null, end_num: rawItems.length || null }];
                    } else {
                        return jsonResponse({ detail: 'صيغة الملف غير مدعومة. الصيغ المدعومة: Excel, PDF, PNG, JPG' }, 400);
                    }

                    state.lastPreviewUrl = previewUrl;
                    const matchedItems = rawItems.map(it => {
                        const m = matchItem(it);
                        m._fromExplicitBatchCol = Boolean(it._fromExplicitBatchCol);
                        return m;
                    });
                    // تنقية وتدقيق الباتش على مستوى الفاتورة (منع الأرقام التسلسلية 1,2,3 ومنع الكلمات الموجودة باسم الصنف)
                    sanitizeBatchNumbersAcrossInvoice(matchedItems);
                    for (const m of matchedItems) delete m._fromExplicitBatchCol;

                    const rawColumns = [
                        { id: 'col_code', header: 'كود الصنف', role: 'code', values: matchedItems.map(it => it.matched_code || it.item_code || it.invoice_barcode || '') },
                        { id: 'col_name', header: 'اسم وبيان الصنف', role: 'name', values: matchedItems.map(it => it.raw_name || '') },
                        { id: 'col_qty', header: 'الكمية / العدد', role: 'qty', values: matchedItems.map(it => String(it.quantity ?? 1)) },
                        { id: 'col_bonus', header: 'البونص / المجاني', role: 'bonus', values: matchedItems.map(it => String(it.bonus ?? 0)) },
                        { id: 'col_cost', header: 'سعر التكلفة (الفاتورة)', role: 'cost_price', values: matchedItems.map(it => String(it.cost_price ?? it.invoice_price ?? 0)) },
                        { id: 'col_disc1', header: 'الخصم 1 %', role: 'discount_1', values: matchedItems.map(it => String(it.discount_1 ?? 0)) },
                        { id: 'col_disc2', header: 'الخصم 2 %', role: 'discount_2', values: matchedItems.map(it => String(it.discount_2 ?? 0)) },
                        { id: 'col_batch', header: 'رقم التشغيلة (الباتش)', role: 'batch', values: matchedItems.map(it => it.batch_number || '') },
                        { id: 'col_exp', header: 'تاريخ الصلاحية (اكسباير)', role: 'expiry', values: matchedItems.map(it => it.expiry_date || '') }
                    ];

                    return jsonResponse({
                        success: true,
                        filename: file.name,
                        temp_file_id: 'inv_' + Date.now(),
                        preview_url: previewUrl,
                        preview_pages: previewPages,
                        total_pages: totalPages,
                        total_items: matchedItems.length,
                        items: matchedItems,
                        raw_columns: rawColumns
                    });
                } catch (err) {
                    console.error('[StaticEngine] Invoice parse error:', err);
                    return jsonResponse({ detail: 'حدث خطأ أثناء معالجة الفاتورة: ' + err.message }, 500);
                }
            }

            if (path === '/api/invoice/apply-mapping') {
                const data = JSON.parse(options.body || '{}');
                const mapping = data.mapping || {};
                const rows = data.rows || [];
                if (!rows.length) return jsonResponse({ detail: 'لا توجد أسطر بيانات لتطبيق التعيين عليها' }, 400);

                const roleToCol = {};
                for (const [colId, role] of Object.entries(mapping)) {
                    if (role && role !== 'ignore') roleToCol[role] = colId;
                }

                const newItems = rows.map(r => matchItem({
                    raw_name: String(r[roleToCol.name] || '').trim(),
                    item_code: String(r[roleToCol.code] || '').trim(),
                    barcode: String(r[roleToCol.code] || '').trim(),
                    quantity: parseIntSafe(r[roleToCol.qty], 1),
                    bonus: parseIntSafe(r[roleToCol.bonus], 0),
                    invoice_price: parseFloatSafe(r[roleToCol.cost_price]),
                    cost_price: parseFloatSafe(r[roleToCol.cost_price]),
                    discount_1: parseFloatSafe(r[roleToCol.discount_1]),
                    discount_2: parseFloatSafe(r[roleToCol.discount_2]),
                    batch_number: String(r[roleToCol.batch] || '').trim(),
                    expiry_date: String(r[roleToCol.expiry] || '').trim()
                }));

                return jsonResponse({ success: true, total_items: newItems.length, items: newItems });
            }

            if (path === '/api/export/excel') {
                const data = JSON.parse(options.body || '{}');
                const items = data.items || [];
                if (!items.length) return jsonResponse({ detail: 'لا توجد بنود لتصديرها' }, 400);
                const blob = buildExcelBlob(items);
                if (window.__LAST_EXPORT_URL__) {
                    try { URL.revokeObjectURL(window.__LAST_EXPORT_URL__); } catch {}
                }
                window.__LAST_EXPORT_URL__ = URL.createObjectURL(blob);
                return new Response(blob, {
                    status: 200,
                    headers: {
                        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                        'X-Static-Blob-Url': window.__LAST_EXPORT_URL__
                    }
                });
            }

            if (path === '/api/export/open-excel') {
                if (!window.__LAST_EXPORT_URL__) {
                    return jsonResponse({ detail: 'يرجى تصدير الفاتورة أولاً.' }, 400);
                }
                const a = document.createElement('a');
                a.href = window.__LAST_EXPORT_URL__;
                a.download = `فاتورة_مطابقة_${new Date().toISOString().slice(0, 10)}.xlsx`;
                document.body.appendChild(a);
                a.click();
                a.remove();
                return jsonResponse({ success: true, message: 'تم تحميل ملف الإكسيل على جهازك — افتحه مباشرة ببرنامج Excel.' });
            }
        }

        return jsonResponse({ detail: 'Endpoint not found in static mode: ' + path }, 404);
    }

    // Override global fetch ONLY for /api/* requests
    window.fetch = function (input, init) {
        const url = typeof input === 'string' ? input : (input && input.url ? input.url : '');
        if (url.startsWith('/api/') || url.includes('/api/')) {
            return handleApiRequest(url, init);
        }
        return nativeFetch(input, init);
    };
})();
