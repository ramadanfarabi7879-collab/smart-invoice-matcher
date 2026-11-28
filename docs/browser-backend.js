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
        s = s.toLowerCase();
        s = s.replace(/[^a-z0-9\s]/g, ' ');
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

    // ================= 5. Smart Matcher (1-to-1 with backend/matcher.py) =================
    const GENERIC_TERMS = new Set(['cream', 'ointment', 'solution', 'spray', 'tablet', 'tab', 'capsule', 'cap', 'drops', 'suspension', 'susp', 'syrup', 'sachet', 'sachets', 'sach', 'vial', 'ampoule', 'extra', 'forte', 'plus', 'adult', 'infant', 'pediatric']);
    const RELEASE_MODS_EN = ['xr', 'sr', 'mr', 'er', 'cr', 'retard', 'la', 'xl', 'plus', 'forte', 'extra', 'max', 'hct', 'comp', 'duo', 'advance'];
    const RELEASE_MODS_AR = {
        'اكس ار': 'xr', 'اس ار': 'sr', 'ام ار': 'mr', 'اي ار': 'er', 'سي ار': 'cr',
        'بلس': 'plus', 'فورت': 'forte', 'اكسترا': 'extra', 'ماكس': 'max', 'مركب': 'comp'
    };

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
        if (invEffectiveCost > 0) costPrice = invEffectiveCost;
        else if (invPrice > 0) costPrice = invPrice;
        else if (matched && parseFloatSafe(matched.cost_price) > 0) costPrice = parseFloatSafe(matched.cost_price);

        let bVal = parseIntSafe(item.bonus, 0);
        let qVal = (item.quantity !== undefined && item.quantity !== null && String(item.quantity).trim() !== '')
            ? parseIntSafe(item.quantity, bVal > 0 ? 0 : 1)
            : (bVal > 0 ? 0 : 1);

        if (bVal === 0 && qVal <= 0) qVal = 1;
        if (qVal === 0 && bVal <= 0) bVal = 1;

        const d1 = parseFloatSafe(item.discount_1 ?? item.discount_percent);
        const d2 = parseFloatSafe(item.discount_2);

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

            matched_code: String(matched ? matched.code : (cleanNumericCode(item.item_code) || cleanNumericCode(item.barcode))).trim(),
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

        // Priority 1: GTIN / Barcode / Code
        for (const bcVal of candidatesBc) {
            for (const v of getBarcodeVariants(bcVal)) {
                if (!v) continue;
                const vl = v.toLowerCase();
                if (state.byGtin.has(v)) return buildMatchResult(item, state.byGtin.get(v), 100, 'high', 'gtin');
                if (state.byGtin.has(vl)) return buildMatchResult(item, state.byGtin.get(vl), 100, 'high', 'gtin');
                if (state.byBarcode.has(v)) return buildMatchResult(item, state.byBarcode.get(v), 100, 'high', 'barcode');
                if (state.byBarcode.has(vl)) return buildMatchResult(item, state.byBarcode.get(vl), 100, 'high', 'barcode');
                const cc = cleanNumericCode(v);
                if (cc && state.byCode.has(cc)) return buildMatchResult(item, state.byCode.get(cc), 100, 'high', 'code');
                if (state.byCode.has(v)) return buildMatchResult(item, state.byCode.get(v), 100, 'high', 'code');
            }
        }

        // Priority 2: Saved Aliases
        const normAr = normalizeArabic(rawName);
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

        // Priority 4: Inverted index fuzzy match
        if (!state.searchEntries.length) return buildMatchResult(item, null, 0, 'low', 'none');

        const rawToks = (normAr + ' ' + normEn).match(/[a-zA-Z0-9\u0600-\u06FF]+/g) || [];
        const inputTokens = rawToks.map(t => t.toLowerCase()).filter(t => t.length >= 3);
        const candidateIndices = new Set();

        for (const t of inputTokens) {
            const idxs = state.tokenToIndices.get(t);
            if (idxs) {
                for (let k = 0; k < idxs.length && k < 150; k++) candidateIndices.add(idxs[k]);
            }
        }
        if (candidateIndices.size < 5) {
            for (const t of inputTokens) {
                const pref = t.slice(0, 4);
                if (pref.length >= 3) {
                    for (const [k, idxs] of state.tokenToIndices.entries()) {
                        if (k.startsWith(pref)) {
                            for (let j = 0; j < Math.min(idxs.length, 12); j++) candidateIndices.add(idxs[j]);
                            if (candidateIndices.size > 250) break;
                        }
                    }
                }
            }
        }

        const candList = candidateIndices.size > 0
            ? Array.from(candidateIndices).map(i => state.searchEntries[i])
            : state.searchEntries.slice(0, 150);

        const invPrice = parseFloatSafe(item.invoice_price);
        const distinctive = inputTokens.filter(t => !GENERIC_TERMS.has(t) && t.length >= 4);
        const inputNums = new Set(normEn.match(/\b\d+\b/g) || []);

        const inputMods = new Set();
        for (const m of RELEASE_MODS_EN) {
            if (new RegExp('\\b' + m + '\\b').test(normEn)) inputMods.add(m);
        }
        for (const [arM, code] of Object.entries(RELEASE_MODS_AR)) {
            if (normAr.includes(arM)) inputMods.add(code);
        }

        const scored = [];
        for (const e of candList) {
            const scEn = e.norm_en ? Math.max(tokenSortRatio(normEn, e.norm_en), tokenSetRatio(normEn, e.norm_en)) : 0;
            const scAr = e.norm_ar ? Math.max(tokenSortRatio(normAr, e.norm_ar), tokenSetRatio(normAr, e.norm_ar)) : 0;
            let sc = Math.max(scEn, scAr);

            const catText = e.norm_ar + ' ' + e.norm_en;
            let matchDist = 0;
            for (const dt of distinctive) if (catText.includes(dt)) matchDist++;
            if (matchDist > 0) sc += Math.min(20, matchDist * 10);

            const catMods = new Set();
            for (const m of RELEASE_MODS_EN) {
                if (new RegExp('\\b' + m + '\\b').test(e.norm_en)) catMods.add(m);
            }
            for (const [arM, code] of Object.entries(RELEASE_MODS_AR)) {
                if (e.norm_ar.includes(arM)) catMods.add(code);
            }

            const sameMods = inputMods.size === catMods.size && [...inputMods].every(x => catMods.has(x));
            if (!sameMods) sc -= 35;
            else if (inputMods.size > 0) sc += 20;

            if (sc >= 40) {
                const catNums = new Set(e.norm_en.match(/\b\d+\b/g) || []);
                let commonNums = 0;
                for (const n of inputNums) if (catNums.has(n)) commonNums++;
                if (commonNums > 0) sc += Math.min(15, commonNums * 8);
                else if (inputNums.size && catNums.size) sc -= 15;

                if (invPrice > 0 && e.p.selling_price > 0) {
                    const sellP = e.p.selling_price;
                    const costP = e.p.cost_price || 0;
                    if (Math.abs(invPrice - sellP) < 0.05) sc += 35;
                    else if (Math.abs(invPrice - sellP) < 0.5) sc += 15;
                    else if (costP > 0 && Math.abs(invPrice - costP) < 0.05) sc += 25;
                }
            }

            if (sc >= 35) scored.push([Math.min(100, Math.round(sc)), e.p]);
        }

        scored.sort((a, b) => b[0] - a[0]);

        if (scored.length > 0) {
            const [topScore, topProd] = scored[0];
            const suggestions = scored.slice(1, 4).map(([sc, alt]) => ({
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
            const confidence = topScore >= 80 ? 'high' : (topScore >= 60 ? 'medium' : 'low');
            const matchType = topScore >= 80 ? 'fuzzy_high' : (topScore >= 60 ? 'fuzzy_medium' : 'none');
            return buildMatchResult(item, topScore >= 45 ? topProd : null, topScore, confidence, matchType, suggestions);
        }

        return buildMatchResult(item, null, 0, 'low', 'none');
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
            const bonusRaw = cBonus !== -1 ? row[cBonus] : 0;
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

            items.push({
                raw_name: rawName || barcode || gtin || itemCode,
                item_code: itemCode,
                barcode,
                gtin,
                quantity: qtyRaw === '' ? '' : parseIntSafe(qtyRaw, 1),
                bonus: parseIntSafe(bonusRaw, 0),
                invoice_price: price,
                cost_price: price,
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

        // استبعاد الأرقام الضريبية (15 رقم أو تبدأ بـ 300/301/302/310/311/312/314)، والرقم الموحد (700)، والهواتف، والسجلات التجارية
        if (digits.length === 15) return false;
        if (/^(300|301|302|310|311|312|314)\d{9,}$/.test(digits)) return false;
        if (/^05\d{8}$/.test(digits) || /^966\d{8,}$/.test(digits) || /^01[1-7]\d{7}$/.test(digits)) return false;
        if (/^(9200\d{5}|800\d{7})$/.test(digits)) return false;
        if (/^700\d{7}$/.test(digits)) return false; // الرقم الوطني الموحد السعودي
        if (/^(1010|4030|2050|5850|3550|1131|4650)\d{6}$/.test(digits)) return false; // أرقام السجل التجاري السعودي
        if (/^(19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$/.test(digits)) return false; // تواريخ YYYYMMDD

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
            // ترويسة الفاتورة والمورد والعميل (إنجليزي)
            'tax invoice', 'simplified tax', 'vat invoice', 'credit note', 'debit note',
            'supplier', 'vendor', 'customer', 'client', 'bill to', 'billed to', 'ship to', 'sold to',
            'next global trade', 'trade company', 'trading company', 'medical company', 'pharma co',
            'co. ltd', 'ltd.', 'l.l.c', 'est.', 'establishment', 'pharmacy', 'drug store', 'warehouse',
            'vat no', 'vat number', 'vat id', 'vat reg', 'tax no', 'tax id', 'tax number', 'trn',
            'c.r.', 'c.r:', 'cr no', 'cr:', 'cr.', 'commercial reg', 'unified no', 'gln',
            'invoice no', 'invoice #', 'invoice number', 'inv no', 'inv #', 'invoice date', 'inv date',
            'due date', 'payment date', 'payment terms', 'terms of payment', 'delivery note', 'customer po',
            'p.o. no', 'po no', 'po number', 'order no', 'salesman', 'sales rep', 'created by', 'printed by',
            'address', 'p.o. box', 'po box', 'postal code', 'zip code', 'building no', 'district', 'street',
            'riyadh', 'jeddah', 'dammam', 'makkah', 'madinah', 'khobar', 'saudi arabia', 'kingdom of saudi', 'ksa',
            'tel.', 'tel:', 'phone', 'mobile', 'mob:', 'fax', 'email', 'e-mail', 'www.', 'http://', 'https://',
            'bank details', 'bank name', 'iban', 'swift', 'account name', 'account no', 'beneficiary',
            'signature', 'received by', 'approved by', 'stamp', 'camscanner', 'original', 'orqinial',
            'page ', 'of pages',
            // ترويسة الفاتورة والمورد والعميل (عربي مطبّع)
            'فاتوره ضريبيه', 'فاتوره مبسطه', 'فاتوره مبيعات', 'اشعار داين', 'اشعار مدين',
            'بيانات المورد', 'اسم المورد', 'المورد:', 'بيانات العميل', 'اسم العميل', 'العميل:', 'فاتوره الي', 'الي:',
            'الرقم الضريبي', 'رقم ضريبي', 'سجل تجاري', 'السجل التجاري', 'رقم موحد', 'الرقم الموحد',
            'رقم الفاتوره', 'تاريخ الفاتوره', 'تاريخ الاستحقاق', 'امر شراء', 'رقم الطلب', 'شروط السداد', 'تاريخ السداد', 'طريقه الدفع',
            'مندوب المبيعات', 'المندوب', 'الباءع', 'المستخدم', 'توقيع المستلم', 'توقيع', 'الختم', 'المستلم',
            'تفاصيل البنك', 'بيانات البنك', 'الحساب البنكي', 'ايبان', 'رقم الحساب', 'مصرف الراجحي', 'البنك الاهلي',
            'شركه صيدليه', 'شركه نيكست', 'نيكست غلوبال', 'شركه تجاره', 'مستودع ادويه', 'مؤسسه',
            'العنوان', 'الحي', 'الشارع', 'الرياض', 'جده', 'الدمام', 'مكه', 'المدينه', 'المملكه العربيه السعوديه',
            'هاتف', 'جوال', 'فاكس', 'تليفون', 'تلفون', 'ص.ب', 'الرمز البريدي', 'صفحه ',
            'اجمالي الرصيد', 'الرصيد المستحق', 'المبلغ المستحق', 'فقط لا غير', 'ريال سعودي فقط'
        ];

        for (const k of metaKeywords) {
            if (combined.includes(k) || normAr.includes(k)) return true;
        }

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

        // 3. الضريبة (نسبة وقيمة) يجب فحصها قبل rate/price حتى لا يُصنّف "Tax Rate" كسعر وحدة!
        if (/(tax\s*rate|vat\s*rate|vat\s*%|tax\s*%|نسبه\s*الضريبه|نسبه)/.test(t)) return 'vat_pct';
        if (/(tax\s*amount|vat\s*amount|قيمه\s*الضريبه|اجمالي\s*الضريبه|الضريبه|\bvat\b|\btax\b)/.test(t) && !/(taxable|subtotal|before|قبل|خاضع|بدون)/.test(t)) return 'vat_amt';

        // 4. سعر البيع مقابل سعر الوحدة/التكلفة
        if (/(retail\s*price|selling\s*price|sale\s*price|sales\s*price|public\s*price|سعر\s*البيع|سعر\s*بيع|البيع)/.test(t)) return 'selling_price';
        if (/(unit\s*price|u\.?\s*price|u\/p|cost\s*price|cost\b|\brate\b|price\b|سعر\s*الوحده|سعر\s*التكلفه|السعر|سعر)/.test(t)) return 'cost_price';

        // 5. الإجماليات والقيمة الخاضعة للضريبة
        if (/(taxable|subtotal|sub\s*total|total|amount|value|net\b|المجموع|الاجمالي|اجمالي|القيمه)/.test(t)) return 'total';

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
                    if (hasAnyBarcode && !nameTxt) {
                        const bcVal = bcFromCol[0] || rowBarcodes[0] || '';
                        const gtinVal = gtinFromCol[0] || rowBarcodes.find(x => x.length === 14) || '';
                        if (bcVal && !lastItem.barcode) lastItem.barcode = bcVal;
                        if (gtinVal && !lastItem.gtin) lastItem.gtin = gtinVal;
                        const { expiry, batch } = extractDateAndBatch(rowText.replace(bcVal, ' '));
                        if (expiry && !lastItem.expiry_date) lastItem.expiry_date = expiry;
                        if (batch && !lastItem.batch_number) lastItem.batch_number = batch;
                        continue;
                    }
                    // هل هذا السطر تكملة لاسم الصنف السابق (مثل سطور Juleb متعددة الأسطر أو Next Global)؟
                    if (nameTxt || (!hasAnyBarcode && /[A-Za-z\u0600-\u06FF]{2,}/.test(rowText))) {
                        const contText = (nameTxt || rowText).trim();
                        // تجاهل سطور العربي المعكوس المكررة إذا كان الصنف له اسم إنجليزي واضح + كود (مثل Juleb)
                        const isPureArabic = /^[\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF\s0-9.,\-/]+$/.test(contText);
                        const lastHasEnglish = /[A-Za-z]{3,}/.test(lastItem.raw_name || '');
                        if (contText.length <= 75 && !(isPureArabic && lastHasEnglish && lastItem.item_code)) {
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

                // إخراج السعر والخصومات والكمية مع استبعاد أي نسب % من خانة السعر وحماية ضد أرقام السجل/الضريبة الضخمة
                let qty = hasQtyNum ? parseIntSafe(qtyTxt, 1) : 1;
                const bonus = bonusTxt ? parseIntSafe(bonusTxt, 0) : 0;
                const cleanCostTxt = costTxt.replace(/\d+(?:\.\d+)?%/g, ' ').trim();
                let costPrice = cleanCostTxt ? parseFloatSafe(cleanCostTxt) : 0;
                const sellPrice = sellTxt ? parseFloatSafe(sellTxt) : 0;
                const disc1 = disc1Txt ? parseFloatSafe(disc1Txt) : 0;
                const disc2 = disc2Txt ? parseFloatSafe(disc2Txt) : 0;

                // حساب سعر الوحدة من الإجمالي إذا لم يوجد عمود سعر
                if (costPrice <= 0 && hasTotalNum && qty > 0) {
                    const totVal = parseFloatSafe(totalTxt);
                    if (totVal > 0) costPrice = Number((totVal / qty).toFixed(2));
                }

                // صمام أمان محاسبي للكمية: إذا لم تُقرأ الكمية من عمودها (أو بقيت 1 رغم أن الإجمالي مضاعف دقيق للسعر مثل 30.00 / 10.00 = 3)
                if (!hasQtyNum && costPrice > 0 && hasTotalNum) {
                    const totCandidates = (totalTxt.match(/\d+(?:,\d{3})*(?:\.\d+)?/g) || []).map(parseFloatSafe).filter(v => v > 0);
                    for (const tv of totCandidates) {
                        const rNet = tv / costPrice;
                        const rVat = tv / (costPrice * 1.15);
                        if (rNet >= 1.5 && rNet <= 5000 && Math.abs(rNet - Math.round(rNet)) < 0.02) {
                            qty = Math.round(rNet);
                            break;
                        }
                        if (rVat >= 1.5 && rVat <= 5000 && Math.abs(rVat - Math.round(rVat)) < 0.02) {
                            qty = Math.round(rVat);
                            break;
                        }
                    }
                }

                // رفض السطور الوهمية التي يكون فيها السعر أو الإجمالي رقم سجل تجاري أو رقم ضريبي (>= 100,000)
                if (costPrice >= 100000 || sellPrice >= 100000) {
                    continue;
                }

                // استخراج الباتش والصلاحية من أعمدتهما أو من نص السطر
                let batch = batchTxt.trim();
                let expiry = expTxt.trim();
                if (!batch || !expiry) {
                    const ext = extractDateAndBatch(rowText.replace(primaryBc, ' ').replace(primaryGtin, ' '));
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
                    expiry_date: expiry
                };

                allItems.push(itemObj);
                lastItem = itemObj;
                pageItemCount++;
            }
        }

        return allItems;
    }

    // المحرك العالمي الثاني (ENGINE 2): محلل بلوكات الفواتير متعددة الأسطر (2 أو 3 أسطر لكل صنف — مثل سيجالة، الصالحية، تمر، أركان، منصور ربيع)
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

    function extractDateAndBatch(text) {
        let expiry = '';
        let batch = '';
        let cleaned = text;
        // Match DD/MM/YYYY, YYYY/MM/DD, MM/YYYY, MM-YYYY
        const mDate = cleaned.match(/\b((?:20\d{2}[\/\-](?:0?[1-9]|1[0-2])(?:[\/\-](?:0?[1-9]|[12]\d|3[01]))?)|(?:(?:0?[1-9]|[12]\d|3[01])[\/\-](?:0?[1-9]|1[0-2])[\/\-](?:20)?\d{2})|(?:(?:0?[1-9]|1[0-2])[\/\-]20\d{2}))\b/);
        if (mDate) {
            expiry = mDate[1];
            cleaned = cleaned.replace(mDate[0], ' ');
        }
        // Match explicit batch tokens (alphanumeric 4-14 chars where BOTH 2+ digits AND 1+ uppercase letter are inside THE SAME WORD!)
        const batchMatches = cleaned.match(/\b(?=[A-Z0-9\-]{4,14}\b)(?=[A-Z0-9\-]*\d{2})(?=[A-Z0-9\-]*[A-Z])[A-Z0-9\-]+\b/g) || [];
        for (const bm of batchMatches) {
            if (/^\d+(ML|MG|GM|MCG|TAB|CAP|PC|PCS|G|L|OZ|MM|CM)$/i.test(bm)) continue;
            if (/^(W\/N|B&W|MEN|SPF\d+|UV\d+)$/i.test(bm)) continue;
            batch = bm;
            break;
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

        // Render Page 1 preview to dataURL
        let previewDataUrl = null;
        try {
            const page1 = await pdf.getPage(1);
            const vp = page1.getViewport({ scale: 1.5 });
            const canvas = document.createElement('canvas');
            canvas.width = vp.width;
            canvas.height = vp.height;
            const ctx = canvas.getContext('2d');
            await page1.render({ canvasContext: ctx, viewport: vp }).promise;
            previewDataUrl = canvas.toDataURL('image/jpeg', 0.85);
        } catch (e) {
            console.warn('[StaticEngine] PDF preview render warning:', e);
        }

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
                    if (Math.abs(row.y - sp.y) <= 5.5) {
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
        // 1. محرك الأعمدة البصرية بإحداثيات X (الأدق لجميع فواتير PDF الرقمية مثل Next Global و Juleb و Odoo و SAP وغيرها)
        let items = extractItemsUsingVisualColumns(pagesVisualRows);

        // 2. محرك بلوكات الأصناف متعددة الأسطر (2-3 أسطر لكل صنف)
        if (items.length === 0) {
            items = parseMultiLinePharmaBlocks(pagesLines);
        }

        // 3. المحرك النصي الذكي الاحتياطي
        if (items.length === 0) {
            items = parseInvoicePages(pagesLines);
        }

        // 4. إذا كان ملف PDF مصوّراً (سكان بدون طبقة نصية)، نشغّل القراءة الضوئية OCR مع إحداثيات الكلمات!
        if (items.length === 0 && totalExtractedChars < 40) {
            const ocrRes = await runBrowserOcrOnPdf(pdf);
            items = extractItemsUsingVisualColumns(ocrRes.pagesVisualRows);
            if (items.length === 0) items = parseMultiLinePharmaBlocks(ocrRes.pagesLines);
            if (items.length === 0) items = parseInvoicePages(ocrRes.pagesLines);
        }

        return { items, previewUrl: previewDataUrl };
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

    function tesseractDataToVisualRows(data) {
        const words = (data && Array.isArray(data.words)) ? data.words : [];
        if (!words.length) {
            const lines = (data && data.text) ? data.text.split(/\r?\n/) : [];
            return { lines, vRows: [] };
        }
        // في OCR، المحور Y يزيد لأسفل (عكس PDF) — نعكس إشارة Y ليتطابق مع محرك الأعمدة البصرية!
        const spans = [];
        for (const w of words) {
            const str = String(w.text || '').trim();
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
                if (Math.abs(row.y - sp.y) <= 10) {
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

    async function runBrowserOcrOnPdf(pdf) {
        const Tesseract = await ensureTesseract();
        const pagesLines = [];
        const pagesVisualRows = [];
        const maxPages = Math.min(pdf.numPages, 5);
        for (let p = 1; p <= maxPages; p++) {
            const page = await pdf.getPage(p);
            const vp = page.getViewport({ scale: 2.0 });
            const canvas = document.createElement('canvas');
            canvas.width = vp.width;
            canvas.height = vp.height;
            await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise;
            const { data } = await Tesseract.recognize(canvas, 'eng+ara');
            const parsed = tesseractDataToVisualRows(data);
            pagesLines.push(parsed.lines);
            pagesVisualRows.push(parsed.vRows);
        }
        return { pagesLines, pagesVisualRows };
    }

    async function parseImageInvoiceFile(file) {
        const previewUrl = URL.createObjectURL(file);
        const Tesseract = await ensureTesseract();
        const { data } = await Tesseract.recognize(file, 'eng+ara');
        const parsed = tesseractDataToVisualRows(data);
        let items = extractItemsUsingVisualColumns([parsed.vRows]);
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

                    if (['xlsx', 'xls', 'csv'].includes(ext)) {
                        const buf = await file.arrayBuffer();
                        const rows = readWorkbookRows(buf);
                        rawItems = parseExcelInvoiceRows(rows);
                    } else if (ext === 'pdf') {
                        const resPdf = await parsePdfInvoiceFile(file);
                        rawItems = resPdf.items;
                        previewUrl = resPdf.previewUrl;
                    } else if (['png', 'jpg', 'jpeg', 'webp'].includes(ext)) {
                        const resImg = await parseImageInvoiceFile(file);
                        rawItems = resImg.items;
                        previewUrl = resImg.previewUrl;
                    } else {
                        return jsonResponse({ detail: 'صيغة الملف غير مدعومة. الصيغ المدعومة: Excel, PDF, PNG, JPG' }, 400);
                    }

                    state.lastPreviewUrl = previewUrl;
                    const matchedItems = rawItems.map(it => matchItem(it));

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
