// إدارة حالة التطبيق

let currentItems = [];

let currentViewingProductCode = null;

let currentViewingInvoiceRowIndex = null;

let invoiceFilterText = '';

let invoiceFilterStatus = 'all'; // 'all', 'high', 'medium', 'low', 'bonus'



document.addEventListener('DOMContentLoaded', () => {

    // منع المتصفح من فتح الملفات كروابط عند إفلاتها خارج منطقة السحب

    window.addEventListener('dragover', (e) => e.preventDefault(), false);

    window.addEventListener('drop', (e) => e.preventDefault(), false);



    loadStats();

    setupNavigation();

    setupCatalogUpload();

    setupInvoiceUpload();

    setupExportHandlers();

    setupClearCatalog();

    setupCatalogManagement();

    setupProductModal();

    setupImportModal();

    setupColumnMappingModal();

    setupInvoiceColumnMappingModal();

    setupHeaderColumnMappingEvents();

    setupInvoiceFilters();

    setupInvoiceImageViewer();

    setupClearInvoice();

});



// 1. التبديل بين التبويبات (معالجة الفواتير / كروت ودليل الأصناف)

function setupNavigation() {

    const btnInvoices = document.getElementById('nav-btn-invoices');

    const btnCatalog = document.getElementById('nav-btn-catalog');

    const viewInvoices = document.getElementById('view-invoices');

    const viewCatalog = document.getElementById('view-catalog');

    const btnOpenFromCard = document.getElementById('btn-open-catalog-tab');



    function switchTab(tab) {

        if (tab === 'invoices') {

            btnInvoices.className = "px-4 py-2 rounded-lg bg-indigo-600 text-white shadow transition flex items-center gap-2";

            btnCatalog.className = "px-4 py-2 rounded-lg text-indigo-200 hover:text-white transition flex items-center gap-2";

            viewInvoices.classList.remove('hidden');

            viewCatalog.classList.add('hidden');

        } else {

            btnCatalog.className = "px-4 py-2 rounded-lg bg-indigo-600 text-white shadow transition flex items-center gap-2";

            btnInvoices.className = "px-4 py-2 rounded-lg text-indigo-200 hover:text-white transition flex items-center gap-2";

            viewCatalog.classList.remove('hidden');

            viewInvoices.classList.add('hidden');

            loadCatalogTable();

        }

    }



    btnInvoices.addEventListener('click', () => switchTab('invoices'));

    btnCatalog.addEventListener('click', () => switchTab('catalog'));

    if (btnOpenFromCard) {

        btnOpenFromCard.addEventListener('click', () => switchTab('catalog'));

    }

}



// 2. تحميل الإحصائيات العامة

async function loadStats() {

    try {

        const res = await fetch('/api/stats');

        const data = await res.json();

        document.getElementById('header-products-count').textContent = data.products_count.toLocaleString('ar-EG');

        document.getElementById('header-aliases-count').textContent = data.aliases_count.toLocaleString('ar-EG');

        document.getElementById('nav-catalog-badge').textContent = data.products_count;

        const totalBadge = document.getElementById('catalog-total-badge');

        if (totalBadge) totalBadge.textContent = `${data.products_count} صنف`;

    } catch (err) {

        console.error("فشل في تحميل الإحصائيات:", err);

    }

}



// 3. رفع ملف قاعدة الأصناف الأساسية (من البطاقة السريعة)

function setupCatalogUpload() {

    const dropzone = document.getElementById('dropzone-catalog');

    const input = document.getElementById('catalog-file-input');

    const status = document.getElementById('catalog-upload-status');



    if (!dropzone || !input) return;



    // منع ارتداد حدث النقر من عنصر input إلى dropzone

    input.addEventListener('click', (e) => e.stopPropagation());



    dropzone.addEventListener('click', (e) => {

        if (e.target !== input) {

            input.click();

        }

    });



    dropzone.addEventListener('dragover', (e) => {

        e.preventDefault();

        e.stopPropagation();

        dropzone.classList.add('border-indigo-500', 'bg-indigo-100/50');

    });



    dropzone.addEventListener('dragleave', (e) => {

        e.preventDefault();

        e.stopPropagation();

        dropzone.classList.remove('border-indigo-500', 'bg-indigo-100/50');

    });



    dropzone.addEventListener('drop', (e) => {

        e.preventDefault();

        e.stopPropagation();

        dropzone.classList.remove('border-indigo-500', 'bg-indigo-100/50');

        if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {

            openColumnMappingFlow(e.dataTransfer.files[0], 'append', status);

        }

    });



    input.addEventListener('change', () => {

        if (input.files && input.files.length > 0) {

            const file = input.files[0];

            input.value = '';

            openColumnMappingFlow(file, 'append', status);

        }

    });

}



// 4. رفع ومعالجة فاتورة المورد

function setupInvoiceUpload() {

    const dropzone = document.getElementById('dropzone-invoice');

    const input = document.getElementById('invoice-file-input');

    const status = document.getElementById('invoice-upload-status');



    if (!dropzone || !input) return;



    // منع ارتداد حدث النقر من عنصر input إلى dropzone

    input.addEventListener('click', (e) => e.stopPropagation());



    dropzone.addEventListener('click', (e) => {

        if (e.target !== input) {

            input.click();

        }

    });



    dropzone.addEventListener('dragover', (e) => {

        e.preventDefault();

        e.stopPropagation();

        dropzone.classList.add('border-emerald-500', 'bg-emerald-100/50');

    });



    dropzone.addEventListener('dragleave', (e) => {

        e.preventDefault();

        e.stopPropagation();

        dropzone.classList.remove('border-emerald-500', 'bg-emerald-100/50');

    });



    dropzone.addEventListener('drop', (e) => {

        e.preventDefault();

        e.stopPropagation();

        dropzone.classList.remove('border-emerald-500', 'bg-emerald-100/50');

        if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {

            handleInvoiceUpload(e.dataTransfer.files[0]);

        }

    });



    input.addEventListener('change', () => {

        if (input.files && input.files.length > 0) {

            const file = input.files[0];

            input.value = ''; // مهم جداً لإتاحة رفع نفس الملف مجدداً أو محاولة أخرى

            handleInvoiceUpload(file);

        }

    });



    async function handleInvoiceUpload(file) {

        if (!file) return;

        const isImg = /\.(png|jpe?g|bmp|webp|tiff)$/i.test(file.name);

        status.className = "mt-3 text-xs font-medium text-emerald-600 block animate-pulse";

        status.textContent = isImg 

            ? `⏳ جاري المسح الضوئي الذكي (OCR) لصورة الفاتورة "${file.name}" واستخراج ومطابقة البنود...` 

            : `⏳ جاري قراءة الفاتورة "${file.name}" واستخراج البيانات والمطابقة الذكية...`;



        const formData = new FormData();

        formData.append('file', file);



        try {

            const res = await fetch('/api/invoice/upload', {

                method: 'POST',

                body: formData

            });

            const data = await res.json();

            if (res.ok) {

                status.className = "mt-3 text-xs font-bold text-emerald-600 block";

                status.textContent = `✅ تم استخراج ومطابقة ${data.total_items} بند بنجاح من (${escapeHtml(file.name)}) مع كروت الأصناف وتفصيل البونص، الخصومات، والأسعار.`;

                currentItems = data.items || [];

                currentInvoiceRawColumns = data.raw_columns || [];

                renderReviewTable(currentItems);



                // تحميل وعرض جميع صفحات الفاتورة الأصلية مع الترقيم التلقائي لكل صنف
                if ((data.preview_pages && data.preview_pages.length > 0) || data.preview_url) {
                    loadInvoiceImage(data.preview_url, data.preview_pages, data.total_items || currentItems.length);
                }

            } else {

                status.className = "mt-3 text-xs font-bold text-rose-600 block";

                status.textContent = `❌ ${data.detail || "حدث خطأ أثناء معالجة الفاتورة"}`;

            }

        } catch (err) {

            console.error("Upload invoice error:", err);

            status.className = "mt-3 text-xs font-bold text-rose-600 block";

            status.textContent = `❌ تعذر رفع أو معالجة الفاتورة: ${err.message || 'خطأ في الشبكة أو الاتصال بالخادم'}`;

        }

    }

}



// 5. فلترة وبناء جدول مراجعة الفاتورة (فلترة بالاسم، GTIN، الباركود، كود الصنف، والباتش)

function getFilteredInvoiceItems() {

    if (!currentItems || currentItems.length === 0) return [];



    const q = (invoiceFilterText || '').trim().toLowerCase();

    const qDigits = q.replace(/\D/g, '');



    return currentItems.map((item, origIndex) => ({ item, origIndex })).filter(({ item }) => {

        // 1. فلترة حسب الحالة (Status Pill)

        if (invoiceFilterStatus === 'high') {

            const isHigh = item.score >= 80 || item.match_type === 'gtin' || item.match_type === 'barcode' || item.match_type === 'alias' || item.match_type === 'code';

            if (!isHigh) return false;

        } else if (invoiceFilterStatus === 'medium') {

            const isMed = item.score >= 60 && item.score < 80;

            if (!isMed) return false;

        } else if (invoiceFilterStatus === 'low') {

            const isLow = (item.score || 0) < 60;

            if (!isLow) return false;

        } else if (invoiceFilterStatus === 'bonus') {

            if (!item.bonus || item.bonus <= 0) return false;

        }



        // 2. فلترة حسب النص (الاسم، GTIN، الباركود، الكود، الباتش)

        if (q) {

            const nameEn = String(item.matched_name_en || item.matched_name || '').toLowerCase();

            const nameAr = String(item.matched_name_ar || '').toLowerCase();

            const rawName = String(item.raw_name || '').toLowerCase();

            const code = String(item.matched_code || '').toLowerCase();

            const gtin = String(item.matched_gtin || item.invoice_gtin || '').toLowerCase();

            const barcode = String(item.matched_barcode || item.invoice_barcode || '').toLowerCase();

            const batch = String(item.batch_number || '').toLowerCase();



            // مطابقة بالاسم العربي، الإنجليزي، كود الصنف، أو الباتش

            if (nameEn.includes(q) || nameAr.includes(q) || rawName.includes(q) || code.includes(q) || batch.includes(q)) {

                return true;

            }



            // مطابقة الأرقام في GTIN أو الباركود أو كود الصنف

            if (qDigits && qDigits.length >= 2) {

                if (gtin.includes(qDigits) || barcode.includes(qDigits) || code.includes(qDigits)) {

                    return true;

                }

            }



            return false;

        }



        return true;

    });

}



function setupInvoiceFilters() {

    const filterInput = document.getElementById('invoice-filter-input');

    const clearBtn = document.getElementById('btn-clear-invoice-filter');

    const filterPills = document.querySelectorAll('.inv-filter-btn');



    if (filterInput) {

        let debounceTimer;

        filterInput.addEventListener('input', () => {

            const val = filterInput.value.trim();

            invoiceFilterText = val;

            if (val) {

                if (clearBtn) clearBtn.classList.remove('hidden');

            } else {

                if (clearBtn) clearBtn.classList.add('hidden');

            }

            clearTimeout(debounceTimer);

            debounceTimer = setTimeout(() => {

                renderReviewTable();

            }, 100);

        });

    }



    if (clearBtn) {

        clearBtn.addEventListener('click', () => {

            if (filterInput) filterInput.value = '';

            invoiceFilterText = '';

            clearBtn.classList.add('hidden');

            renderReviewTable();

            if (filterInput) filterInput.focus();

        });

    }



    filterPills.forEach(btn => {

        btn.addEventListener('click', () => {

            filterPills.forEach(b => {

                b.classList.remove('active', 'bg-indigo-600', 'text-white', 'shadow-2xs');

                b.classList.add('bg-white', 'border', 'border-slate-200');

            });

            btn.classList.add('active', 'bg-indigo-600', 'text-white', 'shadow-2xs');

            btn.classList.remove('bg-white', 'border', 'border-slate-200');



            invoiceFilterStatus = btn.dataset.filter || 'all';

            renderReviewTable();

        });

    });

}



function renderReviewTable(itemsToRender = null) {

    const section = document.getElementById('review-section');

    const tbody = document.getElementById('items-table-body');

    const badge = document.getElementById('items-count-badge');

    const btnClearTop = document.getElementById('btn-clear-invoice-top');



    if (!currentItems || currentItems.length === 0) {

        section.classList.add('hidden');

        if (btnClearTop) btnClearTop.classList.add('hidden');

        return;

    }



    section.classList.remove('hidden');

    if (btnClearTop) btnClearTop.classList.remove('hidden');

    badge.textContent = `${currentItems.length} بنود`;



    // رسم ومزامنة مطابقة خانات الأعمدة في رأس الجدول مباشرة

    renderHeaderColumnMapping();



    // حساب إحصاءات الفاتورة الكلية

    let highCount = 0;

    let medCount = 0;

    let lowCount = 0;

    let bonusCount = 0;



    currentItems.forEach(item => {

        if (item.score >= 80 || item.match_type === 'barcode' || item.match_type === 'gtin' || item.match_type === 'alias' || item.match_type === 'code') {

            highCount++;

        } else if (item.score >= 60) {

            medCount++;

        } else {

            lowCount++;

        }

        if (item.bonus && item.bonus > 0) {

            bonusCount++;

        }

    });



    // تحديث بطاقات الإحصاءات وشارات أزرار الفلترة

    const statTotalEl = document.getElementById('stat-total');

    if (statTotalEl) statTotalEl.textContent = currentItems.length;

    const statHighEl = document.getElementById('stat-high');

    if (statHighEl) statHighEl.textContent = highCount;

    const statMedEl = document.getElementById('stat-medium');

    if (statMedEl) statMedEl.textContent = medCount;

    const statLowEl = document.getElementById('stat-low');

    if (statLowEl) statLowEl.textContent = lowCount;



    const countAllEl = document.getElementById('inv-count-all');

    if (countAllEl) countAllEl.textContent = currentItems.length;

    const countHighEl = document.getElementById('inv-count-high');

    if (countHighEl) countHighEl.textContent = highCount;

    const countMedEl = document.getElementById('inv-count-medium');

    if (countMedEl) countMedEl.textContent = medCount;

    const countLowEl = document.getElementById('inv-count-low');

    if (countLowEl) countLowEl.textContent = lowCount;

    const countBonEl = document.getElementById('inv-count-bonus');

    if (countBonEl) countBonEl.textContent = bonusCount;



    // استخراج القائمة المفلترة

    const filteredList = getFilteredInvoiceItems();



    const visibleCountEl = document.getElementById('inv-visible-count');

    if (visibleCountEl) visibleCountEl.textContent = filteredList.length;

    const totalCountEl = document.getElementById('inv-total-count');

    if (totalCountEl) totalCountEl.textContent = currentItems.length;



    tbody.innerHTML = '';



    if (filteredList.length === 0) {

        tbody.innerHTML = `

            <tr>

                <td colspan="14" class="p-8 text-center text-slate-400 text-xs font-semibold">

                    🔍 لا توجد بنود تطابق الفلتر أو كلمة البحث الحالية. جرب مسح الفلترة أو كتابة مصطلح آخر.

                </td>

            </tr>

        `;

        return;

    }



    filteredList.forEach(({ item, origIndex }) => {

        const tr = document.createElement('tr');

        const isUnmatchedRow = (item.match_type === 'none' || (!item.matched_code && (item.score || 0) < 80));
        tr.className = isUnmatchedRow
            ? "bg-rose-50/45 hover:bg-rose-50/80 transition border-b border-rose-200/70"
            : "hover:bg-slate-50 transition border-b border-slate-100";



        let badgeClass = 'badge-match-high';

        let matchLabel = `تطابق ${item.score}%`;

        if (item.match_type === 'gtin') {

            matchLabel = `GTIN 100%`;

        } else if (item.match_type === 'barcode') {

            matchLabel = `باركود 100%`;

        } else if (item.match_type === 'code') {

            matchLabel = `كود 100%`;

        } else if (item.match_type === 'alias') {

            matchLabel = `ربط سابق 100%`;

        } else if (item.score >= 80) {

            matchLabel = `تطابق ذكي ${item.score}%`;

        } else if (item.score >= 60) {

            badgeClass = 'badge-match-medium';

            matchLabel = `مقترح ${item.score}%`;

        } else {

            badgeClass = 'badge-match-low';

            matchLabel = `غير مطابق`;

        }



        const gtinOrBc = item.matched_gtin || item.matched_barcode || item.invoice_gtin || item.invoice_barcode || '-';

        // إذا طابق الصنف نعرض اسم كرت الصنف؛ وإذا كان غير مطابق نعرض مسمى الفاتورة الأصلي بنفس الترتيب بوضوح
        const cardNameEn = item.matched_name_en || item.matched_name || item.raw_name || '';

        const cardNameAr = item.matched_name_ar || '';



        tr.innerHTML = `

            <td class="py-1 px-0.5 text-center text-slate-500 font-bold bg-slate-50 text-[11px]">

                <div class="flex items-center justify-center gap-1">

                    <input type="checkbox" class="item-select-checkbox cursor-pointer rounded border-slate-300 w-3.5 h-3.5 align-middle" data-index="${origIndex}">

                    <span>${origIndex + 1}</span>

                </div>

            </td>

            <td class="py-1 px-0.5 text-center">

                <div class="flex items-center justify-center gap-0.5 w-full">

                    <input type="text" inputmode="numeric" oninput="this.value=this.value.replace(/\\D/g,'')" 

                           class="table-input text-center font-mono font-bold matched-code-input" 

                           data-index="${origIndex}" value="${escapeHtml(item.matched_code || '')}" 

                           placeholder="كود" title="${escapeHtml(item.matched_code || '')}">

                    <button type="button" class="btn-view-card p-0.5 text-[11px] text-indigo-600 hover:text-indigo-800 hover:bg-indigo-50 rounded transition shrink-0" 

                            title="عرض كرت الصنف كامل وتعديله" data-index="${origIndex}">

                        📋

                    </button>

                </div>

            </td>

            <td class="py-1 px-1.5">

                <div class="relative">

                    <input type="text" class="table-input font-bold text-slate-900 matched-name-input" dir="ltr"

                           data-index="${origIndex}" value="${escapeHtml(cardNameEn)}" placeholder="اسم الصنف (كرت الصنف)...">

                    ${cardNameAr ? `<div class="text-[10px] text-slate-500 font-medium leading-tight mt-0.5 truncate max-w-[260px]" title="${escapeHtml(cardNameAr)}">${escapeHtml(cardNameAr)}</div>` : ''}

                    <div class="search-dropdown-menu hidden absolute right-0 top-full mt-1 w-full bg-white border border-slate-300 rounded-lg shadow-xl z-20 max-h-48 overflow-y-auto"></div>

                </div>

            </td>

            <td class="py-1 px-1 text-center">

                <span class="inline-block px-1.5 py-0.5 rounded-full font-bold text-[9.5px] ${badgeClass}">

                    ${matchLabel}

                </span>

            </td>

            <td class="py-1 px-1 text-center font-mono text-[10px] text-slate-600 font-semibold truncate max-w-[100px]" title="${escapeHtml(gtinOrBc)}">

                ${escapeHtml(gtinOrBc)}

            </td>

            <td class="py-1 px-1 text-center">

                <input type="number" step="0.01" class="table-input text-center font-bold selling-price-input" data-index="${origIndex}" value="${item.selling_price || 0}">

            </td>

            <td class="py-1 px-1 text-center">

                <input type="number" step="0.01" class="table-input text-center font-bold cost-price-input" data-index="${origIndex}" value="${item.cost_price || 0}">

            </td>

            <td class="py-1 px-1 text-center">

                <input type="number" min="0" class="table-input text-center font-bold quantity-input" data-index="${origIndex}" value="${item.quantity !== undefined && item.quantity !== null ? item.quantity : 0}">

            </td>

            <td class="py-1 px-1 text-center">

                <input type="number" min="0" class="table-input text-center font-bold bonus-input" data-index="${origIndex}" value="${item.bonus || 0}" placeholder="0">

            </td>

            <td class="py-1 px-0.5 text-center">

                <input type="number" step="0.01" min="0" max="100" class="table-input text-center disc1-input" data-index="${origIndex}" value="${item.discount_1 || 0}" placeholder="0">

            </td>

            <td class="py-1 px-0.5 text-center">

                <input type="number" step="0.01" min="0" max="100" class="table-input text-center disc2-input" data-index="${origIndex}" value="${item.discount_2 || 0}" placeholder="0">

            </td>

            <td class="py-1 px-1 text-center">

                <input type="text" class="table-input text-center font-mono batch-input" data-index="${origIndex}" value="${escapeHtml(item.batch_number || '')}" placeholder="باتش">

            </td>

            <td class="py-1 px-1 text-center">

                <input type="text" class="table-input text-center font-mono expiry-input" data-index="${origIndex}" value="${escapeHtml(item.expiry_date || '')}" placeholder="DD/MM/YYYY">

            </td>

            <td class="py-1 px-1 text-center">

                <div class="flex items-center justify-center gap-1">

                    <button title="عرض كرت الصنف كامل" class="btn-view-card p-1 text-indigo-600 hover:text-indigo-800 hover:bg-indigo-100 rounded text-xs transition" data-index="${origIndex}">

                        📋

                    </button>

                    <button title="حفظ الربط" class="btn-save-alias p-1 text-sky-600 hover:text-sky-800 hover:bg-sky-100 rounded text-xs transition" data-index="${origIndex}">

                        💾

                    </button>

                    <button title="حذف" class="btn-delete-row p-1 text-rose-500 hover:text-rose-700 hover:bg-rose-100 rounded text-xs transition" data-index="${origIndex}">

                        🗑️

                    </button>

                </div>

            </td>

        `;



        tbody.appendChild(tr);

    });



    // إعادة ربط أحداث العناصر في الجدول

    attachTableEvents();

}



function attachTableEvents() {

    // 1. أزرار عرض كرت الصنف بالكامل

    document.querySelectorAll('.btn-view-card').forEach(btn => {

        btn.addEventListener('click', (e) => {

            const idx = parseInt(e.currentTarget.dataset.index);

            const item = currentItems[idx];

            if (item) {

                openProductCardFromInvoice(item, idx);

            }

        });

    });



    // 2. تحديث الحقول اليدوية ومزامنتها في currentItems

    document.querySelectorAll('.raw-name-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].raw_name = e.target.value.trim();

        });

    });



    document.querySelectorAll('.quantity-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            const val = parseInt(e.target.value);

            currentItems[idx].quantity = isNaN(val) ? 0 : val;

        });

    });



    document.querySelectorAll('.bonus-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].bonus = parseInt(e.target.value) || 0;

        });

    });



    document.querySelectorAll('.disc1-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].discount_1 = parseFloat(e.target.value) || 0.0;

        });

    });



    document.querySelectorAll('.disc2-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].discount_2 = parseFloat(e.target.value) || 0.0;

        });

    });



    document.querySelectorAll('.batch-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].batch_number = e.target.value.trim();

        });

    });



    document.querySelectorAll('.expiry-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].expiry_date = e.target.value.trim();

        });

    });



    document.querySelectorAll('.selling-price-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].selling_price = parseFloat(e.target.value) || 0.0;

        });

    });



    document.querySelectorAll('.cost-price-input').forEach(el => {

        el.addEventListener('change', (e) => {

            const idx = parseInt(e.target.dataset.index);

            currentItems[idx].cost_price = parseFloat(e.target.value) || 0.0;

        });

    });



    document.querySelectorAll('.matched-code-input').forEach(el => {

        el.addEventListener('change', async (e) => {

            const idx = parseInt(e.target.dataset.index);

            const codeVal = e.target.value.replace(/\D/g, '').trim();

            currentItems[idx].matched_code = codeVal;

            e.target.title = codeVal;



            if (codeVal) {

                try {

                    const res = await fetch(`/api/product?code=${encodeURIComponent(codeVal)}`);

                    if (res.ok) {

                        const prod = await res.json();

                        const enName = prod.name_en || prod.name || '';

                        const arName = prod.name_ar || '';

                        currentItems[idx].matched_name = enName || arName;

                        currentItems[idx].matched_name_ar = arName;

                        currentItems[idx].matched_name_en = enName;

                        currentItems[idx].matched_gtin = prod.gtin || '';

                        currentItems[idx].matched_barcode = prod.barcode || '';

                        

                        const catSell = parseFloat(prod.selling_price) || 0.0;

                        const catCost = parseFloat(prod.cost_price) || 0.0;

                        const invPrice = parseFloat(currentItems[idx].invoice_price) || 0.0;

                        const hasGtin = Boolean(prod.gtin || (prod.barcode && prod.barcode.length === 14) || currentItems[idx].invoice_gtin);



                        if (hasGtin) {

                            const sellP = invPrice > 0 ? invPrice : catSell;

                            currentItems[idx].selling_price = sellP;

                            currentItems[idx].cost_price = sellP;

                        } else {

                            if (invPrice > 0 && catSell > 0) {

                                currentItems[idx].cost_price = Math.min(invPrice, catSell);

                                currentItems[idx].selling_price = Math.max(invPrice, catSell);

                            } else if (invPrice > 0) {

                                currentItems[idx].selling_price = invPrice;

                                currentItems[idx].cost_price = invPrice;

                            } else {

                                currentItems[idx].selling_price = catSell;

                                currentItems[idx].cost_price = catCost > 0 ? catCost : catSell;

                            }

                        }

                        currentItems[idx].score = 100;

                        currentItems[idx].confidence = 'high';

                        currentItems[idx].match_type = 'code';

                        renderReviewTable();

                    }

                } catch (err) {}

            }

        });

    });



    document.querySelectorAll('.matched-name-input').forEach(el => {

        let debounceTimer;

        el.addEventListener('input', (e) => {

            clearTimeout(debounceTimer);

            const query = e.target.value.trim();

            const idx = parseInt(e.target.dataset.index);

            const dropdown = e.target.parentElement.querySelector('.search-dropdown-menu');



            if (query.length < 2) {

                if (dropdown) dropdown.classList.add('hidden');

                return;

            }



            debounceTimer = setTimeout(async () => {

                if (window._inlineSearchAbort) window._inlineSearchAbort.abort();
                window._inlineSearchAbort = new AbortController();

                try {

                    const res = await fetch(`/api/catalog/search?q=${encodeURIComponent(query)}`, { signal: window._inlineSearchAbort.signal });

                    const results = await res.json();

                    if (dropdown) renderDropdown(dropdown, results, idx);

                } catch (err) {

                    if (err.name !== 'AbortError') console.error("خطأ في البحث:", err);

                }

            }, 250);

        });



        el.addEventListener('focus', (e) => {

            const idx = parseInt(e.target.dataset.index);

            const dropdown = e.target.parentElement.querySelector('.search-dropdown-menu');

            const item = currentItems[idx];

            if (item && item.suggestions && item.suggestions.length > 0 && dropdown) {

                renderDropdown(dropdown, item.suggestions, idx, true);

            }

        });

    });



    document.addEventListener('click', (e) => {

        if (!e.target.closest('.matched-name-input') && !e.target.closest('.search-dropdown-menu')) {

            document.querySelectorAll('.search-dropdown-menu').forEach(d => d.classList.add('hidden'));

        }

    });



    document.querySelectorAll('.btn-save-alias').forEach(btn => {

        btn.addEventListener('click', async (e) => {

            const idx = parseInt(e.currentTarget.dataset.index);

            const item = currentItems[idx];

            if (!item.matched_code) {

                alert("يرجى اختيار الصنف أو إدخال كود الصنف الرقمي أولاً لحفظ الربط.");

                return;

            }



            try {

                const res = await fetch('/api/aliases/save', {

                    method: 'POST',

                    headers: { 'Content-Type': 'application/json' },

                    body: JSON.stringify({

                        invoice_name: item.raw_name,

                        product_code: item.matched_code

                    })

                });

                const data = await res.json();

                if (res.ok) {

                    alert(`✅ تم حفظ الربط بنجاح!\nسيتذكر البرنامج أن "${item.raw_name}" هو الصنف ذو الكود "${item.matched_code}" تلقائياً.`);

                    loadStats();

                }

            } catch (err) {

                alert("حدث خطأ أثناء حفظ الربط.");

            }

        });

    });



    // إدارة تحديد الأصناف (حذف بعض من الفاتورة)

    function updateSelectedUI() {

        const checked = Array.from(document.querySelectorAll('.item-select-checkbox:checked'));

        const allBoxes = Array.from(document.querySelectorAll('.item-select-checkbox'));

        const count = checked.length;

        const btnDel = document.getElementById('btn-delete-selected');

        const cntSpan = document.getElementById('selected-count');

        if (cntSpan) cntSpan.textContent = count;

        if (btnDel) {

            if (count > 0) btnDel.classList.remove('hidden');

            else btnDel.classList.add('hidden');

        }

        const selectAll = document.getElementById('select-all-items');

        if (selectAll && allBoxes.length > 0) {

            selectAll.checked = (checked.length === allBoxes.length);

            selectAll.indeterminate = (checked.length > 0 && checked.length < allBoxes.length);

        }

    }



    document.querySelectorAll('.item-select-checkbox').forEach(cb => {

        cb.addEventListener('change', updateSelectedUI);

    });



    const selectAll = document.getElementById('select-all-items');

    if (selectAll) {

        selectAll.onclick = (e) => {

            const isChecked = e.target.checked;

            document.querySelectorAll('.item-select-checkbox').forEach(cb => {

                cb.checked = isChecked;

            });

            updateSelectedUI();

        };

    }



    // زر حذف سطر فردي

    document.querySelectorAll('.btn-delete-row').forEach(btn => {

        btn.addEventListener('click', (e) => {

            const idx = parseInt(e.currentTarget.dataset.index);

            const item = currentItems[idx];

            const name = item ? (item.matched_name_en || item.matched_name || `البند رقم ${idx + 1}`) : `البند رقم ${idx + 1}`;

            if (confirm(`هل أنت متأكد من مسح الصنف "${name}" من الفاتورة؟`)) {

                currentItems.splice(idx, 1);

                if (currentItems.length === 0) {

                    document.getElementById('review-section').classList.add('hidden');

                    const fileInput = document.getElementById('invoice-file-input');

                    if (fileInput) fileInput.value = '';

                    const status = document.getElementById('invoice-upload-status');

                    if (status) {

                        status.textContent = 'تم مسح جميع بنود الفاتورة بنجاح. يمكنك رفع فاتورة جديدة الآن.';

                        status.className = 'mt-3 text-xs font-bold text-slate-500 block';

                    }

                } else {

                    renderReviewTable();

                }

            }

        });

    });

}



// فتح كرت الصنف مباشرة من سطر الفاتورة

async function openProductCardFromInvoice(item, origIndex) {

    currentViewingInvoiceRowIndex = origIndex;



    const banner = document.getElementById('modal-invoice-context-banner');

    const rawNameEl = document.getElementById('modal-ctx-raw-name');

    const infoEl = document.getElementById('modal-ctx-info');



    if (banner && rawNameEl && infoEl) {

        banner.classList.remove('hidden');

        rawNameEl.textContent = item.raw_name || item.matched_name || 'صنف غير محدد';

        infoEl.textContent = `العدد: ${item.quantity || 0} | بونص: ${item.bonus || 0} | السعر: ${(item.invoice_price || item.cost_price || 0).toFixed(2)} ر.س`;

    }



    // 1. إذا كان البند يحمل كوداً مطابقاً مسبقاً

    if (item.matched_code) {

        await openProductCardModal(item.matched_code);

        return;

    }



    // 2. محاولة البحث بـ GTIN أو الباركود

    const gtin = item.matched_gtin || item.invoice_gtin;

    const barcode = item.matched_barcode || item.invoice_barcode;



    if (gtin) {

        try {

            const res = await fetch(`/api/product?gtin=${encodeURIComponent(gtin)}`);

            if (res.ok) {

                const prod = await res.json();

                if (prod && prod.code) {

                    await openProductCardModal(prod.code);

                    return;

                }

            }

        } catch (e) {}

    }



    if (barcode) {

        try {

            const res = await fetch(`/api/product?barcode=${encodeURIComponent(barcode)}`);

            if (res.ok) {

                const prod = await res.json();

                if (prod && prod.code) {

                    await openProductCardModal(prod.code);

                    return;

                }

            }

        } catch (e) {}

    }



    // 3. في حال صنف جديد لم يطابق، فتح كرت الصنف وتعبئته ببيانات الفاتورة

    await openProductCardModal(null);

    

    const searchInp = document.getElementById('prod-modal-search-input');

    const fieldNameAr = document.getElementById('prod-field-name-ar');

    const fieldNameEn = document.getElementById('prod-field-name-en');

    const fieldSelling = document.getElementById('prod-field-selling-price');

    const fieldCost = document.getElementById('prod-field-cost-price');



    if (searchInp) searchInp.value = item.raw_name || '';

    renderGtinFields(gtin || '');

    renderBarcodeFields(barcode || '');

    if (fieldNameEn) fieldNameEn.value = item.raw_name || '';

    if (fieldNameAr) fieldNameAr.value = item.matched_name_ar || '';

    if (fieldSelling) fieldSelling.value = item.selling_price || item.invoice_price || 0;

    if (fieldCost) fieldCost.value = item.cost_price || item.invoice_price || 0;



    updateMarginCalculation();

}



function renderDropdown(dropdown, items, rowIndex, isSuggestion = false) {

    if (!items || items.length === 0) {

        dropdown.classList.add('hidden');

        return;

    }



    dropdown.innerHTML = '';

    if (isSuggestion) {

        const header = document.createElement('div');

        header.className = 'px-3 py-1 bg-slate-100 text-[10px] font-bold text-slate-500';

        header.textContent = 'أقرب التطابقات المقترحة:';

        dropdown.appendChild(header);

    }



    items.forEach(prod => {

        const div = document.createElement('div');

        div.className = "px-3 py-2 text-right hover:bg-indigo-50 cursor-pointer border-b border-slate-100 flex justify-between items-center text-xs";

        

        const ar = prod.name_ar || prod.name || '';

        const en = prod.name_en ? ` (${prod.name_en})` : '';



        div.innerHTML = `

            <div>

                <span class="font-bold text-slate-800">${escapeHtml(ar + en)}</span>

                <span class="text-[10px] text-slate-400 block font-mono">كود: ${escapeHtml(prod.code)} ${prod.gtin ? `| GTIN: ${escapeHtml(prod.gtin)}` : ''} ${prod.barcode ? `| باركود: ${escapeHtml(prod.barcode)}` : ''}</span>

            </div>

            <div class="text-emerald-600 font-bold text-left font-mono">

                ${prod.selling_price ? prod.selling_price.toFixed(2) + ' ر.س' : ''}

            </div>

        `;



        div.addEventListener('click', () => {

            const enName = prod.name_en || prod.name || '';

            const arName = prod.name_ar || '';

            currentItems[rowIndex].matched_name = enName || arName;

            currentItems[rowIndex].matched_name_ar = arName;

            currentItems[rowIndex].matched_name_en = enName;

            currentItems[rowIndex].matched_code = prod.code;

            currentItems[rowIndex].matched_gtin = prod.gtin || '';

            currentItems[rowIndex].matched_barcode = prod.barcode || '';

            

            const catSell = parseFloat(prod.selling_price) || 0.0;

            const catCost = parseFloat(prod.cost_price) || 0.0;

            const invPrice = parseFloat(currentItems[rowIndex].invoice_price) || 0.0;

            const hasGtin = Boolean(prod.gtin || (prod.barcode && prod.barcode.length === 14) || currentItems[rowIndex].invoice_gtin);



            if (hasGtin) {

                // قاعدة ثابتة: أي صنف له GTIN أو دواء، سعر التكلفة هو سعر البيع

                const sellP = invPrice > 0 ? invPrice : catSell;

                currentItems[rowIndex].selling_price = sellP;

                currentItems[rowIndex].cost_price = sellP;

            } else {

                // أصناف التجميل أو بدون GTIN:

                if (invPrice > 0 && catSell > 0) {

                    if (Math.abs(invPrice - catSell) < 0.01) {

                        currentItems[rowIndex].selling_price = catSell;

                        currentItems[rowIndex].cost_price = catSell;

                    } else {

                        // ضع السعر الأقل في التكلفة والأعلى في البيع

                        currentItems[rowIndex].cost_price = Math.min(invPrice, catSell);

                        currentItems[rowIndex].selling_price = Math.max(invPrice, catSell);

                    }

                } else if (invPrice > 0) {

                    currentItems[rowIndex].selling_price = invPrice;

                    currentItems[rowIndex].cost_price = invPrice;

                } else {

                    currentItems[rowIndex].selling_price = catSell;

                    currentItems[rowIndex].cost_price = catCost > 0 ? catCost : catSell;

                }

            }



            currentItems[rowIndex].score = 100;

            currentItems[rowIndex].confidence = 'high';

            renderReviewTable(currentItems);

        });



        dropdown.appendChild(div);

    });



    dropdown.classList.remove('hidden');

}



// 6. إدارة جدول كروت الأصناف في تبويب الدليل

function setupCatalogManagement() {

    const searchInput = document.getElementById('catalog-search-input');

    const refreshBtn = document.getElementById('btn-refresh-catalog');

    const clearBtn = document.getElementById('btn-clear-catalog-search');

    const btnOpenSearch = document.getElementById('btn-open-search-product-modal');



    let debounceTimer;

    searchInput.addEventListener('input', () => {

        const val = searchInput.value.trim();

        if (val) {

            clearBtn.classList.remove('hidden');

        } else {

            clearBtn.classList.add('hidden');

        }

        clearTimeout(debounceTimer);

        debounceTimer = setTimeout(() => {

            loadCatalogTable(val);

        }, 250);

    });



    clearBtn.addEventListener('click', () => {

        searchInput.value = '';

        clearBtn.classList.add('hidden');

        document.getElementById('catalog-search-count-badge').classList.add('hidden');

        loadCatalogTable('');

        searchInput.focus();

    });



    refreshBtn.addEventListener('click', () => {

        loadCatalogTable(searchInput.value.trim());

    });



    if (btnOpenSearch) {

        btnOpenSearch.addEventListener('click', () => {

            openProductCardModal(null);

            setTimeout(() => {

                const modalSearchInput = document.getElementById('prod-modal-search-input');

                if (modalSearchInput) modalSearchInput.focus();

            }, 100);

        });

    }

}



async function loadCatalogTable(query = '') {

    const tbody = document.getElementById('catalog-table-body');

    const loading = document.getElementById('catalog-loading');

    const empty = document.getElementById('catalog-empty');

    const countBadge = document.getElementById('catalog-search-count-badge');



    loading.classList.remove('hidden');

    empty.classList.add('hidden');

    tbody.innerHTML = '';



    if (window._catalogTableAbort) window._catalogTableAbort.abort();
    window._catalogTableAbort = new AbortController();

    try {

        const fetchLimit = query ? 150 : 100;
        const url = `/api/catalog/products?query=${encodeURIComponent(query)}&limit=${fetchLimit}`;

        const res = await fetch(url, { signal: window._catalogTableAbort.signal });

        const products = await res.json();



        loading.classList.add('hidden');



        if (query) {

            countBadge.textContent = `تم العثور على ${products.length} صنف`;

            countBadge.classList.remove('hidden');

        } else {

            countBadge.classList.add('hidden');

        }



        if (!products || products.length === 0) {

            empty.classList.remove('hidden');

            if (query) {

                empty.textContent = `لم يتم العثور على أصناف مطابقة لكلمة البحث "${query}". جرب كلمة بحث أخرى.`;

            } else {

                empty.textContent = `لا توجد أصناف مسجلة حالياً. اضغط على "استيراد أصناف" أو "إضافة كرت صنف جديد".`;

            }

            return;

        }



        products.forEach((p, idx) => {

            const tr = document.createElement('tr');

            tr.className = "hover:bg-slate-50 transition border-b border-slate-100";

            

            // تجهيز عرض الباركودات و GTINs المتعددة بنظام عمود تحت بعض

            const renderStackedList = (str) => {

                if (!str || str === '-') return '<span class="text-slate-300">-</span>';

                const parts = str.split(',').map(s => s.trim()).filter(Boolean);

                if (parts.length === 0) return '<span class="text-slate-300">-</span>';

                return `<div class="flex flex-col gap-1 items-center justify-center">` +

                    parts.map(pt => `<span class="inline-block bg-slate-100 text-slate-800 font-mono text-[11px] px-2 py-0.5 rounded border border-slate-200 tracking-tight whitespace-nowrap shadow-2xs">${escapeHtml(pt)}</span>`).join('') +

                    `</div>`;

            };



            tr.innerHTML = `

                <td class="p-2.5 text-center text-slate-400 font-bold">${idx + 1}</td>

                <td class="p-2.5 font-mono font-bold text-indigo-700 text-center tracking-tight">${escapeHtml(p.code)}</td>

                <td class="p-2.5 text-center">${renderStackedList(p.gtin)}</td>

                <td class="p-2.5 text-center">${renderStackedList(p.barcode)}</td>

                <td class="p-2.5 font-bold text-slate-800">${escapeHtml(p.name_ar || p.name || '-')}</td>

                <td class="p-2.5 font-medium text-slate-600" dir="ltr">${escapeHtml(p.name_en || '-')}</td>

                <td class="p-2.5 text-center font-bold text-emerald-600 font-mono">${(p.selling_price || 0).toFixed(2)} ر.س</td>

                <td class="p-2.5 text-center font-bold text-slate-600 font-mono">${(p.cost_price || 0).toFixed(2)} ر.س</td>

                <td class="p-2.5 text-center">

                    <div class="flex items-center justify-center gap-1.5">

                        <button class="btn-edit-prod px-2.5 py-1 bg-indigo-50 hover:bg-indigo-100 text-indigo-700 rounded-lg font-bold text-[11px] transition" data-code="${escapeHtml(p.code)}">

                            ✏️ كرت الصنف

                        </button>

                        <button class="btn-del-prod p-1 text-rose-500 hover:text-rose-700 hover:bg-rose-50 rounded" data-code="${escapeHtml(p.code)}" title="حذف الصنف">

                            🗑️

                        </button>

                    </div>

                </td>

            `;

            tbody.appendChild(tr);

        });



        document.querySelectorAll('.btn-edit-prod').forEach(btn => {

            btn.addEventListener('click', (e) => {

                const code = e.currentTarget.dataset.code;

                openProductCardModal(code);

            });

        });



        document.querySelectorAll('.btn-del-prod').forEach(btn => {

            btn.addEventListener('click', async (e) => {

                const code = e.currentTarget.dataset.code;

                if (confirm(`هل أنت متأكد من حذف الصنف ذو الكود (${code}) نهائياً؟`)) {

                    await deleteProduct(code);

                }

            });

        });



    } catch (err) {

        if (err.name === 'AbortError') return;

        loading.classList.add('hidden');

        console.error("خطأ في تحميل الأصناف:", err);

    }

}



// ==========================================

// دوال إدارة خانات الباركود و GTIN الديناميكية

// ==========================================

function createDynamicFieldRow(containerId, countBadgeId, itemClass, initialValue = '', placeholder = '') {

    const container = document.getElementById(containerId);

    if (!container) return null;



    const row = document.createElement('div');

    row.className = "flex items-center gap-1.5 dynamic-field-row";

    

    row.innerHTML = `

        <input type="text" value="${escapeHtml(initialValue)}" placeholder="${escapeHtml(placeholder)}"

               class="${itemClass} flex-1 p-2 rounded-lg border border-slate-200 bg-white font-mono text-xs focus:outline-none focus:border-indigo-500 shadow-2xs transition">

        <button type="button" class="btn-remove-dynamic-row px-2.5 py-2 text-rose-500 hover:text-rose-700 hover:bg-rose-50 rounded-lg transition text-xs font-bold" title="حذف الخانة">

            ✕

        </button>

    `;



    const inp = row.querySelector('input');

    inp.addEventListener('input', () => updateDynamicBadgeCount(containerId, countBadgeId));



    const btnRemove = row.querySelector('.btn-remove-dynamic-row');

    btnRemove.addEventListener('click', () => {

        const rows = container.querySelectorAll('.dynamic-field-row');

        if (rows.length > 1) {

            row.remove();

        } else {

            inp.value = '';

        }

        updateDynamicBadgeCount(containerId, countBadgeId);

    });



    container.appendChild(row);

    updateDynamicBadgeCount(containerId, countBadgeId);

    return row;

}



function updateDynamicBadgeCount(containerId, countBadgeId) {

    const container = document.getElementById(containerId);

    const badge = document.getElementById(countBadgeId);

    if (!container || !badge) return;

    const inputs = container.querySelectorAll('input');

    const filledCount = Array.from(inputs).filter(i => i.value.trim().length > 0).length;

    badge.textContent = `${inputs.length} خانات (${filledCount} مسجل)`;

}



function renderBarcodeFields(values) {

    const container = document.getElementById('barcode-inputs-container');

    if (!container) return;

    container.innerHTML = '';

    

    let list = [];

    if (Array.isArray(values)) {

        list = values;

    } else if (typeof values === 'string' && values.trim()) {

        list = values.split(',').map(s => s.trim()).filter(Boolean);

    }



    if (list.length === 0) list = [''];



    list.forEach(val => {

        createDynamicFieldRow('barcode-inputs-container', 'badge-barcode-count', 'prod-field-barcode-item', val, 'أدخل الباركود الدولي (مثال: 6281001234567)');

    });

}



function addBarcodeRow(val = '') {

    const row = createDynamicFieldRow('barcode-inputs-container', 'badge-barcode-count', 'prod-field-barcode-item', val, 'أدخل باركود إضافي...');

    if (row) {

        const inp = row.querySelector('input');

        if (inp) inp.focus();

    }

}



function renderGtinFields(values) {

    const container = document.getElementById('gtin-inputs-container');

    if (!container) return;

    container.innerHTML = '';

    

    let list = [];

    if (Array.isArray(values)) {

        list = values;

    } else if (typeof values === 'string' && values.trim()) {

        list = values.split(',').map(s => s.trim()).filter(Boolean);

    }



    if (list.length === 0) list = [''];



    list.forEach(val => {

        createDynamicFieldRow('gtin-inputs-container', 'badge-gtin-count', 'prod-field-gtin-item', val, 'أدخل كود GTIN (14 رقم)');

    });

}



function addGtinRow(val = '') {

    const row = createDynamicFieldRow('gtin-inputs-container', 'badge-gtin-count', 'prod-field-gtin-item', val, 'أدخل GTIN إضافي...');

    if (row) {

        const inp = row.querySelector('input');

        if (inp) inp.focus();

    }

}



// 7. نافذة كرت الصنف (Product Card Modal مع البحث الفوري ودعم بنود الفاتورة)

function updateMarginCalculation() {

    const selling = parseFloat(document.getElementById('prod-field-selling-price')?.value) || 0.0;

    const cost = parseFloat(document.getElementById('prod-field-cost-price')?.value) || 0.0;

    const marginEl = document.getElementById('prod-margin-calc');

    if (!marginEl) return;



    const diff = selling - cost;

    const pct = cost > 0 ? ((diff / cost) * 100).toFixed(1) : 0;

    if (diff > 0) {

        marginEl.textContent = `+${diff.toFixed(2)} ر.س (${pct}%) ربح`;

        marginEl.className = "font-mono font-bold text-emerald-700";

    } else if (diff < 0) {

        marginEl.textContent = `${diff.toFixed(2)} ر.س (${pct}%) فرق`;

        marginEl.className = "font-mono font-bold text-rose-600";

    } else {

        marginEl.textContent = `0.00 ر.س (سعر التكلفة مساوٍ لسعر البيع)`;

        marginEl.className = "font-mono font-bold text-slate-600";

    }

}



function closeProductModal() {

    const modal = document.getElementById('modal-product-card');

    if (modal) modal.classList.add('hidden');

    currentViewingInvoiceRowIndex = null;

    const banner = document.getElementById('modal-invoice-context-banner');

    if (banner) banner.classList.add('hidden');

}



function setupProductModal() {

    const modal = document.getElementById('modal-product-card');

    const btnClose = document.getElementById('btn-close-product-modal');

    const btnCancel = document.getElementById('btn-cancel-product-modal');

    const form = document.getElementById('form-product-card');

    const btnOpenNew = document.getElementById('btn-open-new-product-modal');

    const btnDelete = document.getElementById('btn-delete-product');

    const btnAddAlias = document.getElementById('btn-add-alias');

    const inputNewAlias = document.getElementById('input-new-alias');



    // أزرار إضافة خانات باركود و GTIN ديناميكية

    const btnAddBarcode = document.getElementById('btn-add-barcode-field');

    const btnAddGtin = document.getElementById('btn-add-gtin-field');



    if (btnAddBarcode) btnAddBarcode.addEventListener('click', () => addBarcodeRow());

    if (btnAddGtin) btnAddGtin.addEventListener('click', () => addGtinRow());



    // عناصر البحث وحساب الهامش

    const modalSearchInput = document.getElementById('prod-modal-search-input');

    const modalSearchDropdown = document.getElementById('prod-modal-search-dropdown');

    const btnClearModalSearch = document.getElementById('btn-clear-modal-search');

    const btnResetFields = document.getElementById('btn-reset-card-fields');

    const fieldSelling = document.getElementById('prod-field-selling-price');

    const fieldCost = document.getElementById('prod-field-cost-price');



    if (fieldSelling) fieldSelling.addEventListener('input', updateMarginCalculation);

    if (fieldCost) fieldCost.addEventListener('input', updateMarginCalculation);



    if (btnClose) btnClose.addEventListener('click', closeProductModal);

    if (btnCancel) btnCancel.addEventListener('click', closeProductModal);

    if (btnOpenNew) {

        btnOpenNew.addEventListener('click', () => {

            currentViewingInvoiceRowIndex = null;

            openProductCardModal(null);

        });

    }



    // بحث فوري متقدم داخل كرت الصنف

    let searchDebounce;

    if (modalSearchInput) {

        modalSearchInput.addEventListener('input', () => {

            const query = modalSearchInput.value.trim();

            if (query) {

                if (btnClearModalSearch) btnClearModalSearch.classList.remove('hidden');

            } else {

                if (btnClearModalSearch) btnClearModalSearch.classList.add('hidden');

                modalSearchDropdown.classList.add('hidden');

                return;

            }



            clearTimeout(searchDebounce);

            searchDebounce = setTimeout(async () => {

                if (window._modalSearchAbort) window._modalSearchAbort.abort();
                window._modalSearchAbort = new AbortController();

                try {

                    const res = await fetch(`/api/catalog/search?q=${encodeURIComponent(query)}`, { signal: window._modalSearchAbort.signal });

                    const results = await res.json();

                    renderModalSearchResults(results);

                } catch (err) {

                    if (err.name !== 'AbortError') console.error("خطأ في البحث:", err);

                }

            }, 250);

        });



        modalSearchInput.addEventListener('keydown', (e) => {

            if (e.key === 'Enter') {

                e.preventDefault();

                const firstItem = modalSearchDropdown.querySelector('.prod-search-item');

                if (firstItem) {

                    firstItem.click();

                }

            } else if (e.key === 'Escape') {

                modalSearchDropdown.classList.add('hidden');

            }

        });

    }



    function renderModalSearchResults(results) {

        if (!modalSearchDropdown) return;

        modalSearchDropdown.innerHTML = '';



        if (!results || results.length === 0) {

            modalSearchDropdown.innerHTML = `

                <div class="p-3 text-center text-slate-400 text-xs">

                    لم يتم العثور على أي صنف مطابق لكلمة البحث.

                </div>

            `;

            modalSearchDropdown.classList.remove('hidden');

            return;

        }



        results.forEach(p => {

            const itemDiv = document.createElement('div');

            itemDiv.className = "p-2.5 hover:bg-indigo-50/80 cursor-pointer flex items-center justify-between gap-3 text-xs transition prod-search-item";

            itemDiv.dataset.code = p.code;

            itemDiv.innerHTML = `

                <div class="flex flex-col gap-0.5 flex-1 min-w-0">

                    <div class="flex items-center gap-2">

                        <span class="font-bold text-slate-800 truncate">${escapeHtml(p.name_ar || p.name)}</span>

                        <span class="bg-indigo-100 text-indigo-700 text-[10px] px-1.5 py-0.5 rounded font-mono font-bold shrink-0">كود ${escapeHtml(p.code)}</span>

                    </div>

                    <div class="text-[11px] text-slate-500 flex flex-wrap items-center gap-3">

                        ${p.name_en ? `<span dir="ltr" class="text-slate-600 truncate">${escapeHtml(p.name_en)}</span>` : ''}

                        ${p.barcode ? `<span>باركود: <strong class="font-mono text-slate-700">${escapeHtml(p.barcode)}</strong></span>` : ''}

                        ${p.gtin ? `<span>GTIN: <strong class="font-mono text-slate-700">${escapeHtml(p.gtin)}</strong></span>` : ''}

                    </div>

                </div>

                <div class="text-left font-mono font-bold text-emerald-600 text-xs shrink-0">

                    ${p.selling_price ? `${p.selling_price.toFixed(2)} ر.س` : ''}

                </div>

            `;



            itemDiv.addEventListener('click', () => {

                modalSearchInput.value = p.name_ar || p.name || p.code;

                modalSearchDropdown.classList.add('hidden');

                if (btnClearModalSearch) btnClearModalSearch.classList.remove('hidden');

                openProductCardModal(p.code);

            });



            modalSearchDropdown.appendChild(itemDiv);

        });



        modalSearchDropdown.classList.remove('hidden');

    }



    if (btnClearModalSearch) {

        btnClearModalSearch.addEventListener('click', () => {

            modalSearchInput.value = '';

            btnClearModalSearch.classList.add('hidden');

            modalSearchDropdown.classList.add('hidden');

            modalSearchInput.focus();

        });

    }



    if (btnResetFields) {

        btnResetFields.addEventListener('click', () => {

            if (modalSearchInput) modalSearchInput.value = '';

            if (btnClearModalSearch) btnClearModalSearch.classList.add('hidden');

            if (modalSearchDropdown) modalSearchDropdown.classList.add('hidden');

            openProductCardModal(null);

        });

    }



    // إغلاق القائمة المنسدلة عند النقر في أي مكان خارجها

    document.addEventListener('click', (e) => {

        if (modalSearchDropdown && !modalSearchDropdown.contains(e.target) && e.target !== modalSearchInput) {

            modalSearchDropdown.classList.add('hidden');

        }

    });



    form.addEventListener('submit', async (e) => {

        e.preventDefault();

        const codeDigits = document.getElementById('prod-field-code').value.replace(/\D/g, '').trim();

        if (!codeDigits) {

            alert("كود الصنف يجب أن يحتوي على أرقام فقط.");

            return;

        }



        // تجميع كل الباركودات و GTINs من الخانات المتعددة

        const barcodeValues = Array.from(document.querySelectorAll('.prod-field-barcode-item'))

            .map(i => i.value.trim())

            .filter(Boolean)

            .join(', ');

        const gtinValues = Array.from(document.querySelectorAll('.prod-field-gtin-item'))

            .map(i => i.value.trim())

            .filter(Boolean)

            .join(', ');



        const productData = {

            code: codeDigits,

            gtin: gtinValues,

            barcode: barcodeValues,

            name_ar: document.getElementById('prod-field-name-ar').value.trim(),

            name_en: document.getElementById('prod-field-name-en').value.trim(),

            name: document.getElementById('prod-field-name-ar').value.trim() || document.getElementById('prod-field-name-en').value.trim(),

            selling_price: parseFloat(document.getElementById('prod-field-selling-price').value) || 0.0,

            cost_price: parseFloat(document.getElementById('prod-field-cost-price').value) || 0.0,

            category: document.getElementById('prod-field-category').value.trim()

        };



        try {

            const res = await fetch('/api/product/save', {

                method: 'POST',

                headers: { 'Content-Type': 'application/json' },

                body: JSON.stringify(productData)

            });

            const data = await res.json();

            if (res.ok) {

                // إذا كان كرت الصنف مفتوحاً لسياق بند في الفاتورة، نقوم بتحديث البند فوراً

                if (currentViewingInvoiceRowIndex !== null && currentItems[currentViewingInvoiceRowIndex]) {

                    const rowItem = currentItems[currentViewingInvoiceRowIndex];

                    rowItem.matched_code = productData.code;

                    rowItem.matched_name = productData.name_en || productData.name_ar || productData.name;

                    rowItem.matched_name_en = productData.name_en;

                    rowItem.matched_name_ar = productData.name_ar;

                    rowItem.matched_gtin = productData.gtin;

                    rowItem.matched_barcode = productData.barcode;

                    rowItem.selling_price = productData.selling_price;

                    rowItem.cost_price = productData.cost_price > 0 ? productData.cost_price : productData.selling_price;

                    rowItem.score = 100;

                    rowItem.confidence = 'high';

                    rowItem.match_type = 'code';



                    // حفظ ربط مسمى الفاتورة مع هذا الصنف تلقائياً

                    if (rowItem.raw_name) {

                        try {

                            await fetch('/api/aliases/save', {

                                method: 'POST',

                                headers: { 'Content-Type': 'application/json' },

                                body: JSON.stringify({

                                    invoice_name: rowItem.raw_name,

                                    product_code: productData.code

                                })

                            });

                        } catch (err) {}

                    }



                    closeProductModal();

                    renderReviewTable();

                    alert(`✅ تم حفظ كرت الصنف وتحديث بند الفاتورة [${productData.code}] بنجاح!`);

                } else {

                    closeProductModal();

                    alert("✅ تم حفظ وتحديث كرت الصنف بنجاح!");

                }



                loadStats();

                loadCatalogTable();

            } else {

                alert(`❌ ${data.detail || "تعذر الحفظ"}`);

            }

        } catch (err) {

            alert("حدث خطأ أثناء الاتصال بالخادم.");

        }

    });



    btnDelete.addEventListener('click', async () => {

        if (!currentViewingProductCode) return;

        if (confirm(`هل أنت متأكد من حذف الصنف (${currentViewingProductCode}) نهائياً؟`)) {

            await deleteProduct(currentViewingProductCode);

            closeProductModal();

        }

    });



    btnAddAlias.addEventListener('click', async () => {

        const aliasName = inputNewAlias.value.trim();

        if (!aliasName || !currentViewingProductCode) return;

        try {

            const res = await fetch('/api/aliases/save', {

                method: 'POST',

                headers: { 'Content-Type': 'application/json' },

                body: JSON.stringify({

                    invoice_name: aliasName,

                    product_code: currentViewingProductCode

                })

            });

            if (res.ok) {

                inputNewAlias.value = '';

                openProductCardModal(currentViewingProductCode);

                loadStats();

            }

        } catch (err) {

            alert("خطأ أثناء إضافة المسمى.");

        }

    });

}



async function openProductCardModal(code = null) {

    const modal = document.getElementById('modal-product-card');

    const title = document.getElementById('modal-product-title');

    const fieldCode = document.getElementById('prod-field-code');

    const fieldNameAr = document.getElementById('prod-field-name-ar');

    const fieldNameEn = document.getElementById('prod-field-name-en');

    const fieldSelling = document.getElementById('prod-field-selling-price');

    const fieldCost = document.getElementById('prod-field-cost-price');

    const fieldCategory = document.getElementById('prod-field-category');

    const aliasesContainer = document.getElementById('product-aliases-container');

    const aliasesList = document.getElementById('aliases-list');

    const aliasesBadge = document.getElementById('aliases-count-badge');

    const btnDelete = document.getElementById('btn-delete-product');

    const banner = document.getElementById('modal-invoice-context-banner');



    currentViewingProductCode = code;



    if (currentViewingInvoiceRowIndex === null && banner) {

        banner.classList.add('hidden');

    }



    if (code) {

        title.textContent = `📋 كرت الصنف كامل: [كود ${code}]`;

        fieldCode.value = code;

        fieldCode.readOnly = true;

        fieldCode.classList.add('bg-slate-100', 'cursor-not-allowed');

        btnDelete.classList.remove('hidden');

        aliasesContainer.classList.remove('hidden');



        try {

            const res = await fetch(`/api/product?code=${encodeURIComponent(code)}`);

            const p = await res.json();

            if (res.ok) {

                const searchInp = document.getElementById('prod-modal-search-input');

                const clearSearchBtn = document.getElementById('btn-clear-modal-search');

                if (searchInp) {

                    searchInp.value = p.name_ar || p.name || '';

                    if (clearSearchBtn) clearSearchBtn.classList.remove('hidden');

                }

                renderGtinFields(p.gtin || '');

                renderBarcodeFields(p.barcode || '');

                fieldNameAr.value = p.name_ar || p.name || '';

                fieldNameEn.value = p.name_en || '';

                fieldSelling.value = p.selling_price || 0;

                fieldCost.value = p.cost_price || 0;

                fieldCategory.value = p.category || '';



                const aliases = p.aliases || [];

                aliasesBadge.textContent = `${aliases.length} مسميات`;

                aliasesList.innerHTML = '';

                if (aliases.length === 0) {

                    aliasesList.innerHTML = `<span class="text-slate-400 text-[11px]">لا توجد مسميات فواتير مرتبطة بهذا الصنف حالياً.</span>`;

                } else {

                    aliases.forEach(al => {

                        const tag = document.createElement('span');

                        tag.className = "inline-flex items-center gap-1.5 bg-white border border-slate-200 text-slate-700 px-2 py-0.5 rounded-lg text-[11px] shadow-2xs";

                        tag.innerHTML = `

                            <span>${escapeHtml(al)}</span>

                            <button type="button" class="text-rose-500 hover:text-rose-700 font-bold btn-del-alias" data-alias="${escapeHtml(al)}">×</button>

                        `;

                        aliasesList.appendChild(tag);

                    });



                    aliasesList.querySelectorAll('.btn-del-alias').forEach(b => {

                        b.addEventListener('click', async (e) => {

                            const aName = e.currentTarget.dataset.alias;

                            if (confirm(`حذف ربط المسمى "${aName}"؟`)) {

                                await fetch('/api/alias/delete', {

                                    method: 'POST',

                                    headers: { 'Content-Type': 'application/json' },

                                    body: JSON.stringify({ invoice_name: aName })

                                });

                                openProductCardModal(code);

                                loadStats();

                            }

                        });

                    });

                }

            }

        } catch (err) {

            console.error("خطأ في جلب بيانات الصنف:", err);

        }

    } else {

        const searchInp = document.getElementById('prod-modal-search-input');

        const clearSearchBtn = document.getElementById('btn-clear-modal-search');

        if (searchInp) {

            searchInp.value = '';

            if (clearSearchBtn) clearSearchBtn.classList.add('hidden');

        }

        title.textContent = "📋 إضافة / إدخال كرت صنف جديد";

        fieldCode.value = `${Math.floor(1000 + Math.random() * 9000)}`;

        fieldCode.readOnly = false;

        fieldCode.classList.remove('bg-slate-100', 'cursor-not-allowed');

        renderGtinFields('');

        renderBarcodeFields('');

        fieldNameAr.value = '';

        fieldNameEn.value = '';

        fieldSelling.value = '';

        fieldCost.value = '';

        fieldCategory.value = '';

        btnDelete.classList.add('hidden');

        aliasesContainer.classList.add('hidden');

    }



    updateMarginCalculation();

    modal.classList.remove('hidden');

}



async function deleteProduct(code) {

    try {

        const res = await fetch('/api/product/delete', {

            method: 'POST',

            headers: { 'Content-Type': 'application/json' },

            body: JSON.stringify({ code: code })

        });

        if (res.ok) {

            alert("✅ تم حذف الصنف بنجاح.");

            loadStats();

            loadCatalogTable();

        } else {

            alert("تعذر حذف الصنف.");

        }

    } catch (err) {

        alert("خطأ أثناء الاتصال بالخادم.");

    }

}



// 8. نافذة استيراد أصناف جديدة (دمج / استبدال)

function setupImportModal() {

    const modal = document.getElementById('modal-import-catalog');

    const btnOpen = document.getElementById('btn-open-import-modal');

    const btnClose = document.getElementById('btn-close-import-modal');

    const dropzone = document.getElementById('modal-import-dropzone');

    const fileInput = document.getElementById('modal-import-file-input');

    const status = document.getElementById('modal-import-status');



    if (btnOpen) {

        btnOpen.addEventListener('click', () => {

            if (status) status.classList.add('hidden');

            if (modal) modal.classList.remove('hidden');

        });

    }



    if (btnClose && modal) {

        btnClose.addEventListener('click', () => modal.classList.add('hidden'));

    }



    if (fileInput) {

        fileInput.addEventListener('click', (e) => e.stopPropagation());

    }



    if (dropzone && fileInput) {

        dropzone.addEventListener('click', (e) => {

            if (e.target !== fileInput) fileInput.click();

        });



        dropzone.addEventListener('dragover', (e) => {

            e.preventDefault();

            e.stopPropagation();

            dropzone.classList.add('border-emerald-500', 'bg-emerald-100/50');

        });



        dropzone.addEventListener('dragleave', (e) => {

            e.preventDefault();

            e.stopPropagation();

            dropzone.classList.remove('border-emerald-500', 'bg-emerald-100/50');

        });



        dropzone.addEventListener('drop', (e) => {

            e.preventDefault();

            e.stopPropagation();

            dropzone.classList.remove('border-emerald-500', 'bg-emerald-100/50');

            if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {

                const modeRadio = document.querySelector('input[name="import-mode"]:checked');

                const mode = modeRadio ? modeRadio.value : 'append';

                openColumnMappingFlow(e.dataTransfer.files[0], mode, status);

            }

        });



        fileInput.addEventListener('change', () => {

            if (fileInput.files && fileInput.files.length > 0) {

                const file = fileInput.files[0];

                fileInput.value = '';

                const modeRadio = document.querySelector('input[name="import-mode"]:checked');

                const mode = modeRadio ? modeRadio.value : 'append';

                openColumnMappingFlow(file, mode, status);

            }

        });

    }

}



// 9. تصدير ملف الإكسيل وإجراءات مسح الفاتورة كاملة أو بعض منها

function setupExportHandlers() {

    const exportBtn1 = document.getElementById('btn-export-excel');

    const exportBtn2 = document.getElementById('btn-export-excel-bottom');

    

    const clearBtn1 = document.getElementById('btn-clear-invoice');

    const clearBtn2 = document.getElementById('btn-clear-invoice-bottom');

    const btnDelSelected = document.getElementById('btn-delete-selected');



    function clearEntireInvoice() {

        if (!currentItems || currentItems.length === 0) {

            alert("لا توجد بنود فاتورة لمسحها.");

            return;

        }

        if (confirm("⚠️ هل أنت متأكد من مسح الفاتورة بالكامل وإفراغ الجدول؟")) {

            currentItems = [];

            document.getElementById('review-section').classList.add('hidden');

            const fileInput = document.getElementById('invoice-file-input');

            if (fileInput) fileInput.value = '';

            const status = document.getElementById('invoice-upload-status');

            if (status) {

                status.textContent = '✅ تم مسح الفاتورة كاملة بنجاح. يمكنك رفع فاتورة جديدة الآن.';

                status.className = 'mt-3 text-xs font-bold text-slate-500 block';

            }

        }

    }



    if (clearBtn1) clearBtn1.addEventListener('click', clearEntireInvoice);

    if (clearBtn2) clearBtn2.addEventListener('click', clearEntireInvoice);



    if (btnDelSelected) {

        btnDelSelected.addEventListener('click', () => {

            const checkedBoxes = Array.from(document.querySelectorAll('.item-select-checkbox:checked'));

            if (checkedBoxes.length === 0) return;



            if (confirm(`هل أنت متأكد من مسح (${checkedBoxes.length}) أصناف محددة من الفاتورة؟`)) {

                const indicesToDelete = new Set(checkedBoxes.map(cb => parseInt(cb.dataset.index)));

                currentItems = currentItems.filter((_, idx) => !indicesToDelete.has(idx));



                if (currentItems.length === 0) {

                    document.getElementById('review-section').classList.add('hidden');

                    const fileInput = document.getElementById('invoice-file-input');

                    if (fileInput) fileInput.value = '';

                    const status = document.getElementById('invoice-upload-status');

                    if (status) {

                        status.textContent = '✅ تم مسح جميع الأصناف المحددة، وأصبحت الفاتورة فارغة.';

                        status.className = 'mt-3 text-xs font-bold text-slate-500 block';

                    }

                } else {

                    renderReviewTable(currentItems);

                }

            }

        });

    }



    async function executeExport() {

        if (!currentItems || currentItems.length === 0) {

            alert("لا توجد بنود لتصديرها.");

            return;

        }



        const exportBtn1 = document.getElementById('btn-export-excel');

        const exportBtn2 = document.getElementById('btn-export-excel-bottom');

        const origHtml1 = exportBtn1 ? exportBtn1.innerHTML : '';

        const origHtml2 = exportBtn2 ? exportBtn2.innerHTML : '';



        // تطبيق صمام الأمان المحاسبي قبل التصدير:

        const sanitizedItems = currentItems.map(it => {

            const copy = { ...it };

            const q = parseInt(copy.quantity);

            const b = parseInt(copy.bonus);

            let finalQ = isNaN(q) ? 0 : q;

            let finalB = isNaN(b) ? 0 : b;



            if (finalB === 0 && finalQ <= 0) {

                finalQ = 1;

            }

            if (finalQ === 0 && finalB <= 0) {

                finalB = 1;

            }

            copy.quantity = finalQ;

            copy.bonus = finalB;

            return copy;

        });



        const dateStr = new Date().toISOString().slice(0, 10);

        const defaultFilename = `فاتورة_مطابقة_${dateStr}.xlsx`;



        try {

            if (exportBtn1) {

                exportBtn1.disabled = true;

                exportBtn1.innerHTML = '<span>⏳</span><span>جاري تجهيز التحميل...</span>';

            }

            if (exportBtn2) {

                exportBtn2.disabled = true;

                exportBtn2.innerHTML = '<span>⏳</span><span>جاري تجهيز التحميل...</span>';

            }



            const res = await fetch('/api/export/excel', {

                method: 'POST',

                headers: { 'Content-Type': 'application/json' },

                body: JSON.stringify({

                    items: sanitizedItems,

                    filename: defaultFilename

                })

            });



            if (!res.ok) {

                const errJson = await res.json().catch(() => ({}));

                alert(errJson.detail || "حدث خطأ أثناء تصدير ملف الإكسيل.");

                return;

            }



            // رابط التحميل المباشر (يدعم وضع المتصفح الساكن على GitHub Pages والخادم المحلي)
            const staticBlobUrl = res.headers.get('X-Static-Blob-Url');
            const downloadUrl = staticBlobUrl || `/api/export/latest.xlsx?name=${encodeURIComponent(defaultFilename)}`;

            const a = document.createElement('a');
            a.style.display = 'none';
            a.href = downloadUrl;
            a.setAttribute('download', defaultFilename);
            document.body.appendChild(a);
            a.click();
            setTimeout(() => {
                if (document.body.contains(a)) document.body.removeChild(a);
            }, 3000);

            // إظهار شريط تأكيد وزر فتح مباشر في إكسيل
            let fallbackBanner = document.getElementById('export-direct-fallback');
            if (!fallbackBanner) {
                fallbackBanner = document.createElement('div');
                fallbackBanner.id = 'export-direct-fallback';
                fallbackBanner.className = 'mt-3 mb-3 p-3 bg-emerald-50 border border-emerald-300 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-emerald-900 shadow-sm';
                const reviewSec = document.getElementById('review-section');
                if (reviewSec) {
                    reviewSec.insertBefore(fallbackBanner, reviewSec.children[1] || reviewSec.firstChild);
                }
            }
            fallbackBanner.innerHTML = `
                <div class="flex items-center gap-2">
                    <span class="text-base">✅</span>
                    <span class="font-bold">تم تجهيز وتنزيل ملف الإكسيل بالترتيب المعتمد (${defaultFilename}).</span>
                </div>
                <div class="flex items-center gap-2">
                    <button type="button" id="btn-open-excel-direct" class="bg-indigo-600 hover:bg-indigo-700 text-white px-3.5 py-1.5 rounded-lg font-bold shadow text-xs transition inline-flex items-center gap-1.5 cursor-pointer">
                        <span>📊</span>
                        <span>فتح في برنامج Excel الآن</span>
                    </button>
                    <a href="${downloadUrl}" download="${defaultFilename}" class="bg-emerald-600 hover:bg-emerald-700 text-white px-3.5 py-1.5 rounded-lg font-bold shadow text-xs transition inline-flex items-center gap-1.5 cursor-pointer">
                        <span>📥</span>
                        <span>تحميل مباشر مجدداً</span>
                    </a>
                </div>
            `;
            fallbackBanner.scrollIntoView({ behavior: 'smooth', block: 'nearest' });

            const btnOpenExcel = document.getElementById('btn-open-excel-direct');
            if (btnOpenExcel) {
                btnOpenExcel.addEventListener('click', async () => {
                    btnOpenExcel.disabled = true;
                    btnOpenExcel.textContent = '⏳ جاري الفتح في Excel...';
                    try {
                        const r = await fetch('/api/export/open-excel', { method: 'POST' });
                        const resJ = await r.json();
                        if (!r.ok) {
                            alert(resJ.detail || 'تعذر فتح الملف في برنامج Excel');
                        }
                    } catch(e) {
                        alert('تعذر فتح برنامج Excel: ' + (e.message || e));
                    } finally {
                        btnOpenExcel.disabled = false;
                        btnOpenExcel.innerHTML = '<span>📊</span><span>فتح في برنامج Excel الآن</span>';
                    }
                });
            }



        } catch (err) {

            console.error('Export error:', err);

            alert("تعذر تحميل ملف الإكسيل: " + (err.message || err));

        } finally {

            if (exportBtn1) {

                exportBtn1.disabled = false;

                exportBtn1.innerHTML = origHtml1;

            }

            if (exportBtn2) {

                exportBtn2.disabled = false;

                exportBtn2.innerHTML = origHtml2;

            }

        }

    }



    if (exportBtn1) exportBtn1.addEventListener('click', executeExport);

    if (exportBtn2) exportBtn2.addEventListener('click', executeExport);

}



// 10. إفراغ قاعدة الأصناف

function setupClearCatalog() {

    const btn = document.getElementById('btn-clear-catalog-full');

    if (!btn) return;



    btn.addEventListener('click', async () => {

        if (confirm("⚠️ تحذير: هل أنت متأكد من رغبتك في إفراغ قاعدة الأصناف المرجعية بالكامل؟")) {

            try {

                const res = await fetch('/api/catalog/clear', { method: 'POST' });

                if (res.ok) {

                    alert("تم إفراغ قاعدة الأصناف بنجاح.");

                    loadStats();

                    loadCatalogTable();

                }

            } catch (err) {

                alert("تعذر إفراغ القاعدة.");

            }

        }

    });

}



function escapeHtml(text) {

    if (!text) return '';

    return String(text)

        .replace(/&/g, "&amp;")

        .replace(/</g, "&lt;")

        .replace(/>/g, "&gt;")

        .replace(/"/g, "&quot;")

        .replace(/'/g, "&#039;");

}



// ==========================================

// 11. نظام المطابقة والتحديد اليدوي لأعمدة ملف الأصناف

// ==========================================

let currentMappingData = null;



async function openColumnMappingFlow(file, defaultMode = 'append', originStatusElement = null) {

    if (originStatusElement) {

        originStatusElement.className = "mt-3 text-xs font-medium text-indigo-600 block";

        originStatusElement.textContent = "⏳ جاري فحص ملف الإكسيل واستخراج الأعمدة للمطابقة...";

    }



    const formData = new FormData();

    formData.append('file', file);



    try {

        const res = await fetch('/api/catalog/preview', {

            method: 'POST',

            body: formData

        });

        const data = await res.json();



        if (!res.ok) {

            if (originStatusElement) {

                originStatusElement.className = "mt-3 text-xs font-bold text-rose-600 block";

                originStatusElement.textContent = `❌ ${data.detail || "فشل قراءة الملف"}`;

            } else {

                alert(`❌ ${data.detail || "فشل قراءة الملف"}`);

            }

            return;

        }



        if (originStatusElement) {

            originStatusElement.className = "hidden";

        }



        // إغلاق نافذة الاستيراد البسيطة إن كانت مفتوحة

        const simpleImportModal = document.getElementById('modal-import-catalog');

        if (simpleImportModal) {

            simpleImportModal.classList.add('hidden');

        }



        currentMappingData = data;

        renderColumnMappingModal(data, defaultMode);



        const mappingModal = document.getElementById('modal-column-mapping');

        mappingModal.classList.remove('hidden');



    } catch (err) {

        if (originStatusElement) {

            originStatusElement.className = "mt-3 text-xs font-bold text-rose-600 block";

            originStatusElement.textContent = "❌ تعذر الاتصال بالخادم لفحص الملف.";

        } else {

            alert("❌ تعذر الاتصال بالخادم.");

        }

    }

}



function renderColumnMappingModal(data, defaultMode = 'append') {

    document.getElementById('mapping-file-name').textContent = data.filename || 'ملف الإكسيل';

    document.getElementById('mapping-rows-count').textContent = (data.total_rows || 0).toLocaleString('ar-EG');

    document.getElementById('mapping-cols-count').textContent = (data.columns ? data.columns.length : 0).toLocaleString('ar-EG');



    // ضبط وضع الاستيراد (دمج أو استبدال)

    const modeRadio = document.querySelector(`input[name="mapping-import-mode"][value="${defaultMode}"]`);

    if (modeRadio) modeRadio.checked = true;



    // إخفاء رسائل الحالة السابقة

    const statusEl = document.getElementById('mapping-import-status');

    statusEl.className = "text-center font-bold hidden py-1";

    statusEl.textContent = "";



    // الحقول والقوائم المنسدلة

    const fieldSelects = [

        { id: 'map-select-code', key: 'code_col' },

        { id: 'map-select-name-ar', key: 'name_ar_col' },

        { id: 'map-select-name-en', key: 'name_en_col' },

        { id: 'map-select-barcode', key: 'barcode_col' },

        { id: 'map-select-extra-barcode-1', key: 'extra_barcode_1_col' },

        { id: 'map-select-extra-barcode-2', key: 'extra_barcode_2_col' },

        { id: 'map-select-gtin', key: 'gtin_col' },

        { id: 'map-select-extra-gtin-1', key: 'extra_gtin_1_col' },

        { id: 'map-select-selling', key: 'selling_price_col' },

        { id: 'map-select-cost', key: 'cost_price_col' },

        { id: 'map-select-category', key: 'category_col' },

    ];



    const columns = data.columns || [];

    const suggested = data.suggested_mapping || {};



    fieldSelects.forEach(item => {

        const select = document.getElementById(item.id);

        if (!select) return;



        select.innerHTML = '';

        

        // خيار غير محدد / تجاهل

        const optNone = document.createElement('option');

        optNone.value = '';

        optNone.textContent = '[-- غير محدد / تجاهل هذا الحقل --]';

        optNone.className = 'text-slate-400 font-normal';

        select.appendChild(optNone);



        columns.forEach(col => {

            const opt = document.createElement('option');

            opt.value = col;

            opt.textContent = col;

            select.appendChild(opt);

        });



        // التحديد التلقائي المقترح إن وجد

        const suggestedCol = suggested[item.key];

        if (suggestedCol && columns.includes(suggestedCol)) {

            select.value = suggestedCol;

        } else {

            select.value = '';

        }

    });



    // رسم جدول المعاينة الحية

    const thead = document.getElementById('mapping-preview-thead');

    let thHtml = '<tr><th class="p-2 border border-slate-200 bg-slate-200/70 text-center w-10">#</th>';

    columns.forEach(col => {

        thHtml += `<th class="p-2 border border-slate-200 text-slate-700 whitespace-nowrap">${escapeHtml(col)}</th>`;

    });

    thHtml += '</tr>';

    thead.innerHTML = thHtml;



    const tbody = document.getElementById('mapping-preview-tbody');

    const previewRows = data.preview_rows || [];

    if (previewRows.length === 0) {

        tbody.innerHTML = `<tr><td colspan="${columns.length + 1}" class="p-4 text-center text-slate-400">لا توجد صفوف كافية للمعاينة</td></tr>`;

    } else {

        let rowsHtml = '';

        previewRows.forEach((row, rIdx) => {

            rowsHtml += `<tr class="hover:bg-slate-50 transition"><td class="p-2 border border-slate-200 text-center text-slate-400 font-bold bg-slate-50">${rIdx + 1}</td>`;

            columns.forEach(col => {

                const cellVal = row[col] !== undefined && row[col] !== null ? String(row[col]) : '';

                rowsHtml += `<td class="p-2 border border-slate-200 whitespace-nowrap text-slate-700 font-mono">${escapeHtml(cellVal)}</td>`;

            });

            rowsHtml += '</tr>';

        });

        tbody.innerHTML = rowsHtml;

    }

}



function setupColumnMappingModal() {

    const modal = document.getElementById('modal-column-mapping');

    const btnClose = document.getElementById('btn-close-mapping-modal');

    const btnCancel = document.getElementById('btn-cancel-mapping-modal');

    const btnConfirm = document.getElementById('btn-confirm-mapped-import');

    const statusEl = document.getElementById('mapping-import-status');



    function closeModal() {

        modal.classList.add('hidden');

        currentMappingData = null;

    }



    if (btnClose) btnClose.addEventListener('click', closeModal);

    if (btnCancel) btnCancel.addEventListener('click', closeModal);



    if (btnConfirm) {

        btnConfirm.addEventListener('click', async () => {

            if (!currentMappingData) {

                alert("لم يتم تحديد بيانات الملف.");

                return;

            }



            const codeCol = document.getElementById('map-select-code').value;

            const nameArCol = document.getElementById('map-select-name-ar').value;

            const nameEnCol = document.getElementById('map-select-name-en').value;

            const barcodeCol = document.getElementById('map-select-barcode').value;

            const extraBarcode1Col = document.getElementById('map-select-extra-barcode-1')?.value || '';

            const extraBarcode2Col = document.getElementById('map-select-extra-barcode-2')?.value || '';

            const gtinCol = document.getElementById('map-select-gtin').value;

            const extraGtin1Col = document.getElementById('map-select-extra-gtin-1')?.value || '';

            const sellingCol = document.getElementById('map-select-selling').value;

            const costCol = document.getElementById('map-select-cost').value;

            const categoryCol = document.getElementById('map-select-category').value;



            if (!nameArCol && !nameEnCol) {

                alert("⚠️ تنبيه: يجب تحديد عمود لاسم الصنف (بالعربية أو بالإنجليزية) لإتمام الاستيراد.");

                return;

            }



            const mode = document.querySelector('input[name="mapping-import-mode"]:checked').value;



            statusEl.className = "text-center font-bold text-xs text-indigo-600 block py-1";

            statusEl.textContent = "⏳ جاري استيراد وحفظ كروت الأصناف وتحديث محرك المطابقة...";

            btnConfirm.disabled = true;



            try {

                const res = await fetch('/api/catalog/upload-mapped', {

                    method: 'POST',

                    headers: { 'Content-Type': 'application/json' },

                    body: JSON.stringify({

                        temp_file_id: currentMappingData.temp_file_id,

                        header_idx: currentMappingData.header_idx || 0,

                        mode: mode,

                        mapping: {

                            code_col: codeCol,

                            name_ar_col: nameArCol,

                            name_en_col: nameEnCol,

                            barcode_col: barcodeCol,

                            extra_barcode_1_col: extraBarcode1Col,

                            extra_barcode_2_col: extraBarcode2Col,

                            gtin_col: gtinCol,

                            extra_gtin_1_col: extraGtin1Col,

                            selling_price_col: sellingCol,

                            cost_price_col: costCol,

                            category_col: categoryCol,

                        }

                    })

                });



                const data = await res.json();

                if (res.ok) {

                    statusEl.className = "text-center font-bold text-xs text-emerald-600 block py-1";

                    statusEl.textContent = `✅ ${data.message}`;

                    loadStats();

                    loadCatalogTable();

                    setTimeout(() => {

                        closeModal();

                    }, 1400);

                } else {

                    statusEl.className = "text-center font-bold text-xs text-rose-600 block py-1";

                    statusEl.textContent = `❌ ${data.detail || "حدث خطأ أثناء الاستيراد"}`;

                }

            } catch (err) {

                statusEl.className = "text-center font-bold text-xs text-rose-600 block py-1";

                statusEl.textContent = "❌ فشل الاتصال بالخادم.";

            } finally {

                btnConfirm.disabled = false;

            }

        });

    }

}



// =========================================================================

// 8. مراجعة وتعيين أعمدة الفاتورة المستخرجة يدوياً (Interactive Column Mapping)

// =========================================================================

let currentInvoiceRawColumns = [];



function openInvoiceColumnMappingModal() {

    const modal = document.getElementById('modal-invoice-column-mapping');

    if (!modal) return;



    if (!currentInvoiceRawColumns || currentInvoiceRawColumns.length === 0) {

        if (currentItems && currentItems.length > 0) {

            currentInvoiceRawColumns = [

                { id: "col_name", header: "بيان الفاتورة الأصلي", role: "name", values: currentItems.map(it => it.raw_name || it.matched_name || '') },

                { id: "col_qty", header: "عمود العدد (الكمية)", role: "qty", values: currentItems.map(it => String(it.quantity !== undefined && it.quantity !== null ? it.quantity : 1)) },

                { id: "col_cost", header: "عمود السعر (سعر الفاتورة)", role: "cost_price", values: currentItems.map(it => String(it.cost_price || it.invoice_price || 0.0)) },

                { id: "col_batch", header: "عمود الباتش (رقم التشغيلة)", role: "batch", values: currentItems.map(it => it.batch_number || '') },

                { id: "col_exp", header: "عمود التاريخ (تاريخ الصلاحية)", role: "expiry", values: currentItems.map(it => it.expiry_date || '') },

                { id: "col_code", header: "كود الصنف", role: "code", values: currentItems.map(it => it.matched_code || it.item_code || it.invoice_barcode || '') },

                { id: "col_bonus", header: "البونص / المجاني", role: "bonus", values: currentItems.map(it => String(it.bonus || 0)) },

                { id: "col_disc1", header: "الخصم 1 %", role: "discount_1", values: currentItems.map(it => String(it.discount_1 || 0.0)) },

                { id: "col_disc2", header: "الخصم 2 %", role: "discount_2", values: currentItems.map(it => String(it.discount_2 || 0.0)) },

            ];

        } else {

            alert("⚠️ لا توجد بنود فاتورة محملة حالياً. يرجى رفع فاتورة أولاً لمراجعة وتعيين أعمدتها.");

            return;

        }

    }



    const numRows = currentInvoiceRawColumns[0]?.values?.length || 0;

    const numCols = currentInvoiceRawColumns.length;



    const badgeCount = document.getElementById('inv-map-badge-count');

    const colsCount = document.getElementById('inv-map-cols-count');

    const rowsCount = document.getElementById('inv-map-rows-count');

    if (badgeCount) badgeCount.textContent = `${numRows} بنداً`;

    if (colsCount) colsCount.textContent = numCols;

    if (rowsCount) rowsCount.textContent = numRows;



    const thead = document.getElementById('inv-map-thead');

    const tbody = document.getElementById('inv-map-tbody');

    const statusEl = document.getElementById('inv-map-status');

    if (statusEl) {

        statusEl.className = "px-5 py-1 text-center font-bold text-xs hidden";

        statusEl.textContent = "";

    }



    const roleOptions = [

        { val: "name", label: "🏷️ بيان الفاتورة (اسم الصنف)" },

        { val: "qty", label: "📦 عمود العدد (الكمية)" },

        { val: "cost_price", label: "💰 عمود السعر (سعر الفاتورة)" },

        { val: "batch", label: "🏷️ عمود الباتش (رقم التشغيلة)" },

        { val: "expiry", label: "📅 عمود التاريخ (الصلاحية)" },

        { val: "code", label: "🔢 كود الصنف / الباركود" },

        { val: "bonus", label: "🎁 البونص / المجاني" },

        { val: "discount_1", label: "📉 الخصم 1 %" },

        { val: "discount_2", label: "📉 الخصم 2 %" },

        { val: "ignore", label: "❌ تجاهل هذا العمود" }

    ];



    // بناء الترويسة مع القوائم المنسدلة

    let thHtml = '<tr><th class="p-3 text-center border-b border-slate-200 bg-slate-100 font-bold text-slate-500 w-12 shrink-0">#</th>';

    currentInvoiceRawColumns.forEach((col, cIdx) => {

        let selectHtml = `<select class="inv-col-role-select w-full mt-2 p-1.5 rounded-lg border border-indigo-300 bg-white font-bold text-xs focus:ring-2 focus:ring-indigo-500 shadow-2xs text-indigo-900" data-col-id="${col.id}">`;

        roleOptions.forEach(opt => {

            const isSel = (opt.val === col.role) ? 'selected' : '';

            selectHtml += `<option value="${opt.val}" ${isSel}>${opt.label}</option>`;

        });

        selectHtml += '</select>';



        thHtml += `

            <th class="p-3 text-right border-b border-slate-200 min-w-[170px] bg-slate-50">

                <div class="flex items-center justify-between text-xs font-bold text-slate-700">

                    <span class="truncate" title="${escapeHtml(col.header || `عمود ${cIdx+1}`)}">${escapeHtml(col.header || `عمود ${cIdx+1}`)}</span>

                    <span class="text-[10px] text-indigo-600 bg-indigo-100/70 px-1.5 py-0.2 rounded font-mono font-bold shrink-0">عمود ${cIdx+1}</span>

                </div>

                ${selectHtml}

            </th>

        `;

    });

    thHtml += '</tr>';

    thead.innerHTML = thHtml;



    // بناء الصفوف تحت بعضها تفصيلاً كما في الفاتورة

    let tbHtml = '';

    for (let r = 0; r < numRows; r++) {

        tbHtml += `<tr class="hover:bg-indigo-50/40 transition">

            <td class="p-2.5 text-center font-mono text-slate-400 border-b border-slate-100 font-bold bg-slate-50/50">${r + 1}</td>`;

        currentInvoiceRawColumns.forEach((col) => {

            const val = col.values[r] !== undefined && col.values[r] !== null ? String(col.values[r]) : '';

            tbHtml += `

                <td class="p-2 border-b border-slate-100 text-slate-800">

                    <input type="text" class="inv-map-cell-input w-full p-1.5 rounded border border-transparent hover:border-slate-300 focus:border-indigo-500 focus:bg-white bg-transparent text-xs font-mono transition"

                           data-col-id="${col.id}" data-row="${r}" value="${escapeHtml(val)}">

                </td>

            `;

        });

        tbHtml += '</tr>';

    }

    tbody.innerHTML = tbHtml;



    modal.classList.remove('hidden');

}



function closeInvoiceColumnMappingModal() {

    const modal = document.getElementById('modal-invoice-column-mapping');

    if (modal) modal.classList.add('hidden');

}



function setupInvoiceColumnMappingModal() {

    const btnOpen = document.getElementById('btn-open-column-mapping');

    const btnClose = document.getElementById('btn-close-inv-mapping-modal');

    const btnCancel = document.getElementById('btn-cancel-inv-mapping');

    const btnApply = document.getElementById('btn-apply-inv-mapping');

    const statusEl = document.getElementById('inv-map-status');



    if (btnOpen) {

        btnOpen.addEventListener('click', openInvoiceColumnMappingModal);

    }

    if (btnClose) {

        btnClose.addEventListener('click', closeInvoiceColumnMappingModal);

    }

    if (btnCancel) {

        btnCancel.addEventListener('click', closeInvoiceColumnMappingModal);

    }



    if (btnApply) {

        btnApply.addEventListener('click', async () => {

            const roleSelects = document.querySelectorAll('.inv-col-role-select');

            const mapping = {};

            roleSelects.forEach(sel => {

                const colId = sel.dataset.colId;

                mapping[colId] = sel.value;

            });



            // التأكد من وجود عمود لاسم الصنف

            const hasName = Object.values(mapping).some(v => v === 'name');

            if (!hasName) {

                alert("⚠️ تنبيه: يجب تحديد عمود لاسم الصنف على الأقل لإتمام المطابقة.");

                return;

            }



            const numRows = currentInvoiceRawColumns[0]?.values?.length || 0;

            const rows = [];

            for (let r = 0; r < numRows; r++) {

                const rowObj = {};

                currentInvoiceRawColumns.forEach(col => {

                    const inputEl = document.querySelector(`.inv-map-cell-input[data-col-id="${col.id}"][data-row="${r}"]`);

                    rowObj[col.id] = inputEl ? inputEl.value.trim() : (col.values[r] || '');

                });

                rows.push(rowObj);

            }



            if (statusEl) {

                statusEl.className = "px-5 py-1 text-center font-bold text-xs text-indigo-600 block";

                statusEl.textContent = "⏳ جاري تطبيق التعيين وإعادة المطابقة مع كروت الأصناف وتحديث الخصومات والأسعار...";

            }

            btnApply.disabled = true;



            try {

                const res = await fetch('/api/invoice/apply-mapping', {

                    method: 'POST',

                    headers: { 'Content-Type': 'application/json' },

                    body: JSON.stringify({ mapping, rows })

                });

                const data = await res.json();

                if (res.ok) {

                    currentItems = data.items || [];

                    currentInvoiceRawColumns.forEach(col => {

                        if (mapping[col.id]) col.role = mapping[col.id];

                        col.values = rows.map(r => r[col.id] || '');

                    });

                    renderReviewTable(currentItems);

                    closeInvoiceColumnMappingModal();

                    alert(`✅ تم اعتماد التعيين بنجاح وتحديث ومطابقة ${data.total_items} صنف في الفاتورة!`);

                } else {

                    if (statusEl) {

                        statusEl.className = "px-5 py-1 text-center font-bold text-xs text-rose-600 block";

                        statusEl.textContent = `❌ ${data.detail || "حدث خطأ أثناء تطبيق التعيين"}`;

                    }

                }

            } catch (err) {

                if (statusEl) {

                    statusEl.className = "px-5 py-1 text-center font-bold text-xs text-rose-600 block";

                    statusEl.textContent = `❌ تعذر الاتصال بالخادم: ${err.message}`;

                }

            } finally {

                btnApply.disabled = false;

            }

        });

    }

}



// =========================================================================

// بند مطابقة وتعيين خانات أعمدة الفاتورة في نفس الجدول (Header Column Mapping)

// =========================================================================

function renderHeaderColumnMapping() {

    const row = document.getElementById('header-column-mapping-row');

    if (!row) return;



    if (!currentInvoiceRawColumns || currentInvoiceRawColumns.length === 0) {

        if (currentItems && currentItems.length > 0) {

            currentInvoiceRawColumns = [

                { id: "col_code", header: "كود الصنف", role: "code", values: currentItems.map(it => it.matched_code || it.item_code || it.invoice_barcode || '') },

                { id: "col_name", header: "اسم الصنف", role: "name", values: currentItems.map(it => it.matched_name_en || it.matched_name || it.raw_name || '') },

                { id: "col_qty", header: "الكمية / العدد", role: "qty", values: currentItems.map(it => String(it.quantity !== undefined && it.quantity !== null ? it.quantity : 1)) },

                { id: "col_cost", header: "سعر التكلفة (الفاتورة)", role: "cost_price", values: currentItems.map(it => String(it.cost_price || it.invoice_price || 0.0)) },

                { id: "col_batch", header: "رقم التشغيلة (الباتش)", role: "batch", values: currentItems.map(it => it.batch_number || '') },

                { id: "col_exp", header: "تاريخ الصلاحية (اكسباير)", role: "expiry", values: currentItems.map(it => it.expiry_date || '') },

                { id: "col_bonus", header: "البونص / المجاني", role: "bonus", values: currentItems.map(it => String(it.bonus || 0)) },

                { id: "col_disc1", header: "الخصم 1 %", role: "discount_1", values: currentItems.map(it => String(it.discount_1 || 0.0)) },

                { id: "col_disc2", header: "الخصم 2 %", role: "discount_2", values: currentItems.map(it => String(it.discount_2 || 0.0)) },

            ];

        } else {

            row.classList.add('hidden');

            return;

        }

    }



    row.classList.remove('hidden');



    const selects = row.querySelectorAll('.th-col-map-select');

    selects.forEach(select => {

        const targetRole = select.dataset.targetRole;

        if (!targetRole) return;



        select.innerHTML = '';



        // خيار افتراضي / غير محدد

        const optDefault = document.createElement('option');

        optDefault.value = '';

        optDefault.textContent = targetRole === 'code' ? '[تلقائي]' : '[غير محدد]';

        select.appendChild(optDefault);



        // إضافة جميع أعمدة الفاتورة المستخرجة

        currentInvoiceRawColumns.forEach((col, cIdx) => {

            const opt = document.createElement('option');

            opt.value = col.id;

            let sampleVal = '';

            if (col.values && col.values.length > 0) {

                const nonNull = col.values.find(v => v !== null && v !== undefined && String(v).trim() !== '');

                if (nonNull) sampleVal = ` (${String(nonNull).slice(0, 10)})`;

            }

            opt.textContent = `${col.header || `عمود ${cIdx+1}`}${sampleVal}`;

            select.appendChild(opt);

        });



        // تحديد العمود المطابق للدور حالياً إن وجد

        const matchedCol = currentInvoiceRawColumns.find(c => c.role === targetRole);

        if (matchedCol) {

            select.value = matchedCol.id;

        } else {

            select.value = '';

        }

    });

}



function setupHeaderColumnMappingEvents() {

    const btnToggle = document.getElementById('btn-toggle-header-mapping');

    const headerRow = document.getElementById('header-column-mapping-row');

    const btnApply = document.getElementById('btn-apply-header-mapping');



    if (btnToggle && headerRow) {

        btnToggle.addEventListener('click', () => {

            headerRow.classList.toggle('hidden');

            const isHidden = headerRow.classList.contains('hidden');

            const txt = document.getElementById('btn-toggle-mapping-text');

            if (txt) {

                txt.textContent = isHidden ? "إظهار مطابقة الخانات" : "مطابقة خانات الأعمدة";

            }

        });

    }



    if (btnApply) {

        btnApply.addEventListener('click', async () => {

            await applyHeaderColumnMapping();

        });

    }

}



async function applyHeaderColumnMapping() {

    if (!currentInvoiceRawColumns || currentInvoiceRawColumns.length === 0) return;



    const selects = document.querySelectorAll('.th-col-map-select');

    const mapping = {};

    // البداية بجعل كل الأعمدة المستخرجة غير معينة / تجاهل

    currentInvoiceRawColumns.forEach(c => {

        mapping[c.id] = 'ignore';

    });



    // تعيين كل عمود تم اختياره في رأس الجدول للدور المستهدف

    selects.forEach(sel => {

        const role = sel.dataset.targetRole;

        const colId = sel.value;

        if (colId && role) {

            mapping[colId] = role;

        }

    });



    const hasName = Object.values(mapping).some(v => v === 'name');

    if (!hasName) {

        alert("⚠️ تنبيه: يجب تحديد عمود لاسم الصنف في خانة اسم الصنف لإتمام المطابقة.");

        return;

    }



    const numRows = currentInvoiceRawColumns[0]?.values?.length || 0;

    const rows = [];

    for (let r = 0; r < numRows; r++) {

        const rowObj = {};

        currentInvoiceRawColumns.forEach(col => {

            rowObj[col.id] = col.values[r] || '';

        });

        rows.push(rowObj);

    }



    const btnApply = document.getElementById('btn-apply-header-mapping');

    if (btnApply) {

        btnApply.disabled = true;

        btnApply.innerHTML = '<span>⏳</span><span>جاري...</span>';

    }



    try {

        const res = await fetch('/api/invoice/apply-mapping', {

            method: 'POST',

            headers: { 'Content-Type': 'application/json' },

            body: JSON.stringify({ mapping, rows })

        });

        const data = await res.json();

        if (res.ok) {

            currentItems = data.items || [];

            currentInvoiceRawColumns.forEach(col => {

                if (mapping[col.id]) col.role = mapping[col.id];

            });

            renderReviewTable(currentItems);

            alert(`✅ تم تحديث مطابقة خانات الأعمدة بنجاح لـ ${data.total_items} صنف (مع اعتماد مسميات كروت الأصناف فقط)!`);

        } else {

            alert(`❌ فشل تطبيق المطابقة: ${data.detail || "حدث خطأ غير متوقع"}`);

        }

    } catch (err) {

        alert(`❌ تعذر الاتصال بالخادم: ${err.message}`);

    } finally {

        if (btnApply) {

            btnApply.disabled = false;

            btnApply.innerHTML = '<span>🔄</span><span>تطبيق</span>';

        }

    }

}



// =========================================================================

// عرض وتحكم بصورة الفاتورة المرفوعة الأصلية كما هي (Invoice Image Viewer)

// =========================================================================

let currentInvoiceImgZoom = 1.0;

let currentInvoiceImgRotation = 0;

let currentInvoiceImgUrl = '';



function setupInvoiceImageViewer() {

    const btnToggle = document.getElementById('btn-toggle-invoice-image');

    const panel = document.getElementById('invoice-image-panel');

    const imgEl = document.getElementById('invoice-original-img');

    const zoomIn = document.getElementById('btn-img-zoom-in');

    const zoomOut = document.getElementById('btn-img-zoom-out');

    const zoomReset = document.getElementById('btn-img-zoom-reset');

    const rotateBtn = document.getElementById('btn-img-rotate');

    const openNewTab = document.getElementById('btn-img-open-newtab');

    const zoomText = document.getElementById('img-zoom-level');



    function updateTransform() {

        const pagesStack = document.getElementById('invoice-pages-stack');
        const targets = pagesStack ? Array.from(pagesStack.querySelectorAll('.invoice-page-img')) : (imgEl ? [imgEl] : []);
        targets.forEach(el => {
            el.style.transform = `scale(${currentInvoiceImgZoom}) rotate(${currentInvoiceImgRotation}deg)`;
            el.style.transformOrigin = 'top center';
        });
        if (zoomText) zoomText.textContent = `${Math.round(currentInvoiceImgZoom * 100)}%`;

    }



    if (btnToggle && panel) {

        btnToggle.addEventListener('click', () => {

            panel.classList.toggle('hidden');

            const isHidden = panel.classList.contains('hidden');

            const txt = document.getElementById('btn-toggle-invoice-image-text');

            if (txt) {

                txt.textContent = isHidden ? "عرض صورة الفاتورة" : "إخفاء صورة الفاتورة";

            }

            if (!isHidden && !currentInvoiceImgUrl) {

                loadInvoiceImage('/api/invoice/preview-image');

            }

        });

    }



    if (zoomIn) {

        zoomIn.addEventListener('click', () => {

            currentInvoiceImgZoom = Math.min(3.5, currentInvoiceImgZoom + 0.25);

            updateTransform();

        });

    }



    if (zoomOut) {

        zoomOut.addEventListener('click', () => {

            currentInvoiceImgZoom = Math.max(0.4, currentInvoiceImgZoom - 0.25);

            updateTransform();

        });

    }



    if (zoomReset) {

        zoomReset.addEventListener('click', () => {

            currentInvoiceImgZoom = 1.0;

            currentInvoiceImgRotation = 0;

            updateTransform();

        });

    }



    if (rotateBtn) {

        rotateBtn.addEventListener('click', () => {

            currentInvoiceImgRotation = (currentInvoiceImgRotation + 90) % 360;

            updateTransform();

        });

    }



    if (openNewTab) {

        openNewTab.addEventListener('click', (e) => {

            if (window.currentInvoicePreviewPages && window.currentInvoicePreviewPages.length > 0) {
                e.preventDefault();
                const win = window.open('', '_blank');
                if (win) {
                    const pagesHtml = window.currentInvoicePreviewPages.map(p => `
                        <div style="margin:0 auto 24px;max-width:960px;background:#1e293b;border-radius:12px;overflow:hidden;border:1px solid #334155;">
                            <div style="padding:8px 14px;background:#0f172a;color:#e2e8f0;font-family:Cairo,sans-serif;font-size:13px;font-weight:700;display:flex;justify-content:space-between;">
                                <span>📄 صفحة ${p.page} من ${p.total_pages}</span>
                                <span>${p.items_count > 0 ? `الأصناف المرقّمة: ${p.items_count} (#${p.start_num} إلى #${p.end_num})` : 'بدون أصناف (ملخص / تذييل)'}</span>
                            </div>
                            <img src="${p.url}" style="width:100%;display:block;" />
                        </div>
                    `).join('');
                    win.document.write(`<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="UTF-8"><title>معاينة صفحات الفاتورة المرقّمة</title></head><body style="margin:0;padding:20px;background:#020617;">${pagesHtml}</body></html>`);
                    win.document.close();
                }
                return;
            }

            if (currentInvoiceImgUrl) {

                openNewTab.href = currentInvoiceImgUrl;

            } else {

                openNewTab.href = '/api/invoice/preview-image';

            }

        });

    }



    // دعم تكبير وتصغير الصورة بعجلة الماوس (Ctrl + Scroll)

    const scrollBox = document.getElementById('invoice-image-scroll-box');

    if (scrollBox) {

        scrollBox.addEventListener('wheel', (e) => {

            if (e.ctrlKey) {

                e.preventDefault();

                if (e.deltaY < 0) {

                    currentInvoiceImgZoom = Math.min(3.5, currentInvoiceImgZoom + 0.15);

                } else {

                    currentInvoiceImgZoom = Math.max(0.4, currentInvoiceImgZoom - 0.15);

                }

                updateTransform();

            }

        }, { passive: false });

    }

}



function loadInvoiceImage(url, previewPages = null, totalExtractedItems = null) {

    const panel = document.getElementById('invoice-image-panel');
    const scrollBox = document.getElementById('invoice-image-scroll-box');
    const imgEl = document.getElementById('invoice-original-img');
    const openNewTab = document.getElementById('btn-img-open-newtab');
    const txt = document.getElementById('btn-toggle-invoice-image-text');
    const pagesBadge = document.getElementById('img-pages-badge');

    if (!panel || !scrollBox) return;

    currentInvoiceImgUrl = url || (previewPages && previewPages[0] ? previewPages[0].url : '');
    window.currentInvoicePreviewPages = (Array.isArray(previewPages) && previewPages.length > 0) ? previewPages : null;

    panel.classList.remove('hidden');
    if (txt) txt.textContent = "إخفاء صورة الفاتورة";
    if (openNewTab && currentInvoiceImgUrl) openNewTab.href = currentInvoiceImgUrl;

    currentInvoiceImgZoom = 1.0;
    currentInvoiceImgRotation = 0;
    const zoomText = document.getElementById('img-zoom-level');
    if (zoomText) zoomText.textContent = '100%';

    // عرض جميع صفحات الـ PDF مرقّمة بوضوح داخل لوحة المعاينة
    if (window.currentInvoicePreviewPages) {
        const totalPages = window.currentInvoicePreviewPages.length;
        const numberedTotal = window.currentInvoicePreviewPages.reduce((acc, p) => acc + (p.items_count || 0), 0);
        const sysCount = totalExtractedItems !== null ? totalExtractedItems : (typeof currentItems !== 'undefined' ? currentItems.length : numberedTotal);

        if (pagesBadge) {
            pagesBadge.textContent = `📄 ${totalPages} ${totalPages === 1 ? 'صفحة' : 'صفحات'} | 🔢 مرقّم بالفاتورة: ${numberedTotal} | ✅ بالجدول: ${sysCount}`;
            pagesBadge.classList.remove('hidden');
        }

        scrollBox.className = 'flex-1 overflow-auto p-3 min-h-[450px] max-h-[75vh] bg-slate-950/80';
        scrollBox.innerHTML = `
            <div id="invoice-pages-stack" class="flex flex-col items-center gap-4 w-full">
                ${window.currentInvoicePreviewPages.map(p => `
                    <div class="w-full bg-slate-900 rounded-xl border border-slate-700/80 overflow-hidden shadow-xl">
                        <div class="px-3 py-1.5 bg-slate-800/95 border-b border-slate-700 flex flex-wrap items-center justify-between gap-2 text-[11px] font-bold">
                            <span class="text-indigo-300">📄 صفحة ${p.page} من ${p.total_pages}</span>
                            ${p.items_count > 0
                                ? `<span class="bg-indigo-600/90 text-white px-2 py-0.5 rounded-full font-mono text-[10px]">مرقّم: ${p.items_count} صنف (#${p.start_num} ← #${p.end_num})</span>`
                                : `<span class="bg-slate-700 text-slate-300 px-2 py-0.5 rounded-full text-[10px]">صفحة ملخص / بدون أصناف</span>`
                            }
                        </div>
                        <div class="p-2 flex justify-center overflow-auto bg-slate-950/60">
                            <img src="${p.url}" alt="صفحة ${p.page}" class="invoice-page-img transition-transform duration-100 origin-top shadow-lg rounded max-w-full">
                        </div>
                    </div>
                `).join('')}
            </div>
        `;
    } else if (url) {
        if (pagesBadge) pagesBadge.classList.add('hidden');
        scrollBox.className = 'flex-1 overflow-auto p-4 min-h-[450px] max-h-[75vh] flex items-start justify-center bg-slate-950/70 cursor-grab active:cursor-grabbing';
        scrollBox.innerHTML = `<img id="invoice-original-img" src="${url}" alt="صورة الفاتورة المرفوعة" class="invoice-page-img transition-transform duration-100 origin-top shadow-2xl rounded max-w-full">`;
    }

}

// 14. مسح الفاتورة الحالية وتفريغ الجدول والمعاينة بالكامل لبدء فاتورة جديدة
function clearCurrentInvoice() {
    if (!currentItems || currentItems.length === 0) {
        const btnTop = document.getElementById('btn-clear-invoice-top');
        if (btnTop) btnTop.classList.add('hidden');
        return;
    }

    const ok = confirm(`هل تريد مسح الفاتورة الحالية (${currentItems.length} صنف) وبدء فاتورة جديدة؟\n(قاعدة كروت الأصناف والروابط المحفوظة لن تتأثر)`);
    if (!ok) return;

    currentItems = [];
    if (typeof currentInvoiceRawColumns !== 'undefined') currentInvoiceRawColumns = [];
    currentViewingInvoiceRowIndex = null;
    invoiceFilterText = '';
    invoiceFilterStatus = 'all';

    // إعادة ضبط فلاتر البحث والحالة
    const filterInput = document.getElementById('invoice-filter-input');
    const clearFilterBtn = document.getElementById('btn-clear-invoice-filter');
    if (filterInput) filterInput.value = '';
    if (clearFilterBtn) clearFilterBtn.classList.add('hidden');
    document.querySelectorAll('.inv-filter-btn').forEach(btn => {
        const isAll = btn.dataset.filter === 'all';
        btn.classList.toggle('active', isAll);
        if (isAll) {
            btn.className = 'inv-filter-btn active px-2.5 py-1.5 rounded-lg font-bold text-[11px] transition bg-indigo-600 text-white shadow-2xs';
        } else {
            const colorMap = {
                high: 'text-emerald-700 hover:bg-emerald-50',
                medium: 'text-amber-700 hover:bg-amber-50',
                low: 'text-rose-700 hover:bg-rose-50',
                bonus: 'text-purple-700 hover:bg-purple-50'
            };
            btn.className = `inv-filter-btn px-2.5 py-1.5 rounded-lg font-semibold text-[11px] transition bg-white border border-slate-200 ${colorMap[btn.dataset.filter] || 'text-slate-700'}`;
        }
    });

    // تفريغ الجدول وإخفاء قسم المراجعة وأزرار التحديد
    const tbody = document.getElementById('items-table-body');
    if (tbody) tbody.innerHTML = '';
    const section = document.getElementById('review-section');
    if (section) section.classList.add('hidden');
    const selectAll = document.getElementById('select-all-items');
    if (selectAll) selectAll.checked = false;
    const btnDelSelected = document.getElementById('btn-delete-selected');
    if (btnDelSelected) btnDelSelected.classList.add('hidden');
    const btnTop = document.getElementById('btn-clear-invoice-top');
    if (btnTop) btnTop.classList.add('hidden');

    // تفريغ لوحة معاينة صفحات الفاتورة (PDF/صورة)
    if (typeof currentInvoiceImgUrl !== 'undefined') currentInvoiceImgUrl = '';
    window.currentInvoicePreviewPages = null;
    if (typeof currentInvoiceImgZoom !== 'undefined') currentInvoiceImgZoom = 1.0;
    if (typeof currentInvoiceImgRotation !== 'undefined') currentInvoiceImgRotation = 0;
    const imgPanel = document.getElementById('invoice-image-panel');
    if (imgPanel) imgPanel.classList.add('hidden');
    const scrollBox = document.getElementById('invoice-image-scroll-box');
    if (scrollBox) scrollBox.innerHTML = '';
    const pagesBadge = document.getElementById('img-pages-badge');
    if (pagesBadge) {
        pagesBadge.textContent = '';
        pagesBadge.classList.add('hidden');
    }
    const toggleImgTxt = document.getElementById('btn-toggle-invoice-image-text');
    if (toggleImgTxt) toggleImgTxt.textContent = 'عرض صورة الفاتورة';

    // إعادة ضبط حقل رفع الملف ورسالة الحالة
    const fileInput = document.getElementById('invoice-file-input');
    if (fileInput) fileInput.value = '';
    const status = document.getElementById('invoice-upload-status');
    if (status) {
        status.className = 'mt-3 text-xs font-semibold text-slate-500 block';
        status.textContent = '🧹 تم مسح الفاتورة بنجاح. يمكنك رفع فاتورة جديدة الآن.';
    }

    // التمرير السلس لأعلى الصفحة لرفع الفاتورة التالية فوراً
    window.scrollTo({ top: 0, behavior: 'smooth' });
}

function setupClearInvoice() {
    const btnTop = document.getElementById('btn-clear-invoice-top');
    const btnBar = document.getElementById('btn-clear-invoice');
    if (btnTop) btnTop.addEventListener('click', clearCurrentInvoice);
    if (btnBar) btnBar.addEventListener('click', clearCurrentInvoice);
}



