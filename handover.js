// --- Stock Handover Document (#handover) ---
// Reads the same Inventory file as the converter (readStockWorkbook / buildGroupedData in app.js),
// so departments, brand mappings and categories match the audit Excel file.
// The document is printed through the browser (Save as PDF) as a compact two-column A4 list
// with signature boxes for the senders, receivers and witness.

const HANDOVER_MAX_PEOPLE = 4;

const handoverDropZone = document.getElementById('handoverDropZone');
const handoverFileInput = document.getElementById('handoverFileInput');
const handoverBranchInput = document.getElementById('handoverBranchInput');
const handoverBranchError = document.getElementById('handoverBranchError');
const handoverDateInput = document.getElementById('handoverDateInput');
const handoverPeriodFrom = document.getElementById('handoverPeriodFrom');
const handoverPeriodTo = document.getElementById('handoverPeriodTo');
const handoverReasonInput = document.getElementById('handoverReasonInput');
const handoverCategoryList = document.getElementById('handoverCategoryList');
const handoverCategoryEmpty = document.getElementById('handoverCategoryEmpty');
const handoverCategoryTotal = document.getElementById('handoverCategoryTotal');
const handoverExportBtn = document.getElementById('handoverExportBtn');
const handoverCodeDisplay = document.getElementById('handoverCodeDisplay');

// Signature groups, in the order they are printed
const handoverPeopleGroups = [
    { role: 'ผู้ส่งมอบ', list: document.getElementById('handoverSenderList'), addBtn: document.getElementById('handoverAddSenderBtn'), max: HANDOVER_MAX_PEOPLE },
    { role: 'ผู้รับมอบ', list: document.getElementById('handoverReceiverList'), addBtn: document.getElementById('handoverAddReceiverBtn'), max: HANDOVER_MAX_PEOPLE },
    { role: 'พยาน / Audit', list: document.getElementById('handoverWitnessList'), addBtn: null, max: 1 }
];

// The raw rows are kept so the grouping is rebuilt at export time with the latest brand mappings
let handoverStock = null; // { rows, result, fileName }

// --- File upload ---

function handleHandoverFile(file) {
    if (!file) return;
    renderUploadZoneLoading(handoverDropZone);

    const reader = new FileReader();
    reader.onload = (e) => {
        loadHandoverStock(file, e.target.result);
        restoreUploadZoneEvents(handoverDropZone);
    };
    reader.onerror = () => {
        clearHandoverStock();
        restoreUploadZoneEvents(handoverDropZone);
        showToast('อ่านไฟล์ไม่สำเร็จ\nกรุณาเลือกไฟล์ใหม่อีกครั้ง', 'error');
    };
    reader.readAsArrayBuffer(file);
}

function loadHandoverStock(file, arrayBuffer) {
    let stock;
    try {
        stock = readStockWorkbook(arrayBuffer);
    } catch (err) {
        console.error(err);
        clearHandoverStock();
        showToast('อ่านไฟล์ไม่สำเร็จ\nกรุณาตรวจสอบว่าเป็นไฟล์ Excel (.xls, .xlsx) จากโปรแกรม Inventory', 'error');
        return;
    }

    if (!stock.result || !stock.result.type) {
        clearHandoverStock();
        showFormatErrorToast(stock.result ? stock.result.missingColumns : []);
        return;
    }

    handoverStock = { rows: stock.rows, result: stock.result, fileName: file.name };
    applyHandoverReportTitle(readHandoverReportTitle(stock.rows, stock.result));
    renderUploadZoneActive(file.name, handoverDropZone, handoverFileInput);

    const categoryCount = renderHandoverCategories();
    if (categoryCount === 0) {
        showToast('ไม่พบสินค้าที่มียอดคงเหลือ\nไฟล์นี้ไม่มีรายการที่ยอดคงเหลือไม่เท่ากับ 0', 'warning');
    }
}

function clearHandoverStock() {
    handoverStock = null;
    renderUploadZoneInactive(handoverDropZone);
    renderHandoverCategories();
}

// --- Report title (Row 1): branch code and stock period ---
// The Inventory program exports the title in English or Thai, for example:
//   "Stock Card Report  of shop B0006 : <company> between 1 November 2026 To Date 25 November 2026"
//   "... จากวันที่ 01/11/2569 ถึงวันที่ 25/11/2569"
// Dates are returned as dd/mm/yyyy in the Buddhist year, like the rest of the document.

const HANDOVER_MONTHS = {
    january: 1, february: 2, march: 3, april: 4, may: 5, june: 6,
    july: 7, august: 8, september: 9, october: 10, november: 11, december: 12,
    jan: 1, feb: 2, mar: 3, apr: 4, jun: 6, jul: 7, aug: 8, sep: 9, sept: 9, oct: 10, nov: 11, dec: 12,
    'มกราคม': 1, 'กุมภาพันธ์': 2, 'มีนาคม': 3, 'เมษายน': 4, 'พฤษภาคม': 5, 'มิถุนายน': 6,
    'กรกฎาคม': 7, 'สิงหาคม': 8, 'กันยายน': 9, 'ตุลาคม': 10, 'พฤศจิกายน': 11, 'ธันวาคม': 12,
    'ม.ค.': 1, 'ก.พ.': 2, 'มี.ค.': 3, 'เม.ย.': 4, 'พ.ค.': 5, 'มิ.ย.': 6,
    'ก.ค.': 7, 'ส.ค.': 8, 'ก.ย.': 9, 'ต.ค.': 10, 'พ.ย.': 11, 'ธ.ค.': 12
};

// "01/11/2569" or "1 November 2026" / "1 พฤศจิกายน 2569"
const HANDOVER_DATE_PATTERN = /(\d{1,2})\s*[/.-]\s*(\d{1,2})\s*[/.-]\s*(\d{4})|(\d{1,2})\s+([A-Za-z]+\.?|[฀-๿.]+)\s+(\d{4})/g;
const HANDOVER_BRANCH_PATTERN = /(?:^|[^A-Za-z0-9])([BMPGQC]\d{4})(?![A-Za-z0-9])/;

function toHandoverThaiDate(day, month, year) {
    if (!(day >= 1 && day <= 31 && month >= 1 && month <= 12)) return '';
    // A year before 2400 is a Christian-era year (the English title uses 2026)
    const buddhistYear = year < 2400 ? year + 543 : year;
    return `${String(day).padStart(2, '0')}/${String(month).padStart(2, '0')}/${buddhistYear}`;
}

function findHandoverDates(text) {
    const dates = [];
    for (const match of text.matchAll(HANDOVER_DATE_PATTERN)) {
        const date = match[1]
            ? toHandoverThaiDate(Number(match[1]), Number(match[2]), Number(match[3]))
            : toHandoverThaiDate(Number(match[4]), HANDOVER_MONTHS[match[5].toLowerCase()], Number(match[6]));
        if (date) dates.push(date);
    }
    return dates;
}

// Reads the title rows above the column headers (Row 1 in the current export)
function readHandoverReportTitle(rows, result) {
    const titleRowCount = Math.min(result.headerRowIndex ?? 5, 5);
    const title = { branchCode: '', from: '', to: '' };
    for (let i = 0; i < Math.max(titleRowCount, 1); i++) {
        const text = (rows[i] || []).map(cell => String(cell ?? '')).join(' ');
        if (!title.branchCode) {
            const branch = text.match(HANDOVER_BRANCH_PATTERN);
            if (branch) title.branchCode = branch[1].toUpperCase();
        }
        if (!title.from) {
            const dates = findHandoverDates(text);
            if (dates.length >= 2) {
                title.from = dates[0];
                title.to = dates[1];
            }
        }
    }
    return title;
}

function applyHandoverReportTitle(title) {
    handoverPeriodFrom.value = title.from;
    handoverPeriodTo.value = title.to;
    if (title.branchCode) {
        handoverBranchInput.value = title.branchCode;
        handoverBranchInput.dataset.fromFile = 'true';
    } else if (handoverBranchInput.dataset.fromFile) {
        // Do not keep a branch code read from the previous file
        handoverBranchInput.value = '';
        delete handoverBranchInput.dataset.fromFile;
    }
    showHandoverBranchError(getBranchCodeError(handoverBranchInput.value));
}

function getHandoverData() {
    return handoverStock ? buildGroupedData(handoverStock.rows, handoverStock.result) : {};
}

// Item and piece counts per category, in the converter's export order (Service is excluded there too)
function summarizeHandoverCategories(data) {
    const summary = [];
    EXPORT_CATEGORIES.forEach(category => {
        let itemCount = 0;
        let pieceCount = 0;
        Object.values(data).forEach(items => {
            items.forEach(item => {
                if (item.category !== category) return;
                itemCount++;
                pieceCount += item.balance;
            });
        });
        if (itemCount > 0) summary.push({ category, itemCount, pieceCount });
    });
    return summary;
}

// --- Category selection ---

function getHandoverCategoryColor(category) {
    return `#${getCategoryTabColor(category).slice(2)}`;
}

// Returns how many categories have stock
function renderHandoverCategories() {
    const summary = handoverStock ? summarizeHandoverCategories(getHandoverData()) : [];
    handoverCategoryList.innerHTML = '';

    summary.forEach(({ category, itemCount, pieceCount }) => {
        const item = document.createElement('label');
        item.className = 'pdf-group-item handover-category-item';
        item.innerHTML = `
            <input type="checkbox" data-category="${escapeHtml(category)}" data-items="${itemCount}" data-pieces="${pieceCount}" checked>
            <span class="stat-color-dot" style="background-color: ${getHandoverCategoryColor(category)}"></span>
            <span class="handover-category-name">${escapeHtml(category)}</span>
            <span class="handover-category-count">${itemCount.toLocaleString()} รายการ · ${pieceCount.toLocaleString()} ชิ้น</span>
        `;
        handoverCategoryList.appendChild(item);
    });

    handoverCategoryEmpty.textContent = handoverStock
        ? 'ไม่พบสินค้าที่มียอดคงเหลือในไฟล์นี้'
        : 'กรุณาอัปโหลดไฟล์สต็อกในขั้นตอนที่ 1 ก่อน';
    handoverCategoryEmpty.style.display = summary.length > 0 ? 'none' : 'block';
    handoverExportBtn.disabled = summary.length === 0;
    updateHandoverCategoryTotal();
    return summary.length;
}

function getSelectedHandoverCheckboxes() {
    return Array.from(handoverCategoryList.querySelectorAll('input[type="checkbox"]:checked'));
}

function updateHandoverCategoryTotal() {
    updateHandoverCodeDisplay();
    const checked = getSelectedHandoverCheckboxes();
    if (handoverCategoryList.children.length === 0) {
        handoverCategoryTotal.textContent = '';
        return;
    }
    const items = checked.reduce((sum, box) => sum + Number(box.dataset.items), 0);
    const pieces = checked.reduce((sum, box) => sum + Number(box.dataset.pieces), 0);
    handoverCategoryTotal.textContent = `รวมที่จะพิมพ์: ${items.toLocaleString()} รายการ · ${pieces.toLocaleString()} ชิ้น`;
}

// --- People (senders / receivers / witness) ---

function addHandoverPerson(group) {
    if (group.list.children.length >= group.max) return;
    const row = document.createElement('div');
    row.className = 'handover-person-row';
    row.innerHTML = `
        <span class="handover-person-index"></span>
        <input type="text" class="settings-input handover-person-name" maxlength="60" placeholder="ชื่อ-นามสกุล" autocomplete="off">
        <input type="text" class="settings-input handover-person-position" maxlength="40" placeholder="ตำแหน่ง" autocomplete="off">
        <button type="button" class="remove-mapping handover-person-remove" title="ลบ">&times;</button>
    `;
    row.querySelector('.handover-person-remove').onclick = () => {
        row.remove();
        refreshHandoverPeople(group);
    };
    group.list.appendChild(row);
    refreshHandoverPeople(group);
}

// Renumber rows, keep at least one row, and stop adding at the limit
function refreshHandoverPeople(group) {
    const rows = Array.from(group.list.children);
    rows.forEach((row, index) => {
        row.querySelector('.handover-person-index').textContent = index + 1;
        row.querySelector('.handover-person-remove').style.visibility = rows.length > 1 ? 'visible' : 'hidden';
    });
    if (group.addBtn) {
        group.addBtn.disabled = rows.length >= group.max;
    }
}

function readHandoverPeople(group) {
    return Array.from(group.list.children).map(row => ({
        name: row.querySelector('.handover-person-name').value.trim(),
        position: row.querySelector('.handover-person-position').value.trim()
    }));
}

// --- Document details ---

function toDateInputValue(date) {
    const yyyy = date.getFullYear();
    const mm = String(date.getMonth() + 1).padStart(2, '0');
    const dd = String(date.getDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
}

// 'yyyy-mm-dd' (date input) -> 'dd/mm/yyyy' in the Buddhist year, like the Inventory report dates
function formatHandoverDate(value) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value || '');
    return match ? `${match[3]}/${match[2]}/${Number(match[1]) + 543}` : '';
}

function showHandoverBranchError(message) {
    handoverBranchError.textContent = message || '';
    handoverBranchError.style.display = message ? 'block' : 'none';
}

function onHandoverBranchInput(e) {
    // Typed by hand: no longer the code read from the file
    delete e.target.dataset.fromFile;
    const raw = e.target.value;
    const lettersAndDigits = raw.replace(/[^a-zA-Z0-9]/g, '');
    const cleaned = lettersAndDigits.toUpperCase();
    if (raw !== cleaned) e.target.value = cleaned;
    updateHandoverCodeDisplay();
    if (lettersAndDigits !== raw) {
        showHandoverBranchError('⚠️ กรุณากรอกเฉพาะภาษาอังกฤษและตัวเลขเท่านั้น');
        return;
    }
    showHandoverBranchError(getBranchCodeError(cleaned));
}

// --- Document verification code ---
// A short code from the branch and every printed item (category, code, description, quantity),
// printed on every page. Re-uploading the original file with the same branch and categories
// shows the same code on screen, so edited or swapped pages can be spotted after signing.
// Dept names are left out because they come from the admin brand mappings, which can change later.

async function computeHandoverCode(branchCode, data, categories) {
    const selected = new Set(categories);
    const lines = [];
    Object.values(data).forEach(items => {
        items.forEach(item => {
            if (selected.has(item.category)) {
                lines.push([item.category, item.code, item.description, item.balance].join('\t'));
            }
        });
    });
    lines.sort();
    const text = [branchCode, ...lines].join('\n');
    const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
    const hex = Array.from(new Uint8Array(digest).slice(0, 4))
        .map(byte => byte.toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase();
    return `${hex.slice(0, 4)}-${hex.slice(4)}`;
}

let handoverCodeRequest = 0;

async function updateHandoverCodeDisplay() {
    const request = ++handoverCodeRequest;
    if (!handoverStock) {
        handoverCodeDisplay.innerHTML = '';
        return;
    }
    const branchCode = handoverBranchInput.value.trim().toUpperCase();
    const categories = getSelectedHandoverCheckboxes().map(box => box.dataset.category);
    if (getBranchCodeError(branchCode) !== '' || categories.length === 0) {
        handoverCodeDisplay.innerHTML = 'รหัสตรวจสอบเอกสาร: <span>กรอกรหัสสาขาและเลือกหมวดหมู่เพื่อดูรหัส</span>';
        return;
    }
    const code = await computeHandoverCode(branchCode, getHandoverData(), categories);
    // A newer request (another keystroke or checkbox) has replaced this one
    if (request !== handoverCodeRequest) return;
    handoverCodeDisplay.innerHTML = `รหัสตรวจสอบเอกสาร: <strong>${code}</strong>`;
}

// Whole number in Thai words, e.g. 731 -> "เจ็ดร้อยสามสิบเอ็ด", written next to the totals
// so they cannot be changed by adding a digit. Returns '' for fractions.
function thaiNumberText(value) {
    if (!Number.isInteger(value)) return '';
    if (value < 0) return `ลบ${thaiNumberText(-value)}`;
    if (value === 0) return 'ศูนย์';

    const digitWords = ['', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];
    const placeWords = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน'];
    const belowMillion = (n) => {
        const digits = String(n);
        let words = '';
        for (let i = 0; i < digits.length; i++) {
            const digit = Number(digits[i]);
            const place = digits.length - i - 1;
            if (digit === 0) continue;
            if (place === 1 && digit === 1) words += 'สิบ';
            else if (place === 1 && digit === 2) words += 'ยี่สิบ';
            else if (place === 0 && digit === 1 && digits.length > 1) words += 'เอ็ด';
            else words += digitWords[digit] + placeWords[place];
        }
        return words;
    };

    const millions = Math.floor(value / 1000000);
    const rest = value % 1000000;
    return (millions > 0 ? `${thaiNumberText(millions)}ล้าน` : '') + (rest > 0 ? belowMillion(rest) : '');
}

// --- Export ---

async function onHandoverExport() {
    if (!handoverStock) {
        showToast('ยังไม่มีไฟล์สต็อก\nกรุณาอัปโหลดไฟล์ในขั้นตอนที่ 1 ก่อน', 'warning');
        return;
    }

    const branchCode = handoverBranchInput.value.trim().toUpperCase();
    const branchError = getBranchCodeError(branchCode);
    if (branchError !== '') {
        showHandoverBranchError(branchError || '❌ กรุณากรอกรหัสสาขา');
        handoverBranchInput.scrollIntoView({ behavior: 'smooth', block: 'center' });
        handoverBranchInput.focus({ preventScroll: true });
        showToast('กรุณาตรวจสอบรหัสสาขา\nระบุรหัสสาขาให้ถูกต้องก่อน Export PDF', 'warning');
        return;
    }

    const categories = getSelectedHandoverCheckboxes().map(box => box.dataset.category);
    if (categories.length === 0) {
        showToast('กรุณาเลือกหมวดหมู่\nเลือกอย่างน้อย 1 หมวดหมู่เพื่อพิมพ์ PDF', 'warning');
        return;
    }

    const data = getHandoverData();
    let code;
    try {
        code = await computeHandoverCode(branchCode, data, categories);
    } catch (err) {
        console.error(err);
        showToast('สร้างรหัสตรวจสอบเอกสารไม่สำเร็จ\nกรุณาเปิดหน้าเว็บผ่าน https แล้วลองใหม่', 'error');
        return;
    }

    const doc = {
        branchCode,
        code,
        handoverDate: formatHandoverDate(handoverDateInput.value),
        fileDate: (handoverDateInput.value || toDateInputValue(new Date())).replace(/-/g, ''),
        periodFrom: handoverPeriodFrom.value.trim(),
        periodTo: handoverPeriodTo.value.trim(),
        reason: handoverReasonInput.value.trim(),
        printedAt: formatThaiDate(new Date()),
        signers: handoverPeopleGroups.flatMap(group => {
            const people = readHandoverPeople(group);
            return people.map((person, index) => ({
                ...person,
                role: people.length > 1 ? `${group.role} ${index + 1}` : group.role
            }));
        })
    };

    printHandoverDocument(generateHandoverHtml(doc, data, categories), doc);
}

function printHandoverDocument(html, doc) {
    const printArea = document.getElementById('printArea');
    if (!printArea) return;
    const originalTitle = document.title;
    printArea.innerHTML = html;
    // Browsers suggest the page title as the PDF file name
    document.title = `Stock_Handover_${doc.branchCode}_${doc.fileDate}`;

    const cleanup = () => {
        window.removeEventListener('afterprint', cleanup);
        printArea.innerHTML = '';
        document.title = originalTitle;
    };
    window.addEventListener('afterprint', cleanup);
    window.print();
}

// --- Print HTML (styles: .handover-doc in style.css) ---

const HANDOVER_BLANK = '<span class="handover-blank"></span>';

function handoverTextOrBlank(text) {
    return text ? escapeHtml(text) : HANDOVER_BLANK;
}

function generateHandoverHtml(doc, data, categories) {
    const sections = categories.map(category => {
        const depts = Object.keys(data)
            .map(dept => ({ dept, items: data[dept].filter(item => item.category === category) }))
            .filter(group => group.items.length > 0);
        const items = depts.flatMap(group => group.items);
        return {
            category,
            depts,
            itemCount: items.length,
            pieceCount: items.reduce((sum, item) => sum + item.balance, 0)
        };
    }).filter(section => section.itemCount > 0);

    return `
        ${generateHandoverPageStyle(doc)}
        <div class="handover-doc">
            ${generateHandoverHeader(doc)}
            ${generateHandoverSummary(sections)}
            <div class="handover-columns">
                ${sections.map(generateHandoverCategoryTable).join('')}
            </div>
            ${generateHandoverSignatures(doc, sections)}
        </div>
    `;
}

// Page footer with the branch and verification code, printed on every page next to the page number
function generateHandoverPageStyle(doc) {
    const footer = `ใบส่งมอบ Stock สาขา ${doc.branchCode}${doc.handoverDate ? ` วันที่ ${doc.handoverDate}` : ''}`
        + ` · รหัสตรวจสอบเอกสาร ${doc.code}`;
    const cssString = footer.replace(/[\\"]/g, '\\$&');
    return `<style>@page handover { @bottom-left { content: "${cssString}"; } }</style>`;
}

function generateHandoverHeader(doc) {
    const period = doc.periodFrom || doc.periodTo
        ? `${escapeHtml(doc.periodFrom || '-')} ถึง ${escapeHtml(doc.periodTo || '-')}`
        : '-';
    return `
        <div class="handover-header">
            <div class="handover-header-top">
                <div>
                    <div class="handover-brand">VISION VENTURES</div>
                    <div class="handover-title">ใบส่งมอบสต็อกสินค้า (Stock Handover)</div>
                </div>
                <div class="handover-header-side">
                    <div class="handover-branch">สาขา <strong>${escapeHtml(doc.branchCode)}</strong></div>
                    <div class="handover-header-code">รหัสตรวจสอบเอกสาร <strong>${escapeHtml(doc.code)}</strong></div>
                </div>
            </div>
            <div class="handover-meta">
                <div><span>วันที่ส่งมอบ</span>${handoverTextOrBlank(doc.handoverDate)}</div>
                <div><span>ข้อมูลสต็อกจากวันที่</span>${period}</div>
                <div><span>พิมพ์เมื่อ</span>${escapeHtml(doc.printedAt)}</div>
                <div class="handover-meta-wide"><span>เหตุผลการส่งมอบ</span>${handoverTextOrBlank(doc.reason)}</div>
            </div>
        </div>
    `;
}

function generateHandoverSummary(sections) {
    const totalItems = sections.reduce((sum, section) => sum + section.itemCount, 0);
    const totalPieces = sections.reduce((sum, section) => sum + section.pieceCount, 0);
    const headCells = sections.map(section => `<th>${escapeHtml(section.category)}</th>`).join('');
    const itemCells = sections.map(section => `<td>${section.itemCount.toLocaleString()}</td>`).join('');
    const pieceCells = sections.map(section => `<td>${section.pieceCount.toLocaleString()}</td>`).join('');
    return `
        <table class="handover-summary">
            <thead>
                <tr><th>สรุปยอดส่งมอบ</th>${headCells}<th class="handover-summary-total">รวม</th></tr>
            </thead>
            <tbody>
                <tr><th>รายการ</th>${itemCells}<td class="handover-summary-total">${totalItems.toLocaleString()}</td></tr>
                <tr><th>จำนวน (ชิ้น)</th>${pieceCells}<td class="handover-summary-total">${totalPieces.toLocaleString()}</td></tr>
            </tbody>
        </table>
    `;
}

// One table per category; the browser repeats its <thead> at the top of each column it continues into
function generateHandoverCategoryTable(section) {
    let rowNumber = 0;
    const bodyRows = section.depts.map(({ dept, items }) => {
        const deptPieces = items.reduce((sum, item) => sum + item.balance, 0);
        const deptRow = `
            <tr class="handover-dept-row">
                <td colspan="3">${escapeHtml(dept)} <span class="handover-dept-count">(${items.length.toLocaleString()} รายการ)</span></td>
                <td class="handover-qty">${deptPieces.toLocaleString()}</td>
            </tr>`;
        const itemRows = items.map((item, index) => {
            rowNumber++;
            return `
            <tr class="handover-item${index % 2 === 1 ? ' handover-item-alt' : ''}">
                <td class="handover-no">${rowNumber}</td>
                <td class="handover-code">${escapeHtml(item.code)}</td>
                <td class="handover-desc">${escapeHtml(item.description)}</td>
                <td class="handover-qty">${item.balance.toLocaleString()}</td>
            </tr>`;
        }).join('');
        return deptRow + itemRows;
    }).join('');

    return `
        <table class="handover-table">
            <colgroup>
                <col class="handover-col-no"><col class="handover-col-code"><col><col class="handover-col-qty">
            </colgroup>
            <thead>
                <tr class="handover-cat-row">
                    <th colspan="4">${escapeHtml(section.category)}
                        <span class="handover-cat-count">${section.itemCount.toLocaleString()} รายการ · ${section.pieceCount.toLocaleString()} ชิ้น</span>
                    </th>
                </tr>
                <tr class="handover-head-row">
                    <th class="handover-no">#</th><th>รหัสสินค้า</th><th>รายละเอียด</th><th class="handover-qty">จำนวน</th>
                </tr>
            </thead>
            <tbody>${bodyRows}</tbody>
        </table>
    `;
}

function formatHandoverTotal(value, unit) {
    const words = thaiNumberText(value);
    return `<strong>${value.toLocaleString()}</strong> ${unit}${words ? ` <span class="handover-words">(${words}${unit})</span>` : ''}`;
}

// Totals and the result, ticked by hand when signing, so the signatures cover the whole list
function generateHandoverResult(doc, sections) {
    const totalItems = sections.reduce((sum, section) => sum + section.itemCount, 0);
    const totalPieces = sections.reduce((sum, section) => sum + section.pieceCount, 0);
    const shortBlank = '<span class="handover-blank handover-blank-short"></span>';
    return `
        <div class="handover-result">
            <div class="handover-result-row">
                <span class="handover-result-label">ยอดส่งมอบทั้งสิ้น</span>
                <span>${formatHandoverTotal(totalItems, 'รายการ')}</span>
                <span>${formatHandoverTotal(totalPieces, 'ชิ้น')}</span>
                <span class="handover-result-code">รหัสตรวจสอบเอกสาร <strong>${escapeHtml(doc.code)}</strong></span>
            </div>
            <div class="handover-result-row">
                <span class="handover-result-label">ผลการตรวจนับ (Result)</span>
                <span class="handover-check"><span class="handover-box"></span>ครบทุกรายการ</span>
                <span class="handover-check"><span class="handover-box"></span>ไม่ครบทุกรายการ
                    ขาด ${shortBlank} รายการ ${shortBlank} ชิ้น (ระบุรายละเอียดในหมายเหตุ)</span>
            </div>
        </div>
    `;
}

function generateHandoverSignatures(doc, sections) {
    const boxes = doc.signers.map(signer => `
        <div class="handover-sign-box">
            <div class="handover-sign-role">${escapeHtml(signer.role)}</div>
            <div class="handover-sign-line"><span>ลงชื่อ</span><span class="handover-sign-space"></span></div>
            <div class="handover-sign-name">(${signer.name ? ` ${escapeHtml(signer.name)} ` : HANDOVER_BLANK})</div>
            <div class="handover-sign-meta"><span>ตำแหน่ง</span>${handoverTextOrBlank(signer.position)}</div>
            <div class="handover-sign-meta"><span>วันที่</span>${HANDOVER_BLANK}</div>
        </div>
    `).join('');

    return `
        <div class="handover-sign">
            ${generateHandoverResult(doc, sections)}
            <div class="handover-note"><span>หมายเหตุ</span>${HANDOVER_BLANK}</div>
            <p class="handover-statement">ผู้ส่งมอบและผู้รับมอบได้ร่วมกันตรวจนับสินค้าตามรายการในเอกสารนี้แล้ว
                และรับรองยอดส่งมอบและผลการตรวจนับข้างต้น</p>
            <div class="handover-sign-grid">${boxes}</div>
        </div>
    `;
}

// --- Init ---

function initHandoverPage() {
    if (!handoverDropZone) return;

    bindUploadZone(handoverDropZone, handoverFileInput, handleHandoverFile);
    handoverDateInput.value = toDateInputValue(new Date());
    handoverBranchInput.addEventListener('input', onHandoverBranchInput);

    handoverPeopleGroups.forEach(group => {
        addHandoverPerson(group);
        if (group.addBtn) group.addBtn.onclick = () => addHandoverPerson(group);
    });

    handoverCategoryList.addEventListener('change', updateHandoverCategoryTotal);
    handoverExportBtn.onclick = onHandoverExport;
    renderHandoverCategories();
}

initHandoverPage();
