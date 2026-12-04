let groupedData = {};
// Categories always included in preview and export (Service is intentionally excluded)
const EXPORT_CATEGORIES = new Set(["Frame", "Lens", "Contactlens", "Accessories", "น้ำยา", "ไม่พบข้อมูลสินค้า"]);

// Raw Stock State Variables (for re-processing upon scan file updates)
let rawStockRows = null;
let rawStockResult = null;
let rawStockFileName = '';
let rawStockFileSize = 0;
let rawStockPeriod = { from: '', to: '' };

const dropZone = document.getElementById('dropZone');
const fileInput = document.getElementById('fileInput');
const previewSection = document.getElementById('previewSection');
const previewTableBody = document.querySelector('#previewTable tbody');
const downloadBtn = document.getElementById('downloadBtn');
const errorBanner = document.getElementById('errorBanner');
const previewTabBar = document.getElementById('previewTabBar');

// Admin Elements
const adminBtn = document.getElementById('adminBtn');
const adminModal = document.getElementById('adminModal');
const closeModal = adminModal.querySelector('.close');
const adminPasswordInput = document.getElementById('adminPassword');
const loginBtn = document.getElementById('loginBtn');
const passwordSection = document.getElementById('passwordSection');
const settingsSection = document.getElementById('settingsSection');
const mappingList = document.getElementById('mappingList');
const addMappingBtn = document.getElementById('addMappingBtn');
const saveMappingBtn = document.getElementById('saveMappingBtn');
const importMappingBtn = document.getElementById('importMappingBtn');
const mappingFileInput = document.getElementById('mappingFileInput');

let supabaseClient = null;
let brandMappings = {};
let activePreviewTab = 'All';

// Escape text before inserting into innerHTML (data comes from uploaded files / database)
function escapeHtml(value) {
    return String(value ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

// --- SUPABASE CONFIG (HARDCODED) ---
const DEFAULT_SUPABASE_URL = 'https://qvuviyueajtchprbafbk.supabase.co';
const DEFAULT_SUPABASE_KEY = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InF2dXZpeXVlYWp0Y2hwcmJhZmJrIiwicm9sZSI6ImFub24iLCJpYXQiOjE3Nzc4NDYwMjgsImV4cCI6MjA5MzQyMjAyOH0.JapT1lildN2H_9TeHF_iNiL3ABbT7NJewaf_wqeT0Cg';

async function initSupabase() {
    const url = DEFAULT_SUPABASE_URL;
    const key = DEFAULT_SUPABASE_KEY;

    if (url && key && typeof supabase !== 'undefined') {
        supabaseClient = supabase.createClient(url, key);
        await syncMappings();
    }
}

// Initial Sync for all users (Background)
initSupabase();

// Fetch every row of brand_mappings (Supabase caps a single select at 1000 rows by default)
async function fetchAllMappingRows(columns) {
    const pageSize = 1000;
    const allRows = [];
    for (let from = 0; ; from += pageSize) {
        const { data, error } = await supabaseClient
            .from('brand_mappings')
            .select(columns)
            .order('id', { ascending: true })
            .range(from, from + pageSize - 1);
        if (error) throw error;
        allRows.push(...(data || []));
        if (!data || data.length < pageSize) return allRows;
    }
}

async function syncMappings() {
    if (!supabaseClient) return;
    try {
        const data = await fetchAllMappingRows('*');

        const newMappings = {};
        data.forEach(item => {
            newMappings[item.original_name] = item.replacement_name;
        });
        brandMappings = newMappings;
    } catch (err) {
        showToast(`Sync ล้มเหลว: ${err.message || 'โปรดตรวจสอบชื่อตาราง brand_mappings'}`, 'warning');
    }
}

const CATEGORY_MAP = {
    'Frame': 'Frame',
    'Lens': 'Lens',
    'Contactlens': 'Contactlens',
    'Service': 'Service',
    'Accessories': 'Accessories',
    '': 'น้ำยา'
};

const TARGET_CATEGORIES = ["Frame", "Lens", "Contactlens", "Service", "Accessories", "น้ำยา"];

// UI Events
// Click, file picker and drag & drop for an upload zone (shared with the handover page)
function bindUploadZone(zone, input, onFile) {
    zone.onclick = () => input.click();
    input.onchange = (e) => {
        onFile(e.target.files[0]);
        e.target.value = ''; // Allow re-selecting the same file
    };

    zone.ondragover = (e) => {
        e.preventDefault();
        zone.classList.add('dragover');
    };

    zone.ondragleave = () => zone.classList.remove('dragover');

    zone.ondrop = (e) => {
        e.preventDefault();
        zone.classList.remove('dragover');
        if (e.dataTransfer.files.length) onFile(e.dataTransfer.files[0]);
    };
}

bindUploadZone(dropZone, fileInput, (file) => handleFile(file));

// Admin Logic
adminBtn.onclick = () => {
    adminModal.style.display = 'block';
    passwordSection.style.display = 'flex';
    settingsSection.style.display = 'none';
    adminPasswordInput.value = '';
    loginError.style.display = 'none';
    setTimeout(() => adminPasswordInput.focus(), 100);
};

const adminCancelBtn = document.getElementById('adminCancelBtn');
const togglePasswordBtn = document.getElementById('togglePasswordBtn');
const loginError = document.getElementById('loginError');

closeModal.onclick = () => adminModal.style.display = 'none';
adminCancelBtn.onclick = () => adminModal.style.display = 'none';
window.onclick = (e) => { if (e.target == adminModal) adminModal.style.display = 'none'; };

togglePasswordBtn.onclick = () => {
    const isPassword = adminPasswordInput.type === 'password';
    adminPasswordInput.type = isPassword ? 'text' : 'password';
    togglePasswordBtn.innerHTML = isPassword
        ? `<svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94"></path><path d="M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19"></path><line x1="1" y1="1" x2="23" y2="23"></line></svg>`
        : `<svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"></path><circle cx="12" cy="12" r="3"></circle></svg>`;
};

// Enter key on password field
adminPasswordInput.addEventListener('keypress', (e) => {
    if (e.key === 'Enter') loginBtn.click();
});

// Helper to hash password (SHA-256)
async function hashPassword(password) {
    const msgUint8 = new TextEncoder().encode(password);
    const hashBuffer = await crypto.subtle.digest('SHA-256', msgUint8);
    const hashArray = Array.from(new Uint8Array(hashBuffer));
    return hashArray.map(b => b.toString(16).padStart(2, '0')).join('');
}

loginBtn.onclick = async () => {
    const inputHash = await hashPassword(adminPasswordInput.value);

    if (inputHash === '27a307d3e70ee464d6cbdd13812e501e3010ada7318ddac7c5d3696d9613df0c') {
        loginError.style.display = 'none';
        passwordSection.style.display = 'none';
        settingsSection.style.display = 'block';

        if (supabaseClient) await syncMappings();
        else await initSupabase();
        renderMappings();
        showToast('เข้าสู่ระบบ Admin สำเร็จ', 'success');
    } else {
        loginError.style.display = 'block';
        adminPasswordInput.value = '';
        adminPasswordInput.focus();
    }
};

function renderMappings() {
    mappingList.innerHTML = '';
    Object.entries(brandMappings).forEach(([key, val], index) => {
        addMappingRow(key, val);
    });
}

function addMappingRow(key = '', val = '') {
    const div = document.createElement('div');
    div.className = 'mapping-row';
    div.innerHTML = `
        <input type="text" class="map-key settings-input" placeholder="Original (เช่น FMT หรือ 8851234567)" value="${escapeHtml(key)}">
        <span style="text-align:center; color: var(--text-muted);">&#8594;</span>
        <input type="text" class="map-val settings-input" placeholder="Replace with (เช่น Mykita)" value="${escapeHtml(val)}">
        <button class="remove-mapping" title="ลบ">&times;</button>
    `;
    div.querySelector('.remove-mapping').onclick = () => div.remove();
    mappingList.appendChild(div);
}

addMappingBtn.onclick = () => addMappingRow();

// Import Mappings from Excel
importMappingBtn.onclick = () => mappingFileInput.click();
mappingFileInput.onchange = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const json = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header: 1 });

        json.forEach((row, i) => {
            if (i === 0 || !row[0]) return; // Skip header or empty
            addMappingRow(String(row[0]).trim(), String(row[1] || '').trim());
        });
        mappingFileInput.value = ''; // Reset
    };
    reader.readAsArrayBuffer(file);
};

saveMappingBtn.onclick = async () => {
    if (!supabaseClient) return alert('ยังไม่สามารถเชื่อมต่อ Supabase ได้ กรุณารีเฟรชหน้าแล้วลองใหม่');

    // Collect rows, skipping duplicate keys (first one wins)
    const rowsByKey = new Map();
    const duplicateKeys = new Set();
    document.querySelectorAll('.mapping-row').forEach(row => {
        const key = row.querySelector('.map-key').value.trim();
        const val = row.querySelector('.map-val').value.trim();
        if (!key) return;
        if (rowsByKey.has(key)) {
            duplicateKeys.add(key);
            return;
        }
        rowsByKey.set(key, { original_name: key, replacement_name: val });
    });
    const rowsToSave = Array.from(rowsByKey.values());

    if (duplicateKeys.size > 0 &&
        !confirm(`พบค่าเดิม (Original) ซ้ำกัน ${duplicateKeys.size} รายการ:\n${Array.from(duplicateKeys).join(', ')}\n\nระบบจะบันทึกเฉพาะแถวแรกของแต่ละค่า ต้องการดำเนินการต่อหรือไม่?`)) {
        return;
    }

    try {
        saveMappingBtn.textContent = "⌛ กำลังบันทึก...";
        saveMappingBtn.disabled = true;

        // Insert new rows first, then delete old rows by id,
        // so a failed insert never leaves the table empty.
        const oldRows = await fetchAllMappingRows('id');

        if (rowsToSave.length > 0) {
            const { error: insertError } = await supabaseClient.from('brand_mappings').insert(rowsToSave);
            if (insertError) throw insertError;
        }

        // Delete in chunks to keep the request URL short
        const oldIds = oldRows.map(row => row.id);
        for (let i = 0; i < oldIds.length; i += 200) {
            const { error: deleteError } = await supabaseClient.from('brand_mappings').delete().in('id', oldIds.slice(i, i + 200));
            if (deleteError) throw deleteError;
        }

        await syncMappings();
        alert('บันทึกข้อมูลลง Supabase เรียบร้อยแล้ว!');
        adminModal.style.display = 'none';
        if (Object.keys(groupedData).length > 0) updatePreview();
    } catch (err) {
        alert('เกิดข้อผิดพลาดในการบันทึก: ' + err.message);
    } finally {
        saveMappingBtn.textContent = "บันทึกลง Database (Supabase)";
        saveMappingBtn.disabled = false;
    }
};

function getMappedName(category, rawDept, matCode) {
    if (!rawDept) rawDept = 'General';

    // Clean rawDept (remove "Dept Name:" prefix and trim)
    let deptName = String(rawDept).replace(/Dept\s*Name:\s*/gi, '').trim();
    const cat = String(category || '').trim().toLowerCase();

    if (cat === 'frame') {
        // If Group name = frame, lookup using Deptname from database (brandMappings)
        if (brandMappings[deptName]) {
            return brandMappings[deptName];
        }
        return deptName;
    } else if (cat === 'contactlens') {
        // If Group name = Contactlens, use first 10 characters of Matcode to lookup
        const code = String(matCode || '').trim();
        const first10 = code.substring(0, 10);
        if (brandMappings[first10]) {
            return brandMappings[first10];
        }
        return deptName; // Fallback to raw/cleaned Dept name if not found
    } else {
        // For other groups, lookup using Deptname from database as fallback
        if (brandMappings[deptName]) {
            return brandMappings[deptName];
        }
        return deptName;
    }
}

function formatFileBytes(bytes) {
    if (bytes === 0) return '0 Bytes';
    const kilobytes = 1024;
    const sizes = ['Bytes', 'KB', 'MB', 'GB'];
    const index = Math.floor(Math.log(bytes) / Math.log(kilobytes));
    const formattedSize = parseFloat((bytes / Math.pow(kilobytes, index)).toFixed(2));
    return `${formattedSize} ${sizes[index]}`;
}

function translatePatternType(type) {
    if (type === 'LEGACY_DEPT_MARKER') {
        return 'ตารางแยกแผนก (Legacy)';
    }
    if (type === 'FLAT_TABLE') {
        return 'ตารางทั่วไป (Flat Table)';
    }
    return 'ไม่ระบุรูปแบบ';
}

function calculateCategoryStatistics(dataGroup) {
    const stats = {};
    const categoriesToCount = [...TARGET_CATEGORIES, 'ไม่พบข้อมูลสินค้า'];
    categoriesToCount.forEach(category => {
        stats[category] = 0;
    });

    Object.values(dataGroup).forEach(items => {
        items.forEach(item => {
            if (stats[item.category] !== undefined) {
                stats[item.category] += item.balance;
            }
        });
    });
    return stats;
}

function renderStatCard(category, count, container) {
    if (count === 0) return;
    const categoryColors = {
        'Frame': '#4f46e5',
        'Lens': '#10b981',
        'Contactlens': '#f59e0b',
        'Service': '#8b5cf6',
        'Accessories': '#ec4899',
        'น้ำยา': '#06b6d4',
        'ไม่พบข้อมูลสินค้า': '#64748b'
    };
    const color = categoryColors[category] || '#64748b';
    const card = document.createElement('div');
    card.className = 'popup-stat-card';
    card.innerHTML = `
        <div class="stat-category-info">
            <span class="stat-color-dot" style="background-color: ${color}"></span>
            <span class="stat-cat-name">${escapeHtml(category)}</span>
        </div>
        <span class="stat-value">${count.toLocaleString()} ชิ้น</span>
    `;
    container.appendChild(card);
}

function showUploadSuccessPopup(fileName, fileSize, patternType, dataGroup) {
    const modal = document.getElementById('uploadSuccessModal');
    const nameSpan = document.getElementById('popupFileName');
    const sizeSpan = document.getElementById('popupFileSize');
    const patternSpan = document.getElementById('popupPattern');
    const deptSpan = document.getElementById('popupDeptCount');
    const statsList = document.getElementById('popupStatsList');
    const closeBtn = document.getElementById('closePopupBtn');

    nameSpan.textContent = fileName;
    sizeSpan.textContent = formatFileBytes(fileSize);
    patternSpan.textContent = translatePatternType(patternType);
    deptSpan.textContent = Object.keys(dataGroup).length.toString();

    statsList.innerHTML = '';
    const stats = calculateCategoryStatistics(dataGroup);
    Object.entries(stats).forEach(([category, count]) => {
        renderStatCard(category, count, statsList);
    });

    modal.style.display = 'flex';
    closeBtn.onclick = () => {
        modal.style.display = 'none';
        if (previewSection.style.display !== 'none') {
            previewSection.scrollIntoView({ behavior: 'smooth' });
        }
    };
}

// The upload zone helpers default to the converter's zone; the handover page passes its own
function renderUploadZoneActive(fileName, zone = dropZone, input = fileInput) {
    zone.classList.add('active-file');
    zone.innerHTML = `
        <svg xmlns="http://www.w3.org/2000/svg" width="40" height="40" viewBox="0 0 24 24" fill="none"
            stroke="#10b981" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"
            style="margin-bottom: 1rem;">
            <path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"></path>
            <polyline points="14 2 14 8 20 8"></polyline>
        </svg>
        <p style="font-weight: 600; color: #10b981; margin-bottom: 0.5rem;">กำลังใช้งานไฟล์:</p>
        <p style="font-weight: 700; color: var(--text-main); font-size: 1.1rem; margin-bottom: 1rem;" class="text-truncate">${escapeHtml(fileName)}</p>
        <button type="button" class="btn-secondary change-file-btn" style="display: inline-block; width: auto; padding: 0.5rem 1.5rem;">เปลี่ยนไฟล์</button>
    `;
    zone.querySelector('.change-file-btn').onclick = (e) => {
        e.stopPropagation();
        input.click();
    };
}

function renderUploadZoneInactive(zone = dropZone) {
    zone.classList.remove('active-file');
    zone.innerHTML = `
        <svg xmlns="http://www.w3.org/2000/svg" width="40" height="40" viewBox="0 0 24 24" fill="none"
            stroke="var(--primary)" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"
            style="margin-bottom: 1rem;">
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
            <polyline points="17 8 12 3 7 8"></polyline>
            <line x1="12" y1="3" x2="12" y2="15"></line>
        </svg>
        <p style="font-weight: 600;">ลากไฟล์สต็อกระบบมาวางที่นี่</p>
        <p style="color: var(--text-muted); font-size: 0.85rem; margin-top: 0.5rem;">
            หรือคลิกเพื่อเลือกไฟล์ (.xls, .xlsx)</p>
    `;
}

function renderUploadZoneLoading(zone = dropZone) {
    zone.style.opacity = "0.6";
    zone.style.pointerEvents = "none";
    zone.innerHTML = `
        <p style="font-weight: 600;">⌛ กำลังประมวลผลไฟล์... (Processing)</p>
    `;
}

function restoreUploadZoneEvents(zone = dropZone) {
    zone.style.opacity = "1";
    zone.style.pointerEvents = "all";
}

// Read the first sheet of an Inventory file and detect its layout (shared with the handover page)
function readStockWorkbook(arrayBuffer) {
    const data = new Uint8Array(arrayBuffer);
    const workbook = XLSX.read(data, { type: 'array' });
    const worksheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
    return { rows, result: detectPattern(rows) };
}

function parseAndProcessExcel(file, arrayBuffer) {
    try {
        const { rows: json, result } = readStockWorkbook(arrayBuffer);

        if (result && result.type) {
            processRawData(json, result, file.name, file.size);
            renderUploadZoneActive(file.name);
            return;
        }
        showFormatError(result ? result.missingColumns : []);
        renderUploadZoneInactive();
    } catch (err) {
        showError();
        renderUploadZoneInactive();
    }
}

async function handleFile(file) {
    if (!file) return;

    resetState();
    renderUploadZoneLoading();

    const reader = new FileReader();
    reader.onload = (e) => {
        parseAndProcessExcel(file, e.target.result);
        restoreUploadZoneEvents();
    };
    reader.onerror = () => {
        showError();
        restoreUploadZoneEvents();
        renderUploadZoneInactive();
    };
    reader.readAsArrayBuffer(file);
}

function detectPattern(rows) {
    // 1. Check for Legacy Dept Marker (Row-based)
    for (let i = 0; i < Math.min(rows.length, 200); i++) {
        const firstCell = String(rows[i][0] || '').trim();
        if (firstCell.startsWith('Dept Name:')) return { type: 'LEGACY_DEPT_MARKER' };
    }

    // 2. Smart Header Detection (Search for column keywords)
    const headerKeywords = {
        code: ['mat code', 'รหัสสินค้า', 'product code', 'item code'],
        name: ['mat name', 'ชื่อสินค้า', 'product name', 'item name', 'description'],
        balance: ['current balance', 'คงเหลือ', 'ยอดคงเหลือ', 'qty', 'balance', 'on hand'],
        dept: ['dept name', 'ชื่อแผนก', 'department'],
        groupCode: ['group code', 'รหัสกลุ่ม'],
        groupName: ['group name', 'ชื่อกลุ่ม']
    };

    // Track best candidate row for diagnostics
    let bestMatch = { matchCount: 0, foundKeys: [], row: -1 };

    for (let i = 0; i < Math.min(rows.length, 100); i++) {
        const row = rows[i];
        if (!row || row.length < 3) continue;

        const mapping = {};
        let matchCount = 0;
        const foundKeys = [];

        row.forEach((cell, index) => {
            if (cell === undefined || cell === null) return;
            const cellText = String(cell).toLowerCase().trim();
            if (!cellText) return;

            for (const [key, aliases] of Object.entries(headerKeywords)) {
                const isMatch = aliases.some(alias => cellText.includes(alias));
                if (isMatch && mapping[key] === undefined) {
                    mapping[key] = index;
                    foundKeys.push(key);
                    matchCount++; // Increment for any recognized column
                }
            }
        });

        // Found the core columns? (Strict: Need code, name, balance, and groupName)
        const hasRequired = mapping.code !== undefined &&
            mapping.name !== undefined &&
            mapping.balance !== undefined &&
            mapping.groupName !== undefined;

        if (hasRequired) {
            return {
                type: 'FLAT_TABLE',
                headerRowIndex: i,
                mapping: mapping
            };
        }

        // Keep track of the best partial match for diagnostics
        if (matchCount > bestMatch.matchCount) {
            bestMatch = { matchCount, foundKeys, row: i };
        }
    }

    // Build diagnostic: which required columns were missing
    const requiredLabels = {
        code: 'Mat Code / รหัสสินค้า',
        name: 'Mat Name / ชื่อสินค้า',
        balance: 'Balance / ยอดคงเหลือ',
        groupName: 'Group Name / ชื่อกลุ่ม'
    };
    const missing = Object.keys(requiredLabels).filter(k => !bestMatch.foundKeys.includes(k));
    const missingColumns = missing.map(k => requiredLabels[k]);

    return { type: null, missingColumns };
}

function showError() {
    errorBanner.style.display = 'block';
    window.scrollTo({ top: 0, behavior: 'smooth' });
}

function showFormatError(missingColumns = []) {
    showError();
    showFormatErrorToast(missingColumns);
}

// Toast only, without the converter's error banner (also used by the handover page)
function showFormatErrorToast(missingColumns = []) {
    // Build a descriptive toast message with solutions
    let title = 'รูปแบบไฟล์ไม่ถูกต้อง';
    let body = 'ระบบไม่สามารถตรวจพบข้อมูลที่จำเป็นได้ครบถ้วน:\n';

    if (missingColumns.length > 0) {
        missingColumns.forEach(col => body += `\n  ❌ ไม่พบ: ${col}`);
    } else {
        body += '\n  ❌ ไม่พบคอลัมน์ Group Name (ชื่อกลุ่ม)';
    }

    body += '\n\n----------------------------\n';
    body += '💡 แนวทางการแก้ไข:\n';
    body += '1. ตรวจสอบว่าชื่อหัวคอลัมน์ในไฟล์ตรงตามมาตรฐาน (เช่น Dept Name, Group Name)\n';
    body += '2. ตรวจสอบว่าคุณอัปโหลดไฟล์ "รายงานคงเหลือตามคลังสินค้า" จากโปรแกรม Inventory\n';
    body += '3. ตรวจสอบว่าข้อมูลใน Excel เริ่มต้นที่ Sheet แรกเสมอ\n';
    body += '4. หากยังพบปัญหา โปรดดู "วิธีโหลดไฟล์" ที่ปุ่มด้านล่างขวาของหน้าจอ';

    showToast(`${title}\n${body}`, 'error');
}

function showToast(message, type = 'info') {
    // Remove existing toast
    const existing = document.getElementById('toast-notification');
    if (existing) existing.remove();

    const colors = {
        error: { bg: '#dc2626', icon: '❌' },
        warning: { bg: '#d97706', icon: '⚠️' },
        success: { bg: '#16a34a', icon: '✅' },
        info: { bg: '#2563eb', icon: 'ℹ️' }
    };
    const { bg, icon } = colors[type] || colors.info;

    const toast = document.createElement('div');
    toast.id = 'toast-notification';
    toast.style.cssText = `
        position: fixed;
        bottom: 2rem;
        right: 2rem;
        background: ${bg};
        color: white;
        padding: 1.25rem 1.5rem;
        border-radius: 16px;
        box-shadow: 0 8px 32px rgba(0,0,0,0.35);
        z-index: 9999;
        max-width: 380px;
        font-family: 'Prompt', sans-serif;
        font-size: 0.9rem;
        line-height: 1.6;
        white-space: pre-line;
        animation: slideUp 0.3s ease-out;
        cursor: pointer;
    `;
    const lines = message.split('\n');
    toast.innerHTML = `<strong style="font-size:1rem; display:block; margin-bottom:0.4rem;">${icon} ${escapeHtml(lines[0])}</strong>${lines.slice(1).map(escapeHtml).join('<br>')}`;
    toast.onclick = () => toast.remove();
    document.body.appendChild(toast);

    // Auto remove after 10 seconds
    setTimeout(() => { if (toast.parentNode) toast.remove(); }, 10000);
}

function resetState() {
    groupedData = {};
    rawStockRows = null;
    rawStockResult = null;
    rawStockFileName = '';
    rawStockFileSize = 0;
    rawStockPeriod = { from: '', to: '' };
    activePreviewTab = 'All';
    previewTabBar.innerHTML = '';
    previewTabBar.style.display = 'none';
    errorBanner.style.display = 'none';
    previewSection.style.display = 'none';
    previewTableBody.innerHTML = '';
    renderUploadZoneInactive();
}

// Rows are collected into `target`, an object of dept name -> items
function addGroupedItem(target, item) {
    if (!target[item.dept]) {
        target[item.dept] = [];
    }
    target[item.dept].push(item);
}

function processLegacyRow(row, currentDeptState, target) {
    if (!row || row.length === 0) return;
    const firstCell = String(row[0] || '').trim();

    if (firstCell.startsWith('Dept Name:')) {
        currentDeptState.name = firstCell.replace(/Dept\s*Name:\s*/gi, '').trim();
        return;
    }

    // Empty category is allowed: CATEGORY_MAP maps '' to 'น้ำยา'
    if (!currentDeptState.name || !row[3]) return;

    const rawCat = String(row[0] || '').trim();
    const cat = CATEGORY_MAP[rawCat] || rawCat;
    const balance = parseFloat(row[15]) || 0;
    if (balance === 0) return;

    const code = String(row[3]).trim();
    const finalDeptName = getMappedName(cat, currentDeptState.name, code);

    addGroupedItem(target, {
        category: cat,
        type: String(row[1] ?? '').trim(),
        dept: finalDeptName,
        code: code,
        description: String(row[4] ?? '').trim(),
        balance: balance
    });
}

function processLegacyData(rows, target) {
    const currentDeptState = { name: null };
    rows.forEach(row => {
        processLegacyRow(row, currentDeptState, target);
    });
}

function processFlatTableRow(row, mapping, target) {
    if (!row || !row[mapping.code]) return;

    const rawCat = mapping.groupName !== undefined ? String(row[mapping.groupName] || '').trim() : '';
    const cat = CATEGORY_MAP[rawCat] || rawCat;
    const balance = parseFloat(row[mapping.balance]) || 0;
    if (balance === 0) return;

    const rawDept = mapping.dept !== undefined ? String(row[mapping.dept] || '').trim() : 'General';
    const code = String(row[mapping.code]).trim();
    const finalDeptName = getMappedName(cat, rawDept, code);

    addGroupedItem(target, {
        category: cat,
        type: mapping.groupCode !== undefined ? String(row[mapping.groupCode] || '').trim() : '',
        dept: finalDeptName,
        code: code,
        description: String(row[mapping.name] || '').trim(),
        balance: balance
    });
}

function processFlatTableData(rows, result, target) {
    const { headerRowIndex, mapping } = result;
    for (let i = headerRowIndex + 1; i < rows.length; i++) {
        processFlatTableRow(rows[i], mapping, target);
    }
}

// Group stock rows by mapped dept name: dept -> items.
// Shared by the converter and the handover page, so both apply the same rules and brand mappings.
function buildGroupedData(rows, result) {
    const target = {};
    if (result.type === 'LEGACY_DEPT_MARKER') {
        processLegacyData(rows, target);
    } else if (result.type === 'FLAT_TABLE') {
        processFlatTableData(rows, result, target);
    }
    return target;
}

// Read the report period from the title rows,
// e.g. "... จากวันที่ 01/09/2569 ถึงวันที่ 21/09/2569"
function extractReportPeriod(rows) {
    const periodPattern = /จากวันที่\s*(\d{1,2}\/\d{1,2}\/\d{4})\s*ถึงวันที่\s*(\d{1,2}\/\d{1,2}\/\d{4})/;
    for (let i = 0; i < Math.min(rows.length, 10); i++) {
        const text = (rows[i] || []).map(cell => String(cell ?? '')).join(' ');
        const match = text.match(periodPattern);
        if (match) return { from: match[1], to: match[2] };
    }
    return { from: '', to: '' };
}

function processRawData(rows, result, fileName, fileSize) {
    rawStockRows = rows;
    rawStockResult = result;
    rawStockFileName = fileName;
    rawStockFileSize = fileSize;
    rawStockPeriod = extractReportPeriod(rows);
    rebuildGroupedData();
    showUploadSuccessPopup(fileName, fileSize, rawStockResult.type, groupedData);
}

function rebuildGroupedData() {
    if (!rawStockRows || !rawStockResult) return;
    groupedData = buildGroupedData(rawStockRows, rawStockResult);
    updatePreview();
}

function updatePreview() {
    previewTableBody.innerHTML = '';
    const categoriesWithData = getCategoriesWithData();
    const activeCategories = Array.from(categoriesWithData);

    if (activePreviewTab !== 'All' && !categoriesWithData.has(activePreviewTab)) {
        activePreviewTab = 'All';
    }

    renderPreviewTabBar(activeCategories);
    const rowCount = renderPreviewRows();
    previewSection.style.display = rowCount > 0 ? 'block' : 'none';
}

function getCategoriesWithData() {
    const categories = new Set();
    Object.values(groupedData).forEach(items => {
        items.forEach(item => {
            if (EXPORT_CATEGORIES.has(item.category)) {
                categories.add(item.category);
            }
        });
    });
    return categories;
}

function renderPreviewTabBar(activeCategories) {
    if (activeCategories.length <= 1) {
        previewTabBar.style.display = 'none';
        activePreviewTab = 'All';
        return;
    }
    previewTabBar.innerHTML = '';
    previewTabBar.style.display = 'flex';
    renderAllTabButton();
    activeCategories.forEach(renderCategoryTabButton);
}

function renderAllTabButton() {
    const totalItemsCount = Object.values(groupedData).reduce((sum, items) => {
        return sum + items
            .filter(item => EXPORT_CATEGORIES.has(item.category))
            .reduce((itemSum, item) => itemSum + item.balance, 0);
    }, 0);
    const allTab = document.createElement('div');
    allTab.className = `preview-tab ${activePreviewTab === 'All' ? 'active' : ''}`;
    allTab.innerHTML = `ทั้งหมด <span class="count-badge">${totalItemsCount}</span>`;
    allTab.onclick = () => {
        activePreviewTab = 'All';
        updatePreview();
    };
    previewTabBar.appendChild(allTab);
}

function renderCategoryTabButton(cat) {
    const catItemsCount = Object.values(groupedData).reduce((sum, items) => {
        return sum + items
            .filter(item => item.category === cat)
            .reduce((itemSum, item) => itemSum + item.balance, 0);
    }, 0);
    const tab = document.createElement('div');
    tab.className = `preview-tab ${activePreviewTab === cat ? 'active' : ''}`;
    tab.innerHTML = `${escapeHtml(cat)} <span class="count-badge">${catItemsCount}</span>`;
    tab.onclick = () => {
        activePreviewTab = cat;
        updatePreview();
    };
    previewTabBar.appendChild(tab);
}

const PREVIEW_ROW_LIMIT = 100;

function renderPreviewRows() {
    let rowCount = 0;
    Object.keys(groupedData).forEach(dept => {
        const filteredItems = groupedData[dept].filter(isItemInActiveTab);
        if (filteredItems.length === 0) return;
        // Stop rendering (but keep counting) once the preview limit is reached
        if (rowCount < PREVIEW_ROW_LIMIT) {
            renderDeptHeaderRow(dept, filteredItems);
            filteredItems.slice(0, PREVIEW_ROW_LIMIT - rowCount).forEach(renderItemRow);
        }
        rowCount += filteredItems.length;
    });
    return rowCount;
}

function isItemInActiveTab(item) {
    if (activePreviewTab === 'All') {
        return EXPORT_CATEGORIES.has(item.category);
    }
    return item.category === activePreviewTab;
}

function renderDeptHeaderRow(dept, filteredItems) {
    const systemSubtotal = filteredItems.reduce((sum, item) => sum + item.balance, 0);
    const actualSubtotal = filteredItems.reduce((sum, item) => sum + (item.actualCount || 0), 0);
    const hasScanData = filteredItems.some(item => item.actualCount !== undefined && item.actualCount !== null);
    const actualText = hasScanData ? actualSubtotal.toLocaleString() : '';
    const varianceText = hasScanData ? (actualSubtotal - systemSubtotal).toLocaleString() : '';
    const headerTr = document.createElement('tr');
    headerTr.className = 'dept-row';
    headerTr.innerHTML = `
        <td colspan="5">Dept Name: ${escapeHtml(dept)}</td>
        <td>${systemSubtotal.toLocaleString()}</td>
        <td>${actualText}</td>
        <td>${varianceText}</td>
        <td></td>
    `;
    previewTableBody.appendChild(headerTr);
}

function renderItemRow(item) {
    const hasActual = item.actualCount !== undefined && item.actualCount !== null;
    const actualText = hasActual ? item.actualCount.toLocaleString() : '';
    const varianceText = hasActual ? (item.actualCount - item.balance).toLocaleString() : '';
    const tr = document.createElement('tr');
    tr.innerHTML = `
        <td>${escapeHtml(item.category)}</td>
        <td>${escapeHtml(item.type)}</td>
        <td>${escapeHtml(item.dept)}</td>
        <td>${escapeHtml(item.code)}</td>
        <td>${escapeHtml(item.description)}</td>
        <td>${item.balance.toLocaleString()}</td>
        <td>${actualText}</td>
        <td>${varianceText}</td>
        <td></td>
    `;
    previewTableBody.appendChild(tr);
}

async function saveFileWithPickerOrFallback(blob, filename) {
    if ('showSaveFilePicker' in window) {
        try {
            const handle = await window.showSaveFilePicker({
                suggestedName: filename,
                types: [{
                    description: 'Excel Workbook',
                    accept: {
                        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx']
                    }
                }]
            });
            const writable = await handle.createWritable();
            await writable.write(blob);
            await writable.close();
            return true;
        } catch (err) {
            if (err.name === 'AbortError') {
                return false;
            }
            saveAs(blob, filename);
            return true;
        }
    }
    saveAs(blob, filename);
    return true;
}

async function applySheetProtection(worksheet) {
    await worksheet.protect('', {
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: true,
        formatColumns: true,
        formatRows: true,
        sort: true,
        autoFilter: true
    });
}

async function exportToExcel(branchCode) {
    const workbook = new ExcelJS.Workbook();
    const activeCategories = getActiveExcelCategories();

    await createInstructionSheet(workbook);
    // The scan sheet looks up the 'Frame' sheet, so only create it when that sheet exists.
    // It is added here to keep its tab position, but its formulas need the Frame layout, so they are filled later.
    const scanSheet = activeCategories.includes('Frame') ? createScanSheet(workbook) : null;

    let frameStockLastRow = 0;
    for (const cat of activeCategories) {
        const stockLastRow = await createCategorySheet(workbook, cat, branchCode);
        if (cat === 'Frame') frameStockLastRow = stockLastRow;
    }

    if (scanSheet) {
        await fillScanSheetFormulas(scanSheet, frameStockLastRow);
    }

    await createInfoSheet(workbook, branchCode);

    const filename = getExportFilename(branchCode);
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return await saveFileWithPickerOrFallback(blob, filename);
}

async function createInfoSheet(workbook, branchCode) {
    const infoSheet = workbook.addWorksheet('Info', { state: 'hidden' });
    infoSheet.state = 'hidden';
    infoSheet.columns = [
        { header: 'Property', key: 'property', width: 25 },
        { header: 'Value', key: 'value', width: 35 }
    ];

    const headerRow = infoSheet.getRow(1);
    headerRow.font = { bold: true };

    const downloadDate = formatThaiDate(new Date());
    infoSheet.addRow({ property: 'Branch Code', value: branchCode || '' });
    infoSheet.addRow({ property: 'Convert Date', value: downloadDate });
    infoSheet.addRow({ property: 'From Date', value: rawStockPeriod.from });
    infoSheet.addRow({ property: 'To Date', value: rawStockPeriod.to });
    await applySheetProtection(infoSheet);
}

// Scan sheet layout, shared with the Frame sheet formulas.
// A: what was scanned, B: status, C (hidden): 'Other' numbering, D (hidden): A without surrounding spaces
const SCAN_SHEET_NAME = 'สแกน';
const SCAN_LAST_ROW = 5000;
const SCAN_NOT_FOUND_TEXT = 'ไม่พบข้อมูล';
// Shorter scans are highlighted; not-found scans of exactly this length go to the Frame 'Other' group
const FRAME_BARCODE_LENGTH = 16;
const OTHER_SLOT_COUNT = 100;
// Formulas read the trimmed codes, so a space typed before or after a scan is ignored
const SCAN_CODES_RANGE = `'${SCAN_SHEET_NAME}'!$D$2:$D$${SCAN_LAST_ROW}`;
const SCAN_OTHER_INDEX_RANGE = `'${SCAN_SHEET_NAME}'!$C$2:$C$${SCAN_LAST_ROW}`;

function createScanSheet(workbook) {
    const scanSheet = workbook.addWorksheet(SCAN_SHEET_NAME, { properties: { tabColor: { argb: 'FF5C5C5C' } } });
    // Column A is Text so scanned barcodes keep leading zeros and digits beyond 15
    scanSheet.columns = [
        { header: 'รายการสแกน (Barcode)', key: 'barcode', width: 25, style: { numFmt: '@' } },
        { header: 'สถานะ / รายละเอียดสินค้า', key: 'status', width: 45 },
        { header: 'ลำดับ Other', key: 'otherIndex', width: 12 },
        { header: 'บาร์โค้ด (ตัดช่องว่าง)', key: 'trimmedBarcode', width: 25 }
    ];
    // Helper columns for formulas, not meant for users
    scanSheet.getColumn(3).hidden = true;
    scanSheet.getColumn(4).hidden = true;

    // Highlight not-found scans shorter than a Frame barcode: old barcodes, whose count branches enter by hand.
    // Short codes that are found in stock are counted by the formulas, so they stay plain. Spaces are not counted.
    scanSheet.addConditionalFormatting({
        ref: `A2:B${SCAN_LAST_ROW}`,
        rules: [{
            type: 'expression',
            formulae: [`AND($D2<>"",LEN($D2)<${FRAME_BARCODE_LENGTH},$B2="${SCAN_NOT_FOUND_TEXT}")`],
            style: {
                fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } },
                font: { bold: true, color: { argb: 'FF9C0006' } }
            }
        }]
    });

    const headerRow = scanSheet.getRow(1);
    headerRow.font = { bold: true };
    headerRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEEEEE' } };
    headerRow.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEEEEE' } };
    headerRow.getCell(1).border = { bottom: { style: 'thin' } };
    headerRow.getCell(2).border = { bottom: { style: 'thin' } };
    return scanSheet;
}

async function fillScanSheetFormulas(scanSheet, frameStockLastRow) {
    // Stop at the last stock row: codes listed in the Frame 'Other' group come from this sheet,
    // so looking them up here would make a circular reference
    const frameLookupRange = `'Frame'!$D$3:$E$${frameStockLastRow}`;

    for (let r = 2; r <= SCAN_LAST_ROW; r++) {
        const row = scanSheet.getRow(r);
        row.getCell(1).numFmt = '@';
        row.getCell(1).protection = { locked: false };
        // Cells cannot clean what was typed without a macro, so formulas use this trimmed copy instead.
        // TRIM also returns text, which matches the Frame codes stored as text.
        row.getCell(4).value = { formula: `TRIM(A${r})` };
        row.getCell(2).value = { formula: `IF(D${r}="","",IFERROR(VLOOKUP(D${r},${frameLookupRange},2,FALSE),"${SCAN_NOT_FOUND_TEXT}"))` };
        // Number each distinct not-found code of FRAME_BARCODE_LENGTH (1, 2, 3...) on its first scan.
        // SUMPRODUCT compares exact text; COUNTIF would read long digit-only codes as numbers and drop digits past 15.
        row.getCell(3).value = {
            formula: `IF(D${r}="","",IF(AND(LEN(D${r})=${FRAME_BARCODE_LENGTH},B${r}="${SCAN_NOT_FOUND_TEXT}",SUMPRODUCT(--(D$2:D${r}=D${r}))=1),MAX(C$1:C${r - 1})+1,""))`
        };
    }
    await applySheetProtection(scanSheet);
}

async function createInstructionSheet(workbook) {
    const insSheet = workbook.addWorksheet('คู่มือการใช้งาน', { properties: { tabColor: { argb: 'FFFF0000' } } });
    insSheet.columns = [{ width: 5 }, { width: 80 }];
    const insTitle = insSheet.addRow(["", "คู่มือการใช้งานไฟล์ Audit Stock"]);
    insTitle.font = { size: 18, bold: true, color: { argb: 'FF4F46E5' } };
    insSheet.addRow([]);

    const instructions = [
        "1. ตรวจสอบข้อมูลแผนกและหมวดหมู่สินค้าในแต่ละแท็บ (เช่น Frame, Lens, Contactlens)",
        "2. สำหรับสินค้าหมวดแว่น (Frame): ให้สลับไปที่แท็บ 'สแกน' แล้วใช้เครื่องสแกนยิงบาร์โค้ดลงในคอลัมน์ A (รายการสแกน) ได้ทันที",
        "3. ในแท็บ 'สแกน' คอลัมน์ B จะแสดงชื่อสินค้าโดยอัตโนมัติ หากบาร์โค้ดนั้นไม่มีอยู่ในสต็อกจะขึ้นแจ้งเตือนว่า 'ไม่พบข้อมูล'",
        "4. จำนวนที่ยิงสแกนได้ในแท็บ 'สแกน' จะถูกนำไปคำนวณและป้อนในคอลัมน์ 'Actual Count' ของแท็บ 'Frame' ให้โดยอัตโนมัติ",
        "5. สำหรับสินค้าหมวดอื่นๆ (Lens, Contactlens, Accessories, น้ำยา): ให้ใช้วิธีนับมือแล้วกรอกลงในคอลัมน์ 'Actual Count' (ช่องสีขาว)",
        "6. ระบบจะคำนวณผลต่าง (Variance) และยอดรวมแยกตามแผนก/กลุ่มสินค้าให้โดยอัตโนมัติ",
        "7. การจัดการรูปแบบ Group: สามารถใช้เครื่องหมาย (+) และ (-) ทางด้านซ้ายมือเพื่อย่อหรือขยายรายละเอียดในแต่ละแผนกได้",
        `8. บาร์โค้ด ${FRAME_BARCODE_LENGTH} หลักที่สแกนแล้วขึ้น '${SCAN_NOT_FOUND_TEXT}' จะถูกย้ายไปแสดงในกลุ่ม 'Other' ท้ายแท็บ 'Frame' โดยอัตโนมัติ (ยอดระบบ = 0, นับได้ = จำนวนครั้งที่สแกน)`,
        `9. ในแท็บ 'สแกน' หากบาร์โค้ดมีน้อยกว่า ${FRAME_BARCODE_LENGTH} หลัก (บาร์โค้ดเก่า) และขึ้น '${SCAN_NOT_FOUND_TEXT}' ช่องนั้นจะเป็นสีแดง ให้สแกนต่อจนครบ หลังจากสแกนทั้งหมดแล้ว ให้กรอกยอดที่นับได้ในช่อง 'Actual Count' ของสินค้านั้นในแท็บ 'Frame' ด้วยตนเอง (ช่องว่างที่เผลอกดก่อนหรือหลังสแกนจะไม่มีผลต่อการคำนวณ)`
    ];
    const highlightedInstructions = new Set([1, 2, 3, 7, 8]);
    instructions.forEach((text, i) => {
        const row = insSheet.addRow(["", text]);
        row.font = { size: 12 };
        if (highlightedInstructions.has(i)) {
            row.getCell(2).font = { size: 12, bold: true, color: { argb: 'FF4F46E5' } };
        }
        insSheet.addRow([]);
    });
    await applySheetProtection(insSheet);
}

function getCategoryTabColor(cat) {
    const tabColors = {
        'Frame': 'FF4F46E5',
        'Lens': 'FF10B981',
        'Contactlens': 'FFF59E0B',
        'Service': 'FF8B5CF6',
        'Accessories': 'FFEC4899',
        'น้ำยา': 'FF06B6D4',
        'ไม่พบข้อมูลสินค้า': 'FF64748B'
    };
    return tabColors[cat] || 'FF4F46E5';
}

async function createCategorySheet(workbook, cat, branchCode) {
    const tabColor = getCategoryTabColor(cat);
    const worksheet = workbook.addWorksheet(cat, {
        views: [{ state: 'frozen', ySplit: 2 }],
        properties: {
            tabColor: { argb: tabColor },
            outlineLevelCol: 0,
            outlineLevelRow: 1,
            outlineProperties: { summaryBelow: false }
        }
    });
    setupSheetHeaders(worksheet, cat, branchCode, tabColor);
    populateSheetData(worksheet, cat);
    const stockLastRow = worksheet.rowCount;
    if (cat === 'Frame') {
        addOtherGroup(worksheet);
    }
    worksheet.columns = [
        { width: 15 }, { width: 10 }, { width: 10 }, { width: 25 }, { width: 45 }, { width: 15 }, { width: 15 }, { width: 15 }, { width: 25 }
    ];
    worksheet.autoFilter = `A2:I${worksheet.rowCount}`;
    // Last row of the stock items, before any 'Other' group
    return stockLastRow;
}

// Category sheets are not protected (protection would block expanding/collapsing groups),
// so typing over the 'Other' formulas is rejected with data validation, like the title cell A1
const OTHER_FORMULA_VALIDATION = {
    type: 'custom',
    allowBlank: false,
    formulae: ['=FALSE'],
    showErrorMessage: true,
    errorStyle: 'error',
    errorTitle: 'ไม่อนุญาตให้แก้ไข',
    error: `กลุ่ม Other คำนวณจากแท็บ '${SCAN_SHEET_NAME}' อัตโนมัติ แก้ไขได้เฉพาะช่อง Remark`
};

// Frame 'Other' group: scanned codes that are not in the stock list.
// Each slot k shows the code numbered k in the hidden column C of the scan sheet (see fillScanSheetFormulas).
function addOtherGroup(worksheet) {
    const deptRow = worksheet.addRow(['Dept Name: Other', '', '', '', '', 0, 0, 0, '']);
    deptRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    deptRow.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF404040' } };
    });
    for (let c = 1; c <= 8; c++) {
        deptRow.getCell(c).dataValidation = OTHER_FORMULA_VALIDATION;
    }

    const startRow = worksheet.rowCount + 1;
    for (let k = 1; k <= OTHER_SLOT_COUNT; k++) {
        const row = worksheet.addRow([]);
        const r = row.number;
        row.outlineLevel = 1;
        // Empty slots stay blank
        const whenCodeFound = (formula) => ({ formula: `IF($D${r}="","",${formula})` });

        row.getCell(1).value = whenCodeFound('"Frame"');
        row.getCell(3).value = whenCodeFound('"Other"');
        row.getCell(4).value = { formula: `IFERROR(INDEX(${SCAN_CODES_RANGE},MATCH(${k},${SCAN_OTHER_INDEX_RANGE},0)),"")` };
        // The scanned code doubles as the description, since the product is not in the stock list
        row.getCell(5).value = whenCodeFound(`$D${r}`);
        row.getCell(6).value = whenCodeFound('0');
        // Exact text count, for the same reason as the scan sheet's column C
        row.getCell(7).value = whenCodeFound(`SUMPRODUCT(--(${SCAN_CODES_RANGE}=$D${r}))`);
        row.getCell(8).value = whenCodeFound(`G${r}-F${r}`);
        for (let c = 1; c <= 8; c++) {
            row.getCell(c).dataValidation = OTHER_FORMULA_VALIDATION;
        }
        // Only Remark is editable
        row.getCell(9).protection = { locked: false };
    }
    const endRow = worksheet.rowCount;

    deptRow.getCell(5).value = {
        formula: `IF(MAX(${SCAN_OTHER_INDEX_RANGE})>${OTHER_SLOT_COUNT},"มีรายการเกิน ${OTHER_SLOT_COUNT} รายการ ดูรายการที่เหลือในแท็บ '${SCAN_SHEET_NAME}'","")`
    };
    deptRow.getCell(6).value = { formula: `SUM(F${startRow}:F${endRow})` };
    deptRow.getCell(7).value = { formula: `SUM(G${startRow}:G${endRow})` };
    deptRow.getCell(8).value = { formula: `G${deptRow.number}-F${deptRow.number}` };
}

function setupSheetHeaders(worksheet, cat, branchCode, tabColor) {
    const titleText = branchCode ? `Audit Stock Report (${cat}) สาขา ${branchCode}` : `Audit Stock Report (${cat})`;
    const titleRow = worksheet.addRow([titleText]);
    worksheet.mergeCells('A1:I1');
    titleRow.font = { name: 'Arial', size: 16, bold: true, color: { argb: 'FFFFFFFF' } };
    titleRow.alignment = { vertical: 'middle', horizontal: 'center' };
    titleRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: tabColor } };
    titleRow.getCell(1).dataValidation = {
        type: 'custom',
        allowBlank: false,
        formulae: ['=FALSE'],
        showErrorMessage: true,
        errorStyle: 'error',
        errorTitle: 'ไม่อนุญาตให้แก้ไข',
        error: 'หัวข้อรายงานนี้ถูกล็อก ห้ามแก้ไขข้อมูล'
    };

    const headerRow = worksheet.addRow(["Category", "Type", "Dept", "Code", "Description", "System Stock", "Actual Count", "Variance", "Remark"]);
    headerRow.font = { bold: true };
    headerRow.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEEEEE' } };
        cell.border = { bottom: { style: 'thin' } };
    });
}

function populateSheetData(worksheet, cat) {
    Object.keys(groupedData).forEach(dept => {
        const filteredItems = groupedData[dept].filter(item => item.category === cat);
        if (filteredItems.length === 0) return;

        const deptRow = worksheet.addRow([`Dept Name: ${dept}`, "", "", "", "", 0, 0, 0, ""]);
        deptRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
        deptRow.eachCell(cell => {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF404040' } };
            cell.protection = { locked: false };
        });

        const startRow = worksheet.rowCount + 1;
        filteredItems.forEach(item => {
            const row = worksheet.addRow([
                item.category, item.type, item.dept, item.code, item.description,
                item.balance, null, null, null
            ]);
            row.outlineLevel = 1;
            if (cat === 'Frame') {
                // Count the trimmed scans, so a space typed with a scan still counts
                row.getCell(7).value = { formula: `COUNTIF(${SCAN_CODES_RANGE}, D${row.number})` };
            } else {
                row.getCell(7).value = item.actualCount !== undefined && item.actualCount !== null ? item.actualCount : null;
            }
            row.getCell(8).value = { formula: `G${row.number}-F${row.number}` };
            row.eachCell({ includeEmpty: true }, cell => {
                cell.protection = { locked: false };
            });
        });

        addBlankRowsForDept(worksheet);
        const endRow = worksheet.rowCount;
        deptRow.getCell(6).value = { formula: `SUM(F${startRow}:F${endRow})` };
        deptRow.getCell(7).value = { formula: `SUM(G${startRow}:G${endRow})` };
        deptRow.getCell(8).value = { formula: `G${deptRow.number}-F${deptRow.number}` };
    });
}

function addBlankRowsForDept(worksheet) {
    for (let j = 0; j < 2; j++) {
        const blankRow = worksheet.addRow(["", "", "", "", "-", 0, null, null, null]);
        blankRow.outlineLevel = 1;
        blankRow.getCell(8).value = { formula: `G${blankRow.number}-F${blankRow.number}` };

        blankRow.eachCell({ includeEmpty: true }, (cell) => {
            cell.protection = { locked: false };
            cell.border = {
                top: { style: 'thin' }, left: { style: 'thin' },
                bottom: { style: 'thin' }, right: { style: 'thin' }
            };
        });
    }
}

function getExportFilename(branchCode) {
    const now = new Date();
    const yyyy = now.getFullYear();
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const dd = String(now.getDate()).padStart(2, '0');
    const dateStr = `${yyyy}${mm}${dd}`;
    const cleanBranch = branchCode ? String(branchCode).trim() : '';
    return cleanBranch
        ? `Audit_Stock_${cleanBranch}_${dateStr}.xlsx`
        : `Audit_Stock_${dateStr}.xlsx`;
}

// Branch code check for an upper-cased, letters-and-digits-only value (shared with the handover page).
// Returns null when empty, '' when valid, otherwise the message to show.
function getBranchCodeError(value) {
    if (value.length === 0) return null;
    if (!/^[BMPGQC]/i.test(value)) return "❌ ต้องขึ้นต้นด้วยตัวอักษร B, M, P, G, Q หรือ C เท่านั้น";
    if (value.length < 5) return "❌ ต้องระบุตัวเลขตามหลังอีก 4 หลัก (เช่น B0001)";
    if (!/^[BMPGQC]\d{4}$/.test(value)) {
        return "❌ รูปแบบไม่ถูกต้อง ต้องเป็น Bxxxx, Mxxxx, Pxxxx, Gxxxx, Qxxxx หรือ Cxxxx (เช่น B0001, P5001, Q0001, C0001)";
    }
    return '';
}

const branchCodeModal = document.getElementById('branchCodeModal');
const branchInput = document.getElementById('branchInput');
const branchInputError = document.getElementById('branchInputError');
const cancelBranchBtn = document.getElementById('cancelBranchBtn');
const submitBranchBtn = document.getElementById('submitBranchBtn');

const downloadCompleteModal = document.getElementById('downloadCompleteModal');
const downloadCompleteOkBtn = document.getElementById('downloadCompleteOkBtn');

const pdfConfirmModal = document.getElementById('pdfConfirmModal');
const cancelPdfBtn = document.getElementById('cancelPdfBtn');
const confirmPdfBtn = document.getElementById('confirmPdfBtn');

downloadBtn.onclick = () => {
    if (branchCodeModal && branchInput) {
        branchInput.value = '';
        branchInputError.style.display = 'none';
        submitBranchBtn.disabled = true;
        branchCodeModal.style.display = 'flex';
        setTimeout(() => branchInput.focus(), 100);
    }
};

if (branchCodeModal) {
    cancelBranchBtn.onclick = () => {
        branchCodeModal.style.display = 'none';
    };

    branchInput.addEventListener('input', (e) => {
        const raw = e.target.value;
        const lettersAndDigits = raw.replace(/[^a-zA-Z0-9]/g, '');
        const cleaned = lettersAndDigits.toUpperCase();
        if (raw !== cleaned) e.target.value = cleaned;

        // The button follows the cleaned value even when characters were removed,
        // so typing over a valid code with Thai text cannot leave it enabled
        const error = getBranchCodeError(cleaned);
        submitBranchBtn.disabled = error !== '';

        const message = lettersAndDigits !== raw ? "⚠️ กรุณากรอกเฉพาะภาษาอังกฤษและตัวเลขเท่านั้น" : error;
        branchInputError.textContent = message || '';
        branchInputError.style.display = message ? 'block' : 'none';
    });

    branchInput.addEventListener('keypress', (e) => {
        if (e.key === 'Enter' && !submitBranchBtn.disabled) {
            submitBranchBtn.click();
        }
    });

    submitBranchBtn.onclick = async () => {
        const branchCode = branchInput.value.trim().toUpperCase();
        if (getBranchCodeError(branchCode) !== '') return;
        branchCodeModal.style.display = 'none';
        let isSaved = false;
        try {
            isSaved = await exportToExcel(branchCode);
        } catch (err) {
            console.error(err);
            showToast(`สร้างไฟล์ Excel ไม่สำเร็จ\n${err.message || err}`, 'error');
            return;
        }
        if (!isSaved) return;
        
        if (downloadCompleteModal) {
            downloadCompleteModal.style.display = 'flex';
            downloadCompleteModal.dataset.branchCode = branchCode;
        } else if (pdfConfirmModal) {
            renderPdfGroupOptions();
            pdfConfirmModal.style.display = 'flex';
            pdfConfirmModal.dataset.branchCode = branchCode;
        }
    };
}

if (downloadCompleteModal && downloadCompleteOkBtn) {
    downloadCompleteOkBtn.onclick = () => {
        const branchCode = downloadCompleteModal.dataset.branchCode || '';
        downloadCompleteModal.style.display = 'none';
        
        if (pdfConfirmModal) {
            renderPdfGroupOptions();
            pdfConfirmModal.style.display = 'flex';
            pdfConfirmModal.dataset.branchCode = branchCode;
        }
    };
}

function getActiveExcelCategories() {
    return Array.from(EXPORT_CATEGORIES).filter(category => {
        return Object.values(groupedData).some(items => 
            items.some(item => item.category === category)
        );
    });
}

function renderPdfGroupOptions() {
    const pdfGroupList = document.getElementById('pdfGroupList');
    if (!pdfGroupList) return;
    
    pdfGroupList.innerHTML = '';
    const activeCategories = getActiveExcelCategories();
    
    activeCategories.forEach(category => {
        const itemDiv = document.createElement('div');
        itemDiv.className = 'pdf-group-item';
        itemDiv.innerHTML = `
            <input type="checkbox" id="pdf-chk-${escapeHtml(category)}" data-category="${escapeHtml(category)}" checked>
            <label for="pdf-chk-${escapeHtml(category)}">${escapeHtml(category)}</label>
        `;
        pdfGroupList.appendChild(itemDiv);
    });
}

function getSelectedPdfCategories() {
    const selectedPdfCategories = [];
    const checkboxes = document.querySelectorAll('#pdfGroupList input[type="checkbox"]');
    
    checkboxes.forEach(checkbox => {
        if (checkbox.checked) {
            selectedPdfCategories.push(checkbox.dataset.category);
        }
    });
    
    return selectedPdfCategories;
}

if (pdfConfirmModal) {
    cancelPdfBtn.onclick = () => {
        pdfConfirmModal.style.display = 'none';
    };

    confirmPdfBtn.onclick = () => {
        const branchCode = pdfConfirmModal.dataset.branchCode || '';
        const selectedPdfCategories = getSelectedPdfCategories();
        
        if (selectedPdfCategories.length === 0) {
            alert('กรุณาเลือกอย่างน้อย 1 หมวดหมู่เพื่อพิมพ์ PDF');
            return;
        }
        
        pdfConfirmModal.style.display = 'none';
        exportToPdf(branchCode, selectedPdfCategories);
    };
}

// --- PDF EXPORT FUNCTIONALITY ---

function formatThaiDate(date) {
    const day = String(date.getDate()).padStart(2, '0');
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const year = date.getFullYear() + 543;
    const hours = String(date.getHours()).padStart(2, '0');
    const minutes = String(date.getMinutes()).padStart(2, '0');
    return `${day}/${month}/${year} ${hours}:${minutes}`;
}

function generatePrintHeader(branchCode) {
    const printDate = formatThaiDate(new Date());
    return `
        <div class="print-header">
            <div class="print-logo">VISION VENTURES</div>
            <div class="print-title">รายงานผลการตรวจนับสต็อกสินค้า (Audit Stock Report)</div>
            <div class="print-meta">
                <div><strong>สาขา (Branch):</strong> ${escapeHtml(branchCode)}</div>
                <div><strong>วันที่พิมพ์ (Date):</strong> ${printDate}</div>
            </div>
        </div>
    `;
}

function generatePrintBlankRows() {
    let blankHtml = '';
    for (let index = 0; index < 1; index++) {
        blankHtml += `
            <tr style="height: 20px;">
                <td>-</td>
                <td></td>
                <td style="text-align: right;">0</td>
                <td></td>
                <td></td>
                <td></td>
            </tr>
        `;
    }
    return blankHtml;
}

function generatePrintDeptRows(deptName, items) {
    const sysSum = items.reduce((sum, item) => sum + item.balance, 0);
    const actSum = items.reduce((sum, item) => sum + (item.actualCount || 0), 0);
    const hasAct = items.some(item => item.actualCount !== undefined && item.actualCount !== null);
    const actText = hasAct ? actSum.toLocaleString() : '';
    const varText = hasAct ? (actSum - sysSum).toLocaleString() : '';

    let rowsHtml = `
        <tr class="print-dept-header">
            <td colspan="2">Dept Name: ${escapeHtml(deptName)}</td>
            <td style="text-align: right;">${sysSum.toLocaleString()}</td>
            <td style="text-align: right;">${actText}</td>
            <td style="text-align: right;">${varText}</td>
            <td></td>
        </tr>
    `;

    items.forEach(item => {
        const itemAct = item.actualCount !== undefined && item.actualCount !== null;
        const itemActText = itemAct ? item.actualCount.toLocaleString() : '';
        const itemVarText = itemAct ? (item.actualCount - item.balance).toLocaleString() : '';
        rowsHtml += `
            <tr>
                <td>${escapeHtml(item.code)}</td>
                <td>${escapeHtml(item.description)}</td>
                <td style="text-align: right;">${item.balance.toLocaleString()}</td>
                <td style="text-align: right;">${itemActText}</td>
                <td style="text-align: right;">${itemVarText}</td>
                <td></td>
            </tr>
        `;
    });

    return rowsHtml + generatePrintBlankRows();
}

function generatePrintCategorySection(category) {
    let sectionHtml = `
        <div class="print-category-section">
            <h3 class="print-category-title">หมวดหมู่สินค้า: ${escapeHtml(category)}</h3>
            <table class="print-table">
                <thead>
                    <tr>
                        <th style="width: 15%;">รหัสสินค้า (Code)</th>
                        <th style="width: 45%;">รายละเอียดสินค้า (Description)</th>
                        <th style="width: 10%; text-align: right;">ยอดระบบ (System)</th>
                        <th style="width: 10%; text-align: right;">นับได้ (Actual)</th>
                        <th style="width: 10%; text-align: right;">ส่วนต่าง (Variance)</th>
                        <th style="width: 10%;">หมายเหตุ (Remark)</th>
                    </tr>
                </thead>
                <tbody>
    `;

    Object.keys(groupedData).forEach(dept => {
        const items = groupedData[dept].filter(item => item.category === category);
        if (items.length === 0) return;
        sectionHtml += generatePrintDeptRows(dept, items);
    });

    sectionHtml += `
                </tbody>
            </table>
        </div>
    `;
    return sectionHtml;
}

function generatePrintHtml(branchCode, selectedPdfCategories = []) {
    let html = '';
    html += generatePrintHeader(branchCode);
    
    const categoriesToPrint = selectedPdfCategories.length > 0 
        ? selectedPdfCategories 
        : getActiveExcelCategories();

    const activeCategories = categoriesToPrint.filter(cat => {
        return Object.values(groupedData).some(items => items.some(item => item.category === cat));
    });
    
    activeCategories.forEach(cat => {
        html += generatePrintCategorySection(cat);
    });
    return html;
}

function exportToPdf(branchCode, selectedPdfCategories = []) {
    const printArea = document.getElementById('printArea');
    if (!printArea) return;
    printArea.innerHTML = generatePrintHtml(branchCode, selectedPdfCategories);
    window.print();
    printArea.innerHTML = '';
}

// Scroll to Bottom Logic
const scrollToBottomBtn = document.getElementById('scrollToBottomBtn');
if (scrollToBottomBtn) {
    window.addEventListener('scroll', () => {
        const threshold = 100; // Pixels from bottom
        const totalHeight = document.documentElement.scrollHeight;
        const viewportHeight = window.innerHeight;
        const currentScroll = window.scrollY || window.pageYOffset;

        // Show if page is scrollable and we are not near the bottom
        if (totalHeight - viewportHeight - currentScroll > threshold) {
            scrollToBottomBtn.classList.add('visible');
        } else {
            scrollToBottomBtn.classList.remove('visible');
        }
    });

    scrollToBottomBtn.onclick = () => {
        window.scrollTo({
            top: document.body.scrollHeight,
            behavior: 'smooth'
        });
    };
}

// --- Out of Audit Period Notice Modal ---
function isOutsideAuditPeriod() {
    const today = new Date();
    const currentDay = today.getDate();
    return currentDay < 14;
}

function initDateNoticeModal() {
    const modal = document.getElementById('dateNoticeModal');
    const okBtn = document.getElementById('dateNoticeOkBtn');
    if (!modal || !okBtn) return;

    okBtn.onclick = () => {
        modal.style.display = 'none';
        // The what's new notice waits for this one (see showWhatsNewIfDue)
        showWhatsNewIfDue();
    };

    if (isOutsideAuditPeriod()) {
        modal.style.display = 'flex';
    }
}

initDateNoticeModal();

// --- What's New Notice ---
// Shown once per page load when the converter opens, until the end of December 2026 (viewer's local time)
const WHATS_NEW_SHOW_UNTIL = new Date(2027, 0, 1);
let whatsNewShown = false;

function isWhatsNewActive(now = new Date()) {
    return now < WHATS_NEW_SHOW_UNTIL;
}

function showWhatsNewIfDue() {
    const modal = document.getElementById('whatsNewModal');
    if (!modal || whatsNewShown || !isWhatsNewActive()) return;
    if (!document.body.classList.contains('view-convert')) return;
    // Never stack on the audit period notice; its OK button calls this again
    const dateNotice = document.getElementById('dateNoticeModal');
    if (dateNotice && dateNotice.style.display === 'flex') return;

    whatsNewShown = true;
    modal.style.display = 'flex';
    const okBtn = document.getElementById('whatsNewOkBtn');
    if (okBtn) setTimeout(() => okBtn.focus(), 100);
}

function initWhatsNewModal() {
    const modal = document.getElementById('whatsNewModal');
    const okBtn = document.getElementById('whatsNewOkBtn');
    if (!modal || !okBtn) return;
    okBtn.onclick = () => {
        modal.style.display = 'none';
    };
}

initWhatsNewModal();

// --- Cover / Converter / Handover View Switching ---
// The URL hash picks the view so the browser Back button returns to the cover.
// Keep in step with the inline script at the top of <body> in index.html.
const VIEW_CLASS_BY_HASH = {
    '#convert': 'view-convert',
    '#handover': 'view-handover'
};

function syncViewWithHash() {
    Object.entries(VIEW_CLASS_BY_HASH).forEach(([hash, viewClass]) => {
        document.body.classList.toggle(viewClass, location.hash === hash);
    });
    window.scrollTo(0, 0);
    showWhatsNewIfDue();
}

window.addEventListener('hashchange', syncViewWithHash);
syncViewWithHash();
