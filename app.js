/** ============================================================================
 * 1. ĐĂNG KÝ SERVICE WORKER OFFLINE
 * ============================================================================ */
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  });
}

// Xin quyền lưu bền để trình duyệt không tự dọn dữ liệu khảo sát khi máy thiếu bộ nhớ
if (navigator.storage && navigator.storage.persist) {
  navigator.storage.persisted().then((already) => {
    if (!already) navigator.storage.persist().catch(() => {});
  }).catch(() => {});
}

/** ============================================================================
 * 1b. NHẬT KÝ GỠ LỖI (xem bằng nút 🐞 trên thanh tiêu đề)
 * ============================================================================ */
const APP_VERSION = 'v14';
const debugLog = [];

function dlog(tag, msg, data) {
  const line = {
    time: new Date().toLocaleTimeString('vi-VN'),
    tag,
    msg: String(msg),
    data: data === undefined ? '' : (() => {
      try { return JSON.stringify(data); } catch (e) { return String(data); }
    })()
  };
  debugLog.push(line);
  if (debugLog.length > 300) debugLog.shift();
  try { console.log(`[${line.tag}] ${line.msg}`, data ?? ''); } catch (e) {}
  if (document.getElementById('debugPanel') && !document.getElementById('debugPanel').hidden) {
    renderDebugPanel();
  }
}

window.addEventListener('load', () => dlog('HE-THONG', `Mở app ${APP_VERSION}`, { online: navigator.onLine, standalone: window.matchMedia('(display-mode: standalone)').matches }));
window.addEventListener('error', (e) => dlog('LOI', e.message, { file: e.filename, line: e.lineno }));
window.addEventListener('unhandledrejection', (e) => dlog('LOI', 'Promise lỗi: ' + (e.reason && e.reason.message)));

function debugText() {
  const head = `App ${APP_VERSION} | ${navigator.userAgent}\nOnline: ${navigator.onLine}\n`;
  return head + debugLog.map((l) => `${l.time} [${l.tag}] ${l.msg}${l.data ? ' ' + l.data : ''}`).join('\n');
}

function renderDebugPanel() {
  const body = document.getElementById('debugBody');
  if (!body) return;
  body.textContent = debugText();
  body.scrollTop = body.scrollHeight;
}

function openDebugPanel() {
  const p = document.getElementById('debugPanel');
  p.hidden = false;
  renderDebugPanel();
}

function closeDebugPanel() {
  document.getElementById('debugPanel').hidden = true;
}

async function copyDebugLog() {
  const text = debugText();
  try {
    await navigator.clipboard.writeText(text);
    showToast('Đã chép nhật ký, dán vào chat để gửi Javis');
  } catch (e) {
    const ta = document.createElement('textarea');
    ta.value = text;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand('copy');
    ta.remove();
    showToast('Đã chép nhật ký');
  }
}

function clearDebugLog() {
  debugLog.length = 0;
  dlog('HE-THONG', 'Đã xóa nhật ký');
}

function showToast(msg) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.classList.add('show');
  clearTimeout(el._timer);
  el._timer = setTimeout(() => el.classList.remove('show'), 2700);
}

/** ============================================================================
 * 2. INDEXED-DB LƯU WORKBOOK GỐC & ẢNH CHỤP OFFLINE
 * ============================================================================ */
const DB_NAME = 'ExcelGpsReplicaDB';
const DB_VER = 1;

function openDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VER);
    req.onupgradeneeded = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains('state')) db.createObjectStore('state', { keyPath: 'key' });
      if (!db.objectStoreNames.contains('photos')) db.createObjectStore('photos', { keyPath: 'id' });
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function dbGet(store, key) {
  const db = await openDB();
  return new Promise((resolve) => {
    const tx = db.transaction(store, 'readonly');
    const req = tx.objectStore(store).get(key);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => resolve(null);
  });
}

async function dbGetAll(store) {
  const db = await openDB();
  return new Promise((resolve) => {
    const tx = db.transaction(store, 'readonly');
    const req = tx.objectStore(store).getAll();
    req.onsuccess = () => resolve(req.result || []);
    req.onerror = () => resolve([]);
  });
}

async function dbPut(store, val) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(store, 'readwrite');
    tx.objectStore(store).put(val);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

async function dbDelete(store, key) {
  const db = await openDB();
  return new Promise((resolve) => {
    const tx = db.transaction(store, 'readwrite');
    tx.objectStore(store).delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => resolve();
  });
}

async function dbClearPhotos() {
  const db = await openDB();
  return new Promise((resolve) => {
    const tx = db.transaction('photos', 'readwrite');
    tx.objectStore('photos').clear();
    tx.oncomplete = () => resolve();
  });
}

/** ============================================================================
 * 3. QUẢN LÝ WORKBOOK EXCEL NGUYÊN BẢN (LỌC SHEET ẨN, GỘP Ô, CỘT LAT/LONG)
 * ============================================================================ */
let workbook = null;
let activeSheetName = '';
let fileName = 'Mau_Bieu_6.xlsx';
let selectedRowIdx = null;
let activeCellInfo = null; // { r, c, el, colHeader }
let photoKeys = new Set();

// Lọc chỉ lấy các sheet đang hiển thị (Hidden === 0), bỏ qua sheet ẩn của phần mềm dự toán
function getVisibleSheetNames(wb) {
  const meta = (wb.Workbook && wb.Workbook.Sheets) || [];
  const visible = wb.SheetNames.filter((name, idx) => {
    const m = meta[idx];
    return !m || !m.Hidden || m.Hidden === 0;
  });
  return visible.length ? visible : wb.SheetNames;
}

let quickPresets = JSON.parse(localStorage.getItem('excel_quick_presets') || 'null') || {
  'Vị trí lắp đặt': ['Cột điện', 'Cột mới', 'Tường nhà'],
  'Số lượng loa': ['1', '2', '3', '4'],
  'Cột loa (3m)': ['1', 'X'],
  'Dây điện (m)': ['8', '10', '15', '20'],
  'Dây loa (m)': ['10', '15', '20', '30'],
  'Thay thế': ['HT', 'X'],
  'BX mới': ['X', 'HT'],
  'SIM': ['1', 'X']
};

function saveQuickPresets() {
  localStorage.setItem('excel_quick_presets', JSON.stringify(quickPresets));
}

function createDefaultWorkbook() {
  const wb = XLSX.utils.book_new();
  const aoa = [
    ['BIỂU 6 – DANH SÁCH VỊ TRÍ KHẢO SÁT THỰC ĐỊA'],
    ['STT', 'Phường cũ', 'Địa chỉ lắp đặt', 'Lat', 'Long', 'Vị trí lắp đặt', 'Số lượng loa', 'Cột loa (3m)', 'Dây điện (m)', 'Dây loa (m)', 'Cây tiếp địa', 'Dây tiếp địa (m)', 'SIM', 'Thay thế', 'BX mới']
  ];
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 14 } }];
  XLSX.utils.book_append_sheet(wb, ws, 'Bieu_6');
  return wb;
}

function workbookBuffer() {
  try {
    return XLSX.write(workbook, { type: 'array', bookType: 'xlsx' });
  } catch (err) {
    workbook.SheetNames.forEach((name) => {
      const s = workbook.Sheets[name];
      Object.keys(s).forEach((k) => {
        if (!k.startsWith('!') && s[k] && s[k].f) delete s[k].f;
      });
    });
    return XLSX.write(workbook, { type: 'array', bookType: 'xlsx' });
  }
}

async function persistWorkbook() {
  if (!workbook) return;
  const buffer = workbookBuffer();
  await dbPut('state', { key: 'workbookData', buffer, activeSheetName, fileName });
}

/** ============================================================================
 * 3b. HOÀN TÁC (UNDO) - chụp lại trạng thái bảng trước mỗi thao tác nguy hiểm
 * ============================================================================ */
const UNDO_LIMIT = 10;
let undoStack = [];

/**
 * @param label mô tả việc vừa làm, hiện trên nút và trong thông báo
 * @param opts.photoUndo hàm trả ảnh về đúng chỗ cũ (xóa dòng, xóa ảnh)
 * @param opts.photos chụp nguyên danh sách ảnh (nạp file mới, làm mới phiên)
 */
function pushUndo(label, opts = {}) {
  if (!workbook) return;
  try {
    undoStack.push({
      label,
      buffer: workbookBuffer(),
      sheet: activeSheetName,
      fileName,
      at: Date.now(),
      photoUndo: opts.photoUndo || null,
      photos: opts.photos || null
    });
    if (undoStack.length > UNDO_LIMIT) undoStack.shift();
    refreshUndoButton();
    dlog('HOAN-TAC', `Đã lưu mốc trước khi ${label}`, { conLai: undoStack.length });
  } catch (err) {
    dlog('HOAN-TAC', `Không chụp được trạng thái trước khi ${label}`, { err: String(err) });
  }
}

function refreshUndoButton() {
  const btn = document.getElementById('btnUndo');
  if (!btn) return;
  const n = undoStack.length;
  btn.disabled = n === 0;
  btn.textContent = n ? `↩️ Hoàn tác (${n})` : '↩️ Hoàn tác';
  btn.title = n ? `Hoàn tác: ${undoStack[n - 1].label}` : 'Chưa có thao tác nào để hoàn tác';
}

let undoBusy = false;
async function doUndo() {
  if (undoBusy) return;
  const snap = undoStack.pop();
  refreshUndoButton();
  if (!snap) {
    showToast('Không còn gì để hoàn tác');
    return;
  }

  undoBusy = true;
  const btn = document.getElementById('btnUndo');
  if (btn) btn.disabled = true;
  try {
    workbook = XLSX.read(snap.buffer, { type: 'array', cellStyles: true });
    activeSheetName = workbook.Sheets[snap.sheet] ? snap.sheet : getVisibleSheetNames(workbook)[0];
    fileName = snap.fileName;
    resetSelectionAfterStructureChange();

    if (snap.photos) {
      await dbClearPhotos();
      for (const p of snap.photos) await dbPut('photos', p);
    } else if (snap.photoUndo) {
      await snap.photoUndo();
    }

    await persistWorkbook();
    await renderApp();
    dlog('HOAN-TAC', `Đã hoàn tác: ${snap.label}`);
    showToast(`Đã hoàn tác: ${snap.label}`);
  } catch (err) {
    dlog('HOAN-TAC', `Hoàn tác thất bại: ${snap.label}`, { err: String(err) });
    showToast('Hoàn tác thất bại, xem nhật ký 🐞');
  } finally {
    undoBusy = false;
    refreshUndoButton();
  }
}

function ensureLatLongColumns(ws) {
  if (!ws['!ref']) {
    ws['!ref'] = 'A1:B2';
    ws['A1'] = { t: 's', v: 'Lat' };
    ws['B1'] = { t: 's', v: 'Long' };
  }
  const range = XLSX.utils.decode_range(ws['!ref']);
  let latCol = -1;
  let longCol = -1;
  let headerRow = 0;

  const scanRows = Math.min(12, range.e.r + 1);
  for (let r = 0; r < scanRows; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (!cell || cell.v == null) continue;
      const val = String(cell.v).trim().toLowerCase();
      if (val === 'lat' || val === 'vĩ độ' || val === 'latitude') {
        latCol = c;
        headerRow = r;
      }
      if (val === 'long' || val === 'lng' || val === 'kinh độ' || val === 'longitude') {
        longCol = c;
        headerRow = r;
      }
    }
  }

  if (latCol === -1 || longCol === -1) {
    let bestRow = 0;
    let maxFilled = -1;
    for (let r = 0; r < Math.min(8, range.e.r + 1); r++) {
      let filled = 0;
      for (let c = range.s.c; c <= range.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r, c })];
        if (cell && String(cell.v ?? '').trim() !== '') filled++;
      }
      if (filled > maxFilled) {
        maxFilled = filled;
        bestRow = r;
      }
    }
    headerRow = bestRow;

    if (latCol === -1) {
      latCol = range.e.c + 1;
      range.e.c = latCol;
      ws[XLSX.utils.encode_cell({ r: headerRow, c: latCol })] = { t: 's', v: 'Lat' };
    }
    if (longCol === -1) {
      longCol = range.e.c + 1;
      range.e.c = longCol;
      ws[XLSX.utils.encode_cell({ r: headerRow, c: longCol })] = { t: 's', v: 'Long' };
    }
    ws['!ref'] = XLSX.utils.encode_range(range);
  }

  return { latCol, longCol, headerRow };
}

/** Hai cột kiểm chứng chất lượng tọa độ: sai số (m) và giờ lấy tọa độ */
const META_COLS = [
  { key: 'accCol', title: 'Sai số (m)', aliases: ['sai số (m)', 'sai so (m)', 'sai số', 'accuracy'] },
  { key: 'timeCol', title: 'Giờ lấy tọa độ', aliases: ['giờ lấy tọa độ', 'gio lay toa do', 'thời gian gps'] }
];

function ensureMetaColumns(ws, headerRow) {
  const range = XLSX.utils.decode_range(ws['!ref']);
  const found = {};

  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: headerRow, c })];
    if (!cell || cell.v == null) continue;
    const val = String(cell.v).trim().toLowerCase();
    META_COLS.forEach((m) => {
      if (found[m.key] === undefined && m.aliases.includes(val)) found[m.key] = c;
    });
  }

  let changed = false;
  META_COLS.forEach((m) => {
    if (found[m.key] === undefined) {
      const c = range.e.c + 1;
      range.e.c = c;
      ws[XLSX.utils.encode_cell({ r: headerRow, c })] = { t: 's', v: m.title };
      found[m.key] = c;
      changed = true;
    }
  });
  if (changed) ws['!ref'] = XLSX.utils.encode_range(range);

  return found;
}

/** Ghi tọa độ kèm sai số và giờ lấy vào 1 dòng. Trả về true nếu có ghi tọa độ */
function writeGpsToRow(ws, r, gps, headerRow) {
  if (!gps || gps.lat === null) return false;
  const { latCol, longCol } = ensureLatLongColumns(ws);
  const { accCol, timeCol } = ensureMetaColumns(ws, headerRow);

  ws[XLSX.utils.encode_cell({ r, c: latCol })] = { t: 'n', v: gps.lat, z: '0.000000', w: gps.lat.toFixed(6) };
  ws[XLSX.utils.encode_cell({ r, c: longCol })] = { t: 'n', v: gps.long, z: '0.000000', w: gps.long.toFixed(6) };
  if (gps.acc != null) ws[XLSX.utils.encode_cell({ r, c: accCol })] = { t: 'n', v: gps.acc };
  ws[XLSX.utils.encode_cell({ r, c: timeCol })] = {
    t: 's',
    v: new Date(gps.at || Date.now()).toLocaleString('vi-VN')
  };
  return true;
}

/** ============================================================================
 * 4. RENDER LƯỚI EXCEL NGUYÊN BẢN
 * ============================================================================ */
async function renderApp() {
  const photos = await dbGetAll('photos');
  photoKeys = new Set(photos.map((p) => p.id));

  document.getElementById('fileBadge').textContent = fileName;
  renderSheetTabs();

  const ws = workbook.Sheets[activeSheetName];
  const thead = document.getElementById('gridHead');
  const tbody = document.getElementById('gridBody');

  if (!ws || !ws['!ref']) {
    thead.innerHTML = '';
    tbody.innerHTML = '<tr><td style="padding:20px;color:#64748b;">Sheet này đang trống. Bấm "Chụp thêm dòng mới" để bắt đầu ghi dữ liệu.</td></tr>';
    return;
  }

  const { latCol, longCol, headerRow } = ensureLatLongColumns(ws);
  const range = XLSX.utils.decode_range(ws['!ref']);

  const merges = ws['!merges'] || [];
  const mergeMaster = new Map();
  const mergeHidden = new Set();

  merges.forEach((m) => {
    const rowspan = m.e.r - m.s.r + 1;
    const colspan = m.e.c - m.s.c + 1;
    mergeMaster.set(`${m.s.r},${m.s.c}`, { rowspan, colspan });
    for (let r = m.s.r; r <= m.e.r; r++) {
      for (let c = m.s.c; c <= m.e.c; c++) {
        if (r !== m.s.r || c !== m.s.c) {
          mergeHidden.add(`${r},${c}`);
        }
      }
    }
  });

  let headHtml = '<tr><th>Dòng</th>';
  for (let c = 0; c <= range.e.c; c++) {
    const colLetter = XLSX.utils.encode_col(c);
    const isGps = c === latCol || c === longCol;
    headHtml += `<th class="${isGps ? 'gps-col-head' : ''}">
      <div class="col-head-box">
        <span>${colLetter}${isGps ? (c === latCol ? ' (Lat)' : ' (Long)') : ''}</span>
        <button class="mini-icon-btn col-del-btn" title="Xóa hẳn cột này" onclick="deleteColAt(${c})">🗑️</button>
      </div>
    </th>`;
  }
  headHtml += '</tr>';
  thead.innerHTML = headHtml;

  let bodyHtml = '';
  for (let r = 0; r <= range.e.r; r++) {
    const photoKey = `${activeSheetName}::${r}`;
    const hasPhoto = photoKeys.has(photoKey);
    const isSelected = selectedRowIdx === r;

    bodyHtml += `<tr data-r="${r}" class="${isSelected ? 'row-selected' : ''}">`;
    bodyHtml += `<td class="row-num-cell" onclick="selectRow(${r})">
      <div class="row-tools">
        <span>${r + 1}</span>
        ${hasPhoto ? `<button class="mini-icon-btn" title="Xem lại ảnh dòng này" onclick="event.stopPropagation(); openPhotoViewer('${activeSheetName.replace(/'/g, "\\'")}', ${r})">🖼️</button>` : ''}
        <button class="mini-icon-btn" title="Cập nhật GPS hiện tại cho dòng này" onclick="event.stopPropagation(); updateRowGps(${r})">📍</button>
        <button class="mini-icon-btn" title="Xóa hẳn dòng này" onclick="event.stopPropagation(); deleteRowAt(${r})">🗑️</button>
      </div>
    </td>`;

    for (let c = 0; c <= range.e.c; c++) {
      const coordKey = `${r},${c}`;
      if (mergeHidden.has(coordKey)) continue;

      const span = mergeMaster.get(coordKey);
      const spanAttrs = span
        ? `${span.rowspan > 1 ? `rowspan="${span.rowspan}"` : ''} ${span.colspan > 1 ? `colspan="${span.colspan}"` : ''}`
        : '';

      const cellAddr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[cellAddr];
      const displayVal = cell ? (cell.w !== undefined ? cell.w : (cell.v ?? '')) : '';

      const isGpsDataCell = (c === latCol || c === longCol) && r > headerRow;
      const isHeaderOrMerged = r <= headerRow || Boolean(span);

      if (isGpsDataCell) {
        bodyHtml += `<td ${spanAttrs} class="excel-cell is-locked">${escapeHtml(displayVal)}</td>`;
      } else {
        bodyHtml += `<td ${spanAttrs}>
          <div
            class="excel-cell ${isHeaderOrMerged ? 'is-bold' : ''} ${span ? 'is-merged' : ''}"
            contenteditable="true"
            data-r="${r}"
            data-c="${c}"
            onfocus="onCellFocus(this, ${r}, ${c}, ${headerRow})"
            oninput="onCellEdit(this, ${r}, ${c})"
          >${escapeHtml(displayVal)}</div>
        </td>`;
      }
    }
    bodyHtml += '</tr>';
  }
  tbody.innerHTML = bodyHtml;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function renderSheetTabs() {
  const bar = document.getElementById('sheetTabsBar');
  const visibleSheets = getVisibleSheetNames(workbook);
  bar.innerHTML = visibleSheets
    .map(
      (name) => `
      <button class="sheet-tab ${name === activeSheetName ? 'active' : ''}" onclick="switchSheet('${name.replace(/'/g, "\\'")}')">
        ${name}
      </button>`
    )
    .join('');
}

async function switchSheet(name) {
  activeSheetName = name;
  selectedRowIdx = null;
  activeCellInfo = null;
  document.getElementById('btnCaptureSelected').disabled = true;
  await persistWorkbook();
  await renderApp();
}

function selectRow(r) {
  selectedRowIdx = r;
  const btn = document.getElementById('btnCaptureSelected');
  btn.disabled = false;
  btn.textContent = `📷 Gắn dòng #${r + 1}`;
  document.querySelectorAll('#gridBody tr').forEach((tr) => {
    tr.classList.toggle('row-selected', Number(tr.dataset.r) === r);
  });
}

function getColumnHeaderName(ws, c, headerRow) {
  const cell = ws[XLSX.utils.encode_cell({ r: headerRow, c })];
  return cell && cell.v != null ? String(cell.v).trim() : `Cột ${XLSX.utils.encode_col(c)}`;
}

function onCellFocus(el, r, c, headerRow) {
  selectRow(r);
  const ws = workbook.Sheets[activeSheetName];
  const colHeader = getColumnHeaderName(ws, c, headerRow);
  activeCellInfo = { r, c, el, colHeader };

  document.getElementById('activeCellLabel').textContent = `${colHeader} (Dòng ${r + 1})`;
  document.getElementById('btnAddChip').disabled = false;
  renderChipsForHeader(colHeader, el.innerText.trim());
}

/** Ghi giá trị vào 1 ô, tự nhận biết số hay chữ */
function writeCellValue(ws, r, c, raw) {
  const addr = XLSX.utils.encode_cell({ r, c });
  const text = String(raw);
  const numVal = Number(text.replace(',', '.'));
  if (text.trim() !== '' && !isNaN(numVal) && !/^0\d+/.test(text.trim())) {
    ws[addr] = { t: 'n', v: numVal };
  } else {
    ws[addr] = { t: 's', v: text };
  }
}

let editTimer = null;
function onCellEdit(el, r, c) {
  const ws = workbook.Sheets[activeSheetName];
  const raw = el.innerText;
  writeCellValue(ws, r, c, raw);

  if (activeCellInfo) renderChipsForHeader(activeCellInfo.colHeader, raw.trim());
  clearTimeout(editTimer);
  editTimer = setTimeout(() => persistWorkbook(), 350);
}

/** ============================================================================
 * 5. NẠP FILE EXCEL (.XLS / .XLSX) NGUYÊN BẢN
 * ============================================================================ */
document.getElementById('btnImportExcel').addEventListener('click', () => {
  document.getElementById('excelInput').click();
});

document.getElementById('excelInput').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  e.target.value = '';

  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellStyles: true });
  const visibleSheets = getVisibleSheetNames(wb);

  pushUndo(`nạp file "${file.name}"`, { photos: await dbGetAll('photos') });

  workbook = wb;
  activeSheetName = visibleSheets[0];
  fileName = file.name;
  selectedRowIdx = null;
  activeCellInfo = null;

  await dbClearPhotos();
  await persistWorkbook();
  await renderApp();
  showToast(`Đã nạp "${file.name}" (${visibleSheets.length} sheet hiển thị)!`);
});

/** ============================================================================
 * 6. GPS REALTIME & CHỤP ẢNH GẮN TỌA ĐỘ VÀO DÒNG MỚI HOẶC DÒNG ĐANG CHỌN
 * ============================================================================ */
// Ngưỡng chất lượng tọa độ: sai số tối đa (m) và tuổi tối đa của điểm GPS (giây)
const GPS_MAX_ACCURACY = 10;
const GPS_MAX_AGE_SEC = 8;

let liveGps = { lat: null, long: null, acc: null, at: null };
let frozenGps = { lat: null, long: null, acc: null, at: null };
let captureMode = 'new';
let gpsLastError = null;

function gpsAgeSec(g = liveGps) {
  if (!g || !g.at) return Infinity;
  return (Date.now() - g.at) / 1000;
}

/** Đánh giá chất lượng tọa độ hiện tại: ok | stale | weak | none */
function gpsQuality(g = liveGps) {
  if (!g || g.lat === null) return { level: 'none', text: 'chưa bắt được vệ tinh' };
  const age = gpsAgeSec(g);
  if (age > GPS_MAX_AGE_SEC) {
    return { level: 'stale', text: `tọa độ đã cũ ${Math.round(age)} giây, có thể là của điểm trước` };
  }
  if (g.acc > GPS_MAX_ACCURACY) {
    return { level: 'weak', text: `sai số ±${g.acc}m, vượt ngưỡng ±${GPS_MAX_ACCURACY}m` };
  }
  return { level: 'ok', text: `sai số ±${g.acc}m` };
}

function renderGpsBanner() {
  const banner = document.getElementById('gpsBanner');
  const textEl = document.getElementById('gpsText');
  if (!banner || !textEl) return;

  if (liveGps.lat === null) {
    textEl.textContent = gpsLastError ? `GPS chưa bật: ${gpsLastError}` : 'Đang dò vệ tinh GPS...';
    banner.className = 'gps-pill ' + (gpsLastError ? 'warn' : 'searching');
    return;
  }

  const q = gpsQuality();
  const age = Math.round(gpsAgeSec());
  const ageStr = age <= 1 ? 'vừa xong' : `${age}s trước`;
  textEl.textContent = `GPS: ${liveGps.lat.toFixed(6)}, ${liveGps.long.toFixed(6)} (±${liveGps.acc}m - ${ageStr})`;
  banner.className = 'gps-pill ' + (q.level === 'ok' ? 'ready' : 'warn');
}

if ('geolocation' in navigator) {
  navigator.geolocation.watchPosition(
    (pos) => {
      gpsLastError = null;
      liveGps = {
        lat: Number(pos.coords.latitude.toFixed(6)),
        long: Number(pos.coords.longitude.toFixed(6)),
        acc: Math.round(pos.coords.accuracy),
        at: Date.now()
      };
      renderGpsBanner();
    },
    (err) => {
      gpsLastError = err.message;
      dlog('GPS', `Lỗi định vị: ${err.message} (code ${err.code})`);
      renderGpsBanner();
    },
    { enableHighAccuracy: true, maximumAge: 0, timeout: 15000 }
  );
  // Đếm tuổi tọa độ theo thời gian thực để biết điểm đang đứng yên hay đã cũ
  setInterval(renderGpsBanner, 1000);
} else {
  gpsLastError = 'Thiết bị hoặc trình duyệt không hỗ trợ định vị';
  renderGpsBanner();
}

/** Chặn chụp khi tọa độ chưa đạt; trả về true nếu được phép đi tiếp */
function confirmGpsBeforeCapture() {
  const q = gpsQuality();
  if (q.level === 'ok') return true;

  if (q.level === 'none') {
    return confirm(
      `Chưa có tọa độ GPS (${gpsLastError || 'đang dò vệ tinh'}).\n\n` +
      'Nếu chụp bây giờ, ảnh sẽ được lưu nhưng ô Lat/Long để TRỐNG.\n\nVẫn chụp?'
    );
  }

  return confirm(
    `Tọa độ chưa đạt: ${q.text}.\n\n` +
    `Vị trí hiện có: ${liveGps.lat.toFixed(6)}, ${liveGps.long.toFixed(6)}\n\n` +
    'Nên đứng ra chỗ thoáng và đợi vài giây cho tọa độ cập nhật.\n\nVẫn chụp với tọa độ này?'
  );
}

document.getElementById('btnCaptureNew').addEventListener('click', () => {
  if (!confirmGpsBeforeCapture()) return;
  captureMode = 'new';
  frozenGps = { ...liveGps };
  document.getElementById('cameraInput').click();
});

document.getElementById('btnCaptureSelected').addEventListener('click', () => {
  if (selectedRowIdx === null) return;
  if (!confirmGpsBeforeCapture()) return;
  captureMode = 'selected';
  frozenGps = { ...liveGps };
  document.getElementById('cameraInput').click();
});

document.getElementById('cameraInput').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  e.target.value = '';

  const ws = workbook.Sheets[activeSheetName];
  const { latCol, longCol, headerRow } = ensureLatLongColumns(ws);
  const range = XLSX.utils.decode_range(ws['!ref']);

  let targetRow = selectedRowIdx;

  if (captureMode === 'new' || targetRow === null) {
    targetRow = range.e.r + 1;
    range.e.r = targetRow;
    ws['!ref'] = XLSX.utils.encode_range(range);

    const prevCell = ws[XLSX.utils.encode_cell({ r: targetRow - 1, c: 0 })];
    const prevNum = prevCell && !isNaN(Number(prevCell.v)) ? Number(prevCell.v) : null;
    if (targetRow > headerRow + 1 && prevNum !== null) {
      ws[XLSX.utils.encode_cell({ r: targetRow, c: 0 })] = { t: 'n', v: prevNum + 1 };
    } else if (targetRow === headerRow + 1) {
      ws[XLSX.utils.encode_cell({ r: targetRow, c: 0 })] = { t: 'n', v: 1 };
    }
  }

  const hasGps = writeGpsToRow(ws, targetRow, frozenGps, headerRow);

  await dbPut('photos', {
    id: `${activeSheetName}::${targetRow}`,
    sheet: activeSheetName,
    row: targetRow,
    blob: file,
    time: new Date().toLocaleString('vi-VN'),
    acc: hasGps ? frozenGps.acc : null
  });

  await persistWorkbook();
  await renderApp();
  selectRow(targetRow);

  const rowEl = document.querySelector(`#gridBody tr[data-r="${targetRow}"]`);
  if (rowEl) rowEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
  dlog('ANH', `Lưu ảnh dòng ${targetRow + 1}`, {
    kich_thuoc_KB: Math.round(file.size / 1024),
    toa_do: hasGps ? `${frozenGps.lat},${frozenGps.long} ±${frozenGps.acc}m` : 'KHÔNG CÓ'
  });

  if (hasGps) {
    showToast(`Đã lưu ảnh & tọa độ (±${frozenGps.acc}m) vào dòng #${targetRow + 1}!`);
  } else {
    showToast(`Đã lưu ảnh vào dòng #${targetRow + 1} nhưng CHƯA CÓ TỌA ĐỘ - cần bấm lấy lại GPS!`);
  }

  // Mở xem ngay để kiểm tra ảnh có rõ không
  await openPhotoViewer(activeSheetName, targetRow);
});

/** ----------------------------------------------------------------------------
 * XEM LẠI ẢNH ĐÃ CHỤP CỦA TỪNG DÒNG
 * -------------------------------------------------------------------------- */
let viewerUrl = null;
let viewerTarget = null;

async function openPhotoViewer(sheet, row) {
  const rec = await dbGet('photos', `${sheet}::${row}`);
  if (!rec) {
    showToast(`Dòng #${row + 1} chưa có ảnh`);
    return;
  }

  if (viewerUrl) URL.revokeObjectURL(viewerUrl);
  viewerUrl = URL.createObjectURL(rec.blob);
  viewerTarget = { sheet, row };

  const ws = workbook.Sheets[sheet];
  const { latCol, longCol, headerRow } = ensureLatLongColumns(ws);
  const { accCol } = ensureMetaColumns(ws, headerRow);
  const get = (c) => {
    const cell = ws[XLSX.utils.encode_cell({ r: row, c })];
    return cell ? (cell.w ?? cell.v) : null;
  };
  const lat = get(latCol);
  const long = get(longCol);
  const acc = rec.acc != null ? rec.acc : get(accCol);

  document.getElementById('viewerImg').src = viewerUrl;
  document.getElementById('viewerTitle').textContent = `Ảnh dòng #${row + 1}`;
  document.getElementById('viewerInfo').innerHTML = [
    lat != null && long != null ? `📍 ${lat}, ${long}` : '📍 <b style="color:#fca5a5">Chưa có tọa độ</b>',
    acc != null ? `🎯 Sai số ±${acc}m` : '',
    `🕒 ${rec.time || ''}`,
    `💾 ${Math.round((rec.blob.size || 0) / 1024)} KB`
  ].filter(Boolean).join(' &nbsp;·&nbsp; ');

  document.getElementById('photoViewer').hidden = false;
}

function closePhotoViewer() {
  document.getElementById('photoViewer').hidden = true;
  document.getElementById('viewerImg').src = '';
  if (viewerUrl) {
    URL.revokeObjectURL(viewerUrl);
    viewerUrl = null;
  }
}

function retakePhoto() {
  if (!viewerTarget) return;
  const { row } = viewerTarget;
  closePhotoViewer();
  selectRow(row);
  if (!confirmGpsBeforeCapture()) return;
  captureMode = 'selected';
  frozenGps = { ...liveGps };
  document.getElementById('cameraInput').click();
}

async function deletePhoto() {
  if (!viewerTarget) return;
  const { sheet, row } = viewerTarget;
  if (!confirm(`Xóa ảnh của dòng #${row + 1}? Tọa độ trong bảng vẫn giữ nguyên.`)) return;
  const rec = await dbGet('photos', `${sheet}::${row}`);
  pushUndo(`xóa ảnh dòng #${row + 1}`, {
    photoUndo: async () => {
      if (rec) await dbPut('photos', rec);
    }
  });
  await dbDelete('photos', `${sheet}::${row}`);
  dlog('ANH', `Xóa ảnh dòng ${row + 1}`);
  closePhotoViewer();
  await renderApp();
  showToast(`Đã xóa ảnh dòng #${row + 1}`);
}

async function updateRowGps(r) {
  if (liveGps.lat === null) {
    showToast('Chip GPS chưa lấy được tọa độ, vui lòng đợi vài giây!');
    return;
  }
  const q = gpsQuality();
  if (q.level !== 'ok') {
    const ok = confirm(`Tọa độ chưa đạt: ${q.text}.\n\nVẫn gắn tọa độ này vào dòng #${r + 1}?`);
    if (!ok) return;
  }
  const ws = workbook.Sheets[activeSheetName];
  const { headerRow } = ensureLatLongColumns(ws);
  writeGpsToRow(ws, r, liveGps, headerRow);

  await persistWorkbook();
  await renderApp();
  selectRow(r);
  showToast(`Đã cập nhật tọa độ cho dòng #${r + 1} (±${liveGps.acc}m)`);
}

async function addNewColumnToSheet(colName) {
  const ws = workbook.Sheets[activeSheetName];
  const { headerRow } = ensureLatLongColumns(ws);
  const range = XLSX.utils.decode_range(ws['!ref']);
  const newColIdx = range.e.c + 1;
  range.e.c = newColIdx;
  ws['!ref'] = XLSX.utils.encode_range(range);

  ws[XLSX.utils.encode_cell({ r: headerRow, c: newColIdx })] = { t: 's', v: colName.trim() };

  await persistWorkbook();
  await renderApp();
  showToast(`Đã thêm cột "${colName.trim()}"`);
}

document.getElementById('btnAddCol').addEventListener('click', async () => {
  const colName = prompt('Nhập tên cột mới cần thêm:');
  if (!colName || !colName.trim()) return;
  await addNewColumnToSheet(colName);
});

/** ============================================================================
 * 6b. XÓA DÒNG / XÓA CỘT THỦ CÔNG
 * ============================================================================ */
function sheetRangeOf(ws) {
  return XLSX.utils.decode_range(ws['!ref'] || 'A1:A1');
}

/** Dồn ô, gộp ô, bề rộng cột sau khi bỏ 1 dòng hoặc 1 cột (-1 = không bỏ) */
function shiftSheetCells(ws, { delRow = -1, delCol = -1 }) {
  const range = sheetRangeOf(ws);
  const moved = {};

  for (let r = range.s.r; r <= range.e.r; r++) {
    if (r === delRow) continue;
    const nr = delRow >= 0 && r > delRow ? r - 1 : r;
    for (let c = range.s.c; c <= range.e.c; c++) {
      if (c === delCol) continue;
      const nc = delCol >= 0 && c > delCol ? c - 1 : c;
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (cell) moved[XLSX.utils.encode_cell({ r: nr, c: nc })] = cell;
    }
  }

  Object.keys(ws).forEach((k) => {
    if (!k.startsWith('!')) delete ws[k];
  });
  Object.assign(ws, moved);

  const kept = [];
  (ws['!merges'] || []).forEach((src) => {
    const m = { s: { ...src.s }, e: { ...src.e } };
    if (delRow >= 0) {
      if (delRow < m.s.r) {
        m.s.r--;
        m.e.r--;
      } else if (delRow <= m.e.r) {
        m.e.r--;
      }
    }
    if (delCol >= 0) {
      if (delCol < m.s.c) {
        m.s.c--;
        m.e.c--;
      } else if (delCol <= m.e.c) {
        m.e.c--;
      }
    }
    const valid = m.e.r >= m.s.r && m.e.c >= m.s.c && (m.e.r > m.s.r || m.e.c > m.s.c);
    if (valid) kept.push(m);
  });
  ws['!merges'] = kept;

  if (delCol >= 0 && Array.isArray(ws['!cols']) && ws['!cols'].length > delCol) ws['!cols'].splice(delCol, 1);
  if (delRow >= 0 && Array.isArray(ws['!rows']) && ws['!rows'].length > delRow) ws['!rows'].splice(delRow, 1);

  if (delRow >= 0) range.e.r = Math.max(range.s.r, range.e.r - 1);
  if (delCol >= 0) range.e.c = Math.max(range.s.c, range.e.c - 1);
  ws['!ref'] = XLSX.utils.encode_range(range);
}

/** Ảnh gắn theo số dòng, xóa dòng thì phải đánh số lại cho khỏi lệch */
async function reindexPhotosAfterRowDelete(sheet, delRow) {
  const all = await dbGetAll('photos');
  const rowOf = (p) => (typeof p.row === 'number' ? p.row : Number(String(p.id).split('::')[1]));
  const mine = all.filter((p) => String(p.id).startsWith(`${sheet}::`));

  await dbDelete('photos', `${sheet}::${delRow}`);

  const below = mine.filter((p) => rowOf(p) > delRow).sort((a, b) => rowOf(a) - rowOf(b));
  for (const p of below) {
    const old = rowOf(p);
    await dbDelete('photos', `${sheet}::${old}`);
    await dbPut('photos', { ...p, id: `${sheet}::${old - 1}`, row: old - 1 });
  }
  dlog('BANG', `Đánh số lại ${below.length} ảnh sau khi xóa dòng ${delRow + 1}`, { sheet });
}

function resetSelectionAfterStructureChange() {
  selectedRowIdx = null;
  activeCellInfo = null;
  const btn = document.getElementById('btnCaptureSelected');
  if (btn) {
    btn.disabled = true;
    btn.textContent = '📷 Gắn dòng chọn';
  }
  const label = document.getElementById('activeCellLabel');
  if (label) label.textContent = 'Chưa chọn ô';
}

async function deleteRowAt(r) {
  const ws = workbook && workbook.Sheets[activeSheetName];
  if (!ws || !ws['!ref']) return;

  const { headerRow } = ensureLatLongColumns(ws);
  const hasPhoto = photoKeys.has(`${activeSheetName}::${r}`);

  let msg =
    r <= headerRow
      ? `Dòng #${r + 1} đang là dòng tiêu đề / tên cột của bảng.\nXóa đi sẽ làm hỏng cấu trúc bảng và app không còn nhận ra tên cột.\n\nVẪN XÓA?`
      : `Xóa hẳn dòng #${r + 1}?\n\nCác dòng bên dưới sẽ dồn lên, không hoàn tác được.`;
  if (hasPhoto) msg += '\n\nẢnh đã chụp của dòng này cũng bị xóa luôn.';
  if (!confirm(msg)) return;

  const sheetAtDel = activeSheetName;
  const delRec = hasPhoto ? await dbGet('photos', `${sheetAtDel}::${r}`) : null;
  pushUndo(`xóa dòng #${r + 1}`, {
    photoUndo: async () => {
      const all = await dbGetAll('photos');
      const rowOf = (p) => (typeof p.row === 'number' ? p.row : Number(String(p.id).split('::')[1]));
      const rows = all
        .filter((p) => String(p.id).startsWith(`${sheetAtDel}::`))
        .map(rowOf)
        .filter((x) => x >= r)
        .sort((a, b) => b - a);
      for (const old of rows) {
        const rec = await dbGet('photos', `${sheetAtDel}::${old}`);
        if (!rec) continue;
        await dbDelete('photos', `${sheetAtDel}::${old}`);
        await dbPut('photos', { ...rec, id: `${sheetAtDel}::${old + 1}`, row: old + 1 });
      }
      if (delRec) await dbPut('photos', delRec);
    }
  });

  shiftSheetCells(ws, { delRow: r });
  await reindexPhotosAfterRowDelete(activeSheetName, r);
  resetSelectionAfterStructureChange();
  dlog('BANG', `Xóa dòng ${r + 1}`, { sheet: activeSheetName, headerRow });

  await persistWorkbook();
  await renderApp();
  showToast(`Đã xóa dòng #${r + 1}`);
}

async function deleteColAt(c) {
  const ws = workbook && workbook.Sheets[activeSheetName];
  if (!ws || !ws['!ref']) return;

  const { headerRow, latCol, longCol } = ensureLatLongColumns(ws);
  const name = getColumnHeaderName(ws, c, headerRow);
  const letter = XLSX.utils.encode_col(c);

  let msg = `Xóa hẳn cột ${letter} - "${name}"?\n\nToàn bộ dữ liệu trong cột này sẽ mất, các cột bên phải dồn sang trái. Không hoàn tác được.`;
  if (c === latCol || c === longCol) {
    msg += '\n\nĐây là cột tọa độ GPS. Xóa xong app sẽ tự tạo lại cột trống để còn chỗ ghi tọa độ.';
  }
  if (!confirm(msg)) return;

  pushUndo(`xóa cột "${name}"`);
  shiftSheetCells(ws, { delCol: c });
  resetSelectionAfterStructureChange();
  dlog('BANG', `Xóa cột ${letter} (${name})`, { sheet: activeSheetName });

  await persistWorkbook();
  await renderApp();
  showToast(`Đã xóa cột "${name}"`);
}

/** ============================================================================
 * 7. THANH CHỌN NHANH (QUICK CHIPS) & GIỌNG NÓI THÔNG MINH (VI-VN)
 * ============================================================================ */
function renderChipsForHeader(colHeader, currentVal = '') {
  const listEl = document.getElementById('chipList');
  const presets = quickPresets[colHeader] || [];
  if (!presets.length) {
    listEl.innerHTML = '<span class="chip-hint">Chưa có nút nhanh — bấm "+ Nút nhanh" hoặc dùng "🎙️ Nói"</span>';
    return;
  }
  listEl.innerHTML = presets
    .map(
      (p) => `
    <button type="button" class="chip ${currentVal === p ? 'active' : ''}" onclick="applyChip('${p.replace(/'/g, "\\'")}')">
      ${p}
    </button>`
    )
    .join('');
}

async function applyChip(val) {
  if (!activeCellInfo) return;
  const { r, c, el, colHeader } = activeCellInfo;
  const nextVal = el.innerText.trim() === val ? '' : val;
  el.innerText = nextVal;
  onCellEdit(el, r, c);
  renderChipsForHeader(colHeader, nextVal);
}

document.getElementById('btnAddChip').addEventListener('click', () => {
  if (!activeCellInfo) return;
  const { colHeader, el } = activeCellInfo;
  const val = prompt(`Thêm nút chọn nhanh cho cột "${colHeader}":`);
  if (!val || !val.trim()) return;
  quickPresets[colHeader] = quickPresets[colHeader] || [];
  if (!quickPresets[colHeader].includes(val.trim())) {
    quickPresets[colHeader].push(val.trim());
    saveQuickPresets();
  }
  renderChipsForHeader(colHeader, el.innerText.trim());
});

// Chuẩn hóa khẩu ngữ tiếng Việt (số đếm & ký hiệu nghiệp vụ)
function normalizeVietnameseSpoken(rawText, colHeader = '') {
  let text = rawText.trim();
  const lower = text.toLowerCase();
  const hLower = colHeader.toLowerCase();

  if (lower === 'hoàn thành') return 'HT';
  if (lower === 'ích' || lower === 'đánh dấu' || lower === 'x') return 'X';

  const digitMap = {
    'không': '0', 'một': '1', 'mốt': '1', 'hai': '2', 'ba': '3',
    'bốn': '4', 'tư': '4', 'năm': '5', 'lăm': '5', 'sáu': '6',
    'bảy': '7', 'tám': '8', 'chín': '9', 'mười': '10'
  };

  const isNumericCol = ['stt', 'số lượng', 'đơn giá', 'dây', 'cột', 'sim', '(m)'].some((kw) => hLower.includes(kw));
  if (isNumericCol) {
    text = text.replace(/\b(hai|ba|bốn|năm|sáu|bảy|tám|chín)\s+mươi(?:\s+(mốt|hai|ba|tư|bốn|lăm|sáu|bảy|tám|chín))?\b/gi, (_, tens, ones) => {
      const t = digitMap[tens.toLowerCase()] || '';
      const o = ones ? (digitMap[ones.toLowerCase()] || '') : '0';
      return t + o;
    });
    text = text.replace(/\bmười\s+(một|hai|ba|bốn|lăm|sáu|bảy|tám|chín)\b/gi, (_, ones) => {
      return '1' + (digitMap[ones.toLowerCase()] || '');
    });
    Object.entries(digitMap).forEach(([word, num]) => {
      text = text.replace(new RegExp(`\\b${word}\\b`, 'gi'), num);
    });
  }
  return text;
}

/** ----------------------------------------------------------------------------
 * HIỂU CÂU LỆNH GIỌNG NÓI
 * Mẫu: "sửa <tên cột> dòng <số> là <nội dung>"
 * Ví dụ: "sửa địa chỉ lắp đặt dòng 3 là 119 Hào Khê"
 * -------------------------------------------------------------------------- */
function normVi(s) {
  return String(s)
    .toLowerCase()
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/đ/g, 'd')
    .replace(/[^a-z0-9]/g, '');
}

const VI_UNITS = { khong: 0, mot: 1, hai: 2, ba: 3, bon: 4, tu: 4, nam: 5, lam: 5, sau: 6, bay: 7, tam: 8, chin: 9 };

/** Đọc số từ chuỗi token đã chuẩn hóa: "3", "ba", "mười hai", "hai mươi mốt" */
function parseViNumber(tokens) {
  if (!tokens.length) return null;
  const t0 = tokens[0];
  if (/^\d+$/.test(t0)) return { value: Number(t0), used: 1 };
  if (t0 === 'muoi') {
    const u = tokens[1];
    if (u && VI_UNITS[u] !== undefined) return { value: 10 + VI_UNITS[u], used: 2 };
    return { value: 10, used: 1 };
  }
  if (VI_UNITS[t0] !== undefined) {
    if (tokens[1] === 'muoi') {
      const u = tokens[2];
      if (u && VI_UNITS[u] !== undefined) return { value: VI_UNITS[t0] * 10 + VI_UNITS[u], used: 3 };
      return { value: VI_UNITS[t0] * 10, used: 2 };
    }
    return { value: VI_UNITS[t0], used: 1 };
  }
  return null;
}

/** Khoảng cách Levenshtein để chấp nhận tên cột nghe hơi sai */
function editDistance(a, b) {
  const m = a.length;
  const n = b.length;
  if (!m) return n;
  if (!n) return m;
  let prev = Array.from({ length: n + 1 }, (_, j) => j);
  for (let i = 1; i <= m; i++) {
    const cur = [i];
    for (let j = 1; j <= n; j++) {
      cur[j] = Math.min(
        prev[j] + 1,
        cur[j - 1] + 1,
        prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
      );
    }
    prev = cur;
  }
  return prev[n];
}

/** Tìm cột theo tên đọc được: bỏ dấu, chấp nhận nghe thiếu hoặc sai vài chữ */
function findColumnByName(ws, headerRow, name) {
  const target = normVi(name);
  if (!target) return -1;
  const range = XLSX.utils.decode_range(ws['!ref']);
  let partial = -1;
  let fuzzy = -1;
  let fuzzyBest = Infinity;

  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r: headerRow, c })];
    if (!cell || cell.v == null) continue;
    const h = normVi(cell.v);
    if (!h) continue;
    if (h === target) return c;
    if (partial === -1 && (h.startsWith(target) || target.startsWith(h) || h.includes(target))) partial = c;

    const d = editDistance(h, target);
    const limit = Math.max(1, Math.floor(Math.max(h.length, target.length) * 0.34));
    if (d <= limit && d < fuzzyBest) {
      fuzzyBest = d;
      fuzzy = c;
    }
  }
  return partial !== -1 ? partial : fuzzy;
}

const VOICE_VERBS = ['sua', 'dien', 'nhap', 'ghi', 'dat', 'doi'];
const VOICE_FILLERS = ['cua', 'o', 'cot', 'vao', 'cho', 'tai', 'muc', 'phan', 'thong', 'tin', 'cai'];
// "sao", "xa", "là" đều là cách máy nghe nhầm chữ "là"
const VOICE_CONNECTORS = ['la', 'sao', 'xa', 'thanh', 'bang', 'voi', 'thi', 'ra'];

function parseVoiceCommand(spoken) {
  const rawTokens = spoken.split(/\s+/).filter(Boolean);
  const norm = rawTokens.map(normVi);
  if (!norm.length) return null;

  let i = 0;
  if (norm[0] === 'cap' && norm[1] === 'nhat') i = 2;
  else if (VOICE_VERBS.includes(norm[0])) i = 1;
  else return null; // không phải câu ra lệnh, điền thẳng vào ô đang chọn

  const rowKeyIdx = norm.indexOf('dong', i);
  if (rowKeyIdx === -1) return { type: 'unclear', reason: 'không nghe thấy chữ "dòng"' };

  const num = parseViNumber(norm.slice(rowKeyIdx + 1));
  if (!num) return { type: 'unclear', reason: 'không đọc được số dòng' };

  // Kiểu 1: "sửa <tên cột> dòng <số> là <nội dung>"
  const colTokens = [];
  for (let k = i; k < rowKeyIdx; k++) {
    if (VOICE_FILLERS.includes(norm[k])) continue;
    colTokens.push(rawTokens[k]);
  }

  let v = rowKeyIdx + 1 + num.used;

  // Kiểu 2: "sửa dòng <số> <tên cột> là <nội dung>" - tên cột đứng sau số dòng
  if (!colTokens.length) {
    let connIdx = -1;
    for (let k = v; k < norm.length; k++) {
      if (VOICE_CONNECTORS.includes(norm[k])) { connIdx = k; break; }
    }
    if (connIdx === -1) {
      return { type: 'unclear', reason: 'thiếu tên cột, hoặc thiếu chữ "là" trước nội dung' };
    }
    for (let k = v; k < connIdx; k++) {
      if (VOICE_FILLERS.includes(norm[k])) continue;
      colTokens.push(rawTokens[k]);
    }
    v = connIdx;
  }

  while (v < rawTokens.length && VOICE_CONNECTORS.includes(norm[v])) v++;

  return {
    type: 'set',
    colName: colTokens.join(' ').trim(),
    row: num.value,
    value: rawTokens.slice(v).join(' ').trim()
  };
}

async function applyVoiceSetCommand(cmd) {
  const ws = workbook.Sheets[activeSheetName];
  const { headerRow } = ensureLatLongColumns(ws);

  const c = findColumnByName(ws, headerRow, cmd.colName);
  if (c === -1) {
    const range0 = XLSX.utils.decode_range(ws['!ref']);
    const allHeaders = [];
    for (let k = range0.s.c; k <= range0.e.c; k++) {
      const hc = ws[XLSX.utils.encode_cell({ r: headerRow, c: k })];
      if (hc && hc.v != null) allHeaders.push(String(hc.v));
    }
    dlog('GIONG-NOI', `Không khớp cột "${cmd.colName}"`, { headerRow, cotCo: allHeaders });
    showToast(`Không tìm thấy cột "${cmd.colName}" trong bảng`);
    return;
  }

  const r = cmd.row - 1;
  const range = XLSX.utils.decode_range(ws['!ref']);
  if (r <= headerRow || r > range.e.r) {
    showToast(`Dòng ${cmd.row} không có dữ liệu để sửa`);
    return;
  }

  const colHeader = getColumnHeaderName(ws, c, headerRow);
  const finalVal = normalizeVietnameseSpoken(cmd.value, colHeader);
  if (!finalVal) {
    showToast(`Nghe được lệnh sửa "${colHeader}" dòng ${cmd.row} nhưng chưa có nội dung`);
    return;
  }

  pushUndo(`sửa ${colHeader} dòng ${cmd.row}`);
  writeCellValue(ws, r, c, finalVal);
  await persistWorkbook();
  await renderApp();
  selectRow(r);

  const el = document.querySelector(`#gridBody .excel-cell[data-r="${r}"][data-c="${c}"]`);
  if (el) {
    el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    onCellFocus(el, r, c, headerRow);
  }
  showToast(`🎙️ ${colHeader} dòng ${cmd.row}: "${finalVal}"`);
}

/** Tên cột này có thật trong sheet đang mở không? */
function voiceColumnExists(colName) {
  try {
    const ws = workbook.Sheets[activeSheetName];
    const { headerRow } = ensureLatLongColumns(ws);
    return findColumnByName(ws, headerRow, colName) !== -1;
  } catch (e) {
    return false;
  }
}

/** ============================================================================
 * 7a. HỘP MIC TRÒN + XÁC NHẬN LỆNH TRƯỚC KHI THỰC THI
 *  - Bấm Nói -> hiện vòng tròn mic, vòng sáng phồng lên theo độ to của giọng.
 *  - Nghe xong -> hiện lệnh máy hiểu được -> người dùng bấm Xác nhận mới chạy.
 * ============================================================================ */
let micPendingAction = null; // hàm chạy khi bấm Xác nhận
let micRetryAction = null;   // hàm chạy khi bấm Nói lại
let micLevelCtx = null;
let micLevelStream = null;
let micLevelRaf = null;

function micEl(id) {
  return document.getElementById(id);
}

function micBoxOpen(mode) {
  const box = micEl('micOverlay');
  if (!box) return;
  micPendingAction = null;
  micRetryAction = null;
  box.dataset.mode = mode;
  box.hidden = false;
  const orb = micEl('micOrb');
  orb.classList.remove('thinking', 'loud');
  orb.classList.add('listening');
  micEl('micTitle').textContent = mode === 'ai' ? '🤖 Đang nghe (AI)' : '🎙️ Đang nghe';
  micEl('micHint').textContent = 'Nói xong bấm Dừng. Máy sẽ hỏi lại trước khi sửa bảng.';
  micEl('micHeard').hidden = true;
  micEl('micHeard').textContent = '';
  micEl('micCmd').hidden = true;
  micEl('micCmd').innerHTML = '';
  micEl('micStop').hidden = false;
  micEl('micConfirm').hidden = true;
  micEl('micRetry').hidden = true;
}

function micBoxClose() {
  const box = micEl('micOverlay');
  if (!box) return;
  box.hidden = true;
  micPendingAction = null;
  micRetryAction = null;
  micLevelStop();
}

function micBoxIsOpen() {
  const box = micEl('micOverlay');
  return !!box && !box.hidden;
}

function micBoxThinking(text) {
  if (!micBoxIsOpen()) return;
  const orb = micEl('micOrb');
  orb.classList.remove('listening', 'loud');
  orb.classList.add('thinking');
  micEl('micTitle').textContent = text || 'Đang xử lý...';
  micEl('micHint').textContent = 'Chờ một chút nhé. Lâu quá thì bấm Hủy.';
  micEl('micStop').hidden = true;
  micLevelStop();
}

/**
 * Hiện kết quả nghe được rồi CHỜ người dùng bấm Xác nhận.
 * @param {{heard?:string,title?:string,warn?:string,lines?:Array,run?:Function,retry?:Function}} o
 */
function micBoxAskConfirm(o) {
  if (!micBoxIsOpen()) {
    if (o && o.run) o.run();
    return;
  }
  const orb = micEl('micOrb');
  orb.classList.remove('listening', 'thinking', 'loud');
  micEl('micTitle').textContent = o.title || 'Xác nhận lệnh';
  micEl('micHint').textContent = o.warn || (o.run ? 'Đúng thì bấm Xác nhận, sai thì bấm Nói lại.' : 'Hãy nói lại nhé.');

  const heard = micEl('micHeard');
  heard.hidden = !o.heard;
  heard.textContent = o.heard ? '🗣️ "' + o.heard + '"' : '';

  const cmd = micEl('micCmd');
  if (o.lines && o.lines.length) {
    cmd.hidden = false;
    cmd.innerHTML = o.lines
      .map((l) => '<div class="mic-row"><span>' + escapeHtml(l.k) + '</span><b>' + escapeHtml(l.v) + '</b></div>')
      .join('');
  } else {
    cmd.hidden = true;
    cmd.innerHTML = '';
  }

  micEl('micStop').hidden = true;
  micEl('micConfirm').hidden = !o.run;
  micEl('micRetry').hidden = false;
  micPendingAction = o.run || null;
  micRetryAction = o.retry || null;
}

/** Đo độ to của giọng nói để vòng tròn sáng lên theo. */
async function micLevelStart(stream) {
  micLevelStop();
  try {
    let own = false;
    if (!stream) {
      micLevelStream = await navigator.mediaDevices.getUserMedia({ audio: true });
      stream = micLevelStream;
      own = true;
    }
    const Ctx = window.AudioContext || window.webkitAudioContext;
    micLevelCtx = new Ctx();
    const src = micLevelCtx.createMediaStreamSource(stream);
    const an = micLevelCtx.createAnalyser();
    an.fftSize = 512;
    src.connect(an);
    const buf = new Uint8Array(an.fftSize);
    const tick = () => {
      an.getByteTimeDomainData(buf);
      let sum = 0;
      for (let i = 0; i < buf.length; i++) {
        const v = (buf[i] - 128) / 128;
        sum += v * v;
      }
      const lvl = Math.min(1, Math.sqrt(sum / buf.length) * 6);
      const orb = micEl('micOrb');
      if (orb) {
        orb.style.setProperty('--lvl', lvl.toFixed(3));
        orb.classList.toggle('loud', lvl > 0.1);
      }
      micLevelRaf = requestAnimationFrame(tick);
    };
    tick();
    if (own) dlog('MIC', 'Mở luồng đo mức âm riêng cho vòng tròn');
  } catch (e) {
    dlog('MIC', 'Không đo được mức âm: ' + e.message);
  }
}

function micLevelStop() {
  if (micLevelRaf) {
    cancelAnimationFrame(micLevelRaf);
    micLevelRaf = null;
  }
  if (micLevelCtx) {
    try { micLevelCtx.close(); } catch (e) { /* bỏ qua */ }
    micLevelCtx = null;
  }
  if (micLevelStream) {
    micLevelStream.getTracks().forEach((t) => t.stop());
    micLevelStream = null;
  }
  const orb = micEl('micOrb');
  if (orb) {
    orb.style.setProperty('--lvl', '0');
    orb.classList.remove('loud');
  }
}

/** Dựng nội dung xác nhận cho lệnh sửa ô, dùng chung cho cả mic thường và AI. */
function micBuildSetConfirm(heard, cmd, retry) {
  let colHeader = cmd.colName;
  let warn = '';
  let ok = true;
  try {
    const ws = workbook.Sheets[activeSheetName];
    const { headerRow } = ensureLatLongColumns(ws);
    const c = findColumnByName(ws, headerRow, cmd.colName);
    if (c === -1) {
      ok = false;
      warn = 'Không tìm thấy cột "' + cmd.colName + '" trong bảng. Hãy nói lại tên cột.';
    } else {
      colHeader = getColumnHeaderName(ws, c, headerRow);
    }
  } catch (e) {
    ok = false;
    warn = 'Chưa mở bảng nào để sửa.';
  }
  const value = ok ? normalizeVietnameseSpoken(cmd.value, colHeader) : cmd.value;
  return {
    heard: heard,
    title: ok ? 'Xác nhận lệnh sửa' : 'Không khớp cột',
    warn: warn || undefined,
    lines: [
      { k: 'Cột', v: colHeader },
      { k: 'Dòng', v: String(cmd.row) },
      { k: 'Nội dung mới', v: value }
    ],
    run: ok ? () => applyVoiceSetCommand(cmd) : null,
    retry: retry
  };
}

const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
let recognition = null;
let isListening = false;

if (SpeechRecognition) {
  recognition = new SpeechRecognition();
  recognition.lang = 'vi-VN';
  recognition.interimResults = false;
  recognition.maxAlternatives = 5;

  recognition.onstart = () => {
    isListening = true;
    const btn = document.getElementById('btnVoiceInput');
    btn.textContent = '🛑 Đang nghe...';
    btn.style.background = '#dc2626';
    btn.style.color = '#fff';
  };

  recognition.onresult = async (event) => {
    const res = event.results[0];
    const alts = [];
    for (let i = 0; i < res.length; i++) {
      const t = String(res[i].transcript || '').trim().replace(/\.$/, '');
      if (t && !alts.includes(t)) alts.push(t);
    }
    if (!alts.length) return;
    dlog('GIONG-NOI', `Nghe duoc ${alts.length} phuong an`, alts);
    micBoxThinking('Đang hiểu câu lệnh...');
    const sayAgain = () => startBrowserVoice();

    // 1. Ra lệnh thêm cột mới bằng giọng nói: "Thêm cột ..."
    for (const alt of alts) {
      if (alt.toLowerCase().startsWith('thêm cột ')) {
        const newCol = alt.slice(9).trim();
        if (newCol) {
          const colName = newCol.charAt(0).toUpperCase() + newCol.slice(1);
          micBoxAskConfirm({
            heard: alt,
            title: 'Thêm cột mới',
            lines: [{ k: 'Tên cột', v: colName }],
            run: () => addNewColumnToSheet(colName),
            retry: sayAgain
          });
          return;
        }
      }
    }

    // 2. Câu ra lệnh: duyệt mọi phương án, ưu tiên phương án khớp được cột có thật
    let best = null;
    let anySet = null;
    let unclear = null;
    for (const alt of alts) {
      const cmd = parseVoiceCommand(alt);
      if (cmd && cmd.type === 'set') {
        if (!anySet) anySet = { alt, cmd };
        if (voiceColumnExists(cmd.colName)) { best = { alt, cmd }; break; }
      } else if (cmd && cmd.type === 'unclear' && !unclear) {
        unclear = { alt, cmd };
      }
    }
    const chosen = best || anySet;
    if (chosen) {
      dlog('GIONG-NOI', best ? `Chon phuong an khop cot: "${chosen.alt}"` : `Khong phuong an nao khop cot, dung: "${chosen.alt}"`, chosen.cmd);
      micBoxAskConfirm(micBuildSetConfirm(chosen.alt, chosen.cmd, sayAgain));
      return;
    }
    if (unclear) {
      dlog('GIONG-NOI', 'Chua hieu lenh', unclear);
      micBoxAskConfirm({
        heard: unclear.alt,
        title: 'Chưa hiểu câu lệnh',
        warn: `${unclear.cmd.reason}. Mẫu: sửa <tên cột> dòng <số> là <nội dung>`,
        retry: sayAgain
      });
      return;
    }

    // 3. Không phải câu lệnh: điền thẳng vào ô đang chọn
    const spoken = alts[0];
    if (activeCellInfo) {
      const { r, c, el, colHeader } = activeCellInfo;
      const finalVal = normalizeVietnameseSpoken(spoken, colHeader);
      micBoxAskConfirm({
        heard: spoken,
        title: 'Điền vào ô đang chọn',
        lines: [{ k: 'Cột', v: colHeader }, { k: 'Nội dung', v: finalVal }],
        run: () => {
          el.innerText = finalVal;
          onCellEdit(el, r, c);
          renderChipsForHeader(colHeader, finalVal);
          showToast(`🎙️ ${colHeader}: "${finalVal}"`);
        },
        retry: sayAgain
      });
    } else {
      micBoxAskConfirm({
        heard: spoken,
        title: 'Chưa chọn ô nào',
        warn: 'Hãy đóng hộp này, chạm 1 ô trên bảng rồi nói lại.',
        retry: sayAgain
      });
    }
  };

  recognition.onerror = (e) => {
    dlog('MIC', `Lỗi: ${e.error}`);
    if (micBoxIsOpen() && e.error !== 'aborted') {
      const msg = e.error === 'network'
        ? 'Mất mạng và máy chưa tải gói giọng nói Offline.'
        : (e.error === 'no-speech' ? 'Không nghe thấy gì, hãy nói gần mic hơn.' : `Lỗi mic: ${e.error}`);
      micBoxAskConfirm({ title: 'Không nghe được', warn: msg, retry: () => startBrowserVoice() });
      if (e.error !== 'not-allowed' && e.error !== 'service-not-allowed') return;
      micBoxClose();
    }
    if (e.error === 'network') {
      showToast('Mất mạng & máy chưa tải gói giọng nói Offline!');
    } else if (e.error === 'not-allowed' || e.error === 'service-not-allowed') {
      micDenied = true;
      showMicHelp();
    } else if (e.error === 'no-speech') {
      showToast('Không nghe thấy gì, bạn nói lại gần mic hơn nhé');
    } else if (e.error !== 'aborted') {
      showToast(`Lỗi mic: ${e.error}`);
    }
  };

  recognition.onend = () => {
    isListening = false;
    // Vong tron van dang "listening" nghia la khong co ket qua nao ve -> dong hop
    const orb = micEl('micOrb');
    if (micBoxIsOpen() && orb && orb.classList.contains('listening')) micBoxClose();
    const btn = document.getElementById('btnVoiceInput');
    btn.style.background = '#fee2e2';
    btn.style.color = '#b91c1c';
    refreshVoiceButton();
  };
}

/** Nhận giọng nói cần gửi âm thanh lên máy chủ, mất mạng là không dùng được */
function refreshVoiceButton() {
  const btn = document.getElementById('btnVoiceInput');
  if (!btn || isListening) return;
  const offline = !navigator.onLine;
  btn.disabled = offline || !recognition;
  btn.style.opacity = btn.disabled ? '0.45' : '1';
  btn.title = offline
    ? 'Mất mạng: chức năng nói cần Internet, hãy gõ tay'
    : 'Nhập nội dung ô đang chọn bằng giọng nói';
  btn.textContent = offline ? '🎙️ Nói (mất mạng)' : '🎙️ Nói';
}

window.addEventListener('online', refreshVoiceButton);
window.addEventListener('offline', refreshVoiceButton);
refreshVoiceButton();

let micDenied = false;

function showMicHelp() {
  alert(
    'Trình duyệt đang CHẶN micro của trang này.\n\n' +
    'Cách mở lại trên điện thoại Android:\n' +
    '1. Bấm biểu tượng ổ khóa 🔒 bên trái địa chỉ web (nếu mở từ icon ngoài màn hình chính thì bấm dấu ba chấm, chọn Thông tin trang).\n' +
    '2. Chọn Quyền, bật Micro.\n' +
    '3. Tải lại trang rồi bấm Nói lại.\n\n' +
    'Nếu vẫn chặn: vào Cài đặt điện thoại > Ứng dụng > Chrome > Quyền > Micro, chọn Cho phép.'
  );
}

/** Xin quyền micro rõ ràng trước, để Android hiện hộp thoại thay vì chặn thẳng */
async function ensureMicPermission() {
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) return true;

  // Đã được cấp quyền từ trước thì đi thẳng, không hỏi lại
  try {
    if (navigator.permissions && navigator.permissions.query) {
      const st = await navigator.permissions.query({ name: 'microphone' });
      dlog('MIC', `Trạng thái quyền: ${st.state}`);
      if (st.state === 'granted') {
        micDenied = false;
        return true;
      }
      if (st.state === 'denied') {
        micDenied = true;
        showMicHelp();
        return false;
      }
    }
  } catch (e) {
    dlog('MIC', 'Trình duyệt không đọc được trạng thái quyền, xin trực tiếp');
  }

  try {
    const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
    stream.getTracks().forEach((t) => t.stop());
    micDenied = false;
    dlog('MIC', 'Đã có quyền micro');
    return true;
  } catch (e) {
    micDenied = true;
    dlog('MIC', `Bị từ chối quyền: ${e.name} - ${e.message}`);
    showMicHelp();
    return false;
  }
}

async function startBrowserVoice() {
  if (!recognition) return alert('Trình duyệt không hỗ trợ giọng nói!');
  if (!navigator.onLine) return showToast('Mất mạng: chức năng Nói cần Internet, hãy gõ tay.');
  if (isListening) {
    try { recognition.stop(); } catch (e) { /* bỏ qua */ }
    return;
  }

  const ok = await ensureMicPermission();
  if (!ok) return;

  micBoxOpen('browser');
  micLevelStart(null);
  try {
    recognition.start();
  } catch (e) {
    dlog('MIC', `Không khởi động được: ${e.message}`);
    micBoxClose();
    showToast('Không bật được mic, thử tải lại trang');
  }
}

document.getElementById('btnVoiceInput').addEventListener('click', startBrowserVoice);

// Ba nut cua hop mic tron
if (micEl('micOverlay')) {
micEl('micStop').addEventListener('click', async () => {
  const mode = micEl('micOverlay').dataset.mode;
  if (mode === 'ai') await stopAiRecording();
  else if (recognition) { try { recognition.stop(); } catch (e) { /* bỏ qua */ } }
});

micEl('micConfirm').addEventListener('click', async () => {
  const run = micPendingAction;
  micBoxClose();
  if (run) await run();
});

micEl('micRetry').addEventListener('click', async () => {
  const again = micRetryAction;
  micBoxClose();
  if (again) await again();
});

micEl('micCancel').addEventListener('click', async () => {
  const mode = micEl('micOverlay').dataset.mode;
  if (mode === 'ai') {
    // Hủy = dọn sạch: dừng ghi, hủy cuộc gọi đang treo, trả nút về bình thường.
    if (aiRecorder) aiCancelled = true;
    aiHardReset('người dùng bấm Hủy');
  } else if (isListening && recognition) {
    try { recognition.abort(); } catch (e) { /* bỏ qua */ }
  }
  micBoxClose();
  showToast('Đã hủy, không sửa gì cả');
});
}


/** ============================================================================
 * 7b. NHẬN DẠNG GIỌNG NÓI BẰNG AI (Gemini) - chính xác hơn mic của trình duyệt
 *  - Khóa API do người dùng tự dán, chỉ nằm trong máy họ (localStorage),
 *    KHÔNG nằm trong mã nguồn công khai.
 *  - Ghi âm -> chuyển sang WAV 16kHz -> gửi kèm danh sách cột thật
 *    -> AI trả về JSON {nguyen_van, lenh:{cot, dong, gia_tri}}.
 * ============================================================================ */
const AI_CFG_STORE = 'gps_ai_cfg';
const AI_KEY_STORE = 'gps_ai_key';
const AI_PROVIDERS = {
  worker: {
    label: 'Cổng riêng Cloudflare', base: '', model: 'gemini-3-flash-preview',
    keyLabel: 'Mật khẩu chung', keyHint: 'mật khẩu do người quản lý phát',
    note: 'Khóa API thật nằm trong cổng Cloudflare, không nằm trong máy này. Mỗi người chỉ cần mật khẩu chung.'
  },
  shopaikey: { label: 'ShopAIKey (khóa sk-...)', base: 'https://api.shopaikey.com', model: 'gemini-3-flash-preview' },
  google: { label: 'Google trực tiếp (AI Studio)', base: 'https://generativelanguage.googleapis.com', model: 'gemini-3-flash-preview' },
  custom: { label: 'Khác (tự nhập địa chỉ)', base: '', model: 'gemini-3-flash-preview' }
};
let aiRecorder = null;
let aiChunks = [];
let aiStream = null;
let aiBusy = false;
let aiCancelled = false;
let aiAutoStopTimer = null;  // hẹn giờ tự dừng: PHẢI xóa, nếu không nó giết lần ghi sau
let aiAbort = null;          // để hủy cuộc gọi AI đang treo
let aiStartedAt = 0;

function getAiCfg() {
  let cfg = null;
  try { cfg = JSON.parse(localStorage.getItem(AI_CFG_STORE) || 'null'); } catch (e) { cfg = null; }
  if (!cfg || typeof cfg !== 'object') cfg = {};
  // Tương thích bản v8 cũ: chỉ lưu mỗi khóa Google
  if (!cfg.key) {
    try {
      const old = localStorage.getItem(AI_KEY_STORE);
      if (old) { cfg = { provider: 'google', base: AI_PROVIDERS.google.base, model: AI_PROVIDERS.google.model, key: old }; }
    } catch (e) { /* bỏ qua */ }
  }
  const prov = AI_PROVIDERS[cfg.provider] ? cfg.provider : 'shopaikey';
  return {
    provider: prov,
    base: String(cfg.base || AI_PROVIDERS[prov].base || '').replace(/\/+$/, ''),
    model: String(cfg.model || AI_PROVIDERS[prov].model),
    key: String(cfg.key || '')
  };
}

function saveAiCfg(cfg) {
  try {
    localStorage.setItem(AI_CFG_STORE, JSON.stringify(cfg));
    localStorage.removeItem(AI_KEY_STORE);
  } catch (e) {
    showToast('Trình duyệt không cho lưu cấu hình');
    return false;
  }
  return true;
}

function getAiKey() { return getAiCfg().key; }

/** Địa chỉ gọi Gemini, dùng chung cho Google lẫn các cổng trung gian kiểu ShopAIKey */
function aiEndpoint(cfg) {
  return `${cfg.base}/v1beta/models/${encodeURIComponent(cfg.model)}:generateContent?key=${encodeURIComponent(cfg.key)}`;
}

function openAiSetup() {
  const cfg = getAiCfg();
  const box = document.getElementById('aiSetup');
  if (!box) return;
  document.getElementById('aiProvider').value = cfg.provider;
  document.getElementById('aiBase').value = cfg.base;
  document.getElementById('aiModel').value = cfg.model;
  document.getElementById('aiKey').value = cfg.key;
  document.getElementById('aiTestResult').textContent = '';
  applyAiProviderLabels(cfg.provider);
  box.hidden = false;
}

function closeAiSetup() {
  const box = document.getElementById('aiSetup');
  if (box) box.hidden = true;
}

function onAiProviderChange() {
  const p = document.getElementById('aiProvider').value;
  const preset = AI_PROVIDERS[p];
  if (!preset) return;
  if (p !== 'custom' && p !== 'worker') {
    document.getElementById('aiBase').value = preset.base;
  }
  if (!document.getElementById('aiModel').value.trim()) document.getElementById('aiModel').value = preset.model;
  applyAiProviderLabels(p);
}

/** Đổi nhãn ô khóa: cổng Cloudflare thì đó là mật khẩu chung, không phải khóa API */
function applyAiProviderLabels(p) {
  const preset = AI_PROVIDERS[p] || {};
  const lbl = document.getElementById('aiKeyLabel');
  const inp = document.getElementById('aiKey');
  const note = document.getElementById('aiNote');
  const baseInp = document.getElementById('aiBase');
  if (lbl) lbl.textContent = preset.keyLabel || 'Khóa API';
  if (inp) inp.placeholder = preset.keyHint || 'sk-... hoặc AIza...';
  if (note) {
    note.textContent = preset.note
      || 'Khóa chỉ nằm trong máy này. App gửi đoạn ghi âm thẳng tới máy chủ trên, không qua đâu khác.';
  }
  if (baseInp) {
    baseInp.placeholder = p === 'worker'
      ? 'https://gps-survey-ai.<tên>.workers.dev'
      : 'https://api.shopaikey.com';
  }
}

function readAiForm() {
  return {
    provider: document.getElementById('aiProvider').value,
    base: document.getElementById('aiBase').value.trim().replace(/\/+$/, ''),
    model: document.getElementById('aiModel').value.trim() || 'gemini-3-flash-preview',
    key: document.getElementById('aiKey').value.trim()
  };
}

function saveAiSetup() {
  const cfg = readAiForm();
  if (!cfg.base) return showToast('Thiếu địa chỉ máy chủ');
  if (!saveAiCfg(cfg)) return;
  dlog('AI', 'Đã lưu cấu hình AI', { provider: cfg.provider, base: cfg.base, model: cfg.model, keyLen: cfg.key.length });
  showToast(cfg.key ? 'Đã lưu cấu hình AI' : 'Đã lưu, nhưng chưa có khóa');
  refreshAiButton();
  closeAiSetup();
}

function clearAiKey() {
  try { localStorage.removeItem(AI_CFG_STORE); localStorage.removeItem(AI_KEY_STORE); } catch (e) { /* bỏ qua */ }
  dlog('AI', 'Đã xóa khóa AI');
  showToast('Đã xóa khóa AI');
  refreshAiButton();
  closeAiSetup();
}

/** Gọi thử 1 câu chữ để biết khóa, model và đường mạng có thông không */
async function testAiKey() {
  const cfg = readAiForm();
  const out = document.getElementById('aiTestResult');
  if (!cfg.key) { out.textContent = '⚠️ Chưa dán khóa'; return; }
  if (!cfg.base) { out.textContent = '⚠️ Chưa có địa chỉ máy chủ'; return; }
  out.textContent = '⏳ Đang gọi thử...';
  try {
    const res = await fetch(aiEndpoint(cfg), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ contents: [{ parts: [{ text: 'Trả lời đúng hai chữ: OK NHE' }] }] })
    });
    const txt = await res.text();
    dlog('AI', `Kiểm tra khóa: HTTP ${res.status}`, txt.slice(0, 300));
    if (!res.ok) { out.textContent = `❌ Lỗi ${res.status}: ${txt.slice(0, 160)}`; return; }
    let reply = '';
    try {
      const j = JSON.parse(txt);
      reply = j.candidates[0].content.parts[0].text.trim();
    } catch (e) { reply = txt.slice(0, 80); }
    out.textContent = `✅ Khóa chạy được. AI trả lời: "${reply}"`;
  } catch (e) {
    dlog('AI', `Kiểm tra khóa lỗi: ${e.message}`);
    out.textContent = `❌ Không gọi được: ${e.message} (có thể do chặn CORS hoặc mất mạng)`;
  }
}

function refreshAiButton() {
  const btn = document.getElementById('btnAiVoice');
  if (!btn) return;
  if (aiBusy) return;
  const offline = !navigator.onLine;
  const hasKey = !!getAiKey();
  btn.disabled = offline;
  btn.style.opacity = offline ? '0.45' : '1';
  btn.textContent = aiRecorder ? '🛑 Dừng (AI)' : (hasKey ? '🤖 Nói AI' : '🔑 Bật AI');
  if (!aiRecorder) { btn.style.background = ''; btn.style.color = ''; }
  btn.title = offline
    ? 'Mất mạng: nhận dạng bằng AI cần Internet'
    : (hasKey ? 'Nói bằng AI (chính xác hơn, biết tên cột trong bảng)' : 'Dán khóa Gemini để bật nhận dạng bằng AI');
}

window.addEventListener('online', refreshAiButton);
window.addEventListener('offline', refreshAiButton);

/** Lấy danh sách tên cột thật của sheet đang mở, để mách cho AI */
function currentHeaderList() {
  try {
    const ws = workbook.Sheets[activeSheetName];
    const { headerRow } = ensureLatLongColumns(ws);
    const range = XLSX.utils.decode_range(ws['!ref']);
    const names = [];
    for (let k = range.s.c; k <= range.e.c; k++) {
      const hc = ws[XLSX.utils.encode_cell({ r: headerRow, c: k })];
      if (hc && hc.v != null && String(hc.v).trim()) names.push(String(hc.v).trim());
    }
    return { names, firstDataRow: headerRow + 2, lastRow: range.e.r + 1 };
  } catch (e) {
    return { names: [], firstDataRow: 2, lastRow: 2 };
  }
}

/** Blob ghi âm -> WAV 16kHz mono (định dạng nào Gemini cũng đọc được) */
async function blobToWav16k(blob) {
  const buf = await blob.arrayBuffer();
  const Ctx = window.AudioContext || window.webkitAudioContext;
  const ctx = new Ctx();
  const decoded = await ctx.decodeAudioData(buf);
  const srcRate = decoded.sampleRate;
  const chans = [];
  for (let c = 0; c < decoded.numberOfChannels; c++) chans.push(decoded.getChannelData(c));
  const mono = new Float32Array(decoded.length);
  for (let i = 0; i < decoded.length; i++) {
    let sum = 0;
    for (let c = 0; c < chans.length; c++) sum += chans[c][i];
    mono[i] = sum / chans.length;
  }
  ctx.close();

  const outRate = 16000;
  const ratio = srcRate / outRate;
  const outLen = Math.floor(mono.length / ratio);
  const pcm = new Int16Array(outLen);
  for (let i = 0; i < outLen; i++) {
    const pos = i * ratio;
    const i0 = Math.floor(pos);
    const i1 = Math.min(i0 + 1, mono.length - 1);
    const v = mono[i0] + (mono[i1] - mono[i0]) * (pos - i0);
    pcm[i] = Math.max(-1, Math.min(1, v)) * 0x7fff;
  }

  const bytes = new Uint8Array(44 + pcm.length * 2);
  const dv = new DataView(bytes.buffer);
  const wstr = (off, str) => { for (let i = 0; i < str.length; i++) dv.setUint8(off + i, str.charCodeAt(i)); };
  wstr(0, 'RIFF'); dv.setUint32(4, 36 + pcm.length * 2, true); wstr(8, 'WAVE');
  wstr(12, 'fmt '); dv.setUint32(16, 16, true); dv.setUint16(20, 1, true); dv.setUint16(22, 1, true);
  dv.setUint32(24, outRate, true); dv.setUint32(28, outRate * 2, true);
  dv.setUint16(32, 2, true); dv.setUint16(34, 16, true);
  wstr(36, 'data'); dv.setUint32(40, pcm.length * 2, true);
  for (let i = 0; i < pcm.length; i++) dv.setInt16(44 + i * 2, pcm[i], true);

  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return { base64: btoa(bin), seconds: outLen / outRate };
}

async function askAiToTranscribe(base64) {
  const cfg = getAiCfg();
  const { names, firstDataRow, lastRow } = currentHeaderList();
  const prompt =
    'Bạn là bộ nhận lệnh của một app nhập liệu khảo sát ngoài trời bằng tiếng Việt. ' +
    'Hãy nghe đoạn ghi âm và trả về DUY NHẤT một JSON.\n' +
    'Các cột có thật trong bảng: ' + JSON.stringify(names) + '\n' +
    'Bảng có dữ liệu từ dòng ' + firstDataRow + ' đến dòng ' + lastRow + '.\n' +
    'Quy tắc:\n' +
    '- "nguyen_van": chép đúng lời nói, có dấu tiếng Việt.\n' +
    '- Nếu người nói ra lệnh sửa ô (ví dụ "sửa địa chỉ lắp đặt dòng 3 là 119 Hào Khê", "dòng 5 ghi chú là cột gãy"), ' +
    'trả về "lenh": {"cot": <tên cột chép y hệt một phần tử trong danh sách trên>, "dong": <số nguyên>, "gia_tri": <nội dung cần điền>}.\n' +
    '- Nếu chỉ đọc nội dung, không ra lệnh, thì "lenh": null.\n' +
    '- Tên riêng, địa danh Việt Nam viết hoa đúng chính tả. Số nhà, số liệu viết bằng chữ số.\n' +
    '- Chỉ chép lời nói MỘT LẦN, không lặp lại câu, không bịa thêm chữ.\n' +
    '- Không thêm lời giải thích nào ngoài JSON.';

  const body = (jsonMode) => JSON.stringify({
    contents: [{ parts: [{ text: prompt }, { inlineData: { mimeType: 'audio/wav', data: base64 } }] }],
    generationConfig: jsonMode
      ? { temperature: 0, maxOutputTokens: 512, responseMimeType: 'application/json' }
      : { temperature: 0, maxOutputTokens: 512 }
  });

  aiAbort = new AbortController();
  const killer = setTimeout(() => { if (aiAbort) aiAbort.abort(); }, 45000);
  let res;
  try {
    res = await fetch(aiEndpoint(cfg), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: body(true),
      signal: aiAbort.signal
    });
    // Vài cổng trung gian không nhận responseMimeType -> thử lại kiểu thường
    if (res.status === 400) {
      dlog('AI', 'Máy chủ từ chối chế độ JSON, thử lại kiểu thường');
      res = await fetch(aiEndpoint(cfg), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: body(false),
        signal: aiAbort.signal
      });
    }
  } finally {
    clearTimeout(killer);
  }
  if (!res.ok) {
    const txt = await res.text();
    throw new Error(`AI trả lỗi ${res.status}: ${txt.slice(0, 200)}`);
  }
  const data = await res.json();
  const raw = data && data.candidates && data.candidates[0] && data.candidates[0].content
    && data.candidates[0].content.parts && data.candidates[0].content.parts[0]
    ? data.candidates[0].content.parts[0].text : '';
  dlog('AI', 'AI trả về', raw);
  return parseAiJson(raw);
}

/** Bóc JSON ra khỏi câu trả lời, chịu được cả khi AI kèm lời giải thích hoặc ```json. */
function parseAiJson(raw) {
  let t = String(raw || '').trim();
  t = t.replace(/^```[a-z]*\s*/i, '').replace(/```\s*$/, '').trim();
  try { return JSON.parse(t); } catch (e) { /* thử cách khác */ }
  const i = t.indexOf('{');
  const j = t.lastIndexOf('}');
  if (i >= 0 && j > i) {
    try { return JSON.parse(t.slice(i, j + 1)); } catch (e) { /* thử cách khác */ }
  }
  if (!t) throw new Error('AI không trả về gì (có thể đoạn ghi âm không có tiếng).');
  dlog('AI', 'Không bóc được JSON, coi cả câu là lời nói', t.slice(0, 200));
  return { nguyen_van: t.slice(0, 300), lenh: null };
}

function confirmAiResult(out) {
  const spoken = String((out && out.nguyen_van) || '').trim();
  const lenh = out && out.lenh;
  const sayAgain = () => aiRetryVoice();

  if (lenh && lenh.cot && lenh.dong) {
    const cmd = {
      type: 'set',
      colName: String(lenh.cot).trim(),
      row: parseInt(lenh.dong, 10),
      value: String(lenh.gia_tri == null ? '' : lenh.gia_tri).trim()
    };
    dlog('AI', 'AI hiểu thành lệnh', cmd);
    if (cmd.row && cmd.value) {
      micBoxAskConfirm(micBuildSetConfirm(spoken || '(AI nghe được lệnh)', cmd, sayAgain));
      return;
    }
  }

  if (!spoken) {
    micBoxAskConfirm({ title: 'AI không nghe được gì', warn: 'Hãy nói lại gần mic hơn.', retry: sayAgain });
    return;
  }
  if (activeCellInfo) {
    const { r, c, el, colHeader } = activeCellInfo;
    const finalVal = normalizeVietnameseSpoken(spoken, colHeader);
    micBoxAskConfirm({
      heard: spoken,
      title: 'Điền vào ô đang chọn',
      lines: [{ k: 'Cột', v: colHeader }, { k: 'Nội dung', v: finalVal }],
      run: () => {
        el.innerText = finalVal;
        onCellEdit(el, r, c);
        renderChipsForHeader(colHeader, finalVal);
        showToast(`🤖 ${colHeader}: "${finalVal}"`);
      },
      retry: sayAgain
    });
  } else {
    micBoxAskConfirm({
      heard: spoken,
      title: 'Chưa chọn ô nào',
      warn: 'Hãy đóng hộp này, chạm 1 ô trên bảng rồi nói lại.',
      retry: sayAgain
    });
  }
}

async function stopAiRecording() {
  if (aiAutoStopTimer) { clearTimeout(aiAutoStopTimer); aiAutoStopTimer = null; }
  if (!aiRecorder) return;
  const rec = aiRecorder;
  aiRecorder = null;
  try { rec.stop(); } catch (e) { dlog('AI', `Không dừng được máy ghi: ${e.message}`); }
}

/** Đưa toàn bộ phần Nói AI về trạng thái sạch: dùng khi Hủy, khi lỗi, khi treo. */
function aiHardReset(why) {
  dlog('AI', `Dọn trạng thái AI (${why || 'không rõ'})`);
  if (aiAutoStopTimer) { clearTimeout(aiAutoStopTimer); aiAutoStopTimer = null; }
  if (aiAbort) { try { aiAbort.abort(); } catch (e) { /* bỏ qua */ } aiAbort = null; }
  if (aiRecorder) { try { aiRecorder.stop(); } catch (e) { /* bỏ qua */ } aiRecorder = null; }
  if (aiStream) { try { aiStream.getTracks().forEach((t) => t.stop()); } catch (e) { /* bỏ qua */ } aiStream = null; }
  aiChunks = [];
  aiCancelled = false;
  aiBusy = false;
  micLevelStop();
  const btn = document.getElementById('btnAiVoice');
  if (btn) { btn.disabled = false; btn.style.background = ''; btn.style.color = ''; }
  refreshAiButton();
}

async function startAiRecording() {
  const btn = document.getElementById('btnAiVoice');
  if (!navigator.mediaDevices || !window.MediaRecorder) {
    return alert('Trình duyệt này không ghi âm được, hãy dùng Chrome bản mới.');
  }
  const ok = await ensureMicPermission();
  if (!ok) return;

  // Dọn tàn dư của lần trước (cờ Hủy còn sót, hẹn giờ cũ, luồng mic cũ)
  if (aiAutoStopTimer) { clearTimeout(aiAutoStopTimer); aiAutoStopTimer = null; }
  if (aiAbort) { try { aiAbort.abort(); } catch (e) { /* bỏ qua */ } aiAbort = null; }
  if (aiStream) { try { aiStream.getTracks().forEach((t) => t.stop()); } catch (e) { /* bỏ qua */ } aiStream = null; }
  aiCancelled = false;
  aiChunks = [];

  try {
    aiStream = await navigator.mediaDevices.getUserMedia({ audio: true });
  } catch (e) {
    dlog('AI', `Không mở được mic: ${e.name}`);
    showMicHelp();
    return;
  }

  let mime = '';
  for (const m of ['audio/webm;codecs=opus', 'audio/webm', 'audio/mp4', 'audio/ogg;codecs=opus']) {
    if (window.MediaRecorder.isTypeSupported && window.MediaRecorder.isTypeSupported(m)) { mime = m; break; }
  }
  aiChunks = [];
  aiRecorder = mime ? new MediaRecorder(aiStream, { mimeType: mime }) : new MediaRecorder(aiStream);
  dlog('AI', `Bắt đầu ghi âm (${mime || 'mặc định'})`);

  aiRecorder.ondataavailable = (ev) => { if (ev.data && ev.data.size) aiChunks.push(ev.data); };

  aiRecorder.onstop = async () => {
    if (aiStream) { aiStream.getTracks().forEach((t) => t.stop()); aiStream = null; }
    if (aiCancelled) {
      aiCancelled = false;
      dlog('AI', 'Người dùng bấm Hủy, bỏ đoạn ghi âm');
      refreshAiButton();
      return;
    }
    aiBusy = true;
    micBoxThinking('🤖 AI đang nghe...');
    if (btn) { btn.disabled = true; btn.textContent = '⏳ AI đang nghe...'; }
    try {
      const blob = new Blob(aiChunks, { type: aiChunks[0] ? aiChunks[0].type : 'audio/webm' });
      dlog('AI', `Ghi xong ${Math.round(blob.size / 1024)} KB`);
      if (blob.size < 2000) throw new Error('Đoạn ghi âm quá ngắn');
      const { base64, seconds } = await blobToWav16k(blob);
      dlog('AI', `Đã nén thành WAV ${seconds.toFixed(1)} giây, gửi lên AI`);
      micBoxThinking('🤖 Đang gửi lên AI...');
      const out = await askAiToTranscribe(base64);
      confirmAiResult(out);
    } catch (e) {
      dlog('AI', `Lỗi: ${e.message}`);
      const msg = aiFriendlyError(e);
      if (micBoxIsOpen()) {
        micBoxAskConfirm({ title: 'AI gặp lỗi', warn: msg, retry: () => aiRetryVoice() });
      } else {
        showToast(`AI lỗi: ${msg}`);
      }
    } finally {
      aiAbort = null;
      aiBusy = false;
      if (btn) { btn.disabled = false; btn.style.background = ''; btn.style.color = ''; }
      refreshAiButton();
    }
  };

  const thisRec = aiRecorder;
  aiRecorder.start();
  aiStartedAt = Date.now();
  micBoxOpen('ai');
  micLevelStart(aiStream);
  if (btn) {
    btn.textContent = '🛑 Dừng (AI)';
    btn.style.background = '#dc2626';
    btn.style.color = '#fff';
  }
  // Tự dừng sau 20 giây phòng khi quên bấm.
  // Chỉ dừng ĐÚNG lần ghi này, không giết lần ghi sau (lỗi cũ của bản v12).
  aiAutoStopTimer = setTimeout(() => {
    aiAutoStopTimer = null;
    if (aiRecorder && aiRecorder === thisRec) {
      dlog('AI', 'Quá 20 giây, tự dừng ghi âm');
      stopAiRecording();
    }
  }, 20000);
}

/** Bấm Nói lại: dọn sạch rồi mới ghi, tránh chồng lần ghi cũ lên lần mới. */
async function aiRetryVoice() {
  aiHardReset('bấm Nói lại');
  await new Promise((r) => setTimeout(r, 250));
  await startAiVoice();
}

/** Đổi lỗi kỹ thuật thành câu người dùng hiểu được. */
function aiFriendlyError(e) {
  const m = String((e && e.message) || e || '');
  if (/aborted|AbortError|Quá hạn/i.test(m)) return 'AI trả lời quá lâu (mạng yếu). Hãy thử lại hoặc gõ tay.';
  if (/\b401\b/.test(m)) return 'Mật khẩu chung hoặc khóa API sai. Giữ lâu nút AI để sửa lại.';
  if (/\b403\b/.test(m)) return 'Khóa API bị từ chối (hết hạn hoặc không có quyền).';
  if (/\b404\b/.test(m)) return 'Không tìm thấy model. Giữ lâu nút AI, đổi ô Model.';
  if (/\b429\b/.test(m)) return 'Gọi quá nhiều, hãy chờ vài giây rồi thử lại.';
  if (/quá ngắn/i.test(m)) return 'Đoạn ghi âm quá ngắn, hãy nói dài hơn 1 giây.';
  if (/Failed to fetch|NetworkError/i.test(m)) return 'Không gọi được máy chủ AI (mất mạng hoặc cổng chặn).';
  return m;
}

async function startAiVoice() {
  if (aiBusy) {
    // Treo quá 60 giây thì cho phép bấm để thoát, không để nút kẹt mãi.
    if (Date.now() - aiStartedAt > 60000) {
      aiHardReset('kẹt quá lâu, tự thoát');
      showToast('Đã thoát trạng thái kẹt, bấm lại để nói.');
    } else {
      showToast('AI đang xử lý, chờ một chút hoặc bấm Hủy.');
    }
    return;
  }
  if (!navigator.onLine) return showToast('Mất mạng: nhận dạng bằng AI cần Internet.');
  if (!getAiKey()) return openAiSetup();
  const btn = document.getElementById('btnAiVoice');
  if (aiRecorder) {
    await stopAiRecording();
    if (btn) { btn.style.background = ''; btn.style.color = ''; }
    return;
  }
  await startAiRecording();
}

const btnAiVoiceEl = document.getElementById('btnAiVoice');
if (btnAiVoiceEl) {
  btnAiVoiceEl.addEventListener('click', startAiVoice);
  // Giữ lâu để đổi hoặc xóa khóa API
  let aiHoldTimer = null;
  const holdStart = () => { aiHoldTimer = setTimeout(() => { aiHoldTimer = null; openAiSetup(); }, 700); };
  const holdEnd = () => { if (aiHoldTimer) { clearTimeout(aiHoldTimer); aiHoldTimer = null; } };
  btnAiVoiceEl.addEventListener('touchstart', holdStart, { passive: true });
  btnAiVoiceEl.addEventListener('touchend', holdEnd);
  btnAiVoiceEl.addEventListener('contextmenu', (ev) => { ev.preventDefault(); openAiSetup(); });
  refreshAiButton();
}
/** ============================================================================
 * 8. XUẤT EXCEL (.XLSX) NGUYÊN BẢN & TẢI ẢNH ĐÓNG DẤU (.ZIP)
 * ============================================================================ */
document.getElementById('btnExportExcel').addEventListener('click', () => {
  if (!workbook) return;
  const outName = fileName.replace(/\.(xls|xlsx)$/i, '') + '_DaCapNhat.xlsx';
  XLSX.writeFile(workbook, outName);
  showToast(`Đã xuất file ${outName}`);
});

function stampImageBlob(rawBlob, infoLines) {
  return new Promise((resolve) => {
    const img = new Image();
    const url = URL.createObjectURL(rawBlob);
    img.onload = () => {
      const canvas = document.getElementById('stampCanvas');
      const maxW = 1600;
      const scale = img.width > maxW ? maxW / img.width : 1;
      canvas.width = img.width * scale;
      canvas.height = img.height * scale;

      const ctx = canvas.getContext('2d');
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

      const fontSize = Math.max(22, Math.round(canvas.width * 0.024));
      const lineH = fontSize * 1.35;
      const pad = fontSize * 0.75;
      const boxH = infoLines.length * lineH + pad * 2;

      ctx.fillStyle = 'rgba(0, 0, 0, 0.6)';
      ctx.fillRect(0, canvas.height - boxH, canvas.width, boxH);

      ctx.fillStyle = '#ffffff';
      ctx.font = `bold ${fontSize}px sans-serif`;
      infoLines.forEach((line, i) => {
        ctx.fillText(line, pad, canvas.height - boxH + pad + lineH * (i + 0.8));
      });

      canvas.toBlob((blob) => {
        URL.revokeObjectURL(url);
        resolve(blob);
      }, 'image/jpeg', 0.88);
    };
    img.src = url;
  });
}

document.getElementById('btnExportZip').addEventListener('click', async () => {
  const photos = await dbGetAll('photos');
  if (!photos.length) return alert('Chưa có ảnh nào được chụp!');

  const btn = document.getElementById('btnExportZip');
  btn.disabled = true;
  btn.textContent = '⏳ Đang nén ảnh...';

  try {
    const zip = new JSZip();
    for (const p of photos) {
      const ws = workbook.Sheets[p.sheet];
      if (!ws) continue;
      const { latCol, longCol, headerRow } = ensureLatLongColumns(ws);
      const { accCol, timeCol } = ensureMetaColumns(ws, headerRow);
      const range = XLSX.utils.decode_range(ws['!ref']);

      const rowTexts = [];
      for (let c = 0; c <= range.e.c; c++) {
        if (c === latCol || c === longCol || c === accCol || c === timeCol) continue;
        const cell = ws[XLSX.utils.encode_cell({ r: p.row, c })];
        if (cell && String(cell.v ?? '').trim() !== '') {
          rowTexts.push(String(cell.v).trim());
        }
      }

      const latCell = ws[XLSX.utils.encode_cell({ r: p.row, c: latCol })];
      const longCell = ws[XLSX.utils.encode_cell({ r: p.row, c: longCol })];
      const latStr = latCell ? (latCell.w || latCell.v) : 'Chưa có';
      const longStr = longCell ? (longCell.w || longCell.v) : 'Chưa có';

      const accCell = ws[XLSX.utils.encode_cell({ r: p.row, c: accCol })];
      const accVal = p.acc != null ? p.acc : (accCell ? accCell.v : null);
      const accStr = accVal != null ? `±${accVal}m` : 'không rõ';

      const lines = [
        `[${p.sheet}] ${rowTexts.slice(0, 3).join(' - ') || 'Dòng ' + (p.row + 1)}`,
        `Lat: ${latStr} | Long: ${longStr}`,
        `Sai số: ${accStr} | ${p.time}`
      ];

      const stamped = await stampImageBlob(p.blob, lines);
      const safeLabel = (rowTexts[0] || `Dong_${p.row + 1}`).replace(/[^a-zA-Z0-9\u00C0-\u1EF9_-]/g, '_').slice(0, 25);
      zip.file(`${p.sheet}_${safeLabel}.jpg`, stamped);
    }

    const content = await zip.generateAsync({ type: 'blob' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(content);
    a.download = `Anh_KhaoSat_${new Date().toISOString().slice(0, 10)}.zip`;
    a.click();
    showToast('Đã xuất xong file ảnh .zip!');
  } finally {
    btn.disabled = false;
    btn.textContent = '🗜️ Tải ảnh (.zip)';
  }
});

document.getElementById('btnResetSession').addEventListener('click', async () => {
  if (!confirm('Xóa dữ liệu hiện tại để quay về mẫu Biểu 6 trống?')) return;
  pushUndo('làm mới về mẫu trống', { photos: await dbGetAll('photos') });
  await dbClearPhotos();
  workbook = createDefaultWorkbook();
  activeSheetName = 'Bieu_6';
  fileName = 'Mau_Bieu_6.xlsx';
  selectedRowIdx = null;
  await persistWorkbook();
  await renderApp();
});

/** Ctrl+Z / Cmd+Z: hoàn tác, trừ khi đang gõ trong ô bảng (ô có undo riêng của trình duyệt) */
document.addEventListener('keydown', (e) => {
  if (!(e.ctrlKey || e.metaKey) || e.shiftKey || String(e.key).toLowerCase() !== 'z') return;
  const t = e.target;
  if (t && (t.isContentEditable || t.tagName === 'INPUT' || t.tagName === 'TEXTAREA')) return;
  e.preventDefault();
  doUndo();
});

/** ============================================================================
 * 9. KHỞI CHẠY ỨNG DỤNG
 * ============================================================================ */
(async function init() {
  const saved = await dbGet('state', 'workbookData');
  if (saved && saved.buffer) {
    workbook = XLSX.read(saved.buffer, { type: 'array', cellStyles: true });
    const visibleSheets = getVisibleSheetNames(workbook);
    activeSheetName = visibleSheets.includes(saved.activeSheetName) ? saved.activeSheetName : visibleSheets[0];
    fileName = saved.fileName || 'KhaoSat.xlsx';
  } else {
    workbook = createDefaultWorkbook();
    activeSheetName = 'Bieu_6';
  }
  await renderApp();
  refreshUndoButton();
})();