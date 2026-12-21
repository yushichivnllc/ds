'use strict';
/* Excel Auto — giao diện sửa bảng trực tiếp trên khuôn danh sách lớp CT2903.
   State: { meta, columns:[{key,title,type,align,width,emphasis}], rows:[{key:value}], sheetName }
   State này được gửi nguyên vẹn lên POST /api/export để máy chủ dựng .xlsx đúng khuôn. */

const $ = (s, el) => (el || document).querySelector(s);
const $$ = (s, el) => Array.from((el || document).querySelectorAll(s));

const els = {
  head: $('#gridHead'),
  body: $('#gridBody'),
  tableWrap: $('#tableWrap'),
  workspace: $('.workspace'),
  search: $('#searchInput'),
  warnings: $('#warnings'),
  visibleCount: $('#visibleCount'),
  saveStatus: $('#saveStatus'),
  toast: $('#toast'),
  fileInput: $('#fileInput'),
  exportName: $('#exportFileName'),
  statStudents: $('#statStudents'),
  statColumns: $('#statColumns'),
  statAverage: $('#statAverage'),
  statAverageLabel: $('#statAverageLabel'),
  statClass: $('#statClass'),
  statYear: $('#statYear'),
  undoBtn: $('#btnUndo'),
  dropHint: $('#dropHint'),
  columnModal: $('#columnModal'),
  columnForm: $('#columnForm'),
  colPosition: $('#colPosition'),
};

const META_FIELDS = [
  ['schoolLeft1', '#metaSchool1'],
  ['schoolLeft2', '#metaSchool2'],
  ['department', '#metaDepartment'],
  ['nation1', '#metaNation1'],
  ['nation2', '#metaNation2'],
  ['title', '#metaTitle'],
  ['classLine', '#metaClassLine'],
  ['yearLine', '#metaYearLine'],
];

const TYPE_LABELS = {
  text: 'Văn bản', code: 'Mã', number: 'Số', score: 'Điểm',
  date: 'Ngày', select: 'Nam/Nữ', stt: 'Stt',
};

const DRAFT_KEY = 'excel-auto-draf-v1';
let state = null;
let historyStack = [];
let searchQuery = '';
let exportNameDirty = false;
let editSnapshot = null;
let lastFocusedColumnKey = null;
let saveTimer = null;
let toastTimer = null;

function fold(str) {
  return String(str == null ? '' : str)
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .toLowerCase()
    .trim();
}

function slugifyKey(title, used) {
  let base = fold(title)
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => w.charAt(0).toUpperCase() + w.slice(1))
    .join('');
  if (!base) base = 'Cot';
  let key = base;
  let i = 2;
  while (used.has(key)) key = `${base}${i++}`;
  used.add(key);
  return key;
}

function toast(message, isError) {
  els.toast.textContent = message;
  els.toast.classList.toggle('error', Boolean(isError));
  els.toast.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { els.toast.hidden = true; }, 4200);
}

function snapshot() { return JSON.stringify(state); }

function pushHistory(snap) {
  historyStack.push(snap != null ? snap : snapshot());
  if (historyStack.length > 60) historyStack.shift();
  updateUndoBtn();
}

function updateUndoBtn() {
  els.undoBtn.disabled = historyStack.length === 0;
}

function saveDraft() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try {
      localStorage.setItem(DRAFT_KEY, snapshot());
      const time = new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
      els.saveStatus.textContent = `Đã lưu nháp ${time} · ${state.rows.length} sinh viên · ${state.columns.length} cột`;
    } catch (e) { /* localStorage đầy/khóa: bỏ qua, vẫn xuất file được */ }
  }, 250);
}

function classFromMeta() {
  const line = (state.meta.classLine || '').replace(/^LỚP\s*:\s*/i, '').trim();
  return line || state.sheetName || '—';
}

function suggestExportName() {
  if (exportNameDirty) return;
  const cls = fold(classFromMeta()).replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  els.exportName.value = `danh-sach-${cls || 'lop'}`;
}

function scoreColumn() {
  return (
    state.columns.find((c) => c.type === 'score' && c.emphasis) ||
    state.columns.find((c) => c.type === 'score') ||
    state.columns.find((c) => c.type === 'number') ||
    null
  );
}

function parseNumber(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : NaN;
  const n = Number(String(v == null ? '' : v).replace(',', '.').trim());
  return String(v == null ? '' : v).trim() === '' || Number.isNaN(n) ? NaN : n;
}

/* ---------------- Vấn đề dữ liệu (cảnh báo, không chặn xuất) ---------------- */
function computeIssues() {
  const issues = [];
  const codeCol = state.columns.find((c) => c.type === 'code') || state.columns.find((c) => fold(c.title).includes('ma sv'));
  const scoreCol = scoreColumn();
  const nameCols = state.columns.filter((c) => fold(c.title).includes('ho va') || fold(c.title) === 'ten' || fold(c.title).includes('ho ten'));

  if (codeCol) {
    const seen = new Map();
    state.rows.forEach((row, i) => {
      const code = String(row[codeCol.key] || '').trim();
      if (code && seen.has(code)) issues.push({ row: i, col: codeCol.key, text: `Trùng Mã SV “${code}” (dòng ${seen.get(code) + 1} và ${i + 1})` });
      else if (code) seen.set(code, i);
      else issues.push({ row: i, col: codeCol.key, text: `Thiếu Mã SV ở dòng ${i + 1}` });
    });
  }
  if (scoreCol && scoreCol.type === 'score') {
    state.rows.forEach((row, i) => {
      const raw = String(row[scoreCol.key] == null ? '' : row[scoreCol.key]).trim();
      if (raw === '') return;
      const n = parseNumber(raw);
      if (Number.isNaN(n)) issues.push({ row: i, col: scoreCol.key, text: `“${scoreCol.title}” ở dòng ${i + 1} chưa phải số (${raw})` });
      else if (n < 0 || n > 100) issues.push({ row: i, col: scoreCol.key, text: `“${scoreCol.title}” ở dòng ${i + 1} ngoài thang 0–100 (${raw})` });
    });
  }
  nameCols.forEach((col) => {
    state.rows.forEach((row, i) => {
      if (!String(row[col.key] || '').trim()) issues.push({ row: i, col: col.key, text: `Thiếu “${col.title}” ở dòng ${i + 1}` });
    });
  });
  return issues;
}

function renderWarnings() {
  const issues = computeIssues();
  if (!issues.length) {
    els.warnings.hidden = true;
    els.warnings.innerHTML = '';
    return;
  }
  const shown = issues.slice(0, 6);
  els.warnings.hidden = false;
  els.warnings.innerHTML = '';
  const strong = document.createElement('strong');
  strong.textContent = `⚠ ${issues.length} điểm cần rà soát (vẫn xuất file được):`;
  els.warnings.appendChild(strong);
  const ul = document.createElement('ul');
  shown.forEach((it) => {
    const li = document.createElement('li');
    li.textContent = it.text;
    ul.appendChild(li);
  });
  if (issues.length > shown.length) {
    const li = document.createElement('li');
    li.textContent = `… và ${issues.length - shown.length} cảnh báo nữa.`;
    ul.appendChild(li);
  }
  els.warnings.appendChild(ul);
}

function refreshWarnClasses() {
  const bad = new Set(computeIssues().map((it) => `${it.row}|${it.col}`));
  $$('.cell-input[data-row]', els.body).forEach((input) => {
    const id = `${input.dataset.row}|${input.dataset.col}`;
    input.classList.toggle('cell-warn', bad.has(id));
    input.title = bad.has(id) ? 'Cần rà soát ô này' : '';
  });
}

/* ---------------- Thống kê ---------------- */
function renderStats() {
  els.statStudents.textContent = String(state.rows.length);
  els.statColumns.textContent = String(state.columns.length);
  els.statClass.textContent = classFromMeta();
  els.statYear.textContent = (state.meta.yearLine || '').replace(/^NĂM HỌC\s*/i, '').trim() || '—';
  const col = scoreColumn();
  if (!col) {
    els.statAverage.textContent = '—';
    els.statAverageLabel.textContent = 'Chưa có cột điểm';
    return;
  }
  els.statAverageLabel.textContent = `TB · ${col.title}`;
  const nums = state.rows.map((r) => parseNumber(r[col.key])).filter((n) => !Number.isNaN(n));
  els.statAverage.textContent = nums.length
    ? (nums.reduce((a, b) => a + b, 0) / nums.length).toFixed(1).replace('.', ',')
    : '—';
}

/* ---------------- Vẽ bảng ---------------- */
function makeButton(text, cls, title, dataset) {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = cls;
  b.textContent = text;
  if (title) b.title = title;
  if (dataset) Object.assign(b.dataset, dataset);
  return b;
}

function renderTable() {
  // Header
  els.head.innerHTML = '';
  const headRow = document.createElement('tr');
  state.columns.forEach((col, idx) => {
    const th = document.createElement('th');
    th.scope = 'col';
    if (col.emphasis) th.className = 'col-emphasis';
    th.style.minWidth = `${Math.max(Math.round((col.width || 14) * 8), 84)}px`;

    const inner = document.createElement('div');
    inner.className = 'th-inner';

    const titleRow = document.createElement('div');
    titleRow.className = 'th-title-row';
    const affix = document.createElement('span');
    affix.className = 'th-affix';
    affix.setAttribute('aria-hidden', 'true');
    affix.textContent = col.emphasis ? '★' : '';
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'th-title';
    input.value = col.title;
    input.dataset.colIndex = String(idx);
    input.setAttribute('aria-label', `Tên cột ${idx + 1} — sửa tại đây để đổi tiêu đề`);
    input.title = 'Bấm để đổi tên cột này (ví dụ: Điểm rèn luyện → Điểm rèn luyện HK1)';
    titleRow.append(affix, input);
    inner.appendChild(titleRow);

    const tools = document.createElement('div');
    tools.className = 'th-tools';
    const left = makeButton('◀', 'th-tool', 'Chuyển cột sang trái', { action: 'move-left', colIndex: String(idx) });
    left.disabled = idx === 0;
    const right = makeButton('▶', 'th-tool', 'Chuyển cột sang phải', { action: 'move-right', colIndex: String(idx) });
    right.disabled = idx === state.columns.length - 1;
    const star = makeButton(col.emphasis ? '★ Khung đậm' : '☆ Khung đậm', 'th-tool', 'Bật/tắt khung đậm kiểu cột Điểm rèn luyện', { action: 'toggle-emphasis', colIndex: String(idx) });
    const del = makeButton('✕ Xóa', 'th-tool danger', 'Xóa cột này', { action: 'delete-col', colIndex: String(idx) });
    tools.append(left, right, star, del);
    inner.appendChild(tools);

    const typeLabel = document.createElement('span');
    typeLabel.className = 'th-type';
    typeLabel.textContent = TYPE_LABELS[col.type] || col.type;
    inner.appendChild(typeLabel);

    th.appendChild(inner);
    headRow.appendChild(th);
  });

  const addTh = document.createElement('th');
  addTh.scope = 'col';
  const addBtn = makeButton('＋ CỘT', 'btn-add-col-end', 'Thêm cột vào bảng', { action: 'add-col' });
  addTh.appendChild(addBtn);
  headRow.appendChild(addTh);

  const actTh = document.createElement('th');
  actTh.scope = 'col';
  actTh.textContent = 'DÒNG';
  headRow.appendChild(actTh);
  els.head.appendChild(headRow);

  // Body
  els.body.innerHTML = '';
  if (!state.rows.length) {
    const tr = document.createElement('tr');
    const td = document.createElement('td');
    td.colSpan = state.columns.length + 2;
    td.style.padding = '2rem 1rem';
    td.style.textAlign = 'center';
    td.style.fontWeight = '800';
    td.textContent = 'Bảng đang trống — bấm “＋ Thêm dòng” ở thanh công cụ để nhập sinh viên.';
    tr.appendChild(td);
    els.body.appendChild(tr);
    updateVisibleCount();
    return;
  }

  state.rows.forEach((row, rIdx) => {
    const tr = document.createElement('tr');
    tr.dataset.rowIndex = String(rIdx);
    state.columns.forEach((col) => {
      const td = document.createElement('td');
      if (col.emphasis) td.className = 'col-emphasis';
      const value = row[col.key] == null ? '' : row[col.key];
      let input;
      if (col.type === 'select') {
        input = document.createElement('select');
        ['', 'Nam', 'Nữ'].forEach((opt) => {
          const o = document.createElement('option');
          o.value = opt;
          o.textContent = opt || '—';
          input.appendChild(o);
        });
        if (value && !['Nam', 'Nữ'].includes(String(value))) {
          const o = document.createElement('option');
          o.value = String(value);
          o.textContent = String(value);
          input.appendChild(o);
        }
        input.value = String(value);
      } else {
        input = document.createElement('input');
        input.type = 'text';
        input.value = String(value);
        if (col.type === 'score' || col.type === 'number' || col.type === 'stt') {
          input.inputMode = 'decimal';
          input.classList.add('number');
        }
        if (col.type === 'date') input.placeholder = 'dd/mm/yyyy';
        if (col.type === 'code') { input.autocomplete = 'off'; input.spellcheck = false; }
      }
      input.className += ` cell-input align-${col.align}`;
      input.dataset.row = String(rIdx);
      input.dataset.col = col.key;
      input.setAttribute('aria-label', `${col.title} — dòng ${rIdx + 1}`);
      td.appendChild(input);
      tr.appendChild(td);
    });

    const addTd = document.createElement('td');
    addTd.className = 'add-col-cell';
    addTd.appendChild(makeButton('＋ Cột', 'btn-add-col-end', 'Thêm cột vào bảng', { action: 'add-col' }));
    tr.appendChild(addTd);

    const actTd = document.createElement('td');
    actTd.className = 'row-actions';
    const inner = document.createElement('div');
    inner.className = 'row-actions-inner';
    inner.append(
      makeButton('Nhân bản', 'row-btn', 'Nhân bản dòng này', { action: 'duplicate-row', rowIndex: String(rIdx) }),
      makeButton('Xóa dòng', 'row-btn danger', 'Xóa dòng này (Ctrl+Z để hoàn tác)', { action: 'delete-row', rowIndex: String(rIdx) })
    );
    actTd.appendChild(inner);
    tr.appendChild(actTd);

    els.body.appendChild(tr);
  });

  applySearch();
  refreshWarnClasses();
}

function applySearch() {
  const q = fold(searchQuery);
  let visible = 0;
  $$('#gridBody tr[data-row-index]').forEach((tr) => {
    const rIdx = Number(tr.dataset.rowIndex);
    const row = state.rows[rIdx];
    const hay = fold(state.columns.map((c) => row[c.key] == null ? '' : row[c.key]).join(' '));
    const show = !q || hay.includes(q);
    tr.classList.toggle('row-hidden', !show);
    if (show) visible++;
  });
  updateVisibleCount(visible);
}

function updateVisibleCount(visible) {
  if (!state) return;
  if (visible == null) visible = state.rows.length;
  els.visibleCount.textContent = state.rows.length
    ? (searchQuery
      ? `Đang hiện ${visible} / ${state.rows.length} sinh viên (tìm kiếm chỉ lọc hiển thị — file xuất vẫn đủ ${state.rows.length} dòng).`
      : `${state.rows.length} sinh viên · ${state.columns.length} cột · Stt tự đánh lại khi thêm/xóa/sắp xếp.`)
    : '';
}

/* ---------------- Meta ---------------- */
function renderMeta() {
  META_FIELDS.forEach(([key, sel]) => { $(sel).value = state.meta[key] || ''; });
}

META_FIELDS.forEach(([key, sel]) => {
  $(sel).addEventListener('input', (e) => {
    state.meta[key] = e.target.value;
    if (key === 'classLine') suggestExportName();
    renderStats();
    saveDraft();
  });
});

/* ---------------- Thao tác cấu trúc ---------------- */
function syncStt() {
  const sttCol = state.columns.find((c) => c.type === 'stt');
  if (!sttCol) return;
  state.rows.forEach((row, i) => { row[sttCol.key] = i + 1; });
}

function classDefaultValue() {
  const cls = classFromMeta();
  return cls === '—' ? '' : cls;
}

function addRow(afterIndex) {
  pushHistory();
  const used = new Set(state.columns.map((c) => c.key));
  void used;
  const row = {};
  state.columns.forEach((col) => {
    if (col.type === 'stt') row[col.key] = '';
    else if (fold(col.title) === 'lop') row[col.key] = classDefaultValue();
    else row[col.key] = '';
  });
  if (afterIndex == null || afterIndex < 0) state.rows.push(row);
  else state.rows.splice(afterIndex + 1, 0, row);
  syncStt();
  renderTable(); renderStats(); renderWarnings(); saveDraft();
  const inputs = $$(`tr[data-row-index="${afterIndex == null ? state.rows.length - 1 : afterIndex + 1}"] .cell-input`, els.body);
  const firstText = inputs.find((i) => i.tagName === 'INPUT' && i.type === 'text');
  if (firstText) firstText.focus();
  return afterIndex == null ? state.rows.length - 1 : afterIndex + 1;
}

function openColumnModal(preset) {
  els.colPosition.innerHTML = '';
  const endOpt = document.createElement('option');
  endOpt.value = 'end';
  endOpt.textContent = 'Cuối bảng';
  els.columnPositionAppend(endOpt);
  state.columns.forEach((col, i) => {
    const o = document.createElement('option');
    o.value = `after:${col.key}`;
    o.textContent = `Sau cột “${col.title}”`;
    els.colPosition.appendChild(o);
  });
  if (preset === 'end') els.colPosition.value = 'end';
  else if (preset && state.columns.some((c) => c.key === preset)) els.colPosition.value = `after:${preset}`;
  else if (lastFocusedColumnKey && state.columns.some((c) => c.key === lastFocusedColumnKey)) els.colPosition.value = `after:${lastFocusedColumnKey}`;

  els.columnModal.hidden = false;
  setTimeout(() => $('#colTitle').focus(), 30);
}
els.columnPositionAppend = function (node) { els.colPosition.appendChild(node); };

function closeColumnModal() {
  els.columnModal.hidden = true;
  els.columnForm.reset();
  $('#colWidth').value = '16';
  $('#colAlign').value = 'center';
}
$('#btnCloseColumnModal').addEventListener('click', closeColumnModal);
$('#btnCancelColumn').addEventListener('click', closeColumnModal);
els.columnModal.addEventListener('click', (e) => { if (e.target === els.columnModal) closeColumnModal(); });
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && !els.columnModal.hidden) closeColumnModal();
});

els.columnForm.addEventListener('submit', (e) => {
  e.preventDefault();
  const title = $('#colTitle').value.trim();
  if (!title) { toast('Hãy nhập tên cột.', true); return; }
  pushHistory();
  const used = new Set(state.columns.map((c) => c.key));
  const type = $('#colType').value;
  const col = {
    key: slugifyKey(title, used),
    title,
    type,
    align: $('#colAlign').value,
    width: Math.min(Math.max(parseFloat($('#colWidth').value) || 16, 5), 50),
    emphasis: $('#colEmphasis').checked,
  };
  let defaultValue = $('#colDefault').value;
  if ((type === 'score' || type === 'number' || type === 'stt') && defaultValue.trim() !== '') {
    const n = parseNumber(defaultValue);
    if (!Number.isNaN(n)) defaultValue = n;
  }
  const pos = els.colPosition.value;
  let insertAt = state.columns.length;
  if (pos.startsWith('after:')) {
    const idx = state.columns.findIndex((c) => c.key === pos.slice(6));
    if (idx >= 0) insertAt = idx + 1;
  }
  state.columns.splice(insertAt, 0, col);
  state.rows.forEach((row) => { row[col.key] = defaultValue; });
  if (col.type === 'stt') syncStt();
  closeColumnModal();
  renderTable(); renderStats(); renderWarnings(); saveDraft();
  toast(`Đã thêm cột “${title}”. Sửa tiêu đề cột bất cứ lúc nào bằng cách bấm vào tên cột trên đầu bảng.`);
  const newInput = $(`input.th-title[data-col-index="${insertAt}"]`);
  if (newInput) { newInput.focus(); newInput.select(); }
});

function deleteColumn(idx) {
  const col = state.columns[idx];
  if (!col) return;
  if (state.columns.length <= 1) { toast('Bảng phải còn ít nhất 1 cột.', true); return; }
  if (!window.confirm(`Xóa cột “${col.title}”?\nToàn bộ dữ liệu trong cột này sẽ bị xóa khỏi bảng (Ctrl+Z để hoàn tác).`)) return;
  pushHistory();
  state.columns.splice(idx, 1);
  state.rows.forEach((row) => { delete row[col.key]; });
  renderTable(); renderStats(); renderWarnings(); saveDraft();
  toast(`Đã xóa cột “${col.title}”.`);
}

function moveColumn(idx, dir) {
  const j = idx + dir;
  if (j < 0 || j >= state.columns.length) return;
  pushHistory();
  const [col] = state.columns.splice(idx, 1);
  state.columns.splice(j, 0, col);
  renderTable(); saveDraft();
  const input = $(`input.th-title[data-col-index="${j}"]`);
  if (input) input.focus();
}

/* ---------------- Sự kiện bảng (ủy nhiệm) ---------------- */
els.head.addEventListener('click', (e) => {
  const btn = e.target.closest('button[data-action]');
  if (!btn) return;
  const idx = Number(btn.dataset.colIndex);
  if (btn.dataset.action === 'add-col') openColumnModal('end');
  else if (btn.dataset.action === 'move-left') moveColumn(idx, -1);
  else if (btn.dataset.action === 'move-right') moveColumn(idx, 1);
  else if (btn.dataset.action === 'delete-col') deleteColumn(idx);
  else if (btn.dataset.action === 'toggle-emphasis') {
    pushHistory();
    state.columns[idx].emphasis = !state.columns[idx].emphasis;
    renderTable(); renderStats(); saveDraft();
    toast(state.columns[idx].emphasis
      ? `Cột “${state.columns[idx].title}” sẽ đóng khung đậm trong Excel như cột Điểm rèn luyện.`
      : `Đã tắt khung đậm cho cột “${state.columns[idx].title}”.`);
  }
});

els.head.addEventListener('focusin', (e) => {
  if (e.target.classList.contains('th-title')) {
    editSnapshot = snapshot();
    const idx = Number(e.target.dataset.colIndex);
    lastFocusedColumnKey = state.columns[idx] ? state.columns[idx].key : null;
  }
});
els.head.addEventListener('change', (e) => {
  if (!e.target.classList.contains('th-title')) return;
  const idx = Number(e.target.dataset.colIndex);
  const newTitle = e.target.value.trim() || state.columns[idx].title;
  if (newTitle !== state.columns[idx].title) {
    pushHistory(editSnapshot);
    state.columns[idx].title = newTitle;
    renderStats(); saveDraft();
    toast(`Đã đổi tiêu đề cột thành “${newTitle}” — file xuất sẽ dùng tiêu đề này.`);
  }
  e.target.value = state.columns[idx].title;
});

els.body.addEventListener('click', (e) => {
  const btn = e.target.closest('button[data-action]');
  if (!btn) return;
  const rIdx = Number(btn.dataset.rowIndex);
  if (btn.dataset.action === 'add-col') openColumnModal('end');
  else if (btn.dataset.action === 'delete-row') {
    pushHistory();
    state.rows.splice(rIdx, 1);
    syncStt();
    renderTable(); renderStats(); renderWarnings(); saveDraft();
    toast(`Đã xóa dòng ${rIdx + 1}. Bấm Hoàn tác nếu xóa nhầm.`);
  } else if (btn.dataset.action === 'duplicate-row') {
    pushHistory();
    state.rows.splice(rIdx + 1, 0, { ...state.rows[rIdx] });
    syncStt();
    renderTable(); renderStats(); renderWarnings(); saveDraft();
    toast('Đã nhân bản dòng. Nhớ đổi Mã SV cho dòng mới nếu cần.');
  }
});

els.body.addEventListener('focusin', (e) => {
  if (e.target.classList.contains('cell-input')) editSnapshot = snapshot();
});

els.body.addEventListener('input', (e) => {
  const input = e.target;
  if (!input.classList || !input.classList.contains('cell-input')) return;
  const rIdx = Number(input.dataset.row);
  const colKey = input.dataset.col;
  const col = state.columns.find((c) => c.key === colKey);
  if (!col || !state.rows[rIdx]) return;
  let v = input.value;
  if ((col.type === 'score' || col.type === 'number' || col.type === 'stt') && v.trim() !== '') {
    const n = parseNumber(v);
    if (!Number.isNaN(n)) v = n;
  }
  state.rows[rIdx][colKey] = v;
  if (col.type === 'stt') {
    const n = parseNumber(v);
    if (!Number.isNaN(n)) state.rows[rIdx][colKey] = n;
  }
  renderStats();
  renderWarnings();
  refreshWarnClasses();
  saveDraft();
});

els.body.addEventListener('change', (e) => {
  const input = e.target;
  if (!input.classList || !input.classList.contains('cell-input')) return;
  if (editSnapshot && editSnapshot !== snapshot()) pushHistory(editSnapshot);
  editSnapshot = null;
  renderWarnings();
  refreshWarnClasses();
  saveDraft();
});

/* ---------------- Toolbar ---------------- */
$('#btnAddColumn').addEventListener('click', () => openColumnModal(lastFocusedColumnKey || 'end'));
$('#btnAddRow').addEventListener('click', () => addRow(null));
$('#btnSortScore').addEventListener('click', () => {
  const col = scoreColumn();
  if (!col) { toast('Chưa có cột điểm/số nào để sắp xếp.', true); return; }
  pushHistory();
  state.rows.sort((a, b) => {
    const na = parseNumber(a[col.key]);
    const nb = parseNumber(b[col.key]);
    if (Number.isNaN(na) && Number.isNaN(nb)) return 0;
    if (Number.isNaN(na)) return 1;
    if (Number.isNaN(nb)) return -1;
    return nb - na;
  });
  syncStt();
  renderTable(); renderStats(); renderWarnings(); saveDraft();
  toast(`Đã sắp xếp giảm dần theo “${col.title}” và đánh lại số thứ tự.`);
});

els.undoBtn.addEventListener('click', doUndo);
function doUndo() {
  if (!historyStack.length) return;
  state = JSON.parse(historyStack.pop());
  updateUndoBtn();
  exportNameDirty = false;
  suggestExportName();
  renderMeta(); renderTable(); renderStats(); renderWarnings(); saveDraft();
  toast('Đã hoàn tác thao tác trước.');
}
document.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
    const tag = (document.activeElement && document.activeElement.tagName) || '';
    if (!['INPUT', 'TEXTAREA', 'SELECT'].includes(tag)) {
      e.preventDefault();
      doUndo();
    }
  }
});

els.search.addEventListener('input', (e) => {
  searchQuery = e.target.value;
  applySearch();
});

/* ---------------- Nạp khuôn / dùng mẫu ---------------- */
function applyState(newState, label) {
  pushHistory();
  state = newState;
  exportNameDirty = false;
  suggestExportName();
  renderMeta(); renderTable(); renderStats(); renderWarnings(); saveDraft();
  if (label) toast(label);
}

async function importFile(file) {
  if (!file) return;
  if (!/\.xlsx$/i.test(file.name)) { toast('Chỉ nhận file .xlsx đúng khuôn danh sách lớp.', true); return; }
  const form = new FormData();
  form.append('file', file);
  els.saveStatus.textContent = 'Đang đọc file khuôn…';
  try {
    const res = await fetch('/api/import', { method: 'POST', body: form });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.error || 'Không đọc được file.');
    applyState(data.state, `Đã nạp khuôn “${file.name}”: ${data.state.rows.length} dòng, ${data.state.columns.length} cột.`);
  } catch (err) {
    toast(err.message || 'Không đọc được file .xlsx.', true);
    els.saveStatus.textContent = 'Nháp chưa đổi — thử lại với file .xlsx khác.';
  }
}

els.fileInput.addEventListener('change', (e) => {
  importFile(e.target.files && e.target.files[0]);
  e.target.value = '';
});

['dragenter', 'dragover'].forEach((evt) => {
  els.workspace.addEventListener(evt, (e) => {
    e.preventDefault();
    els.workspace.classList.add('dragover');
    els.dropHint.hidden = false;
  });
});
['dragleave', 'drop'].forEach((evt) => {
  els.workspace.addEventListener(evt, (e) => {
    e.preventDefault();
    if (evt === 'dragleave' && e.relatedTarget && els.workspace.contains(e.relatedTarget)) return;
    els.workspace.classList.remove('dragover');
    els.dropHint.hidden = true;
  });
});
els.workspace.addEventListener('drop', (e) => {
  const file = e.dataTransfer.files && e.dataTransfer.files[0];
  if (file) importFile(file);
});

$('#btnUseTemplate').addEventListener('click', async () => {
  if (state && state.rows.length && !window.confirm('Nạp lại mẫu CT2903?\nBảng đang sửa sẽ được thay bằng mẫu gốc (bấm Hoàn tác để quay lại).')) return;
  try {
    const res = await fetch('/api/template');
    if (!res.ok) throw new Error('Chưa tải được mẫu.');
    const tpl = await res.json();
    applyState(tpl, 'Đã nạp khuôn mẫu CT2903 từ file gốc drl (1).xlsx (32 sinh viên).');
  } catch (err) {
    toast('Không tải được mẫu CT2903. Kiểm tra máy chủ rồi thử lại.', true);
  }
});

/* ---------------- Xuất Excel ---------------- */
els.exportName.addEventListener('input', () => { exportNameDirty = true; });

async function exportExcel(btn) {
  if (!state) return;
  const original = btn.textContent;
  btn.disabled = true;
  btn.textContent = 'Đang xuất…';
  try {
    const fileName = els.exportName.value.trim() || 'danh-sach-lop';
    const res = await fetch('/api/export', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ state, fileName }),
    });
    if (!res.ok) {
      const data = await res.json().catch(() => ({}));
      throw new Error(data.error || 'Xuất Excel thất bại.');
    }
    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${fileName.replace(/\.xlsx$/i, '')}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    toast(`Đã xuất ${a.download} — đúng định dạng khuôn mẫu (${state.rows.length} dòng, ${state.columns.length} cột).`);
  } catch (err) {
    toast(err.message || 'Xuất Excel thất bại.', true);
  } finally {
    btn.disabled = false;
    btn.textContent = original;
  }
}
$('#btnExport').addEventListener('click', (e) => exportExcel(e.currentTarget));
$('#btnExportTop').addEventListener('click', (e) => exportExcel(e.currentTarget));
$('#brandHome').addEventListener('click', (e) => {
  e.preventDefault();
  window.scrollTo({ top: 0, behavior: 'smooth' });
});

/* ---------------- Khởi động ---------------- */
function validState(s) {
  return s && Array.isArray(s.columns) && s.columns.length > 0 && Array.isArray(s.rows) && s.meta;
}

(async function init() {
  els.body.innerHTML = '<tr><td style="padding:2rem 1rem;text-align:center;font-weight:800">Đang nạp khuôn mẫu CT2903…</td></tr>';
  let restored = false;
  try {
    const draft = localStorage.getItem(DRAFT_KEY);
    if (draft) {
      const parsed = JSON.parse(draft);
      if (validState(parsed)) {
        state = parsed;
        restored = true;
        els.saveStatus.textContent = 'Đã khôi phục nháp lần trước (bấm “Dùng mẫu CT2903” nếu muốn về mẫu gốc)';
      }
    }
  } catch (e) { /* bỏ qua nháp hỏng */ }

  if (!restored) {
    try {
      const res = await fetch('/api/template');
      if (!res.ok) throw new Error('template');
      state = await res.json();
    } catch (e) {
      state = {
        sheetName: 'CT2903',
        meta: {
          schoolLeft1: 'TRƯỜNG ĐẠI HỌC QUẢN LÝ', schoolLeft2: 'VÀ CÔNG NGHỆ HẢI PHÒNG',
          department: 'PHÒNG ĐÀO TẠO - QLSV', nation1: 'CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM',
          nation2: 'Độc Lập - Tự Do - Hạnh Phúc', title: 'DANH SÁCH ĐIỂM RÈN LUYỆN',
          classLine: 'LỚP: CT2903', yearLine: 'NĂM HỌC 2026-2027',
        },
        columns: [
          { key: 'stt', title: 'Stt', type: 'stt', align: 'center', width: 6, emphasis: false },
          { key: 'maSV', title: 'Mã SV', type: 'code', align: 'center', width: 14.71, emphasis: false },
          { key: 'lop', title: 'Lớp', type: 'text', align: 'left', width: 9.86, emphasis: false },
          { key: 'hoVa', title: 'Họ và', type: 'text', align: 'left', width: 20.14, emphasis: false },
          { key: 'ten', title: 'Tên', type: 'text', align: 'left', width: 9, emphasis: false },
          { key: 'ngaySinh', title: 'Ngày sinh', type: 'date', align: 'center', width: 13.29, emphasis: false },
          { key: 'gioiTinh', title: 'GT', type: 'select', align: 'center', width: 6.29, emphasis: false },
          { key: 'diemRenLuyen', title: 'Điểm rèn luyện', type: 'score', align: 'center', width: 22, emphasis: true },
        ],
        rows: [],
      };
      toast('Chưa tải được mẫu từ máy chủ — đang mở bảng trống theo khuôn CT2903. Xuất Excel vẫn hoạt động khi máy chủ chạy.', true);
    }
  }

  suggestExportName();
  renderMeta();
  renderTable();
  renderStats();
  renderWarnings();
  updateUndoBtn();
})();
