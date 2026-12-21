'use strict';

/**
 * Lõi Excel — khuôn mẫu cố định theo file gốc `drl (1).xlsx` (lớp CT2903):
 *
 *   Hàng 1-2 : Quốc hiệu 2 bên (trái B:D, phải E:cuối)
 *   Hàng 3   : PHÒNG ĐÀO TẠO - QLSV
 *   Hàng 4   : DANH SÁCH ĐIỂM RÈN LUYỆN      (merge toàn bảng)
 *   Hàng 5   : LỚP: CT2903                   (merge toàn bảng)
 *   Hàng 6   : NĂM HỌC 2026-2027             (merge toàn bảng)
 *   Hàng 7   : (trống)
 *   Hàng 8   : Header — Times New Roman 12 bold, border thin,
 *              riêng cột điểm/cột emphasis dùng border medium như bản gốc
 *   Hàng 9.. : Dữ liệu — Arial 10, border thin (cột emphasis: medium)
 *   Cuối bảng: 1 hàng trống + 2 hàng merge trống (vùng ký tên như bản gốc)
 *
 * Mọi cấu trúc đều co giãn theo số cột hiện tại nên khi người dùng
 * thêm cột / đổi tên cột ("Điểm rèn luyện" → tên khác), file xuất
 * vẫn giữ nguyên khuôn, chỉ mở rộng bề ngang.
 */

const ExcelJS = require('exceljs');

const HEADER_ROW = 8;
const FIRST_DATA_ROW = 9;

const DEFAULT_META = {
  schoolLeft1: 'TRƯỜNG ĐẠI HỌC QUẢN LÝ',
  schoolLeft2: 'VÀ CÔNG NGHỆ HẢI PHÒNG',
  department: 'PHÒNG ĐÀO TẠO - QLSV',
  nation1: 'CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM',
  nation2: 'Độc Lập - Tự Do - Hạnh Phúc',
  title: 'DANH SÁCH ĐIỂM RÈN LUYỆN',
  classLine: 'LỚP: CT2903',
  yearLine: 'NĂM HỌC 2026-2027',
};

const COLUMN_TYPES = new Set(['text', 'code', 'number', 'score', 'date', 'select', 'stt']);
const ALIGNS = new Set(['left', 'center', 'right']);

/** A=1, B=2, ... Z=26, AA=27 */
function colLetter(n) {
  let s = '';
  let x = n;
  while (x > 0) {
    const r = (x - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    x = Math.floor((x - 1) / 26);
  }
  return s;
}

/** Bỏ dấu để match header/meta không phụ thuộc hoa-thường & dấu */
function fold(str) {
  return String(str == null ? '' : str)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .trim()
    .toLowerCase();
}

function slugify(str, fallback) {
  const s = fold(str)
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean)
    .map((w) => w.charAt(0).toUpperCase() + w.slice(1))
    .join('');
  return s || fallback || 'Cot';
}

function uniqueKey(base, used) {
  let key = base;
  let i = 2;
  while (used.has(key)) key = `${base}${i++}`;
  used.add(key);
  return key;
}

function sanitizeState(raw) {
  if (!raw || typeof raw !== 'object') throw new Error('Dữ liệu bảng không hợp lệ.');
  const meta = { ...DEFAULT_META, ...(raw.meta || {}) };
  for (const k of Object.keys(meta)) meta[k] = String(meta[k] == null ? '' : meta[k]).slice(0, 300);

  const rawCols = Array.isArray(raw.columns) ? raw.columns : [];
  if (rawCols.length === 0) throw new Error('Bảng phải có ít nhất 1 cột.');
  if (rawCols.length > 50) throw new Error('Tối đa 50 cột.');

  const used = new Set();
  const columns = rawCols.map((c, idx) => {
    const title = String(c.title || `Cột ${idx + 1}`).slice(0, 120);
    let key = String(c.key || '').replace(/[^a-zA-Z0-9_]/g, '');
    if (!key || used.has(key)) key = uniqueKey(slugify(title, `Cot${idx + 1}`), used);
    else used.add(key);
    return {
      key,
      title,
      type: COLUMN_TYPES.has(c.type) ? c.type : 'text',
      align: ALIGNS.has(c.align) ? c.align : c.type === 'text' ? 'left' : 'center',
      width: Math.min(Math.max(parseFloat(c.width) || 14, 4), 60),
      emphasis: Boolean(c.emphasis),
    };
  });

  const rawRows = Array.isArray(raw.rows) ? raw.rows : [];
  if (rawRows.length > 5000) throw new Error('Tối đa 5000 dòng.');
  const rows = rawRows.map((r) => {
    const row = {};
    for (const col of columns) {
      let v = r ? r[col.key] : '';
      if (v == null) v = '';
      if (typeof v === 'string') v = v.slice(0, 1000);
      else if (typeof v === 'number') { /* giữ nguyên */ }
      else v = String(v).slice(0, 1000);
      row[col.key] = v;
    }
    return row;
  });

  let sheetName = String(raw.sheetName || '').trim();
  const classFromLine = meta.classLine.replace(/^LỚP\s*:\s*/i, '').trim();
  if (!sheetName) sheetName = classFromLine;
  sheetName = sheetName.replace(/[\\/?*[\]:]/g, '').trim().slice(0, 31) || 'DanhSach';

  return { meta, columns, rows, sheetName };
}

const thin = { style: 'thin', color: { argb: 'FF000000' } };
const medium = { style: 'medium', color: { argb: 'FF000000' } };
const borderThin = { top: thin, left: thin, bottom: thin, right: thin };
const borderMedium = { top: medium, left: medium, bottom: medium, right: medium };

function cellValueForExport(col, value) {
  if (value === '' || value == null) return null;
  if (col.type === 'stt' || col.type === 'score' || col.type === 'number') {
    if (typeof value === 'number') return value;
    const num = Number(String(value).replace(',', '.').trim());
    if (!Number.isNaN(num) && String(value).trim() !== '') return num;
    return String(value);
  }
  if (col.type === 'code') return String(value); // giữ dạng text như bản gốc (Mã SV)
  return value;
}

/**
 * Dựng workbook .xlsx ĐÚNG khuôn mẫu từ state.
 * Trả về Buffer.
 */
async function buildWorkbook(inputState) {
  const state = sanitizeState(inputState);
  const { meta, columns, rows } = state;
  const totalCols = columns.length;
  // Bên phải quốc hiệu trong bản gốc merge tới cột K (11) dù bảng chỉ A:H.
  const headerLastCol = Math.max(totalCols, 11);
  const lastL = colLetter(totalCols);
  const headerLastL = colLetter(headerLastCol);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'Excel Auto - Danh sach lop';
  wb.created = new Date();
  const ws = wb.addWorksheet(state.sheetName);

  columns.forEach((col, i) => {
    // ExcelJS coi width = 9 là "mặc định" và bỏ qua khi ghi file,
    // khiến cột Tên (rộng 9 trong bản gốc) bị rơi về bề rộng mặc định.
    // Đặt 9.01 để định nghĩa cột được ghi lại — sai lệch không đáng kể.
    ws.getColumn(i + 1).width = col.width === 9 ? 9.01 : col.width;
  });
  // Các cột phụ bên phải (I, J, K...) giữ độ rộng như bản gốc khi bảng còn hẹp
  const extraWidths = { 9: 15.14, 10: 10.43, 11: 8.71 };
  for (const [c, w] of Object.entries(extraWidths)) {
    if (Number(c) > totalCols) ws.getColumn(Number(c)).width = w;
  }

  const tnr = (size, bold) => ({
    name: 'Times New Roman',
    size,
    bold: Boolean(bold),
    color: { argb: 'FF000000' },
  });

  function put(addr, value, font, alignment) {
    const cell = ws.getCell(addr);
    cell.value = value == null || value === '' ? null : value;
    cell.font = font;
    cell.alignment = { vertical: 'middle', ...(alignment || {}) };
    return cell;
  }

  // --- Khối quốc hiệu (hàng 1-3) ---
  ws.mergeCells(`B1:D1`);
  ws.mergeCells(`B2:D2`);
  ws.mergeCells(`B3:D3`);
  ws.mergeCells(`E1:${headerLastL}1`);
  ws.mergeCells(`E2:${headerLastL}2`);
  put('B1', meta.schoolLeft1, tnr(12, false), { horizontal: 'center' });
  put('B2', meta.schoolLeft2, tnr(12, false), { horizontal: 'center' });
  put('B3', meta.department, tnr(12, true), { horizontal: 'center' });
  put('E1', meta.nation1, tnr(11, true), { horizontal: 'left' });
  put('E2', meta.nation2, tnr(13, true), { horizontal: 'left' });

  // --- Tiêu đề (hàng 4-6), merge theo toàn bộ bề ngang bảng ---
  if (totalCols >= 1) {
    ws.mergeCells(`A4:${lastL}4`);
    ws.mergeCells(`A5:${lastL}5`);
    ws.mergeCells(`A6:${lastL}6`);
  }
  put('A4', meta.title, tnr(16, true), { horizontal: 'center' });
  put('A5', meta.classLine, tnr(13, true), { horizontal: 'center' });
  put('A6', meta.yearLine, tnr(13, true), { horizontal: 'center' });
  ws.getRow(4).height = 21.75;

  // --- Header (hàng 8) ---
  ws.getRow(HEADER_ROW).height = 22.5;
  columns.forEach((col, i) => {
    const cell = ws.getCell(HEADER_ROW, i + 1);
    cell.value = col.title;
    cell.font = tnr(12, true);
    cell.alignment = { horizontal: col.align, vertical: 'middle', wrapText: true };
    cell.border = col.emphasis ? borderMedium : borderThin;
  });

  // --- Dữ liệu (từ hàng 9) ---
  const dataFont = { name: 'Arial', size: 10, color: { argb: 'FF000000' } };
  rows.forEach((row, rIdx) => {
    const excelRow = FIRST_DATA_ROW + rIdx;
    ws.getRow(excelRow).height = 22.5;
    columns.forEach((col, cIdx) => {
      const cell = ws.getCell(excelRow, cIdx + 1);
      cell.value = cellValueForExport(col, row[col.key]);
      cell.font = dataFont;
      cell.alignment = { horizontal: col.align, vertical: 'middle', wrapText: true };
      cell.border = col.emphasis ? borderMedium : borderThin;
    });
  });

  // --- Vùng trống/ký tên cuối bảng như bản gốc (2 hàng merge trống) ---
  const footer1 = FIRST_DATA_ROW + rows.length + 1;
  const footer2 = footer1 + 1;
  if (totalCols >= 1) {
    ws.mergeCells(`A${footer1}:${lastL}${footer1}`);
    ws.mergeCells(`A${footer2}:${lastL}${footer2}`);
    const f1 = ws.getCell(`A${footer1}`);
    f1.font = tnr(13, true);
    f1.alignment = { horizontal: 'left', vertical: 'middle' };
    const f2 = ws.getCell(`A${footer2}`);
    f2.font = tnr(13, true);
    f2.alignment = { horizontal: 'center', vertical: 'middle' };
  }

  ws.pageSetup = {
    paperSize: ws.pageSetup.PAPERSIZE_A4,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
  };
  ws.pageMargins = { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 };
  ws.printArea = `A1:${headerLastL}${footer2}`;
  ws.printTitlesRow = `${HEADER_ROW}:${HEADER_ROW}`;

  const buffer = await wb.xlsx.writeBuffer();
  return Buffer.from(buffer);
}

/** Đọc giá trị ô ExcelJS về dạng JS thuần (giữ text ngày sinh dd/mm/yyyy). */
function readCellValue(cell) {
  if (!cell) return '';
  let v = cell.value;
  if (v == null) return '';
  if (v instanceof Date) {
    const dd = String(v.getDate()).padStart(2, '0');
    const mm = String(v.getMonth() + 1).padStart(2, '0');
    return `${dd}/${mm}/${v.getFullYear()}`;
  }
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map((t) => t.text || '').join('');
    if ('result' in v) return readCellValue({ value: v.result });
    if ('text' in v) return String(v.text);
    return '';
  }
  return v;
}

function inferColumn(title, idx) {
  const t = fold(title);
  if (t === 'stt' || t === 'so thu tu' || t === 'tt') {
    return { type: 'stt', align: 'center', width: 6, emphasis: false };
  }
  if (t.includes('ma sv') || t.includes('ma sinh vien') || t === 'mssv') {
    return { type: 'code', align: 'center', width: 14.71, emphasis: false };
  }
  if (t.includes('ngay sinh') || t === 'ngay' || t.includes('nam sinh')) {
    return { type: 'date', align: 'center', width: 13.29, emphasis: false };
  }
  if (t === 'gt' || t.includes('gioi tinh')) {
    return { type: 'select', align: 'center', width: 8, emphasis: false };
  }
  if (t.includes('diem ren luyen') || t.includes('diem')) {
    // Cột điểm trong bản gốc là cột duy nhất được đóng khung medium
    return { type: 'score', align: 'center', width: 16, emphasis: true };
  }
  if (t === 'lop') return { type: 'text', align: 'left', width: 10, emphasis: false };
  if (t === 'ten') return { type: 'text', align: 'left', width: 12, emphasis: false };
  if (t.includes('ho va') || t === 'ho' || t.includes('ho ten')) {
    return { type: 'text', align: 'left', width: 20, emphasis: false };
  }
  return { type: 'text', align: 'left', width: 16, emphasis: false };
}

const HEADER_KEYWORDS = [
  'stt', 'ma sv', 'mssv', 'lop', 'ho va', 'ten', 'ngay sinh', 'gt',
  'gioi tinh', 'diem ren luyen', 'diem', 'ho ten', 'ma sinh vien',
];

/**
 * Phân tích file .xlsx người dùng tải lên về state dùng cho web.
 * Tự dò hàng header (chứa "Mã SV"/"Điểm rèn luyện"/"Stt"...),
 * tự trích meta quốc hiệu/tiêu đề/lớp/năm học ở các hàng phía trên.
 */
async function parseWorkbook(buffer) {
  if (!buffer || buffer.length < 4 || buffer[0] !== 0x50 || buffer[1] !== 0x4b) {
    throw new Error('File không đúng định dạng .xlsx (zip/Excel).');
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const ws = wb.worksheets[0];
  if (!ws) throw new Error('File Excel không có sheet nào.');

  // ExcelJS lặp giá trị của ô merge gốc sang các ô con trong vùng merge.
  // Tập hợp mọi ô con (trừ ô gốc ở góc trái-trên) để coi là trống —
  // nếu không, hàng tiêu đề merge A4:H4 sẽ bị hiểu nhầm là hàng header.
  const mergedSecondary = new Set();
  const colIndexFromLetters = (letters) => {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  };
  for (const range of (ws.model && ws.model.merges) || []) {
    const m = String(range).match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (!m) continue;
    const c1 = colIndexFromLetters(m[1]);
    const r1 = Number(m[2]);
    const c2 = colIndexFromLetters(m[3]);
    const r2 = Number(m[4]);
    for (let rr = r1; rr <= r2; rr++) {
      for (let cc = c1; cc <= c2; cc++) {
        if (rr === r1 && cc === c1) continue;
        mergedSecondary.add(`${rr},${cc}`);
      }
    }
  }

  const rowValues = (r) => {
    const row = ws.getRow(r);
    const vals = [];
    const mc = Math.max(ws.columnCount || 0, 20);
    for (let c = 1; c <= mc; c++) {
      vals[c] = mergedSecondary.has(`${r},${c}`) ? '' : readCellValue(row.getCell(c));
    }
    return vals;
  };

  // 1) Dò hàng header: hàng có nhiều-cell khớp từ khóa nhất (thường là hàng 8)
  let headerRow = 0;
  let bestScore = -1;
  const scanTo = Math.min(ws.rowCount || 0, 40);
  for (let r = 1; r <= scanTo; r++) {
    const vals = rowValues(r);
    let score = 0;
    for (let c = 1; c < vals.length; c++) {
      const f = fold(vals[c]);
      if (f && HEADER_KEYWORDS.some((k) => f === k || f.includes(k))) score++;
    }
    // Hàng tiêu đề chứa "DANH SÁCH..." không tính là header
    const joined = fold(vals.filter(Boolean).join(' '));
    if (joined.includes('danh sach') && score < 3) continue;
    if (score > bestScore) { bestScore = score; headerRow = r; }
  }
  if (!headerRow || bestScore === 0) {
    throw new Error('Không tìm thấy hàng tiêu đề cột (hàng chứa Mã SV / Điểm rèn luyện...). Hãy tải lên file danh sách lớp đúng khuôn mẫu CT2903.');
  }

  const headerVals = rowValues(headerRow);
  let lastCol = 0;
  let firstCol = Infinity;
  for (let c = 1; c < headerVals.length; c++) {
    if (String(headerVals[c]).trim() !== '') {
      lastCol = c;
      if (c < firstCol) firstCol = c;
    }
  }
  if (!Number.isFinite(firstCol)) firstCol = 1;

  // Key chuẩn cho các cột quen thuộc của khuôn CT2903 để vòng xuất→nhập
  // giữ nguyên định danh (maSV, diemRenLuyen...) thay vì sinh key mới.
  const canonicalKeyFor = (title) => {
    const t = fold(title);
    if (t === 'stt' || t === 'so thu tu') return 'stt';
    if (t === 'ma sv' || t === 'mssv' || t === 'ma sinh vien') return 'maSV';
    if (t === 'lop') return 'lop';
    if (t === 'ho va' || t === 'ho') return 'hoVa';
    if (t === 'ho ten') return 'hoTen';
    if (t === 'ten') return 'ten';
    if (t === 'ngay sinh' || t === 'nam sinh') return 'ngaySinh';
    if (t === 'gt' || t === 'gioi tinh') return 'gioiTinh';
    if (t.startsWith('diem ren luyen')) return 'diemRenLuyen';
    return null;
  };

  const used = new Set();
  const columns = [];
  for (let c = firstCol; c <= lastCol; c++) {
    const title = String(headerVals[c] == null ? '' : headerVals[c]).trim() || `Cột ${c - firstCol + 1}`;
    const inferred = inferColumn(title, c - firstCol);
    const colWidth = ws.getColumn(c).width;
    const canonical = canonicalKeyFor(title);
    let key;
    if (canonical && !used.has(canonical)) {
      key = canonical;
      used.add(key);
    } else {
      key = uniqueKey(slugify(title, `Cot${c}`), used);
    }
    columns.push({
      key,
      title,
      ...inferred,
      width: colWidth ? Math.round(colWidth * 100) / 100 : inferred.width,
    });
  }
  // Chỉ cột điểm đầu tiên giữ khung medium (đúng bản gốc)
  let scoreSeen = false;
  for (const col of columns) {
    if (col.type === 'score') {
      if (scoreSeen) col.emphasis = false;
      scoreSeen = true;
    }
  }

  // 2) Trích meta từ các hàng phía trên header (nếu là khuôn CT2903)
  const meta = { ...DEFAULT_META };
  let hasTemplateMeta = false;
  for (let r = 1; r < headerRow; r++) {
    const vals = rowValues(r);
    for (let c = 1; c < vals.length; c++) {
      const text = String(vals[c] == null ? '' : vals[c]).trim();
      if (!text) continue;
      const f = fold(text);
      const below = (rr) => String(rowValues(rr)[c] || '').trim();
      if (f.includes('truong dai hoc') || f.includes('hoc vien')) {
        meta.schoolLeft1 = text;
        meta.schoolLeft2 = below(r + 1) || meta.schoolLeft2;
        hasTemplateMeta = true;
      } else if (f.includes('cong hoa xa hoi')) {
        meta.nation1 = text;
        meta.nation2 = below(r + 1) || meta.nation2;
        hasTemplateMeta = true;
      } else if (f.includes('phong dao tao')) {
        meta.department = text;
        hasTemplateMeta = true;
      } else if (f.includes('danh sach')) {
        meta.title = text;
        hasTemplateMeta = true;
      } else if (f.startsWith('lop')) {
        meta.classLine = text;
        hasTemplateMeta = true;
      } else if (f.includes('nam hoc')) {
        meta.yearLine = text;
        hasTemplateMeta = true;
      }
    }
  }
  if (!hasTemplateMeta) {
    // File bảng thô (header ở hàng 1): giữ meta khuôn CT2903 mặc định
    // nhưng thử suy lớp từ cột "Lớp" ở dữ liệu.
    meta.title = 'DANH SÁCH ĐIỂM RÈN LUYỆN';
  }

  // 3) Dữ liệu: từ hàng dưới header, dừng ở hàng trống đầu tiên sau khi đã có dữ liệu
  const rows = [];
  for (let r = headerRow + 1; r <= (ws.rowCount || 0); r++) {
    const vals = rowValues(r);
    const slice = vals.slice(firstCol, lastCol + 1);
    const allEmpty = slice.every((v) => v === '' || v == null);
    if (allEmpty) {
      if (rows.length > 0) break;
      continue;
    }
    const row = {};
    columns.forEach((col, i) => {
      let v = slice[i];
      if (typeof v === 'string') v = v.trim();
      if (v == null) v = '';
      row[col.key] = v;
    });
    rows.push(row);
    if (rows.length >= 5000) break;
  }

  // Suy tên sheet + dòng LỚP nếu meta chưa khớp dữ liệu
  const classCol = columns.find((c) => fold(c.title) === 'lop');
  if (classCol && rows.length) {
    const firstClass = String(rows[0][classCol.key] || '').trim();
    if (firstClass && fold(meta.classLine).startsWith('lop')) {
      // Giữ nguyên classLine của khuôn nếu đã có; chỉ dùng khi là bảng thô
      if (!hasTemplateMeta) meta.classLine = `LỚP: ${firstClass}`;
    }
  }

  const sheetName = (ws.name || '').trim() || meta.classLine.replace(/^LỚP\s*:\s*/i, '').trim();

  return sanitizeState({ meta, columns, rows, sheetName });
}

module.exports = {
  buildWorkbook,
  parseWorkbook,
  sanitizeState,
  fold,
  slugify,
  colLetter,
  DEFAULT_META,
  HEADER_ROW,
  FIRST_DATA_ROW,
};
