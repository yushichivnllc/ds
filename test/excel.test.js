'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

const { buildWorkbook, parseWorkbook, sanitizeState } = require('../src/excel');
const { getTemplateState } = require('../src/template');
const app = require('../server');

async function withServer(fn) {
  const server = app.listen(0);
  const port = server.address().port;
  try {
    await fn(`http://127.0.0.1:${port}`);
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
}

test('mẫu CT2903: 8 cột, 32 sinh viên, tiêu đề đúng file gốc', () => {
  const s = getTemplateState();
  assert.equal(s.sheetName, 'CT2903');
  assert.equal(s.rows.length, 32);
  assert.equal(s.columns.length, 8);
  assert.match(s.meta.title, /ĐIỂM RÈN LUYỆN/);
  assert.equal(s.meta.classLine, 'LỚP: CT2903');
  assert.equal(s.columns[7].title, 'Điểm rèn luyện');
  assert.equal(s.columns[7].emphasis, true);
  assert.equal(s.rows[0].maSV, '2512101108');
  assert.equal(s.rows[0].diemRenLuyen, 65);
  assert.equal(s.rows[31].ten, 'Yến');
});

test('xuất .xlsx rồi đọc lại: giữ nguyên khuôn, header và dữ liệu', async () => {
  const buffer = await buildWorkbook(getTemplateState());
  assert.equal(buffer[0], 0x50); // PK zip
  const back = await parseWorkbook(buffer);
  assert.equal(back.rows.length, 32);
  assert.equal(back.columns.length, 8);
  assert.equal(back.meta.title, 'DANH SÁCH ĐIỂM RÈN LUYỆN');
  assert.equal(back.meta.classLine, 'LỚP: CT2903');
  assert.equal(back.meta.yearLine, 'NĂM HỌC 2026-2027');
  assert.match(back.meta.schoolLeft1, /TRƯỜNG ĐẠI HỌC/);
  assert.match(back.meta.nation1, /CỘNG HOÀ/);
  assert.equal(back.columns[1].title, 'Mã SV');
  assert.equal(back.columns[7].title, 'Điểm rèn luyện');
  assert.equal(back.rows[0].maSV, '2512101108');
  assert.equal(back.rows[0].hoVa, 'Vũ Thị Ngọc');
  assert.equal(back.rows[6].diemRenLuyen, 97);
  assert.equal(back.rows[31].gioiTinh, 'Nữ');
});

test('thêm cột + đổi tiêu đề Điểm rèn luyện: xuất ra vẫn đúng', async () => {
  const s = getTemplateState();
  s.columns.find((c) => c.key === 'diemRenLuyen').title = 'Điểm rèn luyện HK1';
  s.columns.splice(8, 0, {
    key: 'xepLoai', title: 'Xếp loại', type: 'text', align: 'center', width: 16, emphasis: false,
  });
  s.rows.forEach((r) => { r.xepLoai = 'Khá'; });
  s.rows[0].diemRenLuyen = 88;

  const back = await parseWorkbook(await buildWorkbook(s));
  assert.equal(back.columns.length, 9);
  assert.equal(back.columns[7].title, 'Điểm rèn luyện HK1');
  assert.equal(back.columns[8].title, 'Xếp loại');
  assert.equal(back.rows[0][back.columns[8].key], 'Khá');
  assert.equal(back.rows[0].diemRenLuyen, 88);
  assert.equal(back.rows.length, 32);
});

test('đọc lại file mẫu gốc trên Drive (drl (1).xlsx)', async () => {
  const p = path.join(__dirname, '..', 'samples', 'drl-CT2903-mau-goc.xlsx');
  const buffer = fs.readFileSync(p);
  const s = await parseWorkbook(buffer);
  assert.equal(s.columns.length, 8);
  assert.equal(s.rows.length, 32);
  assert.equal(s.meta.classLine, 'LỚP: CT2903');
  assert.equal(s.columns.map((c) => c.title).join('|'), 'Stt|Mã SV|Lớp|Họ và|Tên|Ngày sinh|GT|Điểm rèn luyện');
  assert.equal(s.rows[1].hoVa, 'Nguyễn Tiến');
  assert.equal(s.rows[1].ten, 'Đạt');
});

test('sanitizeState: chặn bảng rỗng và khóa key trùng', () => {
  assert.throws(() => sanitizeState({ columns: [], rows: [] }), /ít nhất 1 cột/);
  const s = sanitizeState({
    columns: [
      { key: 'a', title: 'Điểm', type: 'score' },
      { key: 'a', title: 'Điểm', type: 'score' },
    ],
    rows: [{ a: 10 }],
    meta: {},
    sheetName: 'CT:2903/test',
  });
  assert.notEqual(s.columns[0].key, s.columns[1].key);
  assert.equal(s.sheetName.includes(':'), false);
  assert.equal(s.sheetName.includes('/'), false);
});

test('API: /api/template, /api/sample.xlsx, /api/export, /api/import', async () => {
  await withServer(async (base) => {
    const tplRes = await fetch(`${base}/api/template`);
    assert.equal(tplRes.status, 200);
    const tpl = await tplRes.json();
    assert.equal(tpl.rows.length, 32);

    const sampleRes = await fetch(`${base}/api/sample.xlsx`);
    assert.equal(sampleRes.status, 200);
    const sampleBuf = Buffer.from(await sampleRes.arrayBuffer());
    const parsedSample = await parseWorkbook(sampleBuf);
    assert.equal(parsedSample.rows.length, 32);

    const modified = getTemplateState();
    modified.columns.find((c) => c.key === 'diemRenLuyen').title = 'Điểm rèn luyện đã đổi';
    modified.rows[0].diemRenLuyen = 91;
    const expRes = await fetch(`${base}/api/export`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ state: modified, fileName: 'test-xuat' }),
    });
    assert.equal(expRes.status, 200);
    assert.match(expRes.headers.get('content-disposition') || '', /test-xuat\.xlsx/);
    const expBuf = Buffer.from(await expRes.arrayBuffer());
    const parsedExp = await parseWorkbook(expBuf);
    assert.equal(parsedExp.columns[7].title, 'Điểm rèn luyện đã đổi');
    assert.equal(parsedExp.rows[0].diemRenLuyen, 91);

    // Import lại chính file vừa xuất phải cho state tương đương
    const form = new FormData();
    form.append('file', new Blob([expBuf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'danh-sach.xlsx');
    const impRes = await fetch(`${base}/api/import`, { method: 'POST', body: form });
    assert.equal(impRes.status, 200);
    const imp = await impRes.json();
    assert.equal(imp.ok, true);
    assert.equal(imp.state.rows.length, 32);
    assert.equal(imp.state.columns[7].title, 'Điểm rèn luyện đã đổi');

    // Import file không phải xlsx -> 400
    const badForm = new FormData();
    badForm.append('file', new Blob(['hello'], { type: 'text/plain' }), 'sai.txt');
    const badRes = await fetch(`${base}/api/import`, { method: 'POST', body: badForm });
    assert.equal(badRes.status, 400);
  });
});
