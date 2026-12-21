'use strict';

/**
 * Excel Auto — Web Node.js tự động hóa danh sách lớp / điểm rèn luyện.
 *
 *   GET  /api/template        -> state mẫu CT2903 (JSON) để web nạp sẵn
 *   GET  /api/sample.xlsx     -> file .xlsx mẫu đúng khuôn (tải về dùng luôn)
 *   POST /api/import          -> tải lên .xlsx khuôn của bạn, nhận về state JSON
 *   POST /api/export          -> gửi state đã sửa, nhận về .xlsx đúng định dạng
 *   GET  /                    -> giao diện web (public/)
 */

const path = require('path');
const express = require('express');
const multer = require('multer');

const { buildWorkbook, parseWorkbook, sanitizeState } = require('./src/excel');
const { getTemplateState } = require('./src/template');

const app = express();
const PORT = process.env.PORT || 3000;

app.disable('x-powered-by');
app.use(express.json({ limit: '6mb' }));
app.use(express.static(path.join(__dirname, 'public'), { maxAge: 0 }));

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 5 * 1024 * 1024 },
  fileFilter: (req, file, cb) => {
    const okName = /\.xlsx$/i.test(file.originalname || '');
    const okMime =
      file.mimetype === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
      file.mimetype === 'application/octet-stream' ||
      file.mimetype === 'application/zip';
    if (okName && okMime) cb(null, true);
    else cb(new Error('Chỉ chấp nhận file .xlsx'));
  },
});

function asyncRoute(fn) {
  return (req, res, next) => Promise.resolve(fn(req, res, next)).catch(next);
}

app.get('/api/health', (req, res) => {
  res.json({ ok: true, service: 'excel-auto-danh-sach-lop', template: 'CT2903' });
});

app.get('/api/template', (req, res) => {
  res.json(getTemplateState());
});

app.get(
  '/api/sample.xlsx',
  asyncRoute(async (req, res) => {
    const buffer = await buildWorkbook(getTemplateState());
    res
      .type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
      .set('Content-Disposition', 'attachment; filename="danh-sach-CT2903-mau.xlsx"')
      .send(buffer);
  })
);

app.post(
  '/api/import',
  (req, res, next) => {
    upload.single('file')(req, res, (err) => {
      if (err) {
        const status = err.code === 'LIMIT_FILE_SIZE' ? 413 : 400;
        return res.status(status).json({
          error:
            err.code === 'LIMIT_FILE_SIZE'
              ? 'File vượt quá 5MB.'
              : err.message || 'File tải lên không hợp lệ.',
        });
      }
      next();
    });
  },
  asyncRoute(async (req, res) => {
    if (!req.file) return res.status(400).json({ error: 'Thiếu file .xlsx.' });
    const state = await parseWorkbook(req.file.buffer);
    res.json({ ok: true, fileName: req.file.originalname, state });
  })
);

app.post(
  '/api/export',
  asyncRoute(async (req, res) => {
    const state = sanitizeState(req.body && req.body.state ? req.body.state : req.body);
    const buffer = await buildWorkbook(state);
    const requested = String(req.body.fileName || '').trim();
    const safeName = (requested || `danh-sach-${state.sheetName}`)
      .replace(/[\\/:*?"<>|]+/g, '-')
      .replace(/\s+/g, '-')
      .replace(/\.xlsx$/i, '');
    res
      .type('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
      .set('Content-Disposition', `attachment; filename="${encodeURIComponent(safeName)}.xlsx"`)
      .send(buffer);
  })
);

// eslint-disable-next-line no-unused-vars
app.use((err, req, res, next) => {
  console.error(err);
  const status = err.status || (err.message && /không hợp lệ|tối đa|ít nhất|định dạng|Không tìm thấy/.test(err.message) ? 400 : 500);
  res.status(status).json({
    error: status === 500 ? 'Có lỗi ở máy chủ khi xử lý file Excel.' : err.message,
  });
});

if (require.main === module) {
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Excel Auto đang chạy tại http://0.0.0.0:${PORT}`);
  });
}

module.exports = app;
