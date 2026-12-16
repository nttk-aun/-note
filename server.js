// สมุดจด (ใช้ในเครื่อง): เสิร์ฟหน้าเว็บจาก public/ และเก็บข้อมูลทั้งหมดใน data/notes.xlsx
// บน Vercel ใช้ api/notes.js แทน (เก็บใน Vercel Blob)
const http = require('http');
const fs = require('fs');
const path = require('path');
const { fromXlsx, toXlsx, parsePatch, merge, checkKey } = require('./lib/notes');

const PORT = Number(process.env.PORT) || 3000;
const PUBLIC = path.join(__dirname, 'public');
const FILE = path.join(__dirname, 'data', 'notes.xlsx');
const MIME = { '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.js': 'text/javascript', '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon' };

const readNotes = async () => fs.existsSync(FILE) ? fromXlsx(fs.readFileSync(FILE)) : [];

async function writeNotes(notes) {
  // write to a temp file then rename, so a crash never leaves a half-written notes.xlsx
  const tmp = FILE + '.tmp';
  fs.writeFileSync(tmp, await toXlsx(notes));
  try { fs.renameSync(tmp, FILE); } catch (e) { fs.rmSync(tmp, { force: true }); throw e; }
}

const send = (res, code, body, type = 'application/json; charset=utf-8') =>
  res.writeHead(code, { 'Content-Type': type, 'Cache-Control': 'no-store' }).end(type.startsWith('application/json') ? JSON.stringify(body) : body);

let queue = Promise.resolve(); // one read-merge-write at a time

http.createServer(async (req, res) => {
  const url = decodeURIComponent(req.url.split('?')[0]);
  try {
    if (url === '/api/notes' && !checkKey(req.headers['x-note-key'])) return send(res, 401, { error: 'รหัสไม่ถูกต้อง' });
    if (url === '/api/notes' && req.method === 'GET') return send(res, 200, await readNotes());
    if (url === '/api/notes' && req.method === 'PUT') {
      let raw = '';
      for await (const chunk of req) { raw += chunk; if (raw.length > 20e6) return send(res, 413, { error: 'ข้อมูลใหญ่เกินไป' }); }
      let patch;
      try { patch = parsePatch(JSON.parse(raw)); } catch (e) { return send(res, 400, { error: e.message }); }
      const job = queue.then(async () => { const next = merge(await readNotes(), patch); await writeNotes(next); return next; });
      queue = job.catch(() => {});
      try { return send(res, 200, await job); } catch (e) {
        if (['EBUSY', 'EPERM', 'EACCES'].includes(e.code))
          return send(res, 423, { error: 'ไฟล์สมุดเปิดอยู่ใน Excel ปิดก่อนแล้วจะบันทึกให้เอง' });
        throw e;
      }
    }
    if (req.method !== 'GET') return send(res, 405, { error: 'method not allowed' });
    const file = path.join(PUBLIC, url === '/' ? 'index.html' : url);
    if (!file.startsWith(PUBLIC + path.sep)) return send(res, 403, 'forbidden', 'text/plain');
    fs.readFile(file, (err, data) => err ? send(res, 404, 'not found', 'text/plain')
      : send(res, 200, data, MIME[path.extname(file)] || 'application/octet-stream'));
  } catch (e) {
    console.error(e);
    send(res, 500, { error: 'บันทึกไม่สำเร็จ: ' + e.message });
  }
}).listen(PORT, '127.0.0.1', () => {
  fs.mkdirSync(path.dirname(FILE), { recursive: true });
  console.log(`สมุดจดพร้อมแล้ว: http://localhost:${PORT}  (ข้อมูลอยู่ที่ ${FILE})`);
});
