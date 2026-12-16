// สมุดจด: เสิร์ฟหน้าเว็บจาก public/ และเก็บข้อมูลทั้งหมดใน data/notes.xlsx
const http = require('http');
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

const PORT = Number(process.env.PORT) || 3000;
const PUBLIC = path.join(__dirname, 'public');
const FILE = path.join(__dirname, 'data', 'notes.xlsx');
const MAX_CELL = 32767; // Excel limit per cell
const COLUMNS = [
  { header: 'id', key: 'id', width: 12 },
  { header: 'ประเภท', key: 'type', width: 10 },
  { header: 'ชื่อ', key: 'title', width: 32 },
  { header: 'ศิลปิน', key: 'artist', width: 22 },
  { header: 'คีย์', key: 'key', width: 8 },
  { header: 'เนื้อหา', key: 'body', width: 80 },
  { header: 'แก้ไขล่าสุด', key: 'updated', width: 18 },
];
const MIME = { '.html': 'text/html; charset=utf-8', '.css': 'text/css', '.js': 'text/javascript', '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon' };

// cell value -> plain text (handles rich text / hyperlinks the user may add in Excel)
const text = v => v == null ? '' : typeof v !== 'object' ? String(v)
  : v.richText ? v.richText.map(t => t.text).join('') : String(v.text ?? v.result ?? '');

async function readNotes() {
  if (!fs.existsSync(FILE)) return [];
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(FILE);
  const ws = wb.worksheets[0];
  const notes = [];
  ws?.eachRow((row, r) => {
    if (r === 1) return;
    const c = i => text(row.getCell(i).value);
    const n = { id: c(1), type: c(2) === 'เพลง' ? 'song' : 'note', title: c(3), artist: c(4), key: c(5), body: c(6) };
    if (!n.title && !n.body) return;
    const u = row.getCell(7).value;
    n.updated = u instanceof Date ? u.getTime() : Date.now();
    n.id ||= 'x' + Date.now().toString(36) + r; // rows typed straight into Excel have no id
    notes.push(n);
  });
  return notes;
}

async function writeNotes(notes) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('สมุด', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = COLUMNS;
  for (const n of notes) ws.addRow({ ...n, type: n.type === 'song' ? 'เพลง' : 'บันทึก', updated: new Date(n.updated) });
  const head = ws.getRow(1);
  head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF6B2D2A' } };
  ws.getColumn('body').alignment = { wrapText: true, vertical: 'top' };
  ws.getColumn('updated').numFmt = 'yyyy-mm-dd hh:mm';
  // write to a temp file then rename, so a crash never leaves a half-written notes.xlsx
  const tmp = FILE + '.tmp';
  await wb.xlsx.writeFile(tmp);
  try { fs.renameSync(tmp, FILE); } catch (e) { fs.rmSync(tmp, { force: true }); throw e; }
}

function clean(list) {
  if (!Array.isArray(list)) throw new Error('ข้อมูลต้องเป็นรายการ');
  return list.map(n => {
    const s = k => String(n?.[k] ?? '');
    const out = { id: s('id'), type: n?.type === 'song' ? 'song' : 'note', title: s('title'), artist: s('artist'), key: s('key'), body: s('body'), updated: Number(n?.updated) || Date.now() };
    if (Object.values(out).some(v => typeof v === 'string' && v.length > MAX_CELL))
      throw new Error(`"${out.title || 'ไม่มีชื่อ'}" ยาวเกิน ${MAX_CELL.toLocaleString()} ตัวอักษร ซึ่ง Excel เก็บในช่องเดียวไม่ได้`);
    return out;
  });
}

const send = (res, code, body, type = 'application/json; charset=utf-8') =>
  res.writeHead(code, { 'Content-Type': type, 'Cache-Control': 'no-store' }).end(type.startsWith('application/json') ? JSON.stringify(body) : body);

let queue = Promise.resolve(); // one write at a time

http.createServer(async (req, res) => {
  const url = decodeURIComponent(req.url.split('?')[0]);
  try {
    if (url === '/api/notes' && req.method === 'GET') return send(res, 200, await readNotes());
    if (url === '/api/notes' && req.method === 'PUT') {
      let raw = '';
      for await (const chunk of req) { raw += chunk; if (raw.length > 20e6) return send(res, 413, { error: 'ข้อมูลใหญ่เกินไป' }); }
      let notes;
      try { notes = clean(JSON.parse(raw)); } catch (e) { return send(res, 400, { error: e.message }); }
      const job = queue.then(() => writeNotes(notes));
      queue = job.catch(() => {});
      try { await job; } catch (e) {
        if (['EBUSY', 'EPERM', 'EACCES'].includes(e.code))
          return send(res, 423, { error: 'ไฟล์สมุดเปิดอยู่ใน Excel ปิดก่อนแล้วจะบันทึกให้เอง' });
        throw e;
      }
      return send(res, 200, { ok: true, count: notes.length });
    }
    if (req.method !== 'GET') return send(res, 405, { error: 'method not allowed' });
    const file = path.join(PUBLIC, url === '/' ? 'index.html' : url);
    if (!file.startsWith(PUBLIC + path.sep)) return send(res, 403, 'forbidden', 'text/plain');
    fs.readFile(file, (err, data) => err ? send(res, 404, 'not found', 'text/plain')
      : send(res, 200, data, MIME[path.extname(file)] || 'application/octet-stream'));
  } catch (e) {
    console.error(e);
    send(res, 500, { error: 'เซิร์ฟเวอร์ผิดพลาด: ' + e.message });
  }
}).listen(PORT, '127.0.0.1', () => {
  fs.mkdirSync(path.dirname(FILE), { recursive: true });
  console.log(`สมุดจดพร้อมแล้ว: http://localhost:${PORT}  (ข้อมูลอยู่ที่ ${FILE})`);
});
