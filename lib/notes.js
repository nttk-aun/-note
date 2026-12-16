// Shared by server.js (local file) and api/notes.js (Vercel Blob): notes <-> .xlsx, validation, merge.
const ExcelJS = require('exceljs');
const crypto = require('crypto');

// 6-digit notebook code, kept only as sha256('note:' + code); same value in public/index.html
const CODE_HASH = '201f1ce5601a4171ab7bb4e9a1ae0bfbca038940622507369cf316bed07b079b';
const checkKey = key => crypto.createHash('sha256').update('note:' + String(key ?? '')).digest('hex') === CODE_HASH;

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

// cell value -> plain text (handles rich text / hyperlinks the user may add in Excel)
const text = v => v == null ? '' : typeof v !== 'object' ? String(v)
  : v.richText ? v.richText.map(t => t.text).join('') : String(v.text ?? v.result ?? '');

async function fromXlsx(buffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const ws = wb.worksheets[0];
  const notes = [];
  ws?.eachRow((row, r) => {
    if (r === 1) return;
    const c = i => text(row.getCell(i).value);
    const n = { id: c(1), type: c(2) === 'เพลง' ? 'song' : 'note', title: c(3), artist: c(4), key: c(5), body: c(6) };
    if (!n.id && !n.title && !n.body) return; // skip blank rows, keep empty pages made in the web
    const u = row.getCell(7).value;
    n.updated = u instanceof Date ? u.getTime() : Date.now();
    n.id ||= 'x' + Date.now().toString(36) + r; // rows typed straight into Excel have no id
    notes.push(n);
  });
  return notes;
}

async function toXlsx(notes) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('สมุด', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = COLUMNS;
  for (const n of notes) ws.addRow({ ...n, type: n.type === 'song' ? 'เพลง' : 'บันทึก', updated: new Date(n.updated) });
  const head = ws.getRow(1);
  head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF161616' } };
  ws.getColumn('body').alignment = { wrapText: true, vertical: 'top' };
  ws.getColumn('updated').numFmt = 'yyyy-mm-dd hh:mm';
  return Buffer.from(await wb.xlsx.writeBuffer());
}

function cleanNote(n) {
  const s = k => String(n?.[k] ?? '');
  const out = { id: s('id'), type: n?.type === 'song' ? 'song' : 'note', title: s('title'), artist: s('artist'), key: s('key'), body: s('body'), updated: Number(n?.updated) || Date.now() };
  if (!out.id) throw new Error('ไม่มี id');
  if (Object.values(out).some(v => typeof v === 'string' && v.length > MAX_CELL))
    throw new Error(`"${out.title || 'ไม่มีชื่อ'}" ยาวเกิน ${MAX_CELL.toLocaleString()} ตัวอักษร ซึ่ง Excel เก็บในช่องเดียวไม่ได้`);
  return out;
}

// request body: { changed: [note...], deleted: [id...] }
function parsePatch(body) {
  if (!body || !Array.isArray(body.changed) || !Array.isArray(body.deleted)) throw new Error('รูปแบบข้อมูลไม่ถูกต้อง');
  return { changed: body.changed.map(cleanNote), deleted: body.deleted.map(String) };
}

// apply one device's edits on top of the stored notes, so devices never wipe each other's pages
function merge(current, { changed, deleted }) {
  const gone = new Set(deleted);
  const incoming = new Map(changed.map(n => [n.id, n]));
  const out = current.filter(n => !gone.has(n.id)).map(n => {
    const c = incoming.get(n.id);
    if (!c) return n;
    incoming.delete(n.id);
    return c.updated >= n.updated ? c : n; // keep the newer edit
  });
  return out.concat([...incoming.values()].filter(n => !gone.has(n.id)));
}

module.exports = { fromXlsx, toXlsx, parsePatch, merge, checkKey };
