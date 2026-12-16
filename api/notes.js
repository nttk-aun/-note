// Vercel function: the notebook stored as one private notes.xlsx in Vercel Blob, shared by every device.
// Needs BLOB_READ_WRITE_TOKEN (set by connecting a Blob store) and NOTE_PASSWORD (set by you).
const fs = require('fs');
const path = require('path');
const { get, put, BlobPreconditionFailedError } = require('@vercel/blob');
const { fromXlsx, toXlsx, parsePatch, merge } = require('../lib/notes');

const NAME = 'notes.xlsx';
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function load() {
  const r = await get(NAME, { access: 'private', useCache: false });
  if (!r) { // first run: start from the notes.xlsx committed in the repo
    const seed = path.join(process.cwd(), 'data', 'notes.xlsx');
    return { notes: fs.existsSync(seed) ? await fromXlsx(fs.readFileSync(seed)) : [], etag: null };
  }
  return { notes: await fromXlsx(Buffer.from(await new Response(r.stream).arrayBuffer())), etag: r.blob.etag };
}

module.exports = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  const pass = process.env.NOTE_PASSWORD;
  if (!pass) return res.status(500).json({ error: 'ยังไม่ได้ตั้งรหัสสมุด (NOTE_PASSWORD) ใน Vercel' });
  if (req.headers['x-note-key'] !== pass) return res.status(401).json({ error: 'รหัสไม่ถูกต้อง' });
  try {
    if (req.method === 'GET') return res.status(200).json((await load()).notes);
    if (req.method !== 'PUT') return res.status(405).json({ error: 'method not allowed' });
    let patch;
    try { patch = parsePatch(typeof req.body === 'string' ? JSON.parse(req.body) : req.body); }
    catch (e) { return res.status(400).json({ error: e.message }); }
    for (let tries = 0; tries < 3; tries++) {
      const { notes, etag } = await load();
      const next = merge(notes, patch);
      try {
        await put(NAME, await toXlsx(next), { access: 'private', contentType: XLSX, addRandomSuffix: false, allowOverwrite: true, ...(etag && { ifMatch: etag }) });
        return res.status(200).json(next);
      } catch (e) {
        if (!(e instanceof BlobPreconditionFailedError)) throw e; // another device saved in between: reload and merge again
      }
    }
    return res.status(409).json({ error: 'มีการบันทึกพร้อมกันหลายเครื่อง กำลังลองใหม่' });
  } catch (e) {
    console.error(e);
    return res.status(500).json({ error: 'บันทึกไม่สำเร็จ' });
  }
};
