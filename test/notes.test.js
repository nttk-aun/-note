const test = require('node:test');
const assert = require('node:assert');
const { merge, parsePatch, toXlsx, fromXlsx } = require('../lib/notes');

const n = (id, updated, title = id) => ({ id, type: 'note', title, artist: '', key: '', body: '', updated });

test('merge keeps pages from other devices, newer edit wins, deletes stick', () => {
  const stored = [n('a', 1), n('b', 1), n('c', 1)];
  const out = merge(stored, { changed: [n('b', 2, 'B2'), n('a', 0, 'old'), n('d', 3)], deleted: ['c'] });
  assert.deepStrictEqual(out.map(x => [x.id, x.title]), [['a', 'a'], ['b', 'B2'], ['d', 'd']]);
});

test('parsePatch rejects bad bodies', () => {
  assert.throws(() => parsePatch([n('a', 1)]));
  assert.throws(() => parsePatch({ changed: [{ title: 'no id' }], deleted: [] }));
});

test('xlsx round trip keeps Thai text and line breaks', async () => {
  const notes = [{ ...n('a', Date.UTC(2026, 0, 2, 3, 4)), type: 'song', title: 'ลมหนาว', artist: 'ศิลปิน', key: 'G', body: 'G  D\nเนื้อเพลง' }];
  assert.deepStrictEqual(await fromXlsx(await toXlsx(notes)), notes);
});
