// Runs the real googleapis client against a small fake Drive server.
import { test, before, after, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { createHash } from 'node:crypto';
import { request } from 'gaxios';
import { applyEdits, readTextFile, updateTextFile } from '../tools/text.js';

let server, file, uploads, auth;
const md5 = (b) => createHash('md5').update(b).digest('hex');
const meta = () => ({ id: 'abc', name: file.name, mimeType: file.mimeType, size: String(file.bytes.length), md5Checksum: md5(file.bytes), webViewLink: 'https://drive.google.com/file/d/abc/view' });

before(async () => {
  server = http.createServer((req, res) => {
    const url = new URL(req.url, 'http://x');
    const json = (o) => { res.setHeader('content-type', 'application/json'); res.end(JSON.stringify(o)); };
    if (req.method === 'GET' && url.pathname.endsWith('/files/abc')) {
      if (url.searchParams.get('alt') === 'media') { res.setHeader('content-type', file.mimeType); return res.end(file.bytes); }
      return json(meta());
    }
    if (req.method === 'PATCH' && url.pathname.endsWith('/files/abc')) {
      const chunks = [];
      req.on('data', (c) => chunks.push(c));
      req.on('end', () => {
        uploads.push({ type: req.headers['content-type'], path: url.pathname });
        file.bytes = Buffer.concat(chunks);
        json(meta());
      });
      return;
    }
    res.statusCode = 404; json({ error: { message: 'not found' } });
  });
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  // googleapis sends every call through auth.request, so point that at the fake server.
  const base = `http://127.0.0.1:${server.address().port}`;
  auth = { request: (o) => request({ ...o, url: String(o.url).replace('https://www.googleapis.com', base) }) };
});
after(() => server.close());
beforeEach(() => { uploads = []; file = { name: 'Notes.md', mimeType: 'text/markdown', bytes: Buffer.from('# Títle\r\n- one\r\n- two\r\n') }; });

const read = async () => {
  const out = await readTextFile(auth, { fileId: 'https://drive.google.com/file/d/abc/view' });
  return { version: out.match(/Version: (\w+)/)[1], text: out.split('--- content ---\n')[1] };
};

test('read returns exact content and a version', async () => {
  const r = await read();
  assert.equal(r.text, '# Títle\r\n- one\r\n- two\r\n');
  assert.equal(r.version, md5(file.bytes));
});

test('edits save in place, keep type and line endings, and chain', async () => {
  const { version } = await read();
  const out = await updateTextFile(auth, { fileId: 'abc', version, edits: [{ oldText: '- one', newText: '- 1 → $&' }] });
  assert.equal(file.bytes.toString(), '# Títle\r\n- 1 → $&\r\n- two\r\n');
  assert.equal(uploads[0].type, 'text/markdown');
  assert.match(uploads[0].path, /^\/upload\/drive\/v3\/files\/abc$/);
  const next = out.match(/Version: (\w+)/)[1];
  await updateTextFile(auth, { fileId: 'abc', version: next, content: 'new\n' });
  assert.equal(file.bytes.toString(), 'new\n');
});

test('a stale version is refused', async () => {
  const { version } = await read();
  file.bytes = Buffer.from('someone else wrote this');
  await assert.rejects(updateTextFile(auth, { fileId: 'abc', version, content: 'x' }), /has changed since/);
  assert.equal(uploads.length, 0);
});

test('a failing edit saves nothing', async () => {
  const { version } = await read();
  await assert.rejects(updateTextFile(auth, { fileId: 'abc', version, edits: [{ oldText: 'one', newText: '1' }, { oldText: 'nope', newText: '' }] }), /Edit 2: oldText was not found/);
  assert.equal(uploads.length, 0);
});

test('bad arguments, empty results and no-ops do not write', async () => {
  const { version, text } = await read();
  await assert.rejects(updateTextFile(auth, { fileId: 'abc', content: 'x' }), /version is required/);
  await assert.rejects(updateTextFile(auth, { fileId: 'abc', version }), /either edits or content/);
  await assert.rejects(updateTextFile(auth, { fileId: 'abc', version, content: '' }), /empty file/);
  assert.match(await updateTextFile(auth, { fileId: 'abc', version, content: text }), /No change/);
  assert.equal(uploads.length, 0);
});

test('Google-native and binary files are refused', async () => {
  file.mimeType = 'application/vnd.google-apps.document';
  await assert.rejects(read(), /Google-native/);
  file.mimeType = 'application/pdf';
  file.bytes = Buffer.from([0xff, 0xfe, 0x00]);
  await assert.rejects(read(), /not UTF-8/);
});

test('a BOM survives an edit', async () => {
  file.bytes = Buffer.from('\ufeffhello');
  const { version } = await read();
  await updateTextFile(auth, { fileId: 'abc', version, edits: [{ oldText: 'hello', newText: 'bye' }] });
  assert.equal(file.bytes.toString(), '\ufeffbye');
});

test('applyEdits needs a unique match unless replaceAll', () => {
  assert.throws(() => applyEdits('a a', [{ oldText: 'a', newText: 'b' }]), /more than once/);
  assert.equal(applyEdits('a a', [{ oldText: 'a', newText: 'b', replaceAll: true }]), 'b b');
});
