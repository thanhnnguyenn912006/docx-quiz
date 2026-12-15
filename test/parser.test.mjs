import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import zlib from 'node:zlib';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const INDEX_HTML_PATH = path.join(__dirname, '..', 'index.html');

function loadAppScript(extraGlobals = {}) {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  const match = html.match(/<script>([\s\S]*?)<\/script>/);
  assert.ok(match, 'index.html must contain an inline <script> block');
  const sandbox = {
    console,
    DecompressionStream,
    ReadableStream,
    Response,
    Blob,
    TextDecoder,
    TextEncoder,
    Uint8Array,
    DataView,
    ArrayBuffer,
    Map,
    Set,
    Error,
    ...extraGlobals,
  };
  vm.createContext(sandbox);
  vm.runInContext(match[1], sandbox, { filename: 'index.html' });
  return sandbox;
}

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const b of bytes) {
    crc ^= b;
    for (let i = 0; i < 8; i++) {
      crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function toArrayBuffer(buf) {
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function buildZipBuffer(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const entry of entries) {
    const nameBytes = Buffer.from(entry.name, 'utf8');
    const rawBytes = Buffer.isBuffer(entry.content)
      ? entry.content
      : Buffer.from(entry.content, 'utf8');
    const method = entry.method ?? 8;
    const compBytes = method === 8 ? zlib.deflateRawSync(rawBytes) : rawBytes;
    const crc = crc32(rawBytes);

    let flags = 0;
    if (entry.encrypted) flags |= 0x0001;
    if (entry.useDataDescriptor) flags |= 0x0008;

    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0, 12);
    local.writeUInt32LE(entry.useDataDescriptor ? 0 : crc, 14);
    local.writeUInt32LE(entry.useDataDescriptor ? 0 : compBytes.length, 18);
    local.writeUInt32LE(entry.useDataDescriptor ? 0 : rawBytes.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(0, 28);
    nameBytes.copy(local, 30);

    const parts = [local, compBytes];
    if (entry.useDataDescriptor) {
      const dd = Buffer.alloc(16);
      dd.writeUInt32LE(0x08074b50, 0);
      dd.writeUInt32LE(crc, 4);
      dd.writeUInt32LE(compBytes.length, 8);
      dd.writeUInt32LE(rawBytes.length, 12);
      parts.push(dd);
    }

    const central = Buffer.alloc(46 + nameBytes.length);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(flags, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(compBytes.length, 20);
    central.writeUInt32LE(rawBytes.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    nameBytes.copy(central, 46);

    for (const p of parts) {
      localParts.push(p);
      offset += p.length;
    }
    centralParts.push(central);
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return toArrayBuffer(Buffer.concat([...localParts, centralBuf, eocd]));
}

test('unzipDocx reads deflated (method 8) and stored (method 0) entries', async () => {
  const app = loadAppScript();
  const zip = buildZipBuffer([
    { name: 'word/document.xml', content: '<w:document>Câu 1</w:document>', method: 8 },
    { name: 'word/styles.xml', content: '<w:styles>Tiếng Việt</w:styles>', method: 0 },
  ]);

  const files = await app.unzipDocx(zip);
  const dec = new TextDecoder('utf-8');
  assert.equal(dec.decode(files.get('word/document.xml')), '<w:document>Câu 1</w:document>');
  assert.equal(dec.decode(files.get('word/styles.xml')), '<w:styles>Tiếng Việt</w:styles>');
});

test('unzipDocx reads entries with Data Descriptors (local header sizes = 0)', async () => {
  const app = loadAppScript();
  const zip = buildZipBuffer([
    {
      name: 'word/document.xml',
      content: '<w:document>Data Descriptor Content</w:document>',
      method: 8,
      useDataDescriptor: true,
    },
  ]);

  const files = await app.unzipDocx(zip);
  assert.equal(
    new TextDecoder('utf-8').decode(files.get('word/document.xml')),
    '<w:document>Data Descriptor Content</w:document>'
  );
});

test('extractDocxXml returns documentXml and optional stylesXml (null when absent)', async () => {
  const app = loadAppScript();
  const withStyles = buildZipBuffer([
    { name: 'word/document.xml', content: '<doc/>' },
    { name: 'word/styles.xml', content: '<styles/>' },
  ]);
  const res1 = await app.extractDocxXml(withStyles);
  assert.deepEqual(structuredClone(res1), { documentXml: '<doc/>', stylesXml: '<styles/>' });

  const withoutStyles = buildZipBuffer([
    { name: 'word/document.xml', content: '<doc2/>' },
  ]);
  const res2 = await app.extractDocxXml(withoutStyles);
  assert.deepEqual(structuredClone(res2), { documentXml: '<doc2/>', stylesXml: null });
});

test('extractDocxXml rejects non-ZIP, OLE2 .doc, truncated ZIP, encrypted ZIP, and ZIP missing word/document.xml', async () => {
  const app = loadAppScript();

  const plainText = toArrayBuffer(Buffer.from('Not a docx file at all', 'utf8'));
  await assert.rejects(() => app.extractDocxXml(plainText), /docx/i);

  const ole2Doc = toArrayBuffer(Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]));
  await assert.rejects(() => app.extractDocxXml(ole2Doc), /\.doc|mật khẩu/i);

  const validZip = buildZipBuffer([{ name: 'word/document.xml', content: '<doc/>' }]);
  const truncated = validZip.slice(0, Math.floor(validZip.byteLength / 2));
  await assert.rejects(() => app.extractDocxXml(truncated), /docx/i);

  const encrypted = buildZipBuffer([
    { name: 'word/document.xml', content: '<doc/>', encrypted: true },
  ]);
  await assert.rejects(() => app.extractDocxXml(encrypted), /mã hóa|không hỗ trợ/i);

  const missingDoc = buildZipBuffer([{ name: 'other.txt', content: 'hello' }]);
  await assert.rejects(() => app.extractDocxXml(missingDoc), /word\/document\.xml/i);
});
