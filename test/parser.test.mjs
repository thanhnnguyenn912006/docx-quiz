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
    btoa,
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

// Minimal XML DOM adapter for Node unit tests matching browser DOMParser's
// localName / nodeType / childNodes / attributes / textContent interface.
function createTestDomParser() {
  const decodeEntities = (s) =>
    s
      .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
      .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');

  function makeElement(rawTag, rawAttrs) {
    const colon = rawTag.indexOf(':');
    const localName = colon >= 0 ? rawTag.slice(colon + 1) : rawTag;
    const attributes = [];
    const attrRe = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    let m;
    while ((m = attrRe.exec(rawAttrs)) !== null) {
      const name = m[1];
      const val = decodeEntities(m[2] ?? m[3] ?? '');
      const c = name.indexOf(':');
      attributes.push({
        name,
        localName: c >= 0 ? name.slice(c + 1) : name,
        value: val,
      });
    }
    const el = {
      nodeType: 1,
      tagName: rawTag,
      localName,
      attributes,
      childNodes: [],
      getAttribute(name) {
        const found = attributes.find((a) => a.name === name);
        return found ? found.value : null;
      },
      get textContent() {
        return this.childNodes.map((n) => n.textContent).join('');
      },
    };
    return el;
  }

  return function parseXml(xmlStr) {
    const cleaned = xmlStr
      .replace(/<\?[\s\S]*?\?>/g, '')
      .replace(/<!--[\s\S]*?-->/g, '');
    const root = { nodeType: 9, childNodes: [], documentElement: null };
    const stack = [root];
    const tokenRe = /<(\/?)([^\s/>]+)([^>]*?)(\/?)>|([^<]+)/g;
    let m;
    while ((m = tokenRe.exec(cleaned)) !== null) {
      const parent = stack[stack.length - 1];
      if (m[5] !== undefined) {
        const text = decodeEntities(m[5]);
        parent.childNodes.push({ nodeType: 3, textContent: text });
      } else if (m[1] === '/') {
        if (stack.length > 1) stack.pop();
      } else {
        const el = makeElement(m[2], m[3] || '');
        parent.childNodes.push(el);
        if (parent === root && !root.documentElement) {
          root.documentElement = el;
        }
        if (m[4] !== '/') {
          stack.push(el);
        }
      }
    }
    return root;
  };
}

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function makeDocxBuffer(bodyInnerXml, stylesXml = null) {
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}"><w:body>${bodyInnerXml}</w:body></w:document>`;
  const entries = [{ name: 'word/document.xml', content: documentXml }];
  if (stylesXml) {
    entries.push({ name: 'word/styles.xml', content: stylesXml });
  }
  return buildZipBuffer(entries);
}

const p = (runsXml, pPrXml = '') =>
  `<w:p>${pPrXml ? `<w:pPr>${pPrXml}</w:pPr>` : ''}${runsXml}</w:p>`;
const r = (text, rPrXml = '') =>
  `<w:r>${rPrXml ? `<w:rPr>${rPrXml}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;

test('parses title, standard Câu N. with A./B./C./D., missing space B.Text, leading space, and 3-option questions', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const docx = makeDocxBuffer([
    p(r('CÂU HỎI TRẮC NGHIỆM MÔN BẢO MẬT', '<w:b/>')),
    p(r('Câu 1. An toàn máy tính là gì?')),
    p(r('A. Là tập hợp các công cụ bảo vệ dữ liệu', '<w:b/>')),
    p(r('B.Nghiên cứu phương pháp bảo vệ')),
    p(r('C. Là bảo vệ máy tính khỏi Virus.')),
    p(r(' D. Là những phần mềm chống Hacker.')),
    p(r('Câu 8. Tấn công bị động là?')),
    p(r('A. Do thám đường truyền')),
    p(r('B. Thay đổi luồng dữ liệu')),
    p(r('D. Giả danh thực thể khác', '<w:b w:val="true"/>')),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.title, 'CÂU HỎI TRẮC NGHIỆM MÔN BẢO MẬT');
  assert.equal(quiz.questions.length, 2);
  assert.equal(quiz.questions[0].number, '1');
  assert.equal(quiz.questions[0].prompt, 'An toàn máy tính là gì?');
  assert.deepEqual(
    quiz.questions[0].options.map((o) => o.label),
    ['A', 'B', 'C', 'D']
  );
  assert.equal(quiz.questions[0].options[1].text, 'Nghiên cứu phương pháp bảo vệ');
  assert.equal(quiz.questions[0].options[3].text, 'Là những phần mềm chống Hacker.');
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);
  assert.equal(quiz.questions[0].warning, null);

  assert.equal(quiz.questions[1].number, '8');
  assert.deepEqual(
    quiz.questions[1].options.map((o) => o.label),
    ['A', 'B', 'D']
  );
  assert.deepEqual(quiz.questions[1].correctIndices, [2]);
  assert.deepEqual(quiz.warnings, []);
});

test('parses Word <w:numPr> auto-numbered options, multi-line Câu 102 prompt, <w:br/> soft breaks, and XML entities', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>';
  const docx = makeDocxBuffer([
    p(r('Câu 84: Trong thuật toán MD5 thì Mi, Ki , &lt;&lt;&lt;s lần lượt là?')),
    p(r('Khối 64-bit'), numPr),
    p(r('Khối 32-bit, &lt;&lt;&lt;s là xoay trái s bit', '<w:b/>'), numPr),
    p(r('   ')),
    p(r('Câu 102: Trong hệ mật mã RSA:')),
    p(r('Chọn p,q là hai số nguyên tố lớn.')),
    p(r('Tính n=p*q, Phi n= (p-1)*(q-1).')),
    p(r('Chọn e phải thoả mãn điều kiện:')),
    p(r('1&lt;e&lt; Phi(n), e và Phi(n) nguyên tố cùng nhau.', '<w:b/>'), numPr),
    p(r('1&lt;e&lt; n, e và Phi(n) nguyên tố cùng nhau.'), numPr),
    p(r('1&lt;e&lt; p'), numPr),
    p(r('1&lt;e&lt; q'), numPr),
    p(
      r('Câu 103: Soft break?') +
        '<w:r><w:br/></w:r>' +
        r('A. Sai') +
        '<w:r><w:br/></w:r>' +
        r('B. Đúng', '<w:b/>')
    ),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.questions.length, 3);
  assert.equal(quiz.questions[0].prompt, 'Trong thuật toán MD5 thì Mi, Ki , <<<s lần lượt là?');
  assert.equal(quiz.questions[0].options[1].text, 'Khối 32-bit, <<<s là xoay trái s bit');
  assert.deepEqual(quiz.questions[0].correctIndices, [1]);

  assert.equal(
    quiz.questions[1].prompt,
    [
      'Trong hệ mật mã RSA:',
      'Chọn p,q là hai số nguyên tố lớn.',
      'Tính n=p*q, Phi n= (p-1)*(q-1).',
      'Chọn e phải thoả mãn điều kiện:',
    ].join('\n')
  );
  assert.equal(quiz.questions[1].options.length, 4);
  assert.equal(
    quiz.questions[1].options[0].text,
    '1<e< Phi(n), e và Phi(n) nguyên tố cùng nhau.'
  );
  assert.deepEqual(quiz.questions[1].correctIndices, [0]);

  assert.equal(quiz.questions[2].number, '103');
  assert.equal(quiz.questions[2].options.length, 2);
  assert.deepEqual(quiz.questions[2].correctIndices, [1]);
});

test('resolves bold from styles.xml basedOn chain, explicit w:val="0" off-override, bCs, bold-only A. prefix, bold prefix on all + short body, and listMarkerBold', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W_NS}">
  <w:style w:type="paragraph" w:styleId="BaseBold">
    <w:rPr><w:b/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ChildBold">
    <w:basedOn w:val="BaseBold"/>
  </w:style>
  <w:style w:type="character" w:styleId="StrongChar">
    <w:rPr><w:b w:val="1"/></w:rPr>
  </w:style>
</w:styles>`;

  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr>';
  const docx = makeDocxBuffer(
    [
      // Q1: style inheritance + explicit w:val="0" turns bold OFF
      p(r('Câu 1. Kế thừa style?')),
      p(r('A. Bị tắt đậm', '<w:b w:val="0"/>'), '<w:pStyle w:val="ChildBold"/>'),
      p(r('B. Đậm qua style'), '<w:pStyle w:val="ChildBold"/>'),
      p(r('C. Không đậm', '<w:b w:val="false"/>')),
      // Q2: bold only on A. prefix
      p(r('Câu 2. Chỉ in đậm chữ cái?')),
      p(r('A. ', '<w:b/>') + r('Đáp án đúng')),
      p(r('B. ') + r('Đáp án sai')),
      // Q3: ALL prefixes A./B./C. are bold, only single-digit body "2" is bold (like Câu 30)
      p(r('Câu 30. Mã hóa cổ điển có mấy phương pháp?')),
      p(r('A. ', '<w:b/>') + r('2', '<w:b/>')),
      p(r('B. ', '<w:b/>') + r('3')),
      p(r('C. ', '<w:b/>') + r('4')),
      // Q4: auto-list marker bold (<w:pPr><w:rPr><w:b/>) + character style + bCs
      p(r('Câu 4. Marker bold?')),
      p(r('Sai'), numPr),
      p(r('Đúng nhờ marker'), numPr + '<w:rPr><w:b/></w:rPr>'),
      p(r('Câu 5. Character style?')),
      p(r('A. Thường')),
      p(r('B. Qua char style', '<w:rStyle w:val="StrongChar"/>')),
      // Q6: orphan <w:bCs/> on Vietnamese/Latin text (Word renders non-bold; reproduces Câu 29/33/37)
      p(r('Câu 6. Chỉ bCs trên đáp án sai?')),
      p(r('A. Đáp án đúng', '<w:b/>')),
      p(r('B. Thường')),
      p(r('C. Dính bCs không đậm thật', '<w:bCs/>')),
    ].join(''),
    stylesXml
  );

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.deepEqual(quiz.questions[0].correctIndices, [1]);
  assert.deepEqual(quiz.questions[1].correctIndices, [0]);
  assert.deepEqual(quiz.questions[2].correctIndices, [0]);
  assert.deepEqual(quiz.questions[3].correctIndices, [1]);
  assert.deepEqual(quiz.questions[4].correctIndices, [1]);
  assert.deepEqual(quiz.questions[5].correctIndices, [0]);
  assert.equal(quiz.questions[5].warning, null);
});

test('handles 0 bold options, all options bolded, and multiple bold options cleanly', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const docx = makeDocxBuffer([
    p(r('Câu 1. Không có đáp án in đậm?')),
    p(r('A. Một')),
    p(r('B. Hai')),
    p(r('Câu 2. Tất cả đều in đậm?')),
    p(r('A. Một', '<w:b/>')),
    p(r('B. Hai', '<w:b/>')),
    p(r('Câu 3. Có 2 đáp án in đậm?')),
    p(r('A. Một', '<w:b/>')),
    p(r('B. Hai')),
    p(r('C. Ba', '<w:b/>')),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.deepEqual(quiz.questions[0].correctIndices, []);
  assert.ok(quiz.questions[0].warning);
  assert.deepEqual(quiz.questions[1].correctIndices, []);
  assert.ok(quiz.questions[1].warning);
  assert.deepEqual(quiz.questions[2].correctIndices, [0, 2]);
  assert.ok(quiz.questions[2].warning);
  assert.ok(quiz.warnings.some((w) => w.includes('Câu 1') && w.includes('Câu 2')));
  assert.ok(quiz.warnings.some((w) => w.includes('Câu 3')));
});

test('parses questions inside Word tables, fallback plain lines without A. or numPr, and throws when 0 questions found', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const tableDocx = makeDocxBuffer(`
    <w:tbl><w:tr><w:tc>
      ${p(r('Câu 1. Trong bảng?'))}
      ${p(r('A. Đúng', '<w:b/>'))}
      ${p(r('B. Sai'))}
    </w:tc></w:tr></w:tbl>
    ${p(r('Câu 2. Dòng thuần không A. không numPr:'))}
    ${p(r('Dòng đề phụ 1:'))}
    ${p(r('Lựa chọn 1'))}
    ${p(r('Lựa chọn 2', '<w:b/>'))}
    ${p(r('Lựa chọn 3'))}
    ${p(r('Lựa chọn 4'))}
  `);

  const quiz = structuredClone(await app.parseDocxBuffer(tableDocx, parseXml));
  assert.equal(quiz.questions.length, 2);
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);
  assert.equal(quiz.questions[1].prompt, 'Dòng thuần không A. không numPr:\nDòng đề phụ 1:');
  assert.equal(quiz.questions[1].options.length, 4);
  assert.deepEqual(quiz.questions[1].correctIndices, [1]);

  const emptyDocx = makeDocxBuffer(p(r('Tài liệu này không có câu trắc nghiệm nào.')));
  await assert.rejects(() => app.parseDocxBuffer(emptyDocx, parseXml), /Không tìm thấy câu hỏi/i);
});

test('selectAnswer grades right and wrong immediately, locks answered question, and ignores repeat clicks', () => {
  const app = loadAppScript();
  const state = app.createQuizState({
    title: 'Demo',
    questions: [
      {
        number: '1',
        prompt: 'Q1',
        options: [
          { label: 'A', text: 'Right' },
          { label: 'B', text: 'Wrong' },
        ],
        correctIndices: [0],
        warning: null,
      },
      {
        number: '2',
        prompt: 'Q2',
        options: [
          { label: 'A', text: 'Wrong' },
          { label: 'B', text: 'Right' },
        ],
        correctIndices: [1],
        warning: null,
      },
    ],
    warnings: [],
  });

  const first = structuredClone(app.selectAnswer(state, 0, 0));
  assert.deepEqual(first, { changed: true, status: 'correct' });

  const repeat = structuredClone(app.selectAnswer(state, 0, 1));
  assert.deepEqual(repeat, { changed: false, status: 'locked' });

  const second = structuredClone(app.selectAnswer(state, 1, 0));
  assert.deepEqual(second, { changed: true, status: 'wrong' });

  const stats = structuredClone(app.getQuizStats(state));
  assert.deepEqual(stats, {
    total: 2,
    gradable: 2,
    answered: 2,
    correct: 1,
    wrong: 1,
    completed: true,
    accuracyPct: 50,
    score10: 5,
  });
});

test('selectAnswer returns ungraded without affecting score when correctIndices is empty, and resetQuiz clears all progress', () => {
  const app = loadAppScript();
  const state = app.createQuizState({
    title: 'Demo',
    questions: [
      {
        number: '1',
        prompt: 'Gradable',
        options: [
          { label: 'A', text: 'Right' },
          { label: 'B', text: 'Wrong' },
        ],
        correctIndices: [0],
        warning: null,
      },
      {
        number: '2',
        prompt: 'Ungraded',
        options: [
          { label: 'A', text: 'One' },
          { label: 'B', text: 'Two' },
        ],
        correctIndices: [],
        warning: 'Không nhận diện được đáp án in đậm trong file.',
      },
    ],
    warnings: [],
  });

  const ungraded = structuredClone(app.selectAnswer(state, 1, 0));
  assert.deepEqual(ungraded, { changed: false, status: 'ungraded' });

  app.selectAnswer(state, 0, 0);
  assert.deepEqual(structuredClone(app.getQuizStats(state)), {
    total: 2,
    gradable: 1,
    answered: 1,
    correct: 1,
    wrong: 0,
    completed: true,
    accuracyPct: 100,
    score10: 10,
  });

  app.resetQuiz(state);
  assert.deepEqual(structuredClone(app.getQuizStats(state)), {
    total: 2,
    gradable: 1,
    answered: 0,
    correct: 0,
    wrong: 0,
    completed: false,
    accuracyPct: 0,
    score10: 0,
  });
  assert.deepEqual(structuredClone(app.selectAnswer(state, 0, 1)), {
    changed: true,
    status: 'wrong',
  });
});

test('ignores invisible paragraph mark <w:pPr><w:rPr><w:b/> on non-list options', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const docx = makeDocxBuffer([
    p(r('Câu 1. Không có đáp án bôi đậm nhưng dính bold ở dấu đoạn?')),
    p(r('A. Lựa chọn 1'), '<w:rPr><w:b/></w:rPr>'),
    p(r('B. Lựa chọn 2')),
    p(r('C. Lựa chọn 3')),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.deepEqual(quiz.questions[0].correctIndices, []);
  assert.ok(quiz.questions[0].warning);
});

test('does not misclassify technical stem tokens (H.264, G.711) as options on <w:numPr> or A./B. questions', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>';
  const docx = makeDocxBuffer([
    p(r('Câu 1: So sánh hai chuẩn sau:')),
    p(r('H.264 dùng cho video.')),
    p(r('G.711 dùng cho thoại.')),
    p(r('Cả hai đều là chuẩn nén đa phương tiện', '<w:b/>'), numPr),
    p(r('Cả hai đều là giao thức định tuyến'), numPr),
    p(r('Câu 2: Xét giao thức bảo mật:')),
    p(r('H.264 không phải giao thức mã hóa.')),
    p(r('A. Đúng', '<w:b/>')),
    p(r('B. Sai')),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.questions[0].prompt, 'So sánh hai chuẩn sau:\nH.264 dùng cho video.\nG.711 dùng cho thoại.');
  assert.equal(quiz.questions[0].options.length, 2);
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);

  assert.equal(quiz.questions[1].prompt, 'Xét giao thức bảo mật:\nH.264 không phải giao thức mã hóa.');
  assert.deepEqual(
    quiz.questions[1].options.map((o) => o.label),
    ['A', 'B']
  );
  assert.deepEqual(quiz.questions[1].correctIndices, [0]);
});

test('does not split a <w:numPr> option starting with "Câu 1 và Câu 2..." into a new question', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr>';
  const docx = makeDocxBuffer([
    p(r('Câu 10: Chọn khẳng định đúng:')),
    p(r('Phương án thứ nhất'), numPr),
    p(r('Phương án thứ hai'), numPr),
    p(r('Câu 1 và Câu 2 đều đúng', '<w:b/>'), numPr),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.questions.length, 1);
  assert.equal(quiz.questions[0].options.length, 3);
  assert.equal(quiz.questions[0].options[2].text, 'Câu 1 và Câu 2 đều đúng');
  assert.deepEqual(quiz.questions[0].correctIndices, [2]);
});

test('places #quiz-error inside sticky .topbar so file-switch errors remain visible when scrolled', () => {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  const headerMatch = html.match(/<header class="topbar">([\s\S]*?)<\/header>/);
  assert.ok(headerMatch, 'index.html must contain sticky <header class="topbar">');
  assert.match(headerMatch[1], /id="quiz-error"/);
});

test('keeps bulleted prompt list (numId=55) inside prompt when followed by option list (numId=74) like Câu 102', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const bulletPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="55"/></w:numPr>';
  const optPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="74"/></w:numPr>';
  const docx = makeDocxBuffer([
    p(r('Câu 102: Trong hệ mật mã RSA:')),
    p(r('Chọn p,q là hai số nguyên tố lớn.'), bulletPr),
    p(r('Tính n=p*q, Phi n= (p-1)*(q-1).'), bulletPr),
    p(r('Chọn e phải thoả mãn điều kiện:'), bulletPr),
    p(r('1&lt;e&lt; Phi(n), e và Phi(n) là hai số nguyên tố cùng nhau.', '<w:b/>'), optPr),
    p(r('1&lt;e&lt; n, e và Phi(n) là hai số nguyên tố cùng nhau.'), optPr),
    p(r('1&lt;e&lt; p, e và p là hai số nguyên tố cùng nhau.'), optPr),
    p(r('1&lt;e&lt; q, e và q là hai số nguyên tố cùng nhau.'), optPr),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.questions.length, 1);
  assert.equal(
    quiz.questions[0].prompt,
    [
      'Trong hệ mật mã RSA:',
      'Chọn p,q là hai số nguyên tố lớn.',
      'Tính n=p*q, Phi n= (p-1)*(q-1).',
      'Chọn e phải thoả mãn điều kiện:',
    ].join('\n')
  );
  assert.equal(quiz.questions[0].options.length, 4);
  assert.deepEqual(
    quiz.questions[0].options.map((o) => o.label),
    ['A', 'B', 'C', 'D']
  );
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);
});

test('retryWrongQuestions filters to wrong questions only, computes score10/accuracyPct, and resetQuiz restores all', () => {
  const app = loadAppScript();
  const state = app.createQuizState({
    title: 'Bảo mật',
    questions: [
      { number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'ok' }, { label: 'B', text: 'no' }], correctIndices: [0], warning: null },
      { number: '2', prompt: 'Q2', options: [{ label: 'A', text: 'no' }, { label: 'B', text: 'ok' }], correctIndices: [1], warning: null },
      { number: '3', prompt: 'Q3', options: [{ label: 'A', text: 'ok' }, { label: 'B', text: 'no' }], correctIndices: [0], warning: null },
    ],
    warnings: [],
  });

  app.selectAnswer(state, 0, 0); // right
  app.selectAnswer(state, 1, 0); // wrong
  app.selectAnswer(state, 2, 1); // wrong

  assert.deepEqual(structuredClone(app.getWrongQuestionIndices(state)), [1, 2]);
  assert.deepEqual(structuredClone(app.getQuizStats(state)), {
    total: 3,
    gradable: 3,
    answered: 3,
    correct: 1,
    wrong: 2,
    completed: true,
    accuracyPct: 33.3,
    score10: 3.33,
  });

  const started = app.retryWrongQuestions(state);
  assert.equal(started, true);
  assert.equal(state.isRetryWrongMode, true);
  assert.deepEqual(structuredClone(state.activeIndices), [1, 2]);
  assert.deepEqual(structuredClone(app.getQuizStats(state)), {
    total: 2,
    gradable: 2,
    answered: 0,
    correct: 0,
    wrong: 0,
    completed: false,
    accuracyPct: 0,
    score10: 0,
  });

  // Answer both wrong questions correctly on retry
  app.selectAnswer(state, 1, 1);
  app.selectAnswer(state, 2, 0);
  assert.deepEqual(structuredClone(app.getWrongQuestionIndices(state)), []);
  assert.equal(app.retryWrongQuestions(state), false);
  assert.deepEqual(structuredClone(app.getQuizStats(state)), {
    total: 2,
    gradable: 2,
    answered: 2,
    correct: 2,
    wrong: 0,
    completed: true,
    accuracyPct: 100,
    score10: 10,
  });

  // Reset restores full quiz
  app.resetQuiz(state);
  assert.equal(state.isRetryWrongMode, false);
  assert.deepEqual(structuredClone(state.activeIndices), [0, 1, 2]);
  assert.equal(app.getQuizStats(state).total, 3);
});

test('shuffleQuiz shuffles active question order and optionOrders while keeping grading accurate', () => {
  const app = loadAppScript();
  const state = app.createQuizState({
    title: 'Shuffle test',
    questions: [
      { number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'a1' }, { label: 'B', text: 'b1' }, { label: 'C', text: 'c1' }], correctIndices: [0], warning: null },
      { number: '2', prompt: 'Q2', options: [{ label: 'A', text: 'a2' }, { label: 'B', text: 'b2' }, { label: 'C', text: 'c2' }], correctIndices: [1], warning: null },
      { number: '3', prompt: 'Q3', options: [{ label: 'A', text: 'a3' }, { label: 'B', text: 'b3' }, { label: 'C', text: 'c3' }], correctIndices: [2], warning: null },
    ],
    warnings: [],
  });

  app.selectAnswer(state, 0, 0);
  // Deterministic RNG always returning 0 rotates items deterministically
  app.shuffleQuiz(state, () => 0);

  assert.equal(state.shuffled, true);
  assert.equal(state.answers.size, 0);
  assert.deepEqual(structuredClone(state.activeIndices), [1, 2, 0]);
  assert.equal(state.optionOrders.length, 3);
  assert.deepEqual(structuredClone(state.optionOrders[0]), [1, 2, 0]);

  // Grading still checks original option index regardless of displayed order
  assert.deepEqual(structuredClone(app.selectAnswer(state, 0, 0)), {
    changed: true,
    status: 'correct',
  });

  // Reset clears shuffle back to original order
  app.resetQuiz(state);
  assert.equal(state.shuffled, false);
  assert.equal(state.optionOrders, null);
  assert.deepEqual(structuredClone(state.activeIndices), [0, 1, 2]);
});

test('findNextUnansweredIndex finds next unanswered gradable position with wrap-around and returns -1 when complete', () => {
  const app = loadAppScript();
  const state = app.createQuizState({
    title: 'Jump test',
    questions: [
      { number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null },
      { number: '2', prompt: 'Ungraded', options: [{ label: 'A', text: 'a' }], correctIndices: [], warning: 'none' },
      { number: '3', prompt: 'Q3', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null },
      { number: '4', prompt: 'Q4', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null },
    ],
    warnings: [],
  });

  assert.equal(app.findNextUnansweredIndex(state, -1), 0);
  assert.equal(app.findNextUnansweredIndex(state, 0), 2); // skips ungraded pos 1
  assert.equal(app.findNextUnansweredIndex(state, 2), 3);
  assert.equal(app.findNextUnansweredIndex(state, 3), 0); // wraps around

  app.selectAnswer(state, 0, 0);
  app.selectAnswer(state, 2, 0);
  assert.equal(app.findNextUnansweredIndex(state, -1), 3);

  app.selectAnswer(state, 3, 0);
  assert.equal(app.findNextUnansweredIndex(state, -1), -1);
});

test('saveQuizState and loadSavedQuizState round-trip state safely and ignore corrupt or failing storage', () => {
  const app = loadAppScript();
  const store = new Map();
  const mockStorage = {
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k),
  };

  const state = app.createQuizState({
    title: 'Saved quiz',
    questions: [
      { number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'a' }, { label: 'B', text: 'b' }], correctIndices: [0], warning: null },
      { number: '2', prompt: 'Q2', options: [{ label: 'A', text: 'a' }, { label: 'B', text: 'b' }], correctIndices: [1], warning: null },
    ],
    warnings: [],
  });
  app.shuffleQuiz(state, () => 0);
  app.selectAnswer(state, 1, 1);

  app.saveQuizState(state, 'fallback-name', mockStorage);
  const loaded = app.loadSavedQuizState(mockStorage);
  assert.ok(loaded);
  assert.equal(loaded.fallbackTitle, 'fallback-name');
  assert.equal(loaded.state.shuffled, true);
  assert.deepEqual(structuredClone(loaded.state.activeIndices), [1, 0]);
  assert.equal(loaded.state.answers.get(1), 1);
  assert.equal(app.getQuizStats(loaded.state).correct, 1);

  // Corrupt JSON is ignored safely
  mockStorage.setItem('docx_quiz_state_v1', '{not valid json');
  assert.equal(app.loadSavedQuizState(mockStorage), null);

  // Storage throwing QuotaExceededError does not throw
  const brokenStorage = {
    getItem() { throw new Error('denied'); },
    setItem() { throw new Error('QuotaExceededError'); },
  };
  assert.doesNotThrow(() => app.saveQuizState(state, 'x', brokenStorage));
  assert.equal(app.loadSavedQuizState(brokenStorage), null);
});

test('index.html defines automatic dark mode media query', () => {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  assert.match(html, /@media\s*\(prefers-color-scheme:\s*dark\)/);
});

test('index.html includes collapsible mobile topbar menu for narrow screens', () => {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  assert.match(html, /id="btn-menu"[^>]*aria-controls="topbar-actions"/);
  assert.match(html, /id="topbar-actions"/);
  assert.match(html, /@media\s*\(max-width:\s*640px\)/);
});

test('detects X/* marked options with NBSP, strips (1.2đ) header suffix, and skips empty D. option', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const docx = makeDocxBuffer([
    p(r('Thực tế ảo')),
    p(r('Câu 1 ')),
    p(r('Cửa sổ nào tạo khung cảnh?')),
    p(r('\u00a0\u00a0X\u00a0\u00a0 A. Scene View')),
    p(r('\u00a0\u00a0\u00a0\u00a0 B. Hierarchy')),
    p(r('\u00a0\u00a0\u00a0\u00a0 C. Inspector')),
    p(r('Câu 79 (1.2đ) :')),
    p(r('Muốn đưa tài nguyên vào Unity?')),
    p(r('A. Copy vào Assets')),
    p(r('  x   B. Kéo thả vào Project')),
    p(r('Câu 84 (1.2đ) :')),
    p(r('Tối ưu Material?')),
    p(r('  X   A. 1 Material duy nhất.')),
    p(r('B. Mỗi mặt một Material.')),
    p(r('D.')),
  ].join(''));

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.title, 'Thực tế ảo');
  assert.equal(quiz.questions.length, 3);

  assert.equal(quiz.questions[0].prompt, 'Cửa sổ nào tạo khung cảnh?');
  assert.equal(quiz.questions[0].options[0].label, 'A');
  assert.equal(quiz.questions[0].options[0].text, 'Scene View');
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);

  assert.equal(quiz.questions[1].number, '79');
  assert.equal(quiz.questions[1].prompt, 'Muốn đưa tài nguyên vào Unity?');
  assert.deepEqual(quiz.questions[1].correctIndices, [1]);

  assert.equal(quiz.questions[2].number, '84');
  assert.equal(quiz.questions[2].options.length, 2);
  assert.equal(quiz.questions[2].options[1].text, 'Mỗi mặt một Material.');
  assert.deepEqual(quiz.questions[2].correctIndices, [0]);
});

test('extracts inline and standalone docx images via rels, deduplicates media, and ignores mc:Fallback and external links', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const fakePng = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
  <Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="https://evil.example/track.png" TargetMode="External"/>
</Relationships>`;
  const drawing = (rId) =>
    `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <w:body>
    ${p(r('Câu 6'))}
    ${p(r('Trong hình 5 chức năng nào?') + drawing('rId4') + `<w:r><mc:AlternateContent><mc:Choice>${''}</mc:Choice><mc:Fallback><w:pict><v:imagedata r:id="rId4"/></w:pict></mc:Fallback></mc:AlternateContent></w:r>`)}
    ${p(r('  X  A. C'))}
    ${p(r('B. D'))}
    ${p(r('Câu 7'))}
    ${p(r('Ảnh nằm đoạn riêng?'))}
    ${p(drawing('rId4') + drawing('rIdExt'))}
    ${p(r('  X  A. E'))}
    ${p(r('B. A'))}
  </w:body>
</w:document>`;

  const docx = buildZipBuffer([
    { name: 'word/document.xml', content: documentXml },
    { name: 'word/_rels/document.xml.rels', content: relsXml },
    { name: 'word/media/image1.png', content: fakePng, method: 0 },
  ]);

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.questions.length, 2);
  assert.deepEqual(quiz.questions[0].images, ['word/media/image1.png']);
  assert.deepEqual(quiz.questions[1].images, ['word/media/image1.png']);
  assert.equal(Object.keys(quiz.media).length, 1);
  assert.equal(
    quiz.media['word/media/image1.png'],
    `data:image/png;base64,${fakePng.toString('base64')}`
  );
});

test('saveQuizState clears stale localStorage entry if setItem throws QuotaExceededError', () => {
  const app = loadAppScript();
  let removedKey = null;
  const quotaStorage = {
    setItem() { throw new Error('QuotaExceededError'); },
    removeItem(k) { removedKey = k; },
  };
  const state = app.createQuizState({
    title: 'Big',
    questions: [{ number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null }],
    warnings: [],
    media: {},
  });
  app.saveQuizState(state, 'Big', quotaStorage);
  assert.equal(removedKey, 'docx_quiz_state_v1');
});

test('extractPdfImageBoxes tracks CTM save/transform/restore and ignores small footer/header logos', () => {
  const app = loadAppScript();
  const OPS = { save: 10, restore: 11, transform: 12, paintImageXObject: 85, paintInlineImageXObject: 86 };
  const opList = {
    fnArray: [
      OPS.save, OPS.transform, OPS.paintImageXObject, OPS.restore, // footer logo 51x13 at yTop=816 (ignore)
      OPS.save, OPS.transform, OPS.paintImageXObject, OPS.restore, // real diagram 473x122 at yTop=331 (keep)
    ],
    argsArray: [
      [], [51, 0, 0, 13, 43, 14], ['img_footer'], [],
      [], [473, 0, 0, 122, 81, 390], ['img_diagram'], [],
    ],
  };

  const boxes = structuredClone(app.extractPdfImageBoxes(opList, OPS, 843));
  assert.equal(boxes.length, 1);
  assert.equal(boxes[0].x, 81);
  assert.equal(boxes[0].yTop, 331);
  assert.equal(boxes[0].w, 473);
  assert.equal(boxes[0].h, 122);
});

test('parsePdfPages reconstructs fragmented Vietnamese text, splits 2-column options with * marker, attaches cropped images, and drops HẾT footer', () => {
  const app = loadAppScript();
  const H = 843;
  const item = (x, yTop, w, str, fontName = 'f_norm') => ({
    str,
    width: w,
    fontName,
    transform: [11, 0, 0, 11, x, H - yTop],
  });

  const pages = [
    {
      pageNum: 1,
      width: 596,
      height: H,
      items: [
        item(42, 73, 120, 'eduquiz.vn'),
        item(42, 292, 16, 'PH'),
        item(58, 292, 8, 'Ầ'),
        item(66, 292, 150, 'N 1. MICROSOFT PROJECT'),
        item(42, 322, 34, 'Câu 1:'),
        item(81, 322, 34, 'Hãy ch'),
        item(115, 322, 7, 'ọ'),
        item(122, 322, 56, 'n thao tác đ'),
        item(178, 322, 6, 'ể'),
        item(187, 322, 30, 'định?'),
        // 2-col row with synthetic wide space item bridging columns
        item(57, 472, 6, '*'),
        item(66, 472, 12, 'A.'),
        item(82, 472, 160, 'Network Diagram Format / Box'),
        item(242, 472, 96, ' '),
        item(315, 472, 11, 'B.'),
        item(330, 472, 190, 'Collapse Box'),
        item(57, 493, 12, 'C.'),
        item(73, 493, 120, 'Layout'),
        item(200, 493, 115, ' '),
        item(315, 493, 12, 'D.'),
        item(331, 493, 100, 'Align'),
        // End-of-exam footer and page footer
        item(120, 540, 220, '- - - - - H Ế T - - - - -'),
        item(42, 560, 280, 'Lưu ý bản quyền: Tài liệu xuất bản từ EduQuiz'),
        item(514, 825, 40, 'Trang 1 / 1'),
      ],
      imageBoxes: [
        { x: 81, yTop: 331, w: 473, h: 122, dataUrl: 'data:image/webp;base64,AAAA' },
      ],
    },
  ];

  const quiz = structuredClone(app.parsePdfPages(pages));
  assert.equal(quiz.questions.length, 1);
  assert.equal(quiz.questions[0].number, '1');
  assert.equal(quiz.questions[0].prompt, 'Hãy chọn thao tác để định?');
  assert.deepEqual(quiz.questions[0].images, ['pdf_p1_i0']);
  assert.equal(quiz.media['pdf_p1_i0'], 'data:image/webp;base64,AAAA');
  assert.deepEqual(
    quiz.questions[0].options.map((o) => `${o.label}:${o.text}`),
    ['A:Network Diagram Format / Box', 'B:Collapse Box', 'C:Layout', 'D:Align']
  );
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);
  assert.deepEqual(quiz.warnings, []);

  assert.throws(() => app.parsePdfPages([{ pageNum: 1, width: 596, height: 843, items: [], imageBoxes: [] }]), /PDF/i);
});

test('index.html accepts .pdf on file input and detects %PDF- magic bytes', () => {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  assert.match(html, /id="file-input"[^>]*accept="[^"]*\.pdf/);
  const app = loadAppScript();
  const pdfMagic = toArrayBuffer(Buffer.from('%PDF-1.7\n', 'ascii'));
  const zipMagic = toArrayBuffer(Buffer.from('PK\x03\x04', 'binary'));
  assert.equal(app.isPdfBuffer(pdfMagic), true);
  assert.equal(app.isPdfBuffer(zipMagic), false);
});

test('parsePdfPages separates HƯỚNG DẪN GIẢI CHI TIẾT into explanation, ignores a./b. and Câu N inside box, and routes explanation images separately', () => {
  const app = loadAppScript();
  const H = 843;
  const item = (x, yTop, w, str, fontName = 'f_norm') => ({
    str,
    width: w,
    fontName,
    transform: [11, 0, 0, 11, x, H - yTop],
  });

  const pages = [
    {
      pageNum: 1,
      width: 596,
      height: H,
      items: [
        item(42, 46, 300, 'Câu 1: Dịch vụ mạng DNS dùng để:'),
        item(57, 67, 120, 'A. Cấp địa chỉ'),
        item(315, 67, 150, '* B. Phân giải tên'),
        item(57, 88, 120, 'C. Truyền file'),
        item(315, 88, 120, 'D. Gửi thư'),
        item(86, 121, 150, 'HƯỚNG DẪN GIẢI CHI TIẾT:'),
        item(86, 141, 400, 'DNS đóng vai trò như một cuốn danh bạ để dịch tên miền'),
        item(86, 159, 200, 'sang địa chỉ IP.'),
        item(86, 180, 350, 'a. Cấp địa chỉ: Đây là chức năng của DHCP.'),
        item(86, 201, 350, 'c. Truyền file: Đây là chức năng của FTP.'),
        item(86, 222, 400, 'Câu 31 trước đó cũng dùng nguyên tắc tương tự.'),
        item(96, 248, 50, 'Cột 1'),
        item(180, 248, 50, 'Cột 2'),
      ],
      imageBoxes: [
        { x: 87, yTop: 265, w: 300, h: 120, dataUrl: 'data:image/webp;base64,EXPL' },
      ],
    },
    {
      pageNum: 2,
      width: 596,
      height: H,
      items: [
        item(86, 46, 250, 'Ghi chú nối tiếp ở trang 2.'),
        item(42, 84, 250, 'Câu 2: Địa chỉ IPv6 gồm bao nhiêu bit?'),
        item(57, 105, 60, 'A. 32'),
        item(315, 105, 70, '* B. 128'),
      ],
      imageBoxes: [],
    },
  ];

  const quiz = structuredClone(app.parsePdfPages(pages));
  assert.equal(quiz.questions.length, 2);
  assert.deepEqual(quiz.warnings, []);

  const q1 = quiz.questions[0];
  assert.deepEqual(
    q1.options.map((o) => `${o.label}:${o.text}`),
    ['A:Cấp địa chỉ', 'B:Phân giải tên', 'C:Truyền file', 'D:Gửi thư']
  );
  assert.deepEqual(q1.correctIndices, [1]);
  assert.deepEqual(q1.images, []);
  assert.deepEqual(q1.options[3].images, []);
  assert.deepEqual(q1.explanationImages, ['pdf_p1_i0']);
  assert.equal(quiz.media['pdf_p1_i0'], 'data:image/webp;base64,EXPL');
  assert.equal(
    q1.explanation,
    [
      'DNS đóng vai trò như một cuốn danh bạ để dịch tên miền sang địa chỉ IP.',
      'a. Cấp địa chỉ: Đây là chức năng của DHCP.',
      'c. Truyền file: Đây là chức năng của FTP.',
      'Câu 31 trước đó cũng dùng nguyên tắc tương tự.',
      'Cột 1 | Cột 2',
      'Ghi chú nối tiếp ở trang 2.',
    ].join('\n')
  );

  const q2 = quiz.questions[1];
  assert.equal(q2.number, '2');
  assert.equal(q2.options.length, 2);
  assert.deepEqual(q2.correctIndices, [1]);
  assert.equal(q2.explanation, '');
  assert.deepEqual(q2.explanationImages, []);
});

test('parseDocxBuffer extracts explanation blocks and images without false-positive on option text', async () => {
  const app = loadAppScript();
  const parseXml = createTestDomParser();
  const fakePng = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/expl.png"/>
</Relationships>`;
  const drawing = (rId) =>
    `<w:r><w:drawing><wp:inline><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="${rId}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const numPr = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr>';

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  <w:body>
    ${p(r('Câu 1. Giao thức nào gửi mail?'))}
    ${p(r('A. SMTP', '<w:b/>'))}
    ${p(r('B. DNS'))}
    ${p(r('Giải thích: SMTP viết tắt của Simple Mail Transfer Protocol.'))}
    ${p(r('b. DNS dùng để phân giải tên miền.'))}
    ${p(drawing('rId9'))}
    ${p(r('Câu 2. Chức năng tầng Presentation?'))}
    ${p(r('Giải thích dữ liệu cho ứng dụng', '<w:b/>'), numPr)}
    ${p(r('Định tuyến gói tin'), numPr)}
    ${p(r('Hướng dẫn giải chi tiết:'))}
    ${p(r('Tầng 6 chịu trách nhiệm biểu diễn và mã hóa dữ liệu.'))}
  </w:body>
</w:document>`;

  const docx = buildZipBuffer([
    { name: 'word/document.xml', content: documentXml },
    { name: 'word/_rels/document.xml.rels', content: relsXml },
    { name: 'word/media/expl.png', content: fakePng, method: 0 },
  ]);

  const quiz = structuredClone(await app.parseDocxBuffer(docx, parseXml));
  assert.equal(quiz.questions.length, 2);

  assert.deepEqual(
    quiz.questions[0].options.map((o) => `${o.label}:${o.text}`),
    ['A:SMTP', 'B:DNS']
  );
  assert.deepEqual(quiz.questions[0].correctIndices, [0]);
  assert.equal(
    quiz.questions[0].explanation,
    'SMTP viết tắt của Simple Mail Transfer Protocol.\nb. DNS dùng để phân giải tên miền.'
  );
  assert.deepEqual(quiz.questions[0].explanationImages, ['word/media/expl.png']);
  assert.equal(
    quiz.media['word/media/expl.png'],
    `data:image/png;base64,${fakePng.toString('base64')}`
  );

  // Q2: option text starting with "Giải thích dữ liệu" (no colon) stays an option
  assert.deepEqual(
    quiz.questions[1].options.map((o) => o.text),
    ['Giải thích dữ liệu cho ứng dụng', 'Định tuyến gói tin']
  );
  assert.deepEqual(quiz.questions[1].correctIndices, [0]);
  assert.equal(
    quiz.questions[1].explanation,
    'Tầng 6 chịu trách nhiệm biểu diễn và mã hóa dữ liệu.'
  );
});

test('saveQuizState preserves explanation fields and index.html defines .q-explanation UI', () => {
  const app = loadAppScript();
  const store = new Map();
  const mockStorage = {
    getItem: (k) => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: (k) => store.delete(k),
  };
  const state = app.createQuizState({
    title: 'Expl persist',
    questions: [
      {
        number: '1',
        prompt: 'Q1',
        images: [],
        options: [
          { label: 'A', text: 'Right', images: [] },
          { label: 'B', text: 'Wrong', images: [] },
        ],
        correctIndices: [0],
        warning: null,
        explanation: 'Vì A đúng.',
        explanationImages: ['img1'],
      },
    ],
    media: { img1: 'data:image/png;base64,AA==' },
    warnings: [],
  });
  app.saveQuizState(state, 'Expl', mockStorage);
  const loaded = app.loadSavedQuizState(mockStorage);
  assert.equal(loaded.state.quiz.questions[0].explanation, 'Vì A đúng.');
  assert.deepEqual(structuredClone(loaded.state.quiz.questions[0].explanationImages), ['img1']);

  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  assert.match(html, /\.q-explanation\b/);
  assert.match(html, /q-explanation-title/);
});

test('normalizeSearchText and filterQuestionIndices match Vietnamese without diacritics and avoid leaking hidden explanations', () => {
  const app = loadAppScript();
  const quiz = {
    title: 'Mạng máy tính',
    questions: [
      {
        number: '1',
        prompt: 'Dịch vụ mạng DNS dùng để làm gì?',
        options: [{ label: 'A', text: 'Phân giải tên miền' }, { label: 'B', text: 'Cấp IP' }],
        correctIndices: [0],
        explanation: 'DHCP mới là dịch vụ cấp địa chỉ tự động.',
      },
      {
        number: '44',
        prompt: 'Một mạng con lớp A mượn 21 bit chia Subnet Mask là gì?',
        options: [{ label: 'A', text: '255.255.255.248' }, { label: 'B', text: '255.0.0.0' }],
        correctIndices: [0],
        explanation: 'Mẹo nhớ nhanh cho octet cuối.',
      },
    ],
    warnings: [],
  };

  assert.equal(app.normalizeSearchText('Mạng Máy Tính — Địa chỉ ĐẶC biệt'), 'mang may tinh — dia chi dac biet');
  // Diacritic-insensitive prompt search
  assert.deepEqual(structuredClone(app.filterQuestionIndices(quiz, [0, 1], 'mang con lop a')), [1]);
  // Question number search
  assert.deepEqual(structuredClone(app.filterQuestionIndices(quiz, [0, 1], 'cau 44')), [1]);
  // Option text search
  assert.deepEqual(structuredClone(app.filterQuestionIndices(quiz, [0, 1], 'phan giai ten')), [0]);
  // Hidden explanation does NOT match when not revealed (prevents spoiling answers)
  assert.deepEqual(structuredClone(app.filterQuestionIndices(quiz, [0, 1], 'dhcp')), []);
  // Revealed explanation DOES match (e.g. after answering or in study mode)
  assert.deepEqual(structuredClone(app.filterQuestionIndices(quiz, [0, 1], 'dhcp', new Set([0]))), [0]);
  assert.deepEqual(structuredClone(app.filterQuestionIndices(quiz, [0, 1], 'meo nho', true)), [1]);
});

test('toggleBookmark and startBookmarkPractice manage bookmarks and filter bookmarked questions', () => {
  const app = loadAppScript();
  let bm = app.toggleBookmark([], 2);
  bm = app.toggleBookmark(bm, 0);
  bm = app.toggleBookmark(bm, 2); // toggles off
  assert.deepEqual(structuredClone(bm), [0]);

  const state = app.createQuizState({
    title: 'BM test',
    questions: [
      { number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null },
      { number: '2', prompt: 'Q2', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null },
      { number: '3', prompt: 'Q3', options: [{ label: 'A', text: 'a' }], correctIndices: [0], warning: null },
    ],
    warnings: [],
  });
  assert.equal(app.startBookmarkPractice(state, []), false);
  assert.equal(app.startBookmarkPractice(state, [2, 0]), true);
  assert.equal(state.mode, 'practice');
  assert.equal(state.isBookmarkOnlyMode, true);
  assert.deepEqual(structuredClone(state.activeIndices), [0, 2]);
});

test('exam mode allows changing choices before submit, hides scores until submit, grades unanswered as wrong, and supports retryWrongQuestions', () => {
  const app = loadAppScript();
  const state = app.createQuizState({
    title: 'Exam demo',
    questions: [
      { number: '1', prompt: 'Q1', options: [{ label: 'A', text: 'ok' }, { label: 'B', text: 'no' }], correctIndices: [0], warning: null },
      { number: '2', prompt: 'Q2', options: [{ label: 'A', text: 'no' }, { label: 'B', text: 'ok' }], correctIndices: [1], warning: null },
      { number: '3', prompt: 'Q3', options: [{ label: 'A', text: 'ok' }, { label: 'B', text: 'no' }], correctIndices: [0], warning: null },
      { number: '4', prompt: 'Q4', options: [{ label: 'A', text: 'ok' }, { label: 'B', text: 'no' }], correctIndices: [0], warning: null },
    ],
    warnings: [],
  });

  const started = app.startExamSession(state, { count: 3, durationMin: 15, shuffleOptions: true }, () => 0);
  assert.equal(started, true);
  assert.equal(state.mode, 'exam');
  assert.equal(state.activeIndices.length, 3);
  assert.equal(state.examDurationSec, 900);
  assert.equal(state.examRemainingSec, 900);
  assert.equal(state.examSubmitted, false);

  const [qFirst, qSecond, qThird] = state.activeIndices;
  // Pick wrong first, then change mind to right before submitting
  const pick1 = structuredClone(app.selectAnswer(state, qFirst, 1));
  assert.deepEqual(pick1, { changed: true, status: 'selected' });
  const pick2 = structuredClone(app.selectAnswer(state, qFirst, state.quiz.questions[qFirst].correctIndices[0]));
  assert.deepEqual(pick2, { changed: true, status: 'selected' });
  // Answer second question wrongly, leave third unanswered
  const wrongIdxSecond = state.quiz.questions[qSecond].correctIndices[0] === 0 ? 1 : 0;
  app.selectAnswer(state, qSecond, wrongIdxSecond);

  // Before submit: score and correct/wrong remain hidden (0)
  const midStats = structuredClone(app.getQuizStats(state));
  assert.equal(midStats.answered, 2);
  assert.equal(midStats.correct, 0);
  assert.equal(midStats.wrong, 0);
  assert.equal(midStats.completed, false);
  assert.equal(app.getQuestionMapStatus(state, qFirst), 'selected');
  assert.equal(app.getQuestionMapStatus(state, qThird), 'unanswered');

  // Simulate 120 seconds elapsed and submit
  state.examRemainingSec = 780;
  const attempt = structuredClone(app.submitExam(state, 1700000000000));
  assert.equal(state.examSubmitted, true);
  assert.equal(attempt.mode, 'exam');
  assert.equal(attempt.correct, 1);
  assert.equal(attempt.wrong, 2); // 1 answered wrong + 1 unanswered
  assert.equal(attempt.total, 3);
  assert.equal(attempt.score10, 3.33);
  assert.equal(attempt.durationSec, 120);

  // Locked after submit
  assert.deepEqual(structuredClone(app.selectAnswer(state, qThird, 0)), { changed: false, status: 'locked' });
  assert.equal(app.getQuestionMapStatus(state, qFirst), 'correct');
  assert.equal(app.getQuestionMapStatus(state, qSecond), 'wrong');
  assert.equal(app.getQuestionMapStatus(state, qThird), 'wrong');

  // Retry wrong after exam picks both wrong AND unanswered questions in practice mode
  assert.deepEqual(structuredClone(app.getWrongQuestionIndices(state)), [qSecond, qThird]);
  assert.equal(app.retryWrongQuestions(state), true);
  assert.equal(state.mode, 'practice');
  assert.equal(state.examSubmitted, false);
  assert.deepEqual(structuredClone(state.activeIndices), [qSecond, qThird]);
});

test('study mode ignores answer clicks, formatDuration formats timers, and history/meta/migration helpers round-trip cleanly', () => {
  const app = loadAppScript();
  const quizDoc = {
    title: 'Mạng',
    questions: [
      { number: '1', prompt: 'Q1', images: [], options: [{ label: 'A', text: 'a', images: [] }], correctIndices: [0], warning: null, explanation: 'Giải thích', explanationImages: [] },
    ],
    media: { img1: 'data:image/webp;base64,AA==' },
    warnings: [],
  };

  const state = app.createQuizState(quizDoc);
  state.mode = 'study';
  assert.deepEqual(structuredClone(app.selectAnswer(state, 0, 0)), { changed: false, status: 'study' });
  assert.equal(state.answers.size, 0);

  assert.equal(app.formatDuration(0), '00:00');
  assert.equal(app.formatDuration(65), '01:05');
  assert.equal(app.formatDuration(3661), '01:01:01');

  let hist = [];
  hist = app.recordAttempt(hist, { mode: 'practice', score10: 7, correct: 7, wrong: 3, total: 10, accuracyPct: 70, durationSec: 60, finishedAt: 1 });
  hist = app.recordAttempt(hist, { mode: 'exam', score10: 9, correct: 9, wrong: 1, total: 10, accuracyPct: 90, durationSec: 90, finishedAt: 2 });
  const hStats = structuredClone(app.getHistoryStats(hist));
  assert.deepEqual(hStats, { count: 2, bestScore10: 9, avgScore10: 8, lastScore10: 9 });

  const meta = structuredClone(app.createDeckMeta('deck_1', quizDoc, 'mang.pdf', 1000));
  assert.equal(meta.questionCount, 1);
  assert.equal(meta.explanationCount, 1);
  assert.equal(meta.imageCount, 1);

  // Legacy v1 migration preserves answers
  const legacyState = app.createQuizState(quizDoc);
  app.selectAnswer(legacyState, 0, 0);
  const legacyPayload = app.serializeQuizState(legacyState, 'Fallback');
  const migrated = structuredClone(app.migrateLegacyDataToDeck(legacyPayload, 2000));
  assert.ok(migrated);
  assert.equal(migrated.meta.title, 'Mạng');
  assert.equal(migrated.meta.session.answers.length, 1);
  assert.equal(migrated.data.quiz.questions.length, 1);
});

test('every document.getElementById reference in index.html matches a real HTML element id and avoids innerHTML', () => {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  const scriptMatch = html.match(/<script>([\s\S]*?)<\/script>/);
  assert.ok(scriptMatch);
  const markup = html.slice(0, scriptMatch.index);
  const script = scriptMatch[1];

  const missing = [];
  const idRe = /getElementById\(\s*['"]([^'"]+)['"]\s*\)/g;
  let m;
  while ((m = idRe.exec(script)) !== null) {
    if (!new RegExp(`id="${m[1]}"`).test(markup)) {
      missing.push(m[1]);
    }
  }
  assert.deepEqual(missing, []);
  assert.equal(/\.innerHTML\s*=/.test(script), false, 'script must never assign innerHTML');
});

test('index.html defines dedicated mobile bottom navigation, bottom sheets, and iOS Safari safe-area/anti-zoom rules', () => {
  const html = fs.readFileSync(INDEX_HTML_PATH, 'utf8');
  assert.match(html, /viewport-fit=cover/);
  assert.match(html, /safe-area-inset-bottom/);
  assert.match(html, /-webkit-backdrop-filter/);
  assert.match(html, /font-size:\s*16px/);
  assert.match(html, /id="mobile-bottom-nav"/);
  assert.match(html, /id="mobile-exam-bar"/);
  assert.match(html, /id="mobile-lib-bar"/);
  assert.match(html, /id="btn-toggle-search"/);
});
