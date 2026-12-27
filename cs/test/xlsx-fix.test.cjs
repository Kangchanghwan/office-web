// x2t 가 빈 칸에 앞 칸 글자를 복사하는 결함을 막는 전처리(web/cs-xlsx-fix.js) 시험
const test = require('node:test');
const assert = require('node:assert/strict');
const zlib = require('node:zlib');
const F = require('../../web/cs-xlsx-fix.js');

const row = (cells) => `<sheetData><row r="5">${cells}</row></sheetData>`;
const A = '<c r="A5" t="inlineStr"><is><t>총합</t></is></c>';

test('인라인 문자열 뒤의 빈 칸(openpyxl 빈 문자열): 첫 칸에만 빈 <v> 를 넣는다', () => {
  const out = F.fixSheetXml(row(A + '<c r="B5" t="inlineStr"></c><c r="C5" t="inlineStr"></c>'));
  assert.equal(out, row(A + '<c r="B5"><v></v></c><c r="C5" t="inlineStr"></c>'));
});

test('서식만 있는 빈 칸, 계산값 없는 수식 뒤, 접두사 있는 XML', () => {
  assert.equal(F.fixSheetXml(row(A + '<c r="B5" s="1"/>')), row(A + '<c r="B5" s="1"><v></v></c>'));
  const f = '<c r="D5" s="1"><f>SUM(D2:D4)</f></c>';
  assert.equal(F.fixSheetXml(row(f + '<c r="E5" s="1" t="n"/>')), row(f + '<c r="E5" s="1"><v></v></c>'));
  assert.equal(F.fixSheetXml('<x:c r="A1"><x:f>1</x:f></x:c><x:c r="B1"/>'), '<x:c r="A1"><x:f>1</x:f></x:c><x:c r="B1"><x:v></x:v></x:c>');
});

test('엑셀 저장 형식(공유 문자열·계산값 있음)과 줄이 바뀐 빈 칸은 그대로', () => {
  for (const xml of [
    row('<c r="A5" s="1" t="s"><v>7</v></c><c r="B5" s="1"/><c r="D5"><f>SUM(D2:D4)</f><v>50000</v></c><c r="E5"/>'),
    `<sheetData><row r="1">${A}</row><row r="2"><c r="A2"/></row></sheetData>`,
    '<cols><col min="1" max="2"/></cols>',
  ]) assert.equal(F.fixSheetXml(xml), xml);
});

function zip(name, text) {
  const n = Buffer.from(name), raw = Buffer.from(text), data = zlib.deflateRawSync(raw), crc = zlib.crc32(raw);
  const h = Buffer.alloc(30), c = Buffer.alloc(46), e = Buffer.alloc(22);
  h.writeUInt32LE(0x04034b50, 0); h.writeUInt16LE(8, 8); h.writeUInt32LE(crc, 14); h.writeUInt32LE(data.length, 18); h.writeUInt32LE(raw.length, 22); h.writeUInt16LE(n.length, 26);
  c.writeUInt32LE(0x02014b50, 0); c.writeUInt16LE(8, 10); c.writeUInt32LE(crc, 16); c.writeUInt32LE(data.length, 20); c.writeUInt32LE(raw.length, 24); c.writeUInt16LE(n.length, 28);
  e.writeUInt32LE(0x06054b50, 0); e.writeUInt16LE(1, 8); e.writeUInt16LE(1, 10); e.writeUInt32LE(46 + n.length, 12); e.writeUInt32LE(30 + n.length + data.length, 16);
  return new Uint8Array(Buffer.concat([h, n, data, c, n, e]));
}

test('fixXlsx: 시트를 고쳐 다시 묶고, 고칠 것이 없거나 zip 이 아니면 받은 바이트 그대로', async () => {
  const out = Buffer.from(await F.fixXlsx(zip('xl/worksheets/sheet1.xml', row(A + '<c r="B5"/>'))));
  const nameLen = out.readUInt16LE(26), size = out.readUInt32LE(18);
  const body = out.subarray(30 + nameLen, 30 + nameLen + size);
  assert.equal(body.toString(), row(A + '<c r="B5"><v></v></c>'));
  assert.equal(out.readUInt32LE(14), zlib.crc32(body));
  const clean = zip('xl/worksheets/sheet1.xml', row(A));
  assert.equal(await F.fixXlsx(clean), clean);
  const junk = new Uint8Array([1, 2, 3]);
  assert.equal(await F.fixXlsx(junk), junk);
});
