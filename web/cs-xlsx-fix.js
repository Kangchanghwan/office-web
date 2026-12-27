// xlsx 를 x2t 로 열기 전에 손보는 곳.
// x2t(core ed63e94) OOXML/XlsxFormat/Worksheets/SheetData.cpp CRow::compressCell 은 "값 없는 칸"을 앞 칸의 반복으로
// 합치는데, 앞 칸에 <v> 가 있는지만 본다. 그래서 앞 칸이 인라인 문자열(<is>)이거나 계산값 없는 수식(<f>)이고
// 서식이 같은 빈 칸이 바로 뒤에 오면, 앞 칸의 글자·수식이 빈 칸에 복사된다 (화면·PDF·저장 모두).
// 그 빈 칸에 빈 <v></v> 를 넣어 합치지 않게 한다. 빈 값은 x2t 가 쓰지 않으므로 칸은 그대로 비어 있다.
(function (root) {
  'use strict';

  var CELL_OR_ROW = /<((?:[\w-]+:)?)c(?![\w:-])([^>]*?)(?:\/>|>([\s\S]*?)<\/\1c>)|<(?:[\w-]+:)?row(?![\w:-])/g;
  var HAS_V = /<(?:[\w-]+:)?v[\s>\/]/;
  var HAS_IS_OR_F = /<(?:[\w-]+:)?(?:is|f)[\s>\/]/;

  function fixSheetXml(xml) {
    var risky = false; // 바로 앞 칸이 <v> 없이 내용만 있는 칸인가
    return xml.replace(CELL_OR_ROW, function (all, ns, attrs, body) {
      if (attrs === undefined) { risky = false; return all; }
      body = body || '';
      var hasV = HAS_V.test(body);
      var hasContent = hasV || HAS_IS_OR_F.test(body);
      var guard = risky && !hasContent;
      risky = hasContent && !hasV;
      if (!guard) return all;
      var kept = attrs.replace(/\s+t\s*=\s*("[^"]*"|'[^']*')/, ''); // 값이 없으니 형식 표시는 뺀다
      return '<' + ns + 'c' + kept + '><' + ns + 'v></' + ns + 'v></' + ns + 'c>';
    });
  }

  var CRC_TABLE = null;
  function crc32(u8) {
    if (!CRC_TABLE) {
      CRC_TABLE = new Int32Array(256);
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        CRC_TABLE[n] = c;
      }
    }
    var crc = -1;
    for (var i = 0; i < u8.length; i++) crc = (crc >>> 8) ^ CRC_TABLE[(crc ^ u8[i]) & 0xFF];
    return (crc ^ -1) >>> 0;
  }

  function inflate(u8) {
    var stream = new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(stream).arrayBuffer().then(function (b) { return new Uint8Array(b); });
  }

  function readZip(bytes) {
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    var eocd = -1;
    for (var i = bytes.length - 22; i >= 0 && i >= bytes.length - 22 - 65536; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) return null;
    var count = dv.getUint16(eocd + 10, true);
    var p = dv.getUint32(eocd + 16, true);
    if (count === 0xFFFF || p === 0xFFFFFFFF) return null; // zip64 는 건드리지 않는다
    var entries = [];
    for (var n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) return null;
      var nameLen = dv.getUint16(p + 28, true);
      var local = dv.getUint32(p + 42, true);
      var size = dv.getUint32(p + 20, true);
      var start = local + 30 + dv.getUint16(local + 26, true) + dv.getUint16(local + 28, true);
      var nameBytes = bytes.subarray(p + 46, p + 46 + nameLen);
      entries.push({
        nameBytes: nameBytes, name: new TextDecoder().decode(nameBytes),
        flags: dv.getUint16(p + 8, true), method: dv.getUint16(p + 10, true),
        time: dv.getUint32(p + 12, true), crc: dv.getUint32(p + 16, true),
        size: size, rawSize: dv.getUint32(p + 24, true), data: bytes.subarray(start, start + size)
      });
      p += 46 + nameLen + dv.getUint16(p + 30, true) + dv.getUint16(p + 32, true);
    }
    return entries;
  }

  function writeZip(entries) {
    var parts = [], central = [], offset = 0;
    entries.forEach(function (e) {
      var head = new Uint8Array(30 + e.nameBytes.length), h = new DataView(head.buffer);
      var cen = new Uint8Array(46 + e.nameBytes.length), c = new DataView(cen.buffer);
      h.setUint32(0, 0x04034b50, true); c.setUint32(0, 0x02014b50, true);
      h.setUint16(4, 20, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true);
      [[h, 6], [c, 8]].forEach(function (t) {
        var d = t[0], o = t[1];
        d.setUint16(o, e.flags & ~8, true); // 크기를 머리에 적으므로 data descriptor 표시는 끈다
        d.setUint16(o + 2, e.method, true);
        d.setUint32(o + 4, e.time, true);
        d.setUint32(o + 8, e.crc, true);
        d.setUint32(o + 12, e.data.length, true);
        d.setUint32(o + 16, e.rawSize, true);
        d.setUint16(o + 20, e.nameBytes.length, true);
      });
      c.setUint32(42, offset, true);
      head.set(e.nameBytes, 30); cen.set(e.nameBytes, 46);
      parts.push(head, e.data); central.push(cen);
      offset += head.length + e.data.length;
    });
    var cdSize = central.reduce(function (s, c) { return s + c.length; }, 0);
    var end = new Uint8Array(22), d = new DataView(end.buffer);
    d.setUint32(0, 0x06054b50, true);
    d.setUint16(8, entries.length, true); d.setUint16(10, entries.length, true);
    d.setUint32(12, cdSize, true); d.setUint32(16, offset, true);
    var all = parts.concat(central, [end]);
    var out = new Uint8Array(offset + cdSize + 22), at = 0;
    all.forEach(function (a) { out.set(a, at); at += a.length; });
    return out;
  }

  // 고칠 것이 없거나 읽지 못하면 받은 바이트를 그대로 돌려준다
  function fixXlsx(bytes) {
    return Promise.resolve().then(function () {
      var entries = readZip(bytes);
      if (!entries) return bytes;
      var changed = false;
      var jobs = entries.filter(function (e) {
        return /^xl\/worksheets\/[^/]+\.xml$/i.test(e.name) && (e.method === 0 || e.method === 8);
      }).map(function (e) {
        return Promise.resolve(e.method === 8 ? inflate(e.data) : e.data).then(function (raw) {
          if (raw[0] === 0xFF || raw[0] === 0xFE) return; // UTF-16 은 건드리지 않는다
          var xml = new TextDecoder('utf-8', { ignoreBOM: true }).decode(raw);
          var fixed = fixSheetXml(xml);
          if (fixed === xml) return;
          var data = new TextEncoder().encode(fixed);
          e.data = data; e.method = 0; e.rawSize = data.length; e.crc = crc32(data);
          changed = true;
        });
      });
      return Promise.all(jobs).then(function () { return changed ? writeZip(entries) : bytes; });
    }).catch(function () { return bytes; });
  }

  var api = { fixXlsx: fixXlsx, fixSheetXml: fixSheetXml };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.csXlsxFix = api;
})(typeof self !== 'undefined' ? self : this);
