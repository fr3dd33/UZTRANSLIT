// Builds dist/UzAlifbo.dotm - a macro-enabled Word global template (add-in) -
// from the VBA source in src/, the ribbon in src/customUI.xml and assets/*.png.
//
// No Office or third-party packages needed: the VBA project (vbaProject.bin) is
// written per [MS-OVBA] (source only, Word compiles it on first load) inside a
// Compound File [MS-CFB], and the .dotm package is zipped here.
//
//   node build.js
'use strict';
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');

const ROOT = __dirname;
const DEFAULT_OUT = path.join(ROOT, 'dist', 'UzAlifbo.dotm');
const PROJECT_NAME = 'UzAlifboProject';
const PROJECT_ID = '{6B7F3E2A-4C1D-4E8B-9A5F-2D3C4B5A6E71}';
// Word 2016 / 2019 / 2021 / Microsoft 365 (Office 16)
const REFERENCES = [
  ['VBA', '*\\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL#Visual Basic For Applications'],
  ['Word', '*\\G{00020905-0000-0000-C000-000000000046}#8.7#0#C:\\Program Files\\Microsoft Office\\Root\\Office16\\MSWORD.OLB#Microsoft Word 16.0 Object Library'],
  ['stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'],
  ['Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library'],
];

// ---------------------------------------------------------------- helpers
const u16 = v => { const b = Buffer.alloc(2); b.writeUInt16LE(v); return b; };
const u32 = v => { const b = Buffer.alloc(4); b.writeUInt32LE(v >>> 0); return b; };
const ansi = s => Buffer.from(s, 'latin1');
const utf16 = s => Buffer.from(s, 'utf16le');

const VERSION = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8')).version;

// VBA string literal, pure ASCII: other characters become \uXXXX (decoded by T() in VBA)
function vbaString(s) {
  if (s.includes('\\')) throw new Error('backslash in test text: ' + s);
  return '"' + [...s].map(ch => {
    const c = ch.codePointAt(0);
    if (c > 0xFFFF) throw new Error('character outside the BMP: ' + s);
    if (c < 0x20 || c > 0x7E) return '\\u' + c.toString(16).toUpperCase().padStart(4, '0');
    return ch === '"' ? '""' : ch;
  }).join('') + '"';
}

// the self-test's word lists, from tests/cases.json
function generatedCases() {
  const c = JSON.parse(fs.readFileSync(path.join(ROOT, 'tests', 'cases.json'), 'utf8'));
  const out = ['Private Sub WordCases()'];
  for (let mode = 1; mode <= 6; mode++) for (const [a, b] of c[mode]) out.push(`    W ${mode}, ${vbaString(a)}, ${vbaString(b)}`);
  out.push('End Sub', '', 'Private Sub TypoCases()');
  for (const [mode, a, b] of c.typographic) out.push(`    W ${mode}, ${vbaString(a)}, ${vbaString(b)}`);
  out.push('End Sub', '', 'Private Sub RoundTrips()');
  for (const t of c.roundtrip) out.push(`    R ${vbaString(t)}`);
  out.push('End Sub');
  return out.join('\n');
}

function readSource(file) {
  let s = fs.readFileSync(path.join(ROOT, 'src', file), 'utf8').replace(/\r\n/g, '\n');
  s = s.replace('Private Const UZ_VERSION As String = "dev"', `Private Const UZ_VERSION As String = "${VERSION}"`);
  if (s.includes("'@@CASES@@")) s = s.replace("'@@CASES@@", generatedCases());
  const bad = s.match(/[^\x00-\x7e]/);
  if (bad) throw new Error(`${file}: non-ASCII character ${JSON.stringify(bad[0])}`);
  // Word wildcard {n,m} uses the Windows list separator ("," or ";"): such a
  // pattern works on one PC and is "invalid" on another. Keep them out.
  const quant = s.match(/\{\d*[,;]\d*\}/);
  if (quant) throw new Error(`${file}: Word wildcard quantifier ${quant[0]} is locale-dependent; use MoveEndWhile instead`);
  if (!s.endsWith('\n')) s += '\n';
  return Buffer.from(s.replace(/\n/g, '\r\n'), 'latin1');
}

// ---------------------------------------------------------------- MS-OVBA compression (2.4.1)
function ovbaCompress(src) {
  const out = [0x01];
  for (let chunkStart = 0; chunkStart < src.length; chunkStart += 4096) {
    const chunkEnd = Math.min(chunkStart + 4096, src.length);
    const data = [];
    let p = chunkStart;
    while (p < chunkEnd) {
      const flagAt = data.length;
      data.push(0);
      let flags = 0;
      for (let bit = 0; bit < 8 && p < chunkEnd; bit++) {
        const diff = p - chunkStart;
        let bitCount = 4;
        while ((1 << bitCount) < diff) bitCount++;
        const maxLen = (0xFFFF >> bitCount) + 3;
        let bestLen = 0, bestOff = 0;
        for (let cand = p - 1; cand >= chunkStart; cand--) {
          let l = 0;
          while (p + l < chunkEnd && l < maxLen && src[cand + l] === src[p + l]) l++;
          if (l > bestLen) { bestLen = l; bestOff = p - cand; if (l === maxLen) break; }
        }
        if (bestLen >= 3) {
          const token = ((bestOff - 1) << (16 - bitCount)) | (bestLen - 3);
          data.push(token & 0xFF, (token >> 8) & 0xFF);
          flags |= 1 << bit;
          p += bestLen;
        } else {
          data.push(src[p++]);
        }
      }
      data[flagAt] = flags;
    }
    if (data.length + 2 <= 4098) {
      const header = ((data.length + 2 - 3) & 0x0FFF) | (0b011 << 12) | (1 << 15);
      out.push(header & 0xFF, header >> 8, ...data);
    } else {                                   // incompressible: raw chunk of exactly 4096 bytes
      if (chunkEnd - chunkStart !== 4096) throw new Error('cannot store short raw chunk');
      out.push(0xFF, 0x3F, ...src.subarray(chunkStart, chunkEnd));
    }
  }
  return Buffer.from(out);
}

function ovbaDecompress(buf) {
  const out = [];
  let p = 1;
  if (buf[0] !== 1) throw new Error('bad signature');
  while (p < buf.length) {
    const header = buf[p] | (buf[p + 1] << 8);
    const size = (header & 0x0FFF) + 3;
    const end = p + size;
    p += 2;
    const chunkStart = out.length;
    if (!(header & 0x8000)) { for (let i = 0; i < 4096; i++) out.push(buf[p++]); continue; }
    while (p < end) {
      const flags = buf[p++];
      for (let bit = 0; bit < 8 && p < end; bit++) {
        if (flags & (1 << bit)) {
          const token = buf[p] | (buf[p + 1] << 8); p += 2;
          const diff = out.length - chunkStart;
          let bitCount = 4;
          while ((1 << bitCount) < diff) bitCount++;
          const len = (token & (0xFFFF >> bitCount)) + 3;
          const off = (token >> (16 - bitCount)) + 1;
          for (let k = 0; k < len; k++) out.push(out[out.length - off]);
        } else out.push(buf[p++]);
      }
    }
  }
  return Buffer.from(out);
}

// ---------------------------------------------------------------- MS-OVBA data encryption (2.4.3)
function ovbaEncrypt(data) {
  const seed = crypto.randomBytes(1)[0];
  let projKey = 0;
  for (const ch of PROJECT_ID) projKey = (projKey + ch.charCodeAt(0)) & 0xFF;
  const plain = [];
  const ignored = (seed & 6) / 2;
  for (let i = 0; i < ignored; i++) plain.push(seed);
  plain.push(...u32(data.length), ...data);
  const enc = [seed, seed ^ 2, seed ^ projKey];
  let unencrypted1 = projKey;
  for (const b of plain) {
    const e = b ^ ((enc[enc.length - 2] + unencrypted1) & 0xFF);
    enc.push(e);
    unencrypted1 = b;
  }
  return Buffer.from(enc).toString('hex').toUpperCase();
}

// ---------------------------------------------------------------- VBA project streams
function buildVbaStreams(modules) {
  // PROJECT stream (2.3.1)
  const lines = [`ID="${PROJECT_ID}"`];
  for (const m of modules) lines.push(m.type === 'doc' ? `Document=${m.name}/&H00000000` : `Module=${m.name}`);
  lines.push(
    `Name="${PROJECT_NAME}"`,
    'HelpContextID="0"',
    'VersionCompatible32="393222000"',
    `CMG="${ovbaEncrypt([0, 0, 0, 0])}"`,
    `DPB="${ovbaEncrypt([0])}"`,
    `GC="${ovbaEncrypt([0xFF])}"`,
    '',
    '[Host Extender Info]',
    '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
    '',
    '[Workspace]',
    ...modules.map(m => `${m.name}=0, 0, 0, 0, C`),
    '');
  const project = ansi(lines.join('\r\n'));

  // PROJECTwm stream (2.3.3)
  const wm = Buffer.concat([...modules.flatMap(m => [ansi(m.name + '\0'), utf16(m.name + '\0')]), u16(0)]);

  // dir stream (2.3.4.2)
  const d = [];
  const rec = (id, data) => d.push(u16(id), u32(data.length), data);
  const none = Buffer.alloc(0);
  rec(0x0001, u32(3));                     // PROJECTSYSKIND: 64-bit Windows
  rec(0x0002, u32(0x0409));                // PROJECTLCID
  rec(0x0014, u32(0x0409));                // PROJECTLCIDINVOKE
  rec(0x0003, u16(1252));                  // PROJECTCODEPAGE
  rec(0x0004, ansi(PROJECT_NAME));         // PROJECTNAME
  rec(0x0005, none); d.push(u16(0x0040), u32(0));          // PROJECTDOCSTRING
  rec(0x0006, none); d.push(u16(0x003D), u32(0));          // PROJECTHELPFILEPATH
  rec(0x0007, u32(0));                     // PROJECTHELPCONTEXT
  rec(0x0008, u32(0));                     // PROJECTLIBFLAGS
  d.push(u16(0x0009), u32(4), u32(1), u16(0));             // PROJECTVERSION
  rec(0x000C, none); d.push(u16(0x003C), u32(0));          // PROJECTCONSTANTS
  // PROJECTREFERENCES (2.3.4.2.2): registered type libraries, resolved by GUID + version
  for (const [refName, libid] of REFERENCES) {
    rec(0x0016, ansi(refName)); d.push(u16(0x003E), u32(utf16(refName).length), utf16(refName)); // REFERENCENAME
    const lib = ansi(libid);
    d.push(u16(0x000D), u32(4 + lib.length + 4 + 2), u32(lib.length), lib, u32(0), u16(0));     // REFERENCEREGISTERED
  }
  d.push(u16(0x000F), u32(2), u16(modules.length));        // PROJECTMODULES
  d.push(u16(0x0013), u32(2), u16(0xFFFF));                // PROJECTCOOKIE
  for (const m of modules) {
    rec(0x0019, ansi(m.name));                             // MODULENAME
    rec(0x0047, utf16(m.name));                            // MODULENAMEUNICODE
    rec(0x001A, ansi(m.name)); d.push(u16(0x0032), u32(utf16(m.name).length), utf16(m.name)); // MODULESTREAMNAME
    rec(0x001C, none); d.push(u16(0x0048), u32(0));        // MODULEDOCSTRING
    rec(0x0031, u32(0));                                   // MODULEOFFSET: source starts at 0
    rec(0x001E, u32(0));                                   // MODULEHELPCONTEXT
    d.push(u16(0x002C), u32(2), u16(0xFFFF));              // MODULECOOKIE
    d.push(u16(m.type === 'doc' ? 0x0022 : 0x0021), u32(0)); // MODULETYPE
    d.push(u16(0x002B), u32(0));                           // module terminator
  }
  d.push(u16(0x0010), u32(0));                             // dir terminator
  const dir = Buffer.concat(d);

  // _VBA_PROJECT (2.3.4.1): version 0xFFFF and no performance cache -> Word compiles the source
  const vbaProject = Buffer.from([0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00]);

  return { project, wm, dir, vbaProject };
}

// ---------------------------------------------------------------- Compound File writer (MS-CFB v3)
const FREESECT = 0xFFFFFFFF, ENDOFCHAIN = 0xFFFFFFFE, FATSECT = 0xFFFFFFFD, NOSTREAM = 0xFFFFFFFF;

function buildCfb(root) {
  const entries = [];
  (function add(n) { n.id = entries.length; entries.push(n); (n.children || []).forEach(add); })(root);
  for (const e of entries) { e.left = NOSTREAM; e.right = NOSTREAM; e.child = NOSTREAM; e.start = 0; e.size = 0; }
  const cmp = (a, b) => a.name.length - b.name.length ||
    (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : a.name.toUpperCase() > b.name.toUpperCase() ? 1 : 0);
  const tree = list => {
    if (!list.length) return NOSTREAM;
    const m = list.length >> 1;
    list[m].left = tree(list.slice(0, m));
    list[m].right = tree(list.slice(m + 1));
    return list[m].id;
  };
  for (const e of entries) if (e.children) e.child = tree([...e.children].sort(cmp));

  // small streams -> mini stream (64-byte sectors), big ones -> regular sectors
  const miniParts = [], miniFat = [], big = [];
  for (const e of entries.filter(x => x.type === 2)) {
    e.size = e.data.length;
    if (e.size === 0) { e.start = ENDOFCHAIN; continue; }
    if (e.size < 4096) {
      const n = Math.ceil(e.size / 64);
      e.start = miniFat.length;
      for (let i = 0; i < n; i++) miniFat.push(i === n - 1 ? ENDOFCHAIN : e.start + i + 1);
      miniParts.push(e.data, Buffer.alloc(n * 64 - e.size));
    } else big.push(e);
  }
  const ministream = Buffer.concat(miniParts);

  const secs = len => Math.ceil(len / 512);
  const nDir = secs(entries.length * 128);
  const nMiniFat = secs(miniFat.length * 4);
  const nMini = secs(ministream.length);
  const nBig = big.reduce((s, e) => s + secs(e.size), 0);
  let nFat = 1;
  while (nFat * 128 < nFat + nDir + nMiniFat + nMini + nBig) nFat++;
  if (nFat > 109) throw new Error('file too large for header DIFAT');

  const fat = new Array(nFat * 128).fill(FREESECT);
  let next = 0;
  const chain = n => {
    if (!n) return ENDOFCHAIN;
    const first = next;
    for (let i = 0; i < n; i++) fat[next + i] = i === n - 1 ? ENDOFCHAIN : next + i + 1;
    next += n;
    return first;
  };
  for (let i = 0; i < nFat; i++) fat[next++] = FATSECT;
  const dirStart = chain(nDir);
  const miniFatStart = chain(nMiniFat);
  root.start = chain(nMini);
  root.size = ministream.length;
  for (const e of big) e.start = chain(secs(e.size));

  const pad = b => Buffer.concat([b, Buffer.alloc((512 - (b.length % 512)) % 512)]);

  // header
  const h = Buffer.alloc(512);
  Buffer.from('D0CF11E0A1B11AE1', 'hex').copy(h, 0);
  h.writeUInt16LE(0x003E, 0x18); h.writeUInt16LE(3, 0x1A); h.writeUInt16LE(0xFFFE, 0x1C);
  h.writeUInt16LE(9, 0x1E); h.writeUInt16LE(6, 0x20);
  h.writeUInt32LE(0, 0x28); h.writeUInt32LE(nFat, 0x2C); h.writeUInt32LE(dirStart, 0x30);
  h.writeUInt32LE(0, 0x34); h.writeUInt32LE(4096, 0x38);
  h.writeUInt32LE(nMiniFat ? miniFatStart : ENDOFCHAIN, 0x3C); h.writeUInt32LE(nMiniFat, 0x40);
  h.writeUInt32LE(ENDOFCHAIN, 0x44); h.writeUInt32LE(0, 0x48);
  for (let i = 0; i < 109; i++) h.writeUInt32LE(i < nFat ? i : FREESECT, 0x4C + i * 4);

  const fatBuf = Buffer.alloc(nFat * 512);
  fat.forEach((v, i) => fatBuf.writeUInt32LE(v >>> 0, i * 4));

  const dirBuf = Buffer.alloc(nDir * 512);
  for (let i = 0; i < nDir * 4; i++) {
    const o = i * 128, e = entries[i];
    if (!e) { dirBuf.writeUInt32LE(NOSTREAM, o + 0x44); dirBuf.writeUInt32LE(NOSTREAM, o + 0x48); dirBuf.writeUInt32LE(NOSTREAM, o + 0x4C); continue; }
    const nm = utf16(e.name + '\0');
    if (nm.length > 64) throw new Error('name too long: ' + e.name);
    nm.copy(dirBuf, o);
    dirBuf.writeUInt16LE(nm.length, o + 0x40);
    dirBuf[o + 0x42] = e.type;
    dirBuf[o + 0x43] = 1;                      // black
    dirBuf.writeUInt32LE(e.left >>> 0, o + 0x44);
    dirBuf.writeUInt32LE(e.right >>> 0, o + 0x48);
    dirBuf.writeUInt32LE(e.child >>> 0, o + 0x4C);
    dirBuf.writeUInt32LE((e.type === 1 ? 0 : e.start) >>> 0, o + 0x74);
    dirBuf.writeUInt32LE(e.type === 1 ? 0 : e.size, o + 0x78);
  }

  const miniFatBuf = Buffer.alloc(nMiniFat * 512, 0xFF);
  miniFat.forEach((v, i) => miniFatBuf.writeUInt32LE(v >>> 0, i * 4));

  return Buffer.concat([h, fatBuf, dirBuf, miniFatBuf, pad(ministream), ...big.map(e => pad(e.data))]);
}

// ---------------------------------------------------------------- ZIP writer
// f.mode (optional, e.g. 0o755) stores Unix permissions, so macOS Archive
// Utility extracts an executable .command script.
function zip(files) {
  const local = [], central = [];
  let offset = 0;
  const dosDate = ((2026 - 1980) << 9) | (1 << 5) | 1;
  for (const f of files) {
    const name = Buffer.from(f.name, 'utf8');
    const comp = zlib.deflateRawSync(f.data, { level: 9 });
    const crc = zlib.crc32(f.data) >>> 0;
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0, 6); lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(0, 10); lh.writeUInt16LE(dosDate, 12); lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18); lh.writeUInt32LE(f.data.length, 22); lh.writeUInt16LE(name.length, 26); lh.writeUInt16LE(0, 28);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(0, 8); ch.writeUInt16LE(8, 10);
    ch.writeUInt16LE(0, 12); ch.writeUInt16LE(dosDate, 14); ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(comp.length, 20);
    ch.writeUInt32LE(f.data.length, 24); ch.writeUInt16LE(name.length, 28); ch.writeUInt32LE(offset, 42);
    if (f.mode) {
      ch.writeUInt16LE((3 << 8) | 20, 4);                 // made by: Unix
      ch.writeUInt32LE(((0o100000 | f.mode) << 16) >>> 0, 38);  // external attributes: regular file + mode
    }
    local.push(lh, name, comp);
    central.push(ch, name);
    offset += 30 + name.length + comp.length;
  }
  const cd = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, cd, end]);
}

// ---------------------------------------------------------------- package parts
const xml = s => Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + s, 'utf8');
const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function documentXml() {
  const paras = [
    ['Title', 'Oʻzbek Alifbo — Word uchun yozuv oʻgiruvchi'],
    [null, 'Bu fayl Word qoʻshimchasi (global shablon). Uni Word STARTUP papkasiga joylashtiring (install.ps1) — shunda har bir hujjatda «Oʻzbek Alifbo» lentasi paydo boʻladi.'],
    [null, 'This file is a Word add-in (global template). Put it into Word’s STARTUP folder (install.ps1) and an “Oʻzbek Alifbo” ribbon tab appears in every document.'],
    [null, 'Lotin → Кирилл → Yangi alifbo:  Oʻzbekiston → Ўзбекистон → Özbekiston,  shahar → шаҳар → şahar,  choʻqqi → чўққи → çöqqi.'],
  ];
  const body = paras.map(([style, t]) =>
    `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`).join('');
  return xml(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
}

function build(opts = {}) {
  const modules = opts.modules || [
    { name: 'ThisDocument', type: 'doc', source: readSource('ThisDocument.cls') },
    { name: 'UzAlifbo', type: 'std', source: readSource('UzAlifbo.bas') },
    { name: 'UzAlifboTest', type: 'std', source: readSource('UzAlifboTest.bas') },
  ];
  const OUT = opts.out || DEFAULT_OUT;
  for (const m of modules) {
    m.compressed = ovbaCompress(m.source);
    if (!ovbaDecompress(m.compressed).equals(m.source)) throw new Error('compression round-trip failed: ' + m.name);
  }
  const s = buildVbaStreams(modules);
  const vbaBin = buildCfb({
    name: 'Root Entry', type: 5, children: [
      { name: 'VBA', type: 1, children: [
        { name: '_VBA_PROJECT', type: 2, data: s.vbaProject },
        { name: 'dir', type: 2, data: ovbaCompress(s.dir) },
        ...modules.map(m => ({ name: m.name, type: 2, data: m.compressed })),
      ] },
      { name: 'PROJECT', type: 2, data: s.project },
      { name: 'PROJECTwm', type: 2, data: s.wm },
    ],
  });

  const icons = { icoCyr: 'cyr.png', icoLat: 'lat.png', icoNew: 'new.png', icoHelp: 'help.png' };
  const files = [
    { name: '[Content_Types].xml', data: xml(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.ms-word.template.macroEnabledTemplate.main+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
      '</Types>') },
    { name: '_rels/.rels', data: xml(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
      '<Relationship Id="rIdUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/>' +
      '</Relationships>') },
    { name: 'docProps/core.xml', data: xml(
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>Oʻzbek Alifbo</dc:title><dc:description>Lotin / Кирилл / Yangi alifbo (Ö Ğ Ş Ç) converter for Word</dc:description>' +
      '</cp:coreProperties>') },
    { name: 'docProps/app.xml', data: xml(
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office Word</Application><Template>UzAlifbo.dotm</Template></Properties>') },
    { name: 'word/document.xml', data: documentXml() },
    { name: 'word/_rels/document.xml.rels', data: xml(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>' +
      '</Relationships>') },
    { name: 'word/vbaProject.bin', data: vbaBin },
    { name: 'customUI/customUI.xml', data: fs.readFileSync(path.join(ROOT, 'src', 'customUI.xml')) },
    { name: 'customUI/_rels/customUI.xml.rels', data: xml(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      Object.entries(icons).map(([id, f]) => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/${f}"/>`).join('') +
      '</Relationships>') },
    ...Object.values(icons).map(f => ({ name: 'customUI/images/' + f, data: fs.readFileSync(path.join(ROOT, 'assets', f)) })),
  ];

  fs.mkdirSync(path.dirname(OUT), { recursive: true });
  fs.writeFileSync(OUT, zip(files));
  if (process.argv.includes('--bin')) fs.writeFileSync(path.join(ROOT, 'dist', 'vbaProject.bin'), vbaBin);
  console.log(`Built ${path.relative(ROOT, OUT)} v${VERSION} (${fs.statSync(OUT).size} bytes; vbaProject.bin ${vbaBin.length} bytes)`);
  return OUT;
}

// ---------------------------------------------------------------- release package for ordinary users
// dist/UzAlifbo-<version>.zip : UzAlifbo/{UzAlifbo.dotm, Install.cmd, Uninstall.cmd, README.txt}
// dist/UzAlifbo-mac-<version>.zip : UzAlifbo/{UzAlifbo.dotm, Install.command, Uninstall.command, README.txt}
// dist/release-notes.md       : text for the GitHub release page
function release() {
  const dotm = build();
  const crlf = s => s.replace(/\r\n/g, '\n').replace(/\n/g, '\r\n');
  const text = f => crlf(fs.readFileSync(path.join(ROOT, 'release', f), 'utf8').replace(/\{VERSION\}/g, VERSION));
  const bom = s => Buffer.concat([Buffer.from([0xEF, 0xBB, 0xBF]), Buffer.from(s, 'utf8')]);
  for (const f of ['Install.cmd', 'Uninstall.cmd']) {
    if (/[^\x00-\x7e\r\n]/.test(text(f))) throw new Error(`release/${f} must be ASCII (cmd.exe reads it in the OEM code page)`);
  }
  const zipName = `UzAlifbo-${VERSION}.zip`;
  fs.writeFileSync(path.join(ROOT, 'dist', zipName), zip([
    { name: 'UzAlifbo/UzAlifbo.dotm', data: fs.readFileSync(dotm) },
    { name: 'UzAlifbo/Install.cmd', data: Buffer.from(text('Install.cmd'), 'latin1') },
    { name: 'UzAlifbo/Uninstall.cmd', data: Buffer.from(text('Uninstall.cmd'), 'latin1') },
    { name: 'UzAlifbo/README.txt', data: bom(text('README.txt')) },
  ]));

  // dist/UzAlifbo-mac-<version>.zip : the same add-in with Mac installer scripts
  // (UTF-8, LF line endings, executable) and the Mac guide
  const lf = f => fs.readFileSync(path.join(ROOT, 'release', 'mac', f), 'utf8')
    .replace(/\r\n/g, '\n').replace(/\{VERSION\}/g, VERSION);
  for (const f of ['Install.command', 'Uninstall.command']) {
    if (!lf(f).startsWith('#!/bin/bash\n')) throw new Error(`release/mac/${f} must start with #!/bin/bash`);
  }
  const macZip = `UzAlifbo-mac-${VERSION}.zip`;
  fs.writeFileSync(path.join(ROOT, 'dist', macZip), zip([
    { name: 'UzAlifbo/UzAlifbo.dotm', data: fs.readFileSync(dotm), mode: 0o644 },
    { name: 'UzAlifbo/Install.command', data: Buffer.from(lf('Install.command'), 'utf8'), mode: 0o755 },
    { name: 'UzAlifbo/Uninstall.command', data: Buffer.from(lf('Uninstall.command'), 'utf8'), mode: 0o755 },
    { name: 'UzAlifbo/README.txt', data: bom(lf('README.txt')), mode: 0o644 },
  ]));

  // release notes = install guide + this version's section of CHANGELOG.md
  const changelog = fs.readFileSync(path.join(ROOT, 'CHANGELOG.md'), 'utf8').replace(/\r\n/g, '\n');
  const esc = VERSION.replace(/\./g, '\\.');
  const m = changelog.match(new RegExp(`^## \\[?${esc}\\]?.*\\n([\\s\\S]*?)(?=^## |(?![\\s\\S]))`, 'm'));
  if (!m) throw new Error(`CHANGELOG.md has no "## ${VERSION}" section`);
  const notes = fs.readFileSync(path.join(ROOT, 'release', 'release-notes.md'), 'utf8')
    .replace(/\{VERSION\}/g, VERSION).replace('{CHANGES}', m[1].trim());
  fs.writeFileSync(path.join(ROOT, 'dist', 'release-notes.md'), notes);
  console.log(`Packed dist/${zipName}, dist/${macZip} and dist/release-notes.md`);
}

if (require.main === module) {
  if (process.argv.includes('--release')) release(); else build();
}
else module.exports = { build, readSource };
