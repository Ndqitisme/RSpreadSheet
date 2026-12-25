import test from 'node:test';
import assert from 'node:assert/strict';
import { inflateRawSync } from 'node:zlib';

import {
  MAX_XLS_INPUT_BYTES,
  OLE2_XLS_MAGIC,
  XlsWasmError,
  convertXlsToXlsx,
  decodeXlsSheetsTsv,
  initXlsWasm,
  isOle2XlsBytes,
} from '../dist/index.js';

// ---------------------------------------------------------------------------
// Deterministic Pure-JS OLE2 CFB v3 + BIFF8 Fixture Builder
// ---------------------------------------------------------------------------

function concatBytes(parts) {
  let total = 0;
  for (const p of parts) total += p.length;
  const out = new Uint8Array(total);
  let off = 0;
  for (const p of parts) {
    out.set(p, off);
    off += p.length;
  }
  return out;
}

function u16le(n) {
  return new Uint8Array([n & 0xff, (n >>> 8) & 0xff]);
}

function u32le(n) {
  return new Uint8Array([n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff]);
}

function f64le(val) {
  const buf = new ArrayBuffer(8);
  new DataView(buf).setFloat64(0, val, true);
  return new Uint8Array(buf);
}

function encodeUtf16Le(str) {
  const out = new Uint8Array(str.length * 2);
  for (let i = 0; i < str.length; i++) {
    const code = str.charCodeAt(i);
    out[i * 2] = code & 0xff;
    out[i * 2 + 1] = (code >>> 8) & 0xff;
  }
  return out;
}

function biffRecord(recType, payload) {
  return concatBytes([u16le(recType), u16le(payload.length), payload]);
}

function biff8BofPayload(substreamDt) {
  const b = new Uint8Array(16);
  const dv = new DataView(b.buffer);
  dv.setUint16(0, 0x0600, true);
  dv.setUint16(2, substreamDt, true);
  dv.setUint16(4, 0x0dbb, true);
  dv.setUint16(6, 0x07cc, true);
  return b;
}

function biff8ShortUnicodeStr(str) {
  return concatBytes([new Uint8Array([str.length, 0x01]), encodeUtf16Le(str)]);
}

function biff8SstUnicodeStr(str) {
  return concatBytes([u16le(str.length), new Uint8Array([0x01]), encodeUtf16Le(str)]);
}

function makeXfPayload(ifmt) {
  const b = new Uint8Array(20);
  new DataView(b.buffer).setUint16(2, ifmt, true);
  return b;
}

function writeCfbDirEntry(buf, offset, name, objType, color, left, right, child, startSector, streamLen) {
  const dv = new DataView(buf.buffer, buf.byteOffset + offset, 128);
  for (let i = 0; i < name.length; i++) {
    dv.setUint16(i * 2, name.charCodeAt(i), true);
  }
  dv.setUint16(64, (name.length + 1) * 2, true);
  buf[offset + 66] = objType;
  buf[offset + 67] = color;
  dv.setUint32(68, left >>> 0, true);
  dv.setUint32(72, right >>> 0, true);
  dv.setUint32(76, child >>> 0, true);
  dv.setUint32(116, startSector >>> 0, true);
  dv.setUint32(120, streamLen >>> 0, true);
  dv.setUint32(124, 0, true);
}

function wrapOle2V3SingleStream(streamName, rawStream) {
  const SECTOR_SIZE = 512;
  const FREE_SECT = 0xffffffff;
  const END_OF_CHAIN = 0xfffffffe;
  const FAT_SECT = 0xfffffffd;
  const NO_STREAM = 0xffffffff;

  const streamLen = Math.max(rawStream.length, 4096);
  const numStreamSectors = Math.ceil(streamLen / SECTOR_SIZE);
  const totalBytes = (1 + 2 + numStreamSectors) * SECTOR_SIZE;
  const out = new Uint8Array(totalBytes);
  const dv = new DataView(out.buffer);

  out.set(OLE2_XLS_MAGIC, 0);
  dv.setUint16(24, 0x003e, true);
  dv.setUint16(26, 0x0003, true);
  dv.setUint16(28, 0xfffe, true);
  dv.setUint16(30, 9, true);
  dv.setUint16(32, 6, true);
  dv.setUint32(40, 0, true);
  dv.setUint32(44, 1, true);
  dv.setUint32(48, 1, true);
  dv.setUint32(56, 4096, true);
  dv.setUint32(60, END_OF_CHAIN, true);
  dv.setUint32(64, 0, true);
  dv.setUint32(68, END_OF_CHAIN, true);
  dv.setUint32(72, 0, true);
  dv.setUint32(76, 0, true);
  for (let i = 1; i < 109; i++) {
    dv.setUint32(76 + i * 4, FREE_SECT, true);
  }

  const fatBase = SECTOR_SIZE;
  for (let i = 0; i < 128; i++) {
    let val = FREE_SECT;
    if (i === 0) val = FAT_SECT;
    else if (i === 1) val = END_OF_CHAIN;
    else if (i >= 2 && i < 2 + numStreamSectors) {
      val = i + 1 < 2 + numStreamSectors ? i + 1 : END_OF_CHAIN;
    }
    dv.setUint32(fatBase + i * 4, val, true);
  }

  const dirBase = 2 * SECTOR_SIZE;
  writeCfbDirEntry(out, dirBase, 'Root Entry', 5, 1, NO_STREAM, NO_STREAM, 1, END_OF_CHAIN, 0);
  writeCfbDirEntry(out, dirBase + 128, streamName, 2, 1, NO_STREAM, NO_STREAM, NO_STREAM, 2, streamLen);
  for (let slot = 2; slot < 4; slot++) {
    const eBase = dirBase + slot * 128;
    dv.setUint32(eBase + 68, NO_STREAM, true);
    dv.setUint32(eBase + 72, NO_STREAM, true);
    dv.setUint32(eBase + 76, NO_STREAM, true);
  }

  out.set(rawStream, 3 * SECTOR_SIZE);
  return out;
}

function buildBiff8Fixture() {
  const sh1Parts = [biffRecord(0x0809, biff8BofPayload(0x0010))];

  const dim1 = new Uint8Array(14);
  new DataView(dim1.buffer).setUint32(4, 5, true);
  new DataView(dim1.buffer).setUint16(10, 5, true);
  sh1Parts.push(biffRecord(0x0200, dim1));

  // Row 0: A1 = SST[0] (Vietnamese + quotes), D1 = SST[1] (leading zero)
  for (const [col, sstIdx] of [[0, 0], [3, 1]]) {
    sh1Parts.push(biffRecord(0x00fd, concatBytes([u16le(0), u16le(col), u16le(0), u32le(sstIdx)])));
  }

  // Row 1: numbers 100, 200, 300.5, 42 (RK)
  for (const [col, val] of [[0, 100], [1, 200], [2, 300.5]]) {
    sh1Parts.push(biffRecord(0x0203, concatBytes([u16le(1), u16le(col), u16le(0), f64le(val)])));
  }
  sh1Parts.push(biffRecord(0x027e, concatBytes([u16le(1), u16le(3), u16le(0), u32le((42 << 2) | 0x02)])));

  // Row 2: 1900 date 46381 (2026-12-25) with ixfe=1 (ifmt=14)
  sh1Parts.push(biffRecord(0x0203, concatBytes([u16le(2), u16le(0), u16le(1), f64le(46381)])));

  // Row 3: booleans and errors
  for (const [col, bVal, isErr] of [[0, 1, 0], [1, 0, 0], [2, 0x07, 1], [3, 0x17, 1], [4, 0x2a, 1]]) {
    sh1Parts.push(
      biffRecord(0x0205, concatBytes([u16le(3), u16le(col), u16le(0), new Uint8Array([bVal, isErr])])),
    );
  }

  // Row 4: formula A5 = A2+B2 cached 300.0
  const rgce = new Uint8Array([0x44, 0x01, 0x00, 0x00, 0xc0, 0x44, 0x01, 0x00, 0x01, 0xc0, 0x03]);
  sh1Parts.push(
    biffRecord(
      0x0006,
      concatBytes([u16le(4), u16le(0), u16le(0), f64le(300), u16le(0), u32le(0), u16le(rgce.length), rgce]),
    ),
  );

  // Merge A1:C1
  sh1Parts.push(biffRecord(0x00e5, concatBytes([u16le(1), u16le(0), u16le(0), u16le(0), u16le(2)])));
  sh1Parts.push(biffRecord(0x000a, new Uint8Array(0)));
  const sh1 = concatBytes(sh1Parts);

  const sh2 = concatBytes([
    biffRecord(0x0809, biff8BofPayload(0x0010)),
    biffRecord(0x0203, concatBytes([u16le(4), u16le(3), u16le(0), f64le(777.25)])),
    biffRecord(0x000a, new Uint8Array(0)),
  ]);

  const buildGlobals = (sh1Pos, sh2Pos) =>
    concatBytes([
      biffRecord(0x0809, biff8BofPayload(0x0005)),
      biffRecord(0x0042, u16le(1200)),
      biffRecord(0x0022, u16le(0)),
      biffRecord(0x00e0, makeXfPayload(0)),
      biffRecord(0x00e0, makeXfPayload(14)),
      biffRecord(0x0085, concatBytes([u32le(sh1Pos), new Uint8Array([0x00, 0x00]), biff8ShortUnicodeStr('Tổng hợp')])),
      biffRecord(
        0x0085,
        concatBytes([u32le(sh2Pos), new Uint8Array([0x01, 0x00]), biff8ShortUnicodeStr('Ẩn chi tiết')]),
      ),
      biffRecord(
        0x00fc,
        concatBytes([
          u32le(2),
          u32le(2),
          biff8SstUnicodeStr('Công ty TNHH Đại Việt — "ệộữẳ"'),
          biff8SstUnicodeStr('0518431563'),
        ]),
      ),
      biffRecord(0x000a, new Uint8Array(0)),
    ]);

  const dummy = buildGlobals(0, 0);
  const sh1Off = dummy.length;
  const sh2Off = sh1Off + sh1.length;
  const wbStream = concatBytes([buildGlobals(sh1Off, sh2Off), sh1, sh2]);
  return wrapOle2V3SingleStream('Workbook', wbStream);
}

/** Minimal ZIP reader for test verification of produced `.xlsx` entries. */
function extractZipEntries(zipBytes) {
  const dv = new DataView(zipBytes.buffer, zipBytes.byteOffset, zipBytes.byteLength);
  const decoder = new TextDecoder('utf-8');
  const entries = new Map();

  // Locate EOCD (`PK\x05\x06`)
  let eocdOffset = -1;
  for (let i = zipBytes.length - 22; i >= Math.max(0, zipBytes.length - 65557); i--) {
    if (
      zipBytes[i] === 0x50 &&
      zipBytes[i + 1] === 0x4b &&
      zipBytes[i + 2] === 0x05 &&
      zipBytes[i + 3] === 0x06
    ) {
      eocdOffset = i;
      break;
    }
  }
  assert.ok(eocdOffset >= 0, 'ZIP must contain EOCD signature');

  const totalEntries = dv.getUint16(eocdOffset + 10, true);
  let cdPos = dv.getUint32(eocdOffset + 16, true);

  for (let i = 0; i < totalEntries; i++) {
    assert.equal(dv.getUint32(cdPos, true), 0x02014b50, 'Central Directory signature');
    const method = dv.getUint16(cdPos + 10, true);
    const compSize = dv.getUint32(cdPos + 20, true);
    const nameLen = dv.getUint16(cdPos + 28, true);
    const extraLen = dv.getUint16(cdPos + 30, true);
    const commentLen = dv.getUint16(cdPos + 32, true);
    const localHeaderOff = dv.getUint32(cdPos + 42, true);

    const name = decoder.decode(zipBytes.subarray(cdPos + 46, cdPos + 46 + nameLen));
    cdPos += 46 + nameLen + extraLen + commentLen;

    assert.equal(dv.getUint32(localHeaderOff, true), 0x04034b50, 'Local Header signature');
    const localNameLen = dv.getUint16(localHeaderOff + 26, true);
    const localExtraLen = dv.getUint16(localHeaderOff + 28, true);
    const dataStart = localHeaderOff + 30 + localNameLen + localExtraLen;
    const rawSlice = zipBytes.subarray(dataStart, dataStart + compSize);
    const plain = method === 0 ? rawSlice : inflateRawSync(rawSlice);
    entries.set(name, decoder.decode(plain));
  }
  return entries;
}

const FIXTURE_XLS = buildBiff8Fixture();

// Run concurrency test FIRST to exercise singleton initialization race cleanly!
test('concurrent initXlsWasm + convertXlsToXlsx + decodeXlsSheetsTsv settle deterministically', async () => {
  const [initA, initB, xlsx1, xlsx2, tsv1, xlsx3] = await Promise.all([
    initXlsWasm(),
    initXlsWasm(),
    convertXlsToXlsx(FIXTURE_XLS),
    convertXlsToXlsx(FIXTURE_XLS),
    decodeXlsSheetsTsv(FIXTURE_XLS),
    convertXlsToXlsx(FIXTURE_XLS),
  ]);

  assert.equal(initA, undefined);
  assert.equal(initB, undefined);
  assert.ok(xlsx1 instanceof Uint8Array);
  assert.deepEqual(xlsx1, xlsx2);
  assert.deepEqual(xlsx1, xlsx3);
  assert.equal(tsv1.length, 2);
});

test('isOle2XlsBytes detects OLE2 magic without loading WASM', () => {
  assert.equal(isOle2XlsBytes(FIXTURE_XLS), true);
  assert.equal(isOle2XlsBytes(OLE2_XLS_MAGIC), true);
  assert.equal(isOle2XlsBytes(new Uint8Array(0)), false);
  assert.equal(isOle2XlsBytes(new Uint8Array([0xd0, 0xcf, 0x11])), false);
  assert.equal(isOle2XlsBytes(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0, 0])), false);
});

test('convertXlsToXlsx produces valid ZIP/OpenXML preserving Vietnamese text, merges, dates, and formulas', async () => {
  const xlsx = await convertXlsToXlsx(FIXTURE_XLS);
  assert.ok(xlsx instanceof Uint8Array);
  assert.equal(xlsx[0], 0x50); // P
  assert.equal(xlsx[1], 0x4b); // K
  assert.equal(xlsx[2], 0x03);
  assert.equal(xlsx[3], 0x04);

  const entries = extractZipEntries(xlsx);
  assert.ok(entries.has('[Content_Types].xml'));
  assert.ok(entries.has('xl/workbook.xml'));
  assert.ok(entries.has('xl/worksheets/sheet1.xml'));
  assert.ok(entries.has('xl/worksheets/sheet2.xml'));

  const workbookXml = entries.get('xl/workbook.xml');
  const idxSheet1 = workbookXml.indexOf('Tổng hợp');
  const idxSheet2 = workbookXml.indexOf('Ẩn chi tiết');
  assert.ok(idxSheet1 > 0 && idxSheet2 > idxSheet1, 'workbook.xml must preserve exact tab order');

  const sstXml = entries.get('xl/sharedStrings.xml') ?? '';
  const sheet1Xml = entries.get('xl/worksheets/sheet1.xml');
  assert.ok(
    sstXml.includes('Công ty TNHH Đại Việt') || sheet1Xml.includes('Công ty TNHH Đại Việt'),
    'Vietnamese UTF-16LE string must survive conversion',
  );
  assert.ok(
    sstXml.includes('0518431563') || sheet1Xml.includes('0518431563'),
    'leading-zero text must survive conversion',
  );
  assert.ok(sheet1Xml.includes('A1:C1'), 'merged region A1:C1 must be preserved');
  assert.ok(sheet1Xml.includes('<f>A2+B2</f>'), 'BIFF8 formula A2+B2 must be preserved');
  assert.ok(sheet1Xml.includes('46381'), '1900 date serial must be preserved');

  const sheet2Xml = entries.get('xl/worksheets/sheet2.xml');
  assert.ok(sheet2Xml.includes('777.25'), 'sheet2 non-zero offset cell D5 must be preserved');
});

test('decodeXlsSheetsTsv returns ordered sheets with Vietnamese strings and numbers without BOM', async () => {
  const sheets = await decodeXlsSheetsTsv(FIXTURE_XLS);
  assert.equal(sheets.length, 2);
  assert.equal(sheets[0].name, 'Tổng hợp');
  assert.equal(sheets[1].name, 'Ẩn chi tiết');

  for (const s of sheets) {
    assert.ok(!s.tsv.startsWith('\uFEFF'), 'TSV must not have UTF-8 BOM');
  }

  const lines1 = sheets[0].tsv.trimEnd().split('\r\n');
  assert.ok(lines1[0].includes('Công ty TNHH Đại Việt'));
  assert.ok(lines1[0].includes('0518431563'));
  assert.ok(lines1[1].startsWith('100\t200\t300.5\t42'));
  assert.ok(lines1[2].startsWith('46381'));
  assert.equal(lines1[3], 'TRUE\tFALSE\t#DIV/0!\t#REF!\t#N/A');
  assert.ok(lines1[4].startsWith('300'));

  const lines2 = sheets[1].tsv.trimEnd().split('\r\n');
  assert.equal(lines2.length, 5);
  assert.equal(lines2[4], '\t\t\t777.25');
});

test('rejects empty, garbage, ZIP, truncated OLE2, encrypted, and oversized payloads cleanly', async () => {
  await assert.rejects(
    () => convertXlsToXlsx(new Uint8Array(0)),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_EMPTY_INPUT',
  );

  await assert.rejects(
    () => convertXlsToXlsx(new TextEncoder().encode('plain csv,data\n1,2')),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_NOT_OLE2',
  );

  await assert.rejects(
    () => decodeXlsSheetsTsv(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 1, 2, 3, 4])),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_NOT_OLE2',
  );

  const truncatedOle2 = concatBytes([OLE2_XLS_MAGIC, new Uint8Array(32)]);
  await assert.rejects(
    () => convertXlsToXlsx(truncatedOle2),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_CORRUPTED',
  );

  const encBiff = concatBytes([
    biffRecord(0x0809, biff8BofPayload(0x0005)),
    biffRecord(0x002f, new Uint8Array([1, 0, 1, 0])),
    biffRecord(0x000a, new Uint8Array(0)),
  ]);
  const encXls = wrapOle2V3SingleStream('Workbook', encBiff);
  await assert.rejects(
    () => convertXlsToXlsx(encXls),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_ENCRYPTED',
  );

  const encPkg = wrapOle2V3SingleStream('EncryptedPackage', new Uint8Array(4096).fill(0xaa));
  await assert.rejects(
    () => decodeXlsSheetsTsv(encPkg),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_ENCRYPTED',
  );

  const oversized = new Uint8Array(MAX_XLS_INPUT_BYTES + 1);
  oversized.set(OLE2_XLS_MAGIC, 0);
  await assert.rejects(
    () => convertXlsToXlsx(oversized),
    (err) => err instanceof XlsWasmError && err.code === 'XLS_INPUT_TOO_LARGE',
  );
});

test('supports subarray views with non-zero byteOffset identically', async () => {
  const padded = new Uint8Array(FIXTURE_XLS.length + 37);
  padded.fill(0xde);
  padded.set(FIXTURE_XLS, 19);
  const view = padded.subarray(19, 19 + FIXTURE_XLS.length);

  assert.equal(view.byteOffset, 19);
  assert.equal(isOle2XlsBytes(view), true);

  const [directXlsx, viewXlsx, viewSheets] = await Promise.all([
    convertXlsToXlsx(FIXTURE_XLS),
    convertXlsToXlsx(view),
    decodeXlsSheetsTsv(view),
  ]);
  assert.deepEqual(viewXlsx, directXlsx);
  assert.equal(viewSheets.length, 2);
  assert.equal(viewSheets[0].name, 'Tổng hợp');
});

test('initXlsWasm recovers cleanly after failed init and accepts explicit BufferSource', async () => {
  const { execFileSync } = await import('node:child_process');
  const script = `
    import assert from 'node:assert/strict';
    import { readFile } from 'node:fs/promises';
    import { initXlsWasm, XlsWasmError, convertXlsToXlsx } from './dist/index.js';

    await assert.rejects(
      () => initXlsWasm(new Uint8Array([0x00, 0x01, 0x02, 0x03])),
      (err) => err instanceof XlsWasmError,
    );

    const wasmBytes = await readFile(new URL('./dist/pkg/rspreadsheet_xls_bg.wasm', import.meta.url));
    await initXlsWasm(wasmBytes);
    await assert.rejects(
      () => convertXlsToXlsx(new Uint8Array(0)),
      (err) => err instanceof XlsWasmError && err.code === 'XLS_EMPTY_INPUT',
    );
  `;
  execFileSync(process.execPath, ['--input-type=module', '-e', script], {
    cwd: new URL('..', import.meta.url),
    stdio: 'pipe',
  });
});
