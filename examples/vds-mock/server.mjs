#!/usr/bin/env node
/**
 * Plain-HTTP LAN mock server mirroring VDS (ASP.NET Core Kestrel + jQuery 2.1.4 + Bootstrap 3.3.7 + Vue 2.7.14).
 *
 * Key properties matching VDS production environment (without ever touching production):
 * - Serves static assets with ZERO HTTP compression (no `Content-Encoding`) and NO `Cache-Control` header.
 * - Binds to the machine's LAN IPv4 address by default (non-localhost -> `window.isSecureContext === false`).
 * - Serves the built single-script embed bundle from `artifacts/embed/rspreadsheet/` at `/lib/rspreadsheet/*`.
 * - Serves real `jquery@2.1.4`, `bootstrap@3.3.7`, and `vue@2.7.14` from workspace `e2e/node_modules/` at `/vendor/*`.
 * - Generates 100% synthetic `.xlsx` (rich styles/formulas/merges/PNG/multi-sheet/hidden-sheet, 3 tab files,
 *   20k x 20 benchmark), `.xls` (OLE2 CFB v3 + BIFF8), corrupt ZIP, and password-protected fixtures in pure Node.
 * - Provides in-memory `POST /api/vds/save?id=...` and `GET /api/vds/saved/:id` for automated round-trip verification.
 *
 * Usage:
 *   node examples/vds-mock/server.mjs [--host <lan-ip>] [--port 4180]
 *
 * Licensed under MIT OR Apache-2.0.
 */

import crypto from 'node:crypto';
import fs from 'node:fs';
import http from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';

const MOCK_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(MOCK_DIR, '..', '..');
const DEFAULT_EMBED_DIR = path.join(REPO_ROOT, 'artifacts', 'embed', 'rspreadsheet');

/* ============================================================================
 * LAN IPv4 Auto-Discovery (Non-Localhost Plain HTTP)
 * ============================================================================ */

function isPrivateLanIpv4(addr) {
  if (addr.startsWith('192.168.') || addr.startsWith('10.')) return true;
  if (addr.startsWith('172.')) {
    const second = Number(addr.split('.')[1]);
    return second >= 16 && second <= 31;
  }
  return false;
}

function isTunnelInterface(name) {
  return /warp|vpn|wireguard|tailscale|zerotier|vethernet|docker|wsl|hyper-v|virtual|loopback|tap|tun/i.test(name);
}

export function detectLanIpv4() {
  const ifaces = os.networkInterfaces();
  const preferred = [];
  const secondary = [];
  const fallback = [];

  for (const [name, list] of Object.entries(ifaces)) {
    for (const entry of list || []) {
      if (entry.family !== 'IPv4' || entry.internal) continue;
      if (entry.address.startsWith('169.254.')) continue;
      if (!isTunnelInterface(name) && isPrivateLanIpv4(entry.address)) {
        preferred.push({ name, address: entry.address });
      } else if (!isTunnelInterface(name)) {
        secondary.push({ name, address: entry.address });
      } else {
        fallback.push({ name, address: entry.address });
      }
    }
  }

  return preferred[0]?.address ?? secondary[0]?.address ?? fallback[0]?.address ?? '127.0.0.1';
}

/* ============================================================================
 * Pure-Node CRC-32, PNG, ZIP (.xlsx), and OLE2 BIFF8 (.xls) Fixture Builders
 * ============================================================================ */

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const typeBuf = Buffer.from(type, 'ascii');
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

function generateSyntheticPng(width = 180, height = 84) {
  const raw = Buffer.alloc((width * 4 + 1) * height);
  const setPx = (x, y, r, g, b, a = 255) => {
    const off = y * (width * 4 + 1) + 1 + x * 4;
    raw[off] = r;
    raw[off + 1] = g;
    raw[off + 2] = b;
    raw[off + 3] = a;
  };
  for (let y = 0; y < height; y += 1) {
    raw[y * (width * 4 + 1)] = 0;
    for (let x = 0; x < width; x += 1) {
      if (x < 2 || y < 2 || x >= width - 2 || y >= height - 2) {
        setPx(x, y, 0x1d, 0x6a, 0xd0);
      } else if (y < 22) {
        setPx(x, y, 0xc2, 0x41, 0x0c);
      } else if (y >= 30 && y < 66 && x >= 16 && x < width - 16) {
        const stripe = (x - 16) % 10;
        const dark = stripe === 0 || stripe === 1 || stripe === 4 || stripe === 7;
        setPx(x, y, dark ? 0x22 : 0xff, dark ? 0x25 : 0xff, dark ? 0x2a : 0xff);
      } else {
        setPx(x, y, 0xfa, 0xf8, 0xf5);
      }
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 6;
  const idat = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', idat),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function buildZip(entries, { compress = false } = {}) {
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const [name, content] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const rawBytes = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const crc = crc32(rawBytes);
    const useDeflate = compress && rawBytes.length > 64 && !name.endsWith('.png');
    const compBytes = useDeflate ? zlib.deflateRawSync(rawBytes, { level: 6 }) : rawBytes;
    const method = useDeflate ? 8 : 0;

    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0x0021, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(compBytes.length, 18);
    local.writeUInt32LE(rawBytes.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(0, 28);
    nameBytes.copy(local, 30);
    locals.push(local, compBytes);

    const central = Buffer.alloc(46 + nameBytes.length);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x0021, 14);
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
    centrals.push(central);

    offset += local.length + compBytes.length;
  }

  const centralBuf = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);
  return Buffer.concat([...locals, centralBuf, eocd]);
}

export function buildRichOrderXlsx() {
  const png = generateSyntheticPng(180, 84);
  return buildZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="订单明细" sheetId="1" r:id="rId1"/>
    <sheet name="内部核算" sheetId="2" state="hidden" r:id="rId2"/>
    <sheet name="汇总表" sheetId="3" r:id="rId3"/>
  </sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
    ],
    [
      'xl/styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="[$-804]yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/>
    <numFmt numFmtId="165" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="11"/><color rgb="FF22252A"/><name val="Microsoft YaHei UI"/></font>
    <font><b/><sz val="11"/><color rgb="FF22252A"/><name val="Microsoft YaHei UI"/></font>
    <font><b/><sz val="13"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei UI"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF6F3EF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEAF3FE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1D6AD0"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD8D2C9"/></left>
      <right style="thin"><color rgb="FFD8D2C9"/></right>
      <top style="thin"><color rgb="FFD8D2C9"/></top>
      <bottom style="thin"><color rgb="FFD8D2C9"/></bottom>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews>
    <sheetView tabSelected="1" workbookViewId="0">
      <pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="2" width="26" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
    <col min="4" max="4" width="14" customWidth="1"/>
    <col min="5" max="5" width="14" customWidth="1"/>
    <col min="6" max="6" width="16" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1" ht="30" customHeight="1">
      <c r="A1" s="6" t="inlineStr"><is><t>VDS 生产订单明细表 · Bảng chi tiết đơn hàng</t></is></c>
      <c r="B1" s="6"/><c r="C1" s="6"/><c r="D1" s="6"/><c r="E1" s="6"/><c r="F1" s="6"/>
    </row>
    <row r="2" ht="24" customHeight="1">
      <c r="A2" s="1" t="inlineStr"><is><t>货号</t></is></c>
      <c r="B2" s="1" t="inlineStr"><is><t>品名 / Tên hàng</t></is></c>
      <c r="C2" s="1" t="inlineStr"><is><t>交期</t></is></c>
      <c r="D2" s="1" t="inlineStr"><is><t>数量</t></is></c>
      <c r="E2" s="1" t="inlineStr"><is><t>单价</t></is></c>
      <c r="F2" s="1" t="inlineStr"><is><t>金额</t></is></c>
    </row>
    <row r="3" ht="24" customHeight="1">
      <c r="A3" s="5" t="inlineStr"><is><t>0010482</t></is></c>
      <c r="B3" s="5" t="inlineStr"><is><t>缎面织标 · Nhãn dệt</t></is></c>
      <c r="C3" s="2"><v>46096</v></c>
      <c r="D3" s="3"><v>1200</v></c>
      <c r="E3" s="3"><v>15.5</v></c>
      <c r="F3" s="3"><f>D3*E3</f><v>18600</v></c>
    </row>
    <row r="4" ht="24" customHeight="1">
      <c r="A4" s="5" t="inlineStr"><is><t>0010483</t></is></c>
      <c r="B4" s="5" t="inlineStr"><is><t>纸质吊牌 · Thẻ treo</t></is></c>
      <c r="C4" s="2"><v>46101</v></c>
      <c r="D4" s="3"><v>3500</v></c>
      <c r="E4" s="3"><v>4.2</v></c>
      <c r="F4" s="3"><f>D4*E4</f><v>14700</v></c>
    </row>
    <row r="5" ht="24" customHeight="1">
      <c r="A5" s="5" t="inlineStr"><is><t>0010484</t></is></c>
      <c r="B5" s="5" t="inlineStr"><is><t>条码标签 · Tem mã vạch</t></is></c>
      <c r="C5" s="2"><v>46108</v></c>
      <c r="D5" s="3"><v>800</v></c>
      <c r="E5" s="3"><v>22.75</v></c>
      <c r="F5" s="3"><f>D5*E5</f><v>18200</v></c>
    </row>
    <row r="6" ht="26" customHeight="1">
      <c r="A6" s="1" t="inlineStr"><is><t>合计</t></is></c>
      <c r="B6" s="1" t="inlineStr"><is><t>共 3 项</t></is></c>
      <c r="C6" s="1" t="inlineStr"><is><t>Q1</t></is></c>
      <c r="D6" s="4"><f>SUM(D3:D5)</f><v>5500</v></c>
      <c r="E6" s="1" t="inlineStr"><is><t>-</t></is></c>
      <c r="F6" s="4"><f>SUM(F3:F5)</f><v>51500</v></c>
    </row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A1:F1"/></mergeCells>
  <drawing r:id="rId1"/>
</worksheet>`,
    ],
    [
      'xl/worksheets/_rels/sheet1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
    ],
    [
      'xl/drawings/drawing1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>6</xdr:col><xdr:colOff>152400</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>8</xdr:col><xdr:colOff>600000</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>95250</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="2" name="VdsLabelImage" descr="Synthetic Product Label"/>
        <xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rId1"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`,
    ],
    [
      'xl/drawings/_rels/drawing1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>`,
    ],
    ['xl/media/image1.png', png],
    [
      'xl/worksheets/sheet2.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>HiddenInternalCalc</t></is></c></row></sheetData>
</worksheet>`,
    ],
    [
      'xl/worksheets/sheet3.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="inlineStr"><is><t>汇总指标</t></is></c>
      <c r="B1" s="1" t="inlineStr"><is><t>金额</t></is></c>
    </row>
    <row r="2">
      <c r="A2" s="5" t="inlineStr"><is><t>订单总金额</t></is></c>
      <c r="B2" s="4"><f>SUM('订单明细'!F3:F5)</f><v>51500</v></c>
    </row>
  </sheetData>
</worksheet>`,
    ],
  ]);
}

export function buildProtectedAndExternalPreservedXlsx() {
  return buildZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="受保护报价单" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>`,
    ],
    [
      'xl/externalLinks/externalLink1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1">
    <sheetNames><sheetName val="PriceList"/></sheetNames>
  </externalBook>
</externalLink>`,
    ],
    [
      'xl/externalLinks/_rels/externalLink1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="PriceList.xlsx" TargetMode="External"/>
</Relationships>`,
    ],
    [
      'xl/styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Microsoft YaHei UI"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0" hidden="1"/></xf>
  </cellXfs>
</styleSheet>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>货号</t></is></c>
      <c r="B1" t="inlineStr"><is><t>数量</t></is></c>
      <c r="C1" t="inlineStr"><is><t>外部引用价</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>P-9001</t></is></c>
      <c r="B2" s="1"><v>50</v></c>
      <c r="C2"><f>[1]PriceList!B2</f><v>128.5</v></c>
    </row>
  </sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
</worksheet>`,
    ],
  ]);
}

export function buildLossyWarningXlsx() {
  return buildZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="受保护报价单" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
           xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>货号</t></is></c>
      <c r="B1" t="inlineStr"><is><t>数量</t></is></c>
      <c r="C1" t="inlineStr"><is><t>外部引用价</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>P-9001</t></is></c>
      <c r="B2"><v>50</v></c>
      <c r="C2"><f>[1]PriceList!B2</f><v>128.5</v></c>
    </row>
  </sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
  <mc:AlternateContent>
    <mc:Choice Requires="x14">
      <controls>
        <control shapeId="1025" r:id="rIdCtrl1" name="CheckBox1"/>
      </controls>
    </mc:Choice>
    <mc:Fallback>
      <controls>
        <control shapeId="1025" r:id="rIdCtrl1" name="CheckBox1"/>
      </controls>
    </mc:Fallback>
  </mc:AlternateContent>
  <oleObjects>
    <oleObject progId="Package" shapeId="1026" r:id="rIdOle1"/>
  </oleObjects>
</worksheet>`,
    ],
  ]);
}

function buildSimpleTabXlsx(sheetName, tag, baseVal) {
  return buildZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="${sheetName}" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>${tag}-标题</t></is></c>
      <c r="B1" t="inlineStr"><is><t>数值</t></is></c>
      <c r="C1" t="inlineStr"><is><t>双倍</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>${tag}-初始值</t></is></c>
      <c r="B2"><v>${baseVal}</v></c>
      <c r="C2"><f>B2*2</f><v>${baseVal * 2}</v></c>
    </row>
  </sheetData>
</worksheet>`,
    ],
  ]);
}

export function buildUncachedVolatileXlsx() {
  return buildZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="时钟测试" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>TODAY()</f></c>
      <c r="B1"><f>YEAR(A1)*10000+MONTH(A1)*100+DAY(A1)</f></c>
      <c r="C1"><f>NOW()</f></c>
      <c r="D1"><f>HOUR(C1)</f></c>
    </row>
  </sheetData>
</worksheet>`,
    ],
  ]);
}

export function buildTimePeriodTodayXlsx(centerSerial) {
  const s = Number.isFinite(centerSerial)
    ? Math.trunc(centerSerial)
    : Math.floor(Date.now() / 86_400_000) + 25569;
  return buildZip([
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    ],
    [
      'xl/workbook.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="日期条件格式" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    ],
    [
      'xl/_rels/workbook.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`,
    ],
    [
      'xl/styles.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>
  <fonts count="1"><font><sz val="11"/><name val="Microsoft YaHei UI"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <dxfs count="1">
    <dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFCC00"/><bgColor rgb="FFFFCC00"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols><col min="1" max="1" width="18" customWidth="1"/></cols>
  <sheetData>
    <row r="1" ht="24" customHeight="1"><c r="A1" s="1"><v>${s - 1}</v></c></row>
    <row r="2" ht="24" customHeight="1"><c r="A2" s="1"><v>${s}</v></c></row>
    <row r="3" ht="24" customHeight="1"><c r="A3" s="1"><v>${s + 1}</v></c></row>
  </sheetData>
  <conditionalFormatting sqref="A1:A3">
    <cfRule type="timePeriod" dxfId="0" priority="1" timePeriod="today"/>
  </conditionalFormatting>
</worksheet>`,
    ],
  ]);
}

function colLetters(idx) {
  let n = idx;
  let out = '';
  while (n >= 0) {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  }
  return out;
}

export function buildBench20kXlsx(rowCount = 20_000, colCount = 20) {
  const letters = Array.from({ length: colCount }, (_, c) => colLetters(c));
  const chunks = [];
  chunks.push(
    '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>',
  );
  // Header row 1
  const hdrCells = letters.map((col, c) => `<c r="${col}1" t="inlineStr"><is><t>列${c + 1}</t></is></c>`).join('');
  chunks.push(`<row r="1">${hdrCells}</row>`);
  for (let r = 2; r <= rowCount; r += 1) {
    const parts = [`<row r="${r}">`];
    parts.push(`<c r="A${r}" t="inlineStr"><is><t>SO-${String(r).padStart(6, '0')}</t></is></c>`);
    parts.push(`<c r="B${r}" t="inlineStr"><is><t>客户-${(r % 250) + 1}</t></is></c>`);
    parts.push(`<c r="C${r}" t="inlineStr"><is><t>品名-${(r % 120) + 1}</t></is></c>`);
    for (let c = 3; c < colCount - 1; c += 1) {
      parts.push(`<c r="${letters[c]}${r}"><v>${((r * 7 + c * 13) % 9973) / 10}</v></c>`);
    }
    const lastCol = letters[colCount - 1];
    const sumVal = Math.round((((r * 7 + 3 * 13) % 9973) / 10 + ((r * 7 + 4 * 13) % 9973) / 10) * 100) / 100;
    parts.push(`<c r="${lastCol}${r}"><f>D${r}+E${r}</f><v>${sumVal}</v></c>`);
    parts.push('</row>');
    chunks.push(parts.join(''));
  }
  chunks.push('</sheetData></worksheet>');

  return buildZip(
    [
      [
        '[Content_Types].xml',
        `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
      ],
      [
        '_rels/.rels',
        `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
      ],
      [
        'xl/workbook.xml',
        `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="大表20k" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
      ],
      [
        'xl/_rels/workbook.xml.rels',
        `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
      ],
      ['xl/worksheets/sheet1.xml', chunks.join('')],
    ],
    { compress: true },
  );
}

/* ============================================================================
 * Pure-Node OLE2 CFB v3 + BIFF8 (.xls) & Encrypted OLE2 Fixture Builders
 * ============================================================================ */

const OLE2_MAGIC = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

function concatU8(parts) {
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
function u16le(n) { return new Uint8Array([n & 0xff, (n >>> 8) & 0xff]); }
function u32le(n) { return new Uint8Array([n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff]); }
function f64le(val) { const b = new ArrayBuffer(8); new DataView(b).setFloat64(0, val, true); return new Uint8Array(b); }
function utf16le(str) {
  const out = new Uint8Array(str.length * 2);
  for (let i = 0; i < str.length; i += 1) {
    const code = str.charCodeAt(i);
    out[i * 2] = code & 0xff;
    out[i * 2 + 1] = (code >>> 8) & 0xff;
  }
  return out;
}
function biffRecord(recType, payload) { return concatU8([u16le(recType), u16le(payload.length), payload]); }
function biff8BofPayload(dt) {
  const b = new Uint8Array(16);
  const dv = new DataView(b.buffer);
  dv.setUint16(0, 0x0600, true);
  dv.setUint16(2, dt, true);
  dv.setUint16(4, 0x0dbb, true);
  dv.setUint16(6, 0x07cc, true);
  return b;
}
function biff8ShortStr(str) { return concatU8([new Uint8Array([str.length, 0x01]), utf16le(str)]); }
function biff8SstStr(str) { return concatU8([u16le(str.length), new Uint8Array([0x01]), utf16le(str)]); }
function makeXfPayload(ifmt) { const b = new Uint8Array(20); new DataView(b.buffer).setUint16(2, ifmt, true); return b; }

function writeCfbDirEntry(buf, offset, name, objType, color, left, right, child, startSector, streamLen) {
  const dv = new DataView(buf.buffer, buf.byteOffset + offset, 128);
  for (let i = 0; i < name.length; i += 1) dv.setUint16(i * 2, name.charCodeAt(i), true);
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

function wrapOle2SingleStream(streamName, rawStream) {
  const SECTOR = 512;
  const FREE = 0xffffffff;
  const EOC = 0xfffffffe;
  const FAT = 0xfffffffd;
  const NO_STREAM = 0xffffffff;
  const streamLen = Math.max(rawStream.length, 4096);
  const numSectors = Math.ceil(streamLen / SECTOR);
  const out = new Uint8Array((1 + 2 + numSectors) * SECTOR);
  const dv = new DataView(out.buffer);

  out.set(OLE2_MAGIC, 0);
  dv.setUint16(24, 0x003e, true);
  dv.setUint16(26, 0x0003, true);
  dv.setUint16(28, 0xfffe, true);
  dv.setUint16(30, 9, true);
  dv.setUint16(32, 6, true);
  dv.setUint32(44, 1, true);
  dv.setUint32(48, 1, true);
  dv.setUint32(56, 4096, true);
  dv.setUint32(60, EOC, true);
  dv.setUint32(68, EOC, true);
  dv.setUint32(76, 0, true);
  for (let i = 1; i < 109; i += 1) dv.setUint32(76 + i * 4, FREE, true);

  for (let i = 0; i < 128; i += 1) {
    let val = FREE;
    if (i === 0) val = FAT;
    else if (i === 1) val = EOC;
    else if (i >= 2 && i < 2 + numSectors) val = i + 1 < 2 + numSectors ? i + 1 : EOC;
    dv.setUint32(SECTOR + i * 4, val, true);
  }

  const dirBase = 2 * SECTOR;
  writeCfbDirEntry(out, dirBase, 'Root Entry', 5, 1, NO_STREAM, NO_STREAM, 1, EOC, 0);
  writeCfbDirEntry(out, dirBase + 128, streamName, 2, 1, NO_STREAM, NO_STREAM, NO_STREAM, 2, streamLen);
  for (let slot = 2; slot < 4; slot += 1) {
    const eBase = dirBase + slot * 128;
    dv.setUint32(eBase + 68, NO_STREAM, true);
    dv.setUint32(eBase + 72, NO_STREAM, true);
    dv.setUint32(eBase + 76, NO_STREAM, true);
  }
  out.set(rawStream, 3 * SECTOR);
  return Buffer.from(out);
}

export function buildLegacyBiff8Xls() {
  const sh1Parts = [biffRecord(0x0809, biff8BofPayload(0x0010))];
  const dim1 = new Uint8Array(14);
  new DataView(dim1.buffer).setUint32(4, 4, true);
  new DataView(dim1.buffer).setUint16(10, 4, true);
  sh1Parts.push(biffRecord(0x0200, dim1));
  sh1Parts.push(biffRecord(0x00fd, concatU8([u16le(0), u16le(0), u16le(0), u32le(0)])));
  sh1Parts.push(biffRecord(0x00fd, concatU8([u16le(0), u16le(3), u16le(0), u32le(1)])));
  sh1Parts.push(biffRecord(0x0203, concatU8([u16le(1), u16le(0), u16le(0), f64le(150)])));
  sh1Parts.push(biffRecord(0x0203, concatU8([u16le(1), u16le(1), u16le(0), f64le(250.5)])));
  sh1Parts.push(biffRecord(0x0203, concatU8([u16le(2), u16le(0), u16le(1), f64le(46381)])));
  const rgce = new Uint8Array([0x44, 0x01, 0x00, 0x00, 0xc0, 0x44, 0x01, 0x00, 0x01, 0xc0, 0x03]);
  sh1Parts.push(
    biffRecord(0x0006, concatU8([u16le(3), u16le(0), u16le(0), f64le(400.5), u16le(0), u32le(0), u16le(rgce.length), rgce])),
  );
  sh1Parts.push(biffRecord(0x00e5, concatU8([u16le(1), u16le(0), u16le(0), u16le(0), u16le(2)])));
  sh1Parts.push(biffRecord(0x000a, new Uint8Array(0)));
  const sh1 = concatU8(sh1Parts);

  const sh2 = concatU8([
    biffRecord(0x0809, biff8BofPayload(0x0010)),
    biffRecord(0x0203, concatU8([u16le(0), u16le(0), u16le(0), f64le(999)])),
    biffRecord(0x000a, new Uint8Array(0)),
  ]);

  const buildGlobals = (sh1Pos, sh2Pos) =>
    concatU8([
      biffRecord(0x0809, biff8BofPayload(0x0005)),
      biffRecord(0x0042, u16le(1200)),
      biffRecord(0x0022, u16le(0)),
      biffRecord(0x00e0, makeXfPayload(0)),
      biffRecord(0x00e0, makeXfPayload(14)),
      biffRecord(0x0085, concatU8([u32le(sh1Pos), new Uint8Array([0x00, 0x00]), biff8ShortStr('旧版订单')])),
      biffRecord(0x0085, concatU8([u32le(sh2Pos), new Uint8Array([0x01, 0x00]), biff8ShortStr('隐藏页')])),
      biffRecord(0x00fc, concatU8([u32le(2), u32le(2), biff8SstStr('旧版XLS汇总 · Tiếng Việt'), biff8SstStr('00518431563')])),
      biffRecord(0x000a, new Uint8Array(0)),
    ]);

  const dummy = buildGlobals(0, 0);
  const sh1Off = dummy.length;
  const sh2Off = sh1Off + sh1.length;
  return wrapOle2SingleStream('Workbook', concatU8([buildGlobals(sh1Off, sh2Off), sh1, sh2]));
}

export function buildEncryptedXlsx() {
  return wrapOle2SingleStream('EncryptedPackage', new Uint8Array(4096).fill(0xaa));
}

export function buildEncryptedXls() {
  const encBiff = concatU8([
    biffRecord(0x0809, biff8BofPayload(0x0005)),
    biffRecord(0x002f, new Uint8Array([1, 0, 1, 0])), // FILEPASS
    biffRecord(0x000a, new Uint8Array(0)),
  ]);
  return wrapOle2SingleStream('Workbook', encBiff);
}

/* ============================================================================
 * Real Vendor Resolution (jquery@2.1.4, bootstrap@3.3.7, vue@2.7.14)
 * ============================================================================ */

function resolveVendorFile(pkgName, relPath) {
  const candidates = [
    path.join(REPO_ROOT, 'e2e', 'node_modules', pkgName, relPath),
    path.join(MOCK_DIR, 'node_modules', pkgName, relPath),
    path.join(REPO_ROOT, 'node_modules', pkgName, relPath),
  ];
  for (const p of candidates) {
    if (fs.existsSync(p) && fs.statSync(p).isFile()) return p;
  }
  return null;
}

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.wasm': 'application/wasm',
  '.gz': 'application/octet-stream',
  '.json': 'application/json; charset=utf-8',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xls': 'application/vnd.ms-excel',
  '.svg': 'image/svg+xml',
  '.eot': 'application/vnd.ms-fontobject',
  '.ttf': 'font/ttf',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.md': 'text/markdown; charset=utf-8',
};

function sendBuffer(res, status, contentType, body) {
  // Intentionally NO `Content-Encoding` and NO `Cache-Control` (mirrors VDS Kestrel default static serving).
  res.writeHead(status, {
    'Content-Type': contentType,
    'Content-Length': String(body.length),
  });
  res.end(body);
}

function sendDiskFile(res, filePath) {
  if (!filePath || !fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) {
    sendBuffer(res, 404, 'text/plain; charset=utf-8', Buffer.from('404 Not Found'));
    return;
  }
  const ext = path.extname(filePath).toLowerCase();
  const body = fs.readFileSync(filePath);
  sendBuffer(res, 200, MIME[ext] ?? 'application/octet-stream', body);
}

export async function startVdsMockServer({
  host = process.env.VDS_HOST || process.env.HOST || detectLanIpv4(),
  port = Number(process.env.PORT ?? 4180),
  embedDir = DEFAULT_EMBED_DIR,
} = {}) {
  const fixtures = {
    'rich-edit.xlsx': buildRichOrderXlsx(),
    // Mirrors VDS backend converting `.csv` to `.xlsx` bytes before Excel preview
    'backend-converted.csv': buildSimpleTabXlsx('CSV转XLSX', 'CSV-BACKEND', 420),
    'protected-ext-preserved.xlsx': buildProtectedAndExternalPreservedXlsx(),
    'lossy-warning.xlsx': buildLossyWarningXlsx(),
    'tab-a.xlsx': buildSimpleTabXlsx('订单A', 'TAB-A', 100),
    'tab-b.xlsx': buildSimpleTabXlsx('采购B', 'TAB-B', 200),
    'tab-c.xlsx': buildSimpleTabXlsx('库存C', 'TAB-C', 300),
    'uncached-volatile.xlsx': buildUncachedVolatileXlsx(),
    'legacy-biff8.xls': buildLegacyBiff8Xls(),
    'corrupt.xlsx': Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00, 0xff, 0xde, 0xad]),
    'encrypted.xlsx': buildEncryptedXlsx(),
    'encrypted.xls': buildEncryptedXls(),
    'sample-notice.docx': Buffer.from('VDS-MOCK-DOCX-PAYLOAD', 'utf8'),
  };
  let cachedBench20k = null;
  const savedStore = new Map();

  const server = http.createServer(async (req, res) => {
    const parsed = new URL(req.url ?? '/', 'http://localhost');
    const pathname = decodeURIComponent(parsed.pathname);

    if (pathname === '/favicon.ico') {
      res.writeHead(204);
      res.end();
      return;
    }

    // 1. Mock HTML pages
    if (pathname === '/' || pathname === '/index.html') {
      return sendDiskFile(res, path.join(MOCK_DIR, 'index.html'));
    }
    if (pathname === '/show-file-form.html' || pathname === '/xlsx-file-edit-form.html') {
      return sendDiskFile(res, path.join(MOCK_DIR, pathname.slice(1)));
    }

    // 2. Real vendor libraries: jquery@2.1.4, bootstrap@3.3.7, vue@2.7.14
    if (pathname === '/vendor/jquery.min.js') {
      const f = resolveVendorFile('jquery', path.join('dist', 'jquery.min.js'));
      if (!f) {
        return sendBuffer(res, 503, 'text/plain; charset=utf-8', Buffer.from('jquery@2.1.4 not installed. Run pnpm install.'));
      }
      return sendDiskFile(res, f);
    }
    if (pathname === '/vendor/vue.min.js') {
      const f =
        resolveVendorFile('vds-vue2', path.join('dist', 'vue.min.js')) ??
        resolveVendorFile('vue', path.join('dist', 'vue.min.js'));
      if (!f) {
        return sendBuffer(res, 503, 'text/plain; charset=utf-8', Buffer.from('vue@2.7.14 not installed. Run pnpm install.'));
      }
      return sendDiskFile(res, f);
    }
    if (pathname.startsWith('/vendor/bootstrap/')) {
      const rel = pathname.slice('/vendor/bootstrap/'.length);
      if (rel.includes('..') || rel.includes('\0')) {
        return sendBuffer(res, 400, 'text/plain; charset=utf-8', Buffer.from('Bad path'));
      }
      const f = resolveVendorFile('bootstrap', path.join('dist', rel));
      if (!f) {
        return sendBuffer(res, 503, 'text/plain; charset=utf-8', Buffer.from('bootstrap@3.3.7 not installed. Run pnpm install.'));
      }
      return sendDiskFile(res, f);
    }

    // 3. Built embed bundle (`artifacts/embed/rspreadsheet/` -> `/lib/rspreadsheet/*`)
    if (pathname.startsWith('/lib/rspreadsheet/')) {
      const rel = pathname.slice('/lib/rspreadsheet/'.length);
      if (!rel || rel.includes('..') || rel.includes('\0') || rel.includes('/') || rel.includes('\\')) {
        return sendBuffer(res, 400, 'text/plain; charset=utf-8', Buffer.from('Invalid embed asset path'));
      }
      return sendDiskFile(res, path.join(embedDir, rel));
    }

    // 4. Synthetic VDS workbook files
    if (pathname.startsWith('/api/files/')) {
      const delayRaw = Number(parsed.searchParams.get('delayMs') ?? '0');
      if (Number.isFinite(delayRaw) && delayRaw > 0) {
        await new Promise((r) => setTimeout(r, Math.min(5_000, Math.round(delayRaw))));
      }
      const name = pathname.slice('/api/files/'.length);
      if (name === 'bench-20k.xlsx') {
        if (!cachedBench20k) cachedBench20k = buildBench20kXlsx(20_000, 20);
        return sendBuffer(res, 200, MIME['.xlsx'], cachedBench20k);
      }
      if (name === 'timeperiod-today.xlsx') {
        const serialParam = parsed.searchParams.get('serial');
        const centerSerial = serialParam !== null ? Number(serialParam) : Number.NaN;
        return sendBuffer(res, 200, MIME['.xlsx'], buildTimePeriodTodayXlsx(centerSerial));
      }
      if (Object.prototype.hasOwnProperty.call(fixtures, name)) {
        const ext = path.extname(name).toLowerCase();
        return sendBuffer(res, 200, MIME[ext] ?? 'application/octet-stream', fixtures[name]);
      }
      return sendBuffer(res, 404, 'text/plain; charset=utf-8', Buffer.from(`Unknown fixture: ${name}`));
    }

    // 5. Mock VDS save endpoints (`/api/vds/save` and real VDS path `/VDSManage/VDSFiles/SaveFileBlob`)
    if (
      (pathname === '/api/vds/save' || pathname === '/VDSManage/VDSFiles/SaveFileBlob') &&
      req.method === 'POST'
    ) {
      const id = parsed.searchParams.get('id') || parsed.searchParams.get('fileId') || 'default';
      const chunks = [];
      for await (const chunk of req) chunks.push(chunk);
      const body = Buffer.concat(chunks);
      savedStore.set(id, body);
      const sha256 = crypto.createHash('sha256').update(body).digest('hex');
      const payload = Buffer.from(
        JSON.stringify({ ok: true, endpoint: pathname, id, bytes: body.length, sha256 }),
        'utf8',
      );
      return sendBuffer(res, 200, MIME['.json'], payload);
    }

    if (pathname.startsWith('/api/vds/saved/') && req.method === 'GET') {
      const id = pathname.slice('/api/vds/saved/'.length);
      const saved = savedStore.get(id);
      if (!saved) {
        return sendBuffer(res, 404, 'text/plain; charset=utf-8', Buffer.from(`No saved file for id=${id}`));
      }
      return sendBuffer(res, 200, MIME['.xlsx'], saved);
    }

    return sendBuffer(res, 404, 'text/plain; charset=utf-8', Buffer.from('Not Found'));
  });

  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(port, host, () => {
      server.removeListener('error', reject);
      resolve();
    });
  });

  const addr = server.address();
  const actualPort = typeof addr === 'object' && addr ? addr.port : port;
  const origin = `http://${host}:${actualPort}`;

  return {
    server,
    host,
    port: actualPort,
    origin,
    savedStore,
    fixtures,
    close: () => new Promise((resolve) => server.close(() => resolve())),
  };
}

// CLI entrypoint
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  let host;
  let port;
  for (let i = 0; i < args.length; i += 1) {
    if (args[i] === '--host' && args[i + 1]) { host = args[i + 1]; i += 1; }
    else if (args[i] === '--port' && args[i + 1]) { port = Number(args[i + 1]); i += 1; }
  }
  const running = await startVdsMockServer({
    ...(host ? { host } : {}),
    ...(Number.isFinite(port) ? { port } : {}),
  });
  console.log(`[vds-mock] Listening on ${running.origin} (no HTTP compression, no Cache-Control)`);
  console.log(`[vds-mock]   ShowFileForm:     ${running.origin}/show-file-form.html`);
  console.log(`[vds-mock]   XlsxFileEditForm: ${running.origin}/xlsx-file-edit-form.html`);
  if (!fs.existsSync(DEFAULT_EMBED_DIR)) {
    console.warn(`[vds-mock] WARNING: ${DEFAULT_EMBED_DIR} not found yet. Run "pnpm build:embed" first.`);
  }
}
