#!/usr/bin/env node
/**
 * Self-contained plain-HTTP development server for `examples/iframe-vue2-preview/`.
 *
 * - Serves `index.html` (jQuery + Vue 2.7 modal host) and `preview-frame.html` (iframe viewer).
 * - Serves `@rspreadsheet/viewer` built assets from `../../packages/viewer/dist/` at `/lib/*`
 *   WITHOUT HTTP gzip `Content-Encoding` to mirror plain LAN HTTP servers (browsers inflate
 *   `rspreadsheet_viewer_bg.wasm.gz` natively via `DecompressionStream('gzip')`).
 * - Generates 100% synthetic `.xlsx` workbooks on the fly (including a procedurally encoded PNG
 *   image, rounded-rectangle textbox shape, connector, chart placeholder, `[$-804]` Chinese dates,
 *   non-ASCII `definedName`, and a hidden worksheet). Zero external packages or real customer data.
 * - Serves lightweight offline-safe jQuery & Vue 2.7 API shims at `/vendor/*` so the example works
 *   with zero internet access; in production replace those tags with your app's own jQuery & Vue 2.7.
 *
 * Usage:
 *   node examples/iframe-vue2-preview/server.mjs [--port 4173] [--host 127.0.0.1]
 *
 * Licensed under MIT OR Apache-2.0.
 */

import fs from 'node:fs';
import http from 'node:http';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';

const EXAMPLE_DIR = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(EXAMPLE_DIR, '..', '..');
const VIEWER_DIST_DIR = path.join(REPO_ROOT, 'packages', 'viewer', 'dist');

/* ============================================================================
 * Pure-Node CRC-32, PNG Encoder & Stored-ZIP Builder (Zero External Deps)
 * ============================================================================ */

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const typeBuf = Buffer.from(type, 'ascii');
  const lenBuf = Buffer.alloc(4);
  lenBuf.writeUInt32BE(data.length, 0);
  const crcInput = Buffer.concat([typeBuf, data]);
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32(crcInput), 0);
  return Buffer.concat([lenBuf, typeBuf, data, crcBuf]);
}

/**
 * Procedurally creates a crisp 200x96 RGBA PNG product-label graphic (Warm Stone + Rust accent
 * header + synthetic barcode stripes) so drawing/image rendering can be verified with zero assets.
 */
function generateSyntheticLabelPng(width = 200, height = 96) {
  const raw = Buffer.alloc((width * 4 + 1) * height);
  const setPx = (x, y, r, g, b, a = 255) => {
    const off = y * (width * 4 + 1) + 1 + x * 4;
    raw[off] = r;
    raw[off + 1] = g;
    raw[off + 2] = b;
    raw[off + 3] = a;
  };

  for (let y = 0; y < height; y += 1) {
    raw[y * (width * 4 + 1)] = 0; // PNG filter type 0 (None)
    for (let x = 0; x < width; x += 1) {
      const border = x < 2 || y < 2 || x >= width - 2 || y >= height - 2;
      if (border) {
        setPx(x, y, 0x1d, 0x6a, 0xd0);
      } else if (y < 24) {
        // Warm rust-terracotta header band
        setPx(x, y, 0xc2, 0x41, 0x0c);
      } else if (y >= 34 && y < 74 && x >= 18 && x < width - 18) {
        // Synthetic barcode pattern
        const stripe = ((x - 18) % 11);
        const dark = stripe === 0 || stripe === 1 || stripe === 4 || stripe === 6 || stripe === 9;
        if (dark) {
          setPx(x, y, 0x22, 0x25, 0x2a);
        } else {
          setPx(x, y, 0xff, 0xff, 0xff);
        }
      } else if (y >= 80 && y < 86 && x >= 18 && x < width - 18) {
        // Accent rule
        setPx(x, y, 0x42, 0x95, 0xf5);
      } else {
        // Warm stone paper background
        setPx(x, y, 0xfa, 0xf8, 0xf5);
      }
    }
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const idat = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    pngChunk('IHDR', ihdr),
    pngChunk('IDAT', idat),
    pngChunk('IEND', Buffer.alloc(0)),
  ]);
}

function buildZip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const [name, content] of entries) {
    const nameBytes = Buffer.from(name, 'utf8');
    const dataBytes = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const crc = crc32(dataBytes);

    const local = Buffer.alloc(30 + nameBytes.length);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(0, 8); // Stored (method 0)
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0x0021, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(dataBytes.length, 18);
    local.writeUInt32LE(dataBytes.length, 22);
    local.writeUInt16LE(nameBytes.length, 26);
    local.writeUInt16LE(0, 28);
    nameBytes.copy(local, 30);
    locals.push(local, dataBytes);

    const central = Buffer.alloc(46 + nameBytes.length);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(0, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0x0021, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(dataBytes.length, 20);
    central.writeUInt32LE(dataBytes.length, 24);
    central.writeUInt16LE(nameBytes.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(0, 38);
    central.writeUInt32LE(offset, 42);
    nameBytes.copy(central, 46);
    centrals.push(central);

    offset += local.length + dataBytes.length;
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

function buildSyntheticOrderWorkbook() {
  const labelPng = generateSyntheticLabelPng(200, 96);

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
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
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
    <sheet name="Đơn hàng · 订单" sheetId="1" r:id="rId1"/>
    <sheet name="InternalCalc" sheetId="2" state="hidden" r:id="rId2"/>
    <sheet name="Tổng hợp · 汇总" sheetId="3" r:id="rId3"/>
  </sheets>
  <definedNames>
    <definedName name="单价范围">'Đơn hàng · 订单'!$E$2:$E$4</definedName>
  </definedNames>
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
  <fonts count="2">
    <font><sz val="11"/><color rgb="FF22252A"/><name val="Segoe UI"/></font>
    <font><b/><sz val="11"/><color rgb="FF22252A"/><name val="Segoe UI"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF6F3EF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEAF3FE"/></patternFill></fill>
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
  <cellXfs count="6">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="1" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="left" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`,
    ],
    [
      'xl/worksheets/sheet1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews>
    <sheetView tabSelected="1" workbookViewId="0">
      <pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="2" width="28" customWidth="1"/>
    <col min="3" max="3" width="18" customWidth="1"/>
    <col min="4" max="4" width="14" customWidth="1"/>
    <col min="5" max="5" width="14" customWidth="1"/>
    <col min="6" max="6" width="16" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1" ht="26" customHeight="1">
      <c r="A1" s="1" t="inlineStr"><is><t>Mã hàng / 货号</t></is></c>
      <c r="B1" s="1" t="inlineStr"><is><t>Tên nhãn / 标签名称</t></is></c>
      <c r="C1" s="1" t="inlineStr"><is><t>Ngày giao / 交期</t></is></c>
      <c r="D1" s="1" t="inlineStr"><is><t>Số lượng / 数量</t></is></c>
      <c r="E1" s="1" t="inlineStr"><is><t>Đơn giá / 单价</t></is></c>
      <c r="F1" s="1" t="inlineStr"><is><t>Thành tiền / 金额</t></is></c>
    </row>
    <row r="2" ht="24" customHeight="1">
      <c r="A2" s="5" t="inlineStr"><is><t>0010482</t></is></c>
      <c r="B2" s="5" t="inlineStr"><is><t>Nhãn dệt satin · 缎面织标</t></is></c>
      <c r="C2" s="2"><v>46096</v></c>
      <c r="D2" s="3"><v>1200</v></c>
      <c r="E2" s="3"><v>15.5</v></c>
      <c r="F2" s="3"><f>D2*E2</f><v>18600</v></c>
    </row>
    <row r="3" ht="24" customHeight="1">
      <c r="A3" s="5" t="inlineStr"><is><t>0010483</t></is></c>
      <c r="B3" s="5" t="inlineStr"><is><t>Thẻ treo giấy · 纸质吊牌</t></is></c>
      <c r="C3" s="2"><v>46101</v></c>
      <c r="D3" s="3"><v>3500</v></c>
      <c r="E3" s="3"><v>4.2</v></c>
      <c r="F3" s="3"><f>D3*E3</f><v>14700</v></c>
    </row>
    <row r="4" ht="24" customHeight="1">
      <c r="A4" s="5" t="inlineStr"><is><t>0010484</t></is></c>
      <c r="B4" s="5" t="inlineStr"><is><t>Tem mã vạch · 条码标签</t></is></c>
      <c r="C4" s="2"><v>46108</v></c>
      <c r="D4" s="3"><v>800</v></c>
      <c r="E4" s="3"><v>22.75</v></c>
      <c r="F4" s="3"><f>D4*E4</f><v>18200</v></c>
    </row>
    <row r="5" ht="26" customHeight="1">
      <c r="A5" s="1" t="inlineStr"><is><t>Tổng · 合计</t></is></c>
      <c r="B5" s="1" t="inlineStr"><is><t>3 mã nhãn · 3项</t></is></c>
      <c r="C5" s="1" t="inlineStr"><is><t>Q1 / 2026</t></is></c>
      <c r="D5" s="4"><f>SUM(D2:D4)</f><v>5500</v></c>
      <c r="E5" s="1" t="inlineStr"><is><t>—</t></is></c>
      <c r="F5" s="4"><f>SUM(F2:F4)</f><v>51500</v></c>
    </row>
  </sheetData>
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
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>6</xdr:col><xdr:colOff>152400</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>8</xdr:col><xdr:colOff>762000</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>95250</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr>
        <xdr:cNvPr id="2" name="LabelSample" descr="Synthetic Barcode Label"/>
        <xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>
      </xdr:nvPicPr>
      <xdr:blipFill>
        <a:blip r:embed="rId1"/>
        <a:stretch><a:fillRect/></a:stretch>
      </xdr:blipFill>
      <xdr:spPr>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>6</xdr:col><xdr:colOff>152400</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>8</xdr:col><xdr:colOff>762000</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>114300</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr>
        <xdr:cNvPr id="3" name="QCNote"/>
        <xdr:cNvSpPr txBox="1"/>
      </xdr:nvSpPr>
      <xdr:spPr>
        <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
        <a:solidFill><a:srgbClr val="FFF7ED"/></a:solidFill>
        <a:ln w="15875"><a:solidFill><a:srgbClr val="C2410C"/></a:solidFill></a:ln>
      </xdr:spPr>
      <xdr:txBody>
        <a:bodyPr anchor="ctr"/>
        <a:p>
          <a:pPr algn="ctr"/>
          <a:r><a:rPr sz="1000" b="1"><a:solidFill><a:srgbClr val="9A3412"/></a:solidFill></a:rPr><a:t>QC Passed · 质检通过</a:t></a:r>
        </a:p>
        <a:p>
          <a:pPr algn="ctr"/>
          <a:r><a:rPr sz="900"><a:solidFill><a:srgbClr val="4A4F56"/></a:solidFill></a:rPr><a:t>HTTP Copy: Ctrl+C / Right-Click</a:t></a:r>
        </a:p>
      </xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>7</xdr:col><xdr:colOff>400000</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>95250</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>7</xdr:col><xdr:colOff>440000</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:to>
    <xdr:cxnSp>
      <xdr:nvCxnSpPr>
        <xdr:cNvPr id="4" name="Connector1"/>
        <xdr:cNvCxnSpPr/>
      </xdr:nvCxnSpPr>
      <xdr:spPr>
        <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
        <a:ln w="19050"><a:solidFill><a:srgbClr val="1D6AD0"/></a:solidFill></a:ln>
      </xdr:spPr>
    </xdr:cxnSp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>

  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>38100</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>38100</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame>
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="5" name="OrderVolumeChart"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart r:id="rId2"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>`,
    ],
    [
      'xl/drawings/_rels/drawing1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`,
    ],
    ['xl/media/image1.png', labelPng],
    [
      'xl/charts/chart1.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Order Volume · 订单数量</a:t></a:r></a:p></c:rich></c:tx></c:title>
  </c:chart>
</c:chartSpace>`,
    ],
    [
      'xl/worksheets/sheet2.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>InternalHiddenFormulaSheet</t></is></c></row></sheetData>
</worksheet>`,
    ],
    [
      'xl/worksheets/sheet3.xml',
      `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="24" customWidth="1"/>
    <col min="2" max="2" width="18" customWidth="1"/>
    <col min="3" max="3" width="24" customWidth="1"/>
  </cols>
  <sheetData>
    <row r="1" ht="26" customHeight="1">
      <c r="A1" s="1" t="inlineStr"><is><t>Chỉ tiêu / 指标</t></is></c>
      <c r="B1" s="1" t="inlineStr"><is><t>Giá trị / 数值</t></is></c>
      <c r="C1" s="1" t="inlineStr"><is><t>Ghi chú / 备注</t></is></c>
    </row>
    <row r="2" ht="24" customHeight="1">
      <c r="A2" s="5" t="inlineStr"><is><t>Tổng số lượng / 总数量</t></is></c>
      <c r="B2" s="3"><v>5500</v></c>
      <c r="C2" s="5" t="inlineStr"><is><t>Đạt kiểm định / 合格</t></is></c>
    </row>
    <row r="3" ht="24" customHeight="1">
      <c r="A3" s="5" t="inlineStr"><is><t>Tổng thành tiền / 总金额</t></is></c>
      <c r="B3" s="4"><v>51500</v></c>
      <c r="C3" s="5" t="inlineStr"><is><t>Hidden sheet stays hidden</t></is></c>
    </row>
  </sheetData>
</worksheet>`,
    ],
  ]);
}

/* ============================================================================
 * Offline-Safe Minimal jQuery & Vue 2.7 Runtime Shims
 * (Replace these script tags with your production jquery.min.js & vue@2.7.min.js;
 * application code in index.html & preview-frame.html uses standard Vue 2.7 / jQuery APIs.)
 * ============================================================================ */

const JQUERY_COMPAT_JS = `/*! Offline-safe jQuery-compatible helper for local example smoke tests. Replace with jquery.min.js in production. */
(function (global) {
  'use strict';
  function JQ(nodes) {
    this.length = 0;
    for (var i = 0; i < nodes.length; i++) {
      if (nodes[i]) this[this.length++] = nodes[i];
    }
  }
  JQ.prototype.each = function (fn) {
    for (var i = 0; i < this.length; i++) fn.call(this[i], i, this[i]);
    return this;
  };
  JQ.prototype.on = function (type, handler) {
    return this.each(function () { this.addEventListener(type, handler); });
  };
  JQ.prototype.off = function (type, handler) {
    return this.each(function () { this.removeEventListener(type, handler); });
  };
  JQ.prototype.click = function (handler) {
    if (handler) return this.on('click', handler);
    return this.each(function () { this.click(); });
  };
  JQ.prototype.text = function (val) {
    if (val === undefined) return this[0] ? this[0].textContent : '';
    return this.each(function () { this.textContent = String(val); });
  };
  JQ.prototype.val = function (val) {
    if (val === undefined) return this[0] ? this[0].value : '';
    return this.each(function () { this.value = String(val); });
  };
  JQ.prototype.attr = function (name, val) {
    if (val === undefined) return this[0] ? this[0].getAttribute(name) : null;
    return this.each(function () { this.setAttribute(name, String(val)); });
  };
  JQ.prototype.addClass = function (cls) {
    return this.each(function () {
      cls.split(/\\s+/).filter(Boolean).forEach(function (c) { this.classList.add(c); }, this);
    });
  };
  JQ.prototype.removeClass = function (cls) {
    return this.each(function () {
      cls.split(/\\s+/).filter(Boolean).forEach(function (c) { this.classList.remove(c); }, this);
    });
  };
  JQ.prototype.find = function (sel) {
    var out = [];
    this.each(function () {
      var list = this.querySelectorAll(sel);
      for (var i = 0; i < list.length; i++) out.push(list[i]);
    });
    return new JQ(out);
  };
  function $(arg) {
    if (typeof arg === 'function') {
      if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', arg, { once: true });
      } else {
        arg();
      }
      return;
    }
    if (typeof arg === 'string') {
      return new JQ(document.querySelectorAll(arg));
    }
    if (arg instanceof JQ) return arg;
    return new JQ(arg ? [arg] : []);
  }
  global.jQuery = $;
  global.$ = $;
})(window);
`;

const VUE2_COMPAT_JS = `/*! Offline-safe Vue 2.7 runtime-only helper for local example smoke tests. Replace with vue@2.7.min.js in production. */
(function (global) {
  'use strict';
  var globalComponents = Object.create(null);

  function toKebab(s) {
    return String(s).replace(/([a-z0-9])([A-Z])/g, '$1-$2').toLowerCase();
  }

  function resolveComp(localComps, tag) {
    if (typeof tag === 'object' && tag) return tag;
    if (localComps) {
      if (localComps[tag]) return localComps[tag];
      var k = toKebab(tag);
      for (var key in localComps) {
        if (toKebab(key) === k) return localComps[key];
      }
    }
    if (globalComponents[tag]) return globalComponents[tag];
    var gk = toKebab(tag);
    for (var gkey in globalComponents) {
      if (toKebab(gkey) === gk) return globalComponents[gkey];
    }
    return null;
  }

  function h(tag, data, children) {
    if (Array.isArray(data) || typeof data === 'string' || typeof data === 'number') {
      children = data;
      data = {};
    }
    return { tag: tag, data: data || {}, children: children };
  }

  function createDomFromVNode(vnode, ownerVm) {
    if (vnode == null) return document.createTextNode('');
    if (typeof vnode === 'string' || typeof vnode === 'number') {
      return document.createTextNode(String(vnode));
    }
    var compDef = resolveComp(ownerVm.$options.components, vnode.tag);
    if (compDef) {
      var child = new Vue(compDef, vnode.data.props || {}, vnode.data.on || {}, true);
      ownerVm._children.push(child);
      if (vnode.data.ref) ownerVm.$refs[vnode.data.ref] = child;
      child._vnodeData = vnode.data;
      return child.$el;
    }
    var el = document.createElement(vnode.tag);
    var d = vnode.data || {};
    if (d.staticClass) el.className = d.staticClass;
    if (d.class) el.className = (el.className ? el.className + ' ' : '') + d.class;
    if (d.style) {
      for (var sk in d.style) el.style[sk] = d.style[sk];
    }
    if (d.attrs) {
      for (var ak in d.attrs) {
        if (d.attrs[ak] !== false && d.attrs[ak] != null) el.setAttribute(ak, String(d.attrs[ak]));
      }
    }
    if (d.on) {
      for (var ek in d.on) el.addEventListener(ek, d.on[ek]);
    }
    if (d.ref) ownerVm.$refs[d.ref] = el;
    var kids = Array.isArray(vnode.children) ? vnode.children : vnode.children != null ? [vnode.children] : [];
    for (var i = 0; i < kids.length; i++) {
      el.appendChild(createDomFromVNode(kids[i], ownerVm));
    }
    return el;
  }

  function invokeMounted(vm) {
    for (var i = 0; i < vm._children.length; i++) invokeMounted(vm._children[i]);
    if (typeof vm.$options.mounted === 'function') {
      vm.$options.mounted.call(vm);
    }
  }

  function Vue(options, initialProps, listeners, deferMount) {
    var vm = this;
    vm.$options = options || {};
    vm.$refs = Object.create(null);
    vm._listeners = listeners || Object.create(null);
    vm._children = [];
    vm._state = Object.create(null);
    vm._destroyed = false;

    vm.$emit = function (event) {
      var args = Array.prototype.slice.call(arguments, 1);
      var fn = vm._listeners[event];
      if (typeof fn === 'function') fn.apply(null, args);
    };

    vm.$nextTick = function (cb) {
      return Promise.resolve().then(cb);
    };

    var methods = vm.$options.methods || {};
    for (var m in methods) {
      vm[m] = methods[m].bind(vm);
    }

    var propsDef = vm.$options.props || {};
    for (var pk in propsDef) {
      (function (propKey) {
        var def = propsDef[propKey];
        var initVal = initialProps && initialProps[propKey] !== undefined
          ? initialProps[propKey]
          : (def && typeof def.default === 'function' ? def.default() : def && def.default);
        vm._state[propKey] = initVal;
        Object.defineProperty(vm, propKey, {
          enumerable: true,
          get: function () { return vm._state[propKey]; },
          set: function (next) {
            var prev = vm._state[propKey];
            if (prev === next) return;
            vm._state[propKey] = next;
            if (vm.$options.watch && typeof vm.$options.watch[propKey] === 'function') {
              vm.$options.watch[propKey].call(vm, next, prev);
            }
          },
        });
      })(pk);
    }

    var rawData = typeof vm.$options.data === 'function' ? vm.$options.data.call(vm) : (vm.$options.data || {});
    for (var dk in rawData) {
      (function (dataKey) {
        vm._state[dataKey] = rawData[dataKey];
        Object.defineProperty(vm, dataKey, {
          enumerable: true,
          get: function () { return vm._state[dataKey]; },
          set: function (next) {
            var prev = vm._state[dataKey];
            if (prev === next) return;
            vm._state[dataKey] = next;
            if (vm.$options.watch && typeof vm.$options.watch[dataKey] === 'function') {
              vm.$options.watch[dataKey].call(vm, next, prev);
            }
            vm._syncChildProps();
          },
        });
      })(dk);
    }

    vm._syncChildProps = function () {
      if (vm._destroyed || typeof vm.$options.render !== 'function') return;
      var nextTree = vm.$options.render.call(vm, h);
      var syncNode = function (node, idxRef) {
        if (!node || typeof node !== 'object') return;
        var compDef = resolveComp(vm.$options.components, node.tag);
        if (compDef) {
          var child = vm._children[idxRef.i++];
          if (child && node.data && node.data.props) {
            for (var k in node.data.props) {
              child[k] = node.data.props[k];
            }
          }
          return;
        }
        var kids = Array.isArray(node.children) ? node.children : [];
        for (var i = 0; i < kids.length; i++) syncNode(kids[i], idxRef);
      };
      syncNode(nextTree, { i: 0 });
    };

    vm.$destroy = function () {
      if (vm._destroyed) return;
      vm._destroyed = true;
      for (var i = 0; i < vm._children.length; i++) vm._children[i].$destroy();
      if (typeof vm.$options.beforeDestroy === 'function') {
        vm.$options.beforeDestroy.call(vm);
      }
      if (vm.$el && vm.$el.parentNode) vm.$el.parentNode.removeChild(vm.$el);
    };

    if (typeof vm.$options.render === 'function') {
      var tree = vm.$options.render.call(vm, h);
      vm.$el = createDomFromVNode(tree, vm);
    }

    if (vm.$options.el) {
      var target = typeof vm.$options.el === 'string'
        ? document.querySelector(vm.$options.el)
        : vm.$options.el;
      if (target && vm.$el) {
        target.replaceWith(vm.$el);
      }
    }

    if (!deferMount) {
      invokeMounted(vm);
    }
  }

  Vue.version = '2.7.16-compat';
  Vue.component = function (name, def) {
    globalComponents[name] = def;
    return def;
  };
  Vue.use = function (plugin) {
    if (plugin && typeof plugin.install === 'function') {
      plugin.install(Vue);
    }
    return Vue;
  };

  global.Vue = Vue;
})(window);
`;

/* ============================================================================
 * HTTP Server
 * ============================================================================ */

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.wasm': 'application/wasm',
  '.gz': 'application/octet-stream',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.svg': 'image/svg+xml',
  '.json': 'application/json; charset=utf-8',
};

const sampleXlsxBuf = buildSyntheticOrderWorkbook();
const corruptXlsxBuf = Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00, 0xff, 0xde, 0xad]);

function sendFile(res, filePath) {
  if (!fs.existsSync(filePath) || !fs.statSync(filePath).isFile()) {
    res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' });
    res.end(`Not found: ${path.basename(filePath)}`);
    return;
  }
  const ext = path.extname(filePath).toLowerCase();
  const body = fs.readFileSync(filePath);
  // Intentionally omit Content-Encoding gzip to test plain HTTP uncompressed static servers
  res.writeHead(200, {
    'content-type': MIME[ext] ?? 'application/octet-stream',
    'content-length': String(body.length),
    'cache-control': 'no-cache',
  });
  res.end(body);
}

export function createExampleServer() {
  return http.createServer((req, res) => {
    const parsed = new URL(req.url ?? '/', 'http://127.0.0.1');
    const pathname = decodeURIComponent(parsed.pathname);

    if (pathname === '/favicon.ico') {
      res.writeHead(204);
      res.end();
      return;
    }

    if (pathname === '/' || pathname === '/index.html') {
      sendFile(res, path.join(EXAMPLE_DIR, 'index.html'));
      return;
    }
    if (pathname === '/preview-frame.html') {
      sendFile(res, path.join(EXAMPLE_DIR, 'preview-frame.html'));
      return;
    }

    if (pathname === '/vendor/jquery-compat.js') {
      res.writeHead(200, { 'content-type': MIME['.js'], 'cache-control': 'no-cache' });
      res.end(JQUERY_COMPAT_JS);
      return;
    }
    if (pathname === '/vendor/vue2-compat.js') {
      res.writeHead(200, { 'content-type': MIME['.js'], 'cache-control': 'no-cache' });
      res.end(VUE2_COMPAT_JS);
      return;
    }

    if (pathname === '/api/files/sample-order.xlsx') {
      res.writeHead(200, {
        'content-type': MIME['.xlsx'],
        'content-length': String(sampleXlsxBuf.length),
        'content-disposition': 'inline; filename="sample-order.xlsx"',
      });
      res.end(sampleXlsxBuf);
      return;
    }
    if (pathname === '/api/files/corrupt.xlsx') {
      res.writeHead(200, {
        'content-type': MIME['.xlsx'],
        'content-length': String(corruptXlsxBuf.length),
      });
      res.end(corruptXlsxBuf);
      return;
    }
    if (pathname === '/api/files/empty.xlsx') {
      res.writeHead(200, { 'content-type': MIME['.xlsx'], 'content-length': '0' });
      res.end(Buffer.alloc(0));
      return;
    }

    if (pathname.startsWith('/lib/')) {
      const rel = pathname.slice('/lib/'.length);
      const safeTarget = path.resolve(VIEWER_DIST_DIR, rel);
      if (!safeTarget.startsWith(VIEWER_DIST_DIR + path.sep)) {
        res.writeHead(403);
        res.end('Forbidden');
        return;
      }
      sendFile(res, safeTarget);
      return;
    }

    res.writeHead(404, { 'content-type': 'text/plain; charset=utf-8' });
    res.end('Not found');
  });
}

function parseCliArgs(argv) {
  let host = process.env.HOST || '127.0.0.1';
  let port = Number(process.env.PORT || 4173);
  for (let i = 0; i < argv.length; i += 1) {
    if (argv[i] === '--host' && argv[i + 1]) {
      host = argv[i + 1];
      i += 1;
    } else if (argv[i] === '--port' && argv[i + 1]) {
      port = Number(argv[i + 1]);
      i += 1;
    }
  }
  return { host, port };
}

const isDirectEntry =
  process.argv[1] &&
  fs.realpathSync(process.argv[1]) === fs.realpathSync(fileURLToPath(import.meta.url));

if (isDirectEntry) {
  if (!fs.existsSync(path.join(VIEWER_DIST_DIR, 'rspreadsheet-viewer.iife.js'))) {
    console.error(
      'Missing packages/viewer/dist/rspreadsheet-viewer.iife.js — run `node scripts/build-viewer.mjs` from the repo root first.',
    );
    process.exit(1);
  }
  const { host, port } = parseCliArgs(process.argv.slice(2));
  const server = createExampleServer();
  server.listen(port, host, () => {
    const addr = server.address();
    const actualPort = typeof addr === 'object' && addr ? addr.port : port;
    console.log(`RSpreadsheet iframe + Vue 2.7 example listening on http://${host}:${actualPort}/`);
  });
}
