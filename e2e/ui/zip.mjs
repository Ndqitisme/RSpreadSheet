/** Writes and reads small ZIP packages, for spreadsheet files no library produces. Licensed under MIT OR Apache-2.0. */
import { crc32, inflateRawSync } from 'node:zlib';

export function zip(parts) {
  const local = [];
  const central = [];
  let offset = 0;
  for (const [name, text] of Object.entries(parts)) {
    const data = Buffer.from(text);
    const id = Buffer.from(name);
    const common = Buffer.alloc(26);
    common.writeUInt16LE(20, 0);
    common.writeUInt32LE(crc32(data), 10);
    common.writeUInt32LE(data.length, 14);
    common.writeUInt32LE(data.length, 18);
    common.writeUInt16LE(id.length, 22);
    local.push(Buffer.from('PK\x03\x04'), common, id, data);
    const tail = Buffer.alloc(14);
    tail.writeUInt32LE(offset, 10);
    central.push(Buffer.from('PK\x01\x02\x14\x00'), common, tail, id);
    offset += 30 + id.length + data.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.write('PK\x05\x06', 'latin1');
  end.writeUInt16LE(central.length / 4, 8);
  end.writeUInt16LE(central.length / 4, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, directory, end]);
}

export function unzip(bytes) {
  const b = Buffer.from(bytes);
  const parts = {};
  let at = b.readUInt32LE(b.lastIndexOf('PK\x05\x06', undefined, 'latin1') + 16);
  while (b.toString('latin1', at, at + 4) === 'PK\x01\x02') {
    const [size, names, extra, note] = [b.readUInt32LE(at + 20), b.readUInt16LE(at + 28), b.readUInt16LE(at + 30), b.readUInt16LE(at + 32)];
    const head = b.readUInt32LE(at + 42);
    const start = head + 30 + b.readUInt16LE(head + 26) + b.readUInt16LE(head + 28);
    const data = b.subarray(start, start + size);
    parts[b.toString('utf8', at + 46, at + 46 + names)] = (b.readUInt16LE(at + 10) ? inflateRawSync(data) : data).toString('utf8');
    at += 46 + names + extra + note;
  }
  return parts;
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A minimal workbook around the given `<worksheet>` content, with optional extra parts. */
export const xlsx = (sheet, extra = {}, sheetRels = '') =>
  zip({
    '[Content_Types].xml': `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>${Object.entries(extra).map(([p, x]) => (x.type ? `<Override PartName="/${p}" ContentType="${x.type}"/>` : '')).join('')}</Types>`,
    '_rels/.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${XML}<workbook ${MAIN}><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': `${XML}<worksheet ${MAIN}>${sheet}</worksheet>`,
    ...(sheetRels ? { 'xl/worksheets/_rels/sheet1.xml.rels': `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels}</Relationships>` } : {}),
    ...Object.fromEntries(Object.entries(extra).map(([p, x]) => [p, x.text])),
  });
