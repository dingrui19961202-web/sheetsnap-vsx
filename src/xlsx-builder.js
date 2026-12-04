"use strict";

/**
 * Zero-dependency native OOXML (.xlsx) workbook generator for SheetSnap VSX.
 * Produces styled headers, frozen top row, auto-fitted column widths, and native numeric cells.
 */

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    t[i] = c >>> 0;
  }
  return t;
})();

function crc32(bytes) {
  let crc = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function xmlEsc(v) {
  return String(v ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;")
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
}

function colLetter(idx) {
  let l = "", n = idx + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    l = String.fromCharCode(65 + r) + l;
    n = Math.floor((n - 1) / 26);
  }
  return l;
}

function isNum(v) {
  if (typeof v === "number") return Number.isFinite(v);
  const s = String(v ?? "").trim();
  if (!s || s.length > 15 || /^0\d+/.test(s)) return false;
  return /^-?\d+(\.\d+)?$/.test(s);
}

function buildXlsx(headers, rows, sheetName = "Sheet1") {
  const safeSheet = String(sheetName || "Sheet1").replace(/[:\\/?*\[\]]/g, "_").slice(0, 31) || "Sheet1";
  const all = [headers, ...rows];
  const widths = headers.map((h, ci) => {
    let m = Math.max(10, String(h ?? "").length + 3);
    for (let r = 0; r < Math.min(rows.length, 300); r++) {
      m = Math.max(m, Math.min(50, String((rows[r] && rows[r][ci]) ?? "").length + 2));
    }
    return m;
  });
  const colsXml = widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(1)}" customWidth="1"/>`).join("");
  const rowXml = all.map((row, ri) => {
    const rNum = ri + 1, isH = ri === 0;
    const cells = headers.map((_, ci) => {
      const raw = (row && row[ci]) ?? "";
      const ref = `${colLetter(ci)}${rNum}`;
      if (!isH && isNum(raw)) return `<c r="${ref}"><v>${Number(String(raw).trim())}</v></c>`;
      return `<c r="${ref}" t="inlineStr"${isH ? ' s="1"' : ""}><is><t xml:space="preserve">${xmlEsc(raw)}</t></is></c>`;
    }).join("");
    return `<row r="${rNum}">${cells}</row>`;
  }).join("");

  const files = [
    { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>` },
    { name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${xmlEsc(safeSheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: "xl/_rels/workbook.xml.rels", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: "xl/styles.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0F766E"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>` },
    { name: "xl/worksheets/sheet1.xml", data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${colsXml}</cols><sheetData>${rowXml}</sheetData></worksheet>` }
  ];

  const localParts = [], centralParts = [];
  let offset = 0;
  for (const f of files) {
    const nb = Buffer.from(f.name, "utf8");
    const db = Buffer.from(f.data, "utf8");
    const crc = crc32(db);
    const sz = db.length;

    const loc = Buffer.alloc(30 + nb.length);
    loc.writeUInt32LE(0x04034b50, 0);
    loc.writeUInt16LE(20, 4);
    loc.writeUInt16LE(0x0800, 6);
    loc.writeUInt16LE(0x5421, 12);
    loc.writeUInt32LE(crc, 14);
    loc.writeUInt32LE(sz, 18);
    loc.writeUInt32LE(sz, 22);
    loc.writeUInt16LE(nb.length, 26);
    nb.copy(loc, 30);
    localParts.push(loc, db);

    const cen = Buffer.alloc(46 + nb.length);
    cen.writeUInt32LE(0x02014b50, 0);
    cen.writeUInt16LE(20, 4);
    cen.writeUInt16LE(20, 6);
    cen.writeUInt16LE(0x0800, 8);
    cen.writeUInt16LE(0x5421, 14);
    cen.writeUInt32LE(crc, 16);
    cen.writeUInt32LE(sz, 20);
    cen.writeUInt32LE(sz, 24);
    cen.writeUInt16LE(nb.length, 28);
    cen.writeUInt32LE(offset, 42);
    nb.copy(cen, 46);
    centralParts.push(cen);
    offset += loc.length + sz;
  }

  const cSz = centralParts.reduce((a, b) => a + b.length, 0);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(cSz, 12);
  eocd.writeUInt32LE(offset, 16);

  return Buffer.concat([...localParts, ...centralParts, eocd]);
}

module.exports = { buildXlsx };
