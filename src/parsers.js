"use strict";

/**
 * Zero-dependency data parsers, cleaners, and formatters for SheetSnap VSX.
 * Supports CSV, TSV, semicolon-CSV, nested JSON, Markdown tables, SQL INSERT, XML, and YAML lists.
 */

function isNum(v) {
  if (typeof v === "number") return Number.isFinite(v);
  const s = String(v ?? "").trim();
  if (!s || s.length > 15 || /^0\d+/.test(s)) return false;
  return /^-?\d+(\.\d+)?$/.test(s);
}

function parseCSV(text) {
  const s = String(text || "").replace(/^\uFEFF/, "").trim();
  if (!s) return { headers: [], rows: [] };
  const firstLine = s.split(/\r?\n/)[0] || "";
  const tabCount = firstLine.split("\t").length;
  const commaCount = firstLine.split(",").length;
  const semiCount = firstLine.split(";").length;
  const delim = tabCount >= commaCount && tabCount > 1 ? "\t" : (semiCount > commaCount && semiCount > 1 ? ";" : ",");
  const rows = [];
  let row = [], cell = "", inQuotes = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i], nx = s[i + 1];
    if (inQuotes) {
      if (ch === '"' && nx === '"') { cell += '"'; i++; }
      else if (ch === '"') inQuotes = false;
      else cell += ch;
    } else {
      if (ch === '"') inQuotes = true;
      else if (ch === delim) { row.push(cell); cell = ""; }
      else if (ch === "\r" && nx === "\n") { row.push(cell); rows.push(row); row = []; cell = ""; i++; }
      else if (ch === "\n") { row.push(cell); rows.push(row); row = []; cell = ""; }
      else cell += ch;
    }
  }
  if (cell !== "" || row.length > 0) { row.push(cell); rows.push(row); }
  const maxC = rows.reduce((m, r) => Math.max(m, r.length), 0);
  const norm = rows.map((r) => { const x = [...r]; while (x.length < maxC) x.push(""); return x; });
  return { headers: norm[0] || [], rows: norm.slice(1) };
}

function flattenObj(obj, prefix = "", out = {}) {
  for (const [k, v] of Object.entries(obj || {})) {
    const key = prefix ? `${prefix}.${k}` : k;
    if (v && typeof v === "object" && !Array.isArray(v)) flattenObj(v, key, out);
    else if (Array.isArray(v)) out[key] = v.map((x) => (typeof x === "object" ? JSON.stringify(x) : String(x))).join("; ");
    else out[key] = v ?? "";
  }
  return out;
}

function parseJson(text) {
  const parsed = JSON.parse(text);
  const arr = Array.isArray(parsed)
    ? parsed
    : (Object.values(parsed).find((v) => Array.isArray(v)) || [parsed]);
  const flat = arr.map((item) => (item && typeof item === "object" ? flattenObj(item) : { value: item }));
  const keySet = new Set();
  flat.forEach((o) => Object.keys(o).forEach((k) => keySet.add(k)));
  const headers = Array.from(keySet);
  const rows = flat.map((o) => headers.map((h) => String(o[h] ?? "")));
  return { headers, rows };
}

function parseMarkdownTable(text) {
  const lines = String(text || "").trim().split(/\r?\n/).map((l) => l.trim()).filter((l) => l.includes("|"));
  if (lines.length < 2) throw new Error("No Markdown table found (expected | header | rows).");
  const splitRow = (line) => {
    const stripped = line.replace(/^\|/, "").replace(/\|$/, "");
    const cells = [];
    let cur = "";
    for (let i = 0; i < stripped.length; i++) {
      if (stripped[i] === "\\" && stripped[i + 1] === "|") { cur += "|"; i++; }
      else if (stripped[i] === "|") { cells.push(cur.trim()); cur = ""; }
      else cur += stripped[i];
    }
    cells.push(cur.trim());
    return cells;
  };
  const isSep = (cells) => cells.every((c) => /^:?-{2,}:?$/.test(c.replace(/\s+/g, "")));
  const parsed = lines.map(splitRow);
  const headers = parsed[0];
  const dataRows = parsed.slice(1).filter((r) => !isSep(r));
  const maxC = Math.max(headers.length, ...dataRows.map((r) => r.length));
  const pad = (r) => { const x = [...r]; while (x.length < maxC) x.push(""); return x; };
  return { headers: pad(headers), rows: dataRows.map(pad) };
}

function parseSqlInsert(text) {
  const headers = [];
  const rows = [];
  const stmtRe = /INSERT\s+INTO\s+[`"\[]?[\w.\-]+[`"\]]?\s*(?:\(([^)]+)\))?\s*VALUES\s*([\s\S]*?)(?:;|$)/gi;
  let m;
  while ((m = stmtRe.exec(text)) !== null) {
    if (m[1] && headers.length === 0) {
      m[1].split(",").forEach((c) => headers.push(c.trim().replace(/^[`"\[]|[`"\]]$/g, "")));
    }
    const valBlock = m[2];
    let i = 0;
    while (i < valBlock.length) {
      if (valBlock[i] === "(") {
        i++;
        const row = [];
        let cur = "", inStr = false, quote = "";
        while (i < valBlock.length) {
          const ch = valBlock[i];
          if (inStr) {
            if (ch === quote && valBlock[i + 1] === quote) { cur += quote; i += 2; continue; }
            if (ch === "\\" && i + 1 < valBlock.length) { cur += valBlock[i + 1]; i += 2; continue; }
            if (ch === quote) { inStr = false; i++; continue; }
            cur += ch; i++;
          } else {
            if (ch === "'" || ch === '"') { inStr = true; quote = ch; i++; continue; }
            if (ch === ",") { row.push(cur.trim() === "NULL" ? "" : cur.trim()); cur = ""; i++; continue; }
            if (ch === ")") { row.push(cur.trim() === "NULL" ? "" : cur.trim()); i++; break; }
            cur += ch; i++;
          }
        }
        if (row.length) rows.push(row);
      } else i++;
    }
  }
  if (!rows.length) throw new Error("No SQL INSERT INTO ... VALUES (...) statements found.");
  const maxC = Math.max(headers.length, ...rows.map((r) => r.length));
  while (headers.length < maxC) headers.push(`col_${headers.length + 1}`);
  return { headers, rows: rows.map((r) => { const x = [...r]; while (x.length < maxC) x.push(""); return x; }) };
}

function parseSimpleYaml(text) {
  const lines = String(text || "").split(/\r?\n/).filter((l) => l.trim() && !l.trim().startsWith("#"));
  const items = [];
  let current = null;
  const unq = (v) => {
    const s = v.trim();
    return ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) ? s.slice(1, -1) : s;
  };
  for (const rawLine of lines) {
    const line = rawLine.replace(/\t/g, "  ");
    const listM = line.match(/^\s*-\s+([^:]+):\s*(.*)$/);
    if (listM) {
      if (current) items.push(current);
      current = { [listM[1].trim()]: unq(listM[2]) };
      continue;
    }
    const kv = line.match(/^\s*([^:]+):\s*(.*)$/);
    if (kv) {
      if (!current) current = {};
      if (kv[2].trim() === "" && !line.startsWith(" ")) continue;
      current[kv[1].trim()] = unq(kv[2]);
    }
  }
  if (current) items.push(current);
  if (!items.length) throw new Error("No YAML key-value list found.");
  const keys = new Set();
  items.forEach((o) => Object.keys(o).forEach((k) => keys.add(k)));
  const headers = Array.from(keys);
  return { headers, rows: items.map((o) => headers.map((h) => String(o[h] ?? ""))) };
}

function parseSimpleXml(text) {
  const cleaned = String(text || "").replace(/<\?[\s\S]*?\?>/g, "").replace(/<!--[\s\S]*?-->/g, "").trim();
  const rootMatch = cleaned.match(/^<([\w:-]+)[^>]*>([\s\S]*)<\/\1>\s*$/);
  const inner = rootMatch ? rootMatch[2].trim() : cleaned;
  const itemRe = /<([\w:-]+)([^>]*)>([\s\S]*?)<\/\1>/g;
  const records = [];
  let m;
  while ((m = itemRe.exec(inner)) !== null) {
    const obj = {};
    const attrStr = m[2] || "";
    const attrRe = /([\w:-]+)\s*=\s*["']([^"']*)["']/g;
    let am;
    while ((am = attrRe.exec(attrStr)) !== null) obj[`@${am[1]}`] = am[2];
    const body = m[3];
    const fieldRe = /<([\w:-]+)[^>]*>([^<]*)<\/\1>/g;
    let fm, hadChild = false;
    while ((fm = fieldRe.exec(body)) !== null) {
      hadChild = true;
      obj[fm[1]] = fm[2].trim();
    }
    if (!hadChild) obj[m[1]] = body.replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim();
    records.push(obj);
  }
  if (!records.length) throw new Error("No repeating XML elements found.");
  const keys = new Set();
  records.forEach((o) => Object.keys(o).forEach((k) => keys.add(k)));
  const headers = Array.from(keys);
  return { headers, rows: records.map((o) => headers.map((h) => String(o[h] ?? ""))) };
}

function autoParse(text, ext = "") {
  const e = String(ext || "").toLowerCase().replace(/^\./, "");
  const trimmed = String(text || "").trim();
  if (!trimmed) throw new Error("Input is empty.");
  if (e === "json" || trimmed.startsWith("[") || trimmed.startsWith("{")) return parseJson(trimmed);
  if (e === "sql" || /^\s*INSERT\s+INTO\s+/i.test(trimmed)) return parseSqlInsert(trimmed);
  if (e === "md" || (trimmed.includes("|") && /^\|?[\s:-]+\|/m.test(trimmed))) return parseMarkdownTable(trimmed);
  if (e === "xml" || trimmed.startsWith("<")) return parseSimpleXml(trimmed);
  if (e === "yaml" || e === "yml" || /^\s*-\s+[\w-]+:/m.test(trimmed)) return parseSimpleYaml(trimmed);
  return parseCSV(trimmed);
}

function cleanTable(headers, rows, opts = {}) {
  const { trim = true, dropEmpty = true, dedupe = false, cleanNumbers = false } = opts;
  const cleanCell = (v) => {
    let s = String(v ?? "");
    if (trim) s = s.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
    if (cleanNumbers) {
      const st = s.replace(/^[£€$¥₹₩]\s*/, "").replace(/,/g, "").replace(/\s*%$/, "").trim();
      if (/^-?\d+(\.\d+)?$/.test(st) && s.length <= 24) s = st;
    }
    return s;
  };
  const h = headers.map(cleanCell);
  const seen = new Set();
  const out = [];
  for (const r of rows) {
    const nr = r.map(cleanCell);
    if (dropEmpty && nr.every((c) => c === "")) continue;
    if (dedupe) { const sig = JSON.stringify(nr); if (seen.has(sig)) continue; seen.add(sig); }
    out.push(nr);
  }
  return { headers: h, rows: out };
}

function toCSV(headers, rows) {
  const esc = (v) => { const s = String(v ?? ""); return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
  return "\uFEFF" + [headers.map(esc).join(","), ...rows.map((r) => r.map(esc).join(","))].join("\r\n");
}

function toMarkdown(headers, rows) {
  const esc = (v) => String(v ?? "").replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
  return [
    "| " + headers.map(esc).join(" | ") + " |",
    "| " + headers.map(() => "---").join(" | ") + " |",
    ...rows.map((r) => "| " + r.map(esc).join(" | ") + " |")
  ].join("\n");
}

function toJsonString(headers, rows) {
  const objs = rows.map((r) => {
    const o = {};
    headers.forEach((h, i) => {
      const val = r[i] ?? "";
      if (val === "true") o[h] = true;
      else if (val === "false") o[h] = false;
      else if (isNum(val)) o[h] = Number(val);
      else o[h] = val;
    });
    return o;
  });
  return JSON.stringify(objs, null, 2);
}

function toSqlInsert(headers, rows, tableName = "exported_data") {
  const safeTable = tableName.replace(/[^a-zA-Z0-9_]/g, "_") || "exported_data";
  const cols = headers.map((h) => `"${String(h).replace(/[^a-zA-Z0-9_]/g, "_")}"`).join(", ");
  return rows.map((r) => {
    const vals = headers.map((_, i) => {
      const v = String(r[i] ?? "");
      if (v === "") return "NULL";
      if (isNum(v)) return v.trim();
      return `'${v.replace(/'/g, "''")}'`;
    }).join(", ");
    return `INSERT INTO ${safeTable} (${cols}) VALUES (${vals});`;
  }).join("\n");
}

module.exports = {
  autoParse,
  parseCSV,
  parseJson,
  parseMarkdownTable,
  parseSqlInsert,
  parseSimpleYaml,
  parseSimpleXml,
  cleanTable,
  toCSV,
  toMarkdown,
  toJsonString,
  toSqlInsert
};
