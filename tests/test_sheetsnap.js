"use strict";

const assert = require("assert");
const fs = require("fs");
const path = require("path");
const { autoParse, cleanTable, toCSV, toMarkdown, toJsonString, toSqlInsert } = require("../src/parsers");
const { buildXlsx } = require("../src/xlsx-builder");

// 1. Nested JSON auto-flatten
const jsonIn = '[{"id":1,"user":{"name":"Alice","tier":"Pro"},"mrr":"$1,200.50"},{"id":2,"user":{"name":"Bob","tier":"Free"},"mrr":"$0"}]';
const j = autoParse(jsonIn, ".json");
assert.strictEqual(j.headers.includes("user.name"), true);
assert.strictEqual(j.rows.length, 2);

// 2. Clean currency & dedupe
const cleaned = cleanTable(j.headers, [...j.rows, j.rows[0]], { trim: true, dropEmpty: true, dedupe: true, cleanNumbers: true });
assert.strictEqual(cleaned.rows.length, 2);
assert.strictEqual(cleaned.rows[0][3], "1200.50");

// 3. SQL INSERT -> table -> SQL INSERT roundtrip
const sqlIn = "INSERT INTO leads (id, company, arr) VALUES (1, 'O''Reilly', 5000), (2, 'Acme', NULL);";
const s = autoParse(sqlIn, ".sql");
assert.strictEqual(s.rows[0][1], "O'Reilly");
assert.strictEqual(s.rows[1][2], "");
const sqlOut = toSqlInsert(s.headers, s.rows, "leads");
assert.ok(sqlOut.includes("O''Reilly"));

// 4. Markdown table
const md = autoParse("| Tool | Price |\n|---|---|\n| SheetSnap | $14.99 |", ".md");
assert.strictEqual(md.rows[0][0], "SheetSnap");

// 5. XML & YAML
const xml = autoParse('<items><item id="1"><name>Pro</name><price>19.99</price></item></items>', ".xml");
assert.strictEqual(xml.rows[0][0], "1");
assert.strictEqual(xml.rows[0][1], "Pro");
const yml = autoParse("- service: worker\n  cost: 0\n- service: pages\n  cost: 0", ".yaml");
assert.strictEqual(yml.rows.length, 2);

// 6. Native .xlsx ZIP generation
const xlsxBuf = buildXlsx(cleaned.headers, cleaned.rows, "Revenue");
assert.ok(Buffer.isBuffer(xlsxBuf));
assert.strictEqual(xlsxBuf[0], 0x50);
assert.strictEqual(xlsxBuf[1], 0x4b);
const outPath = path.join(__dirname, "sample_sheetsnap.xlsx");
fs.writeFileSync(outPath, xlsxBuf);

// 7. UTF-8 BOM CSV + JSON + Markdown formatters
assert.ok(toCSV(cleaned.headers, cleaned.rows).startsWith("\uFEFF"));
assert.strictEqual(JSON.parse(toJsonString(cleaned.headers, cleaned.rows))[0].mrr, 1200.5);
assert.ok(toMarkdown(cleaned.headers, cleaned.rows).includes("| --- |"));

console.log(`SHEETSNAP VSX: ALL UNIT TESTS PASSED! Generated ${xlsxBuf.length}B valid .xlsx at ${outPath}`);
