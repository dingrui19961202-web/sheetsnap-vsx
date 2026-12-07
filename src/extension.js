"use strict";

const vscode = require("vscode");
const fs = require("fs");
const path = require("path");
const { autoParse, cleanTable, toCSV, toMarkdown, toJsonString, toSqlInsert } = require("./parsers");
const { buildXlsx } = require("./xlsx-builder");
const { CHECKOUT_URL, FREE_XLSX_ROW_LIMIT, isPro, activateLicense } = require("./license");

async function readSource(uri) {
  if (uri && uri.fsPath) {
    const text = fs.readFileSync(uri.fsPath, "utf8");
    return {
      text,
      ext: path.extname(uri.fsPath),
      baseName: path.basename(uri.fsPath, path.extname(uri.fsPath)),
      dir: path.dirname(uri.fsPath)
    };
  }
  const editor = vscode.window.activeTextEditor;
  if (!editor) throw new Error("Open or right-click a CSV, JSON, SQL, XML, YAML, or Markdown file first.");
  const sel = editor.selection;
  const text = !sel.isEmpty ? editor.document.getText(sel) : editor.document.getText();
  const fsPath = editor.document.uri.scheme === "file" ? editor.document.uri.fsPath : "";
  return {
    text,
    ext: fsPath ? path.extname(fsPath) : "",
    baseName: fsPath ? path.basename(fsPath, path.extname(fsPath)) : "sheetsnap_export",
    dir: fsPath ? path.dirname(fsPath) : (vscode.workspace.workspaceFolders?.[0]?.uri.fsPath || require("os").homedir())
  };
}

async function promptProUpgrade(reason) {
  const choice = await vscode.window.showInformationMessage(
    `${reason} Unlock unlimited rows, SQL export & all 9 TableSnap Studio tools — $9.99 Early-Bird Lifetime (67% off $29.99).`,
    "Unlock All 9 Tools ($9.99)",
    "Activate License Key"
  );
  if (choice === "Unlock All 9 Tools ($9.99)") {
    vscode.env.openExternal(vscode.Uri.parse(CHECKOUT_URL));
  } else if (choice === "Activate License Key") {
    vscode.commands.executeCommand("sheetsnap.activateLicense");
  }
}

async function exportToXlsx(context, parsed, baseName, dir) {
  const pro = isPro(context);
  let rows = parsed.rows;
  let truncated = false;
  if (!pro && rows.length > FREE_XLSX_ROW_LIMIT) {
    rows = rows.slice(0, FREE_XLSX_ROW_LIMIT);
    truncated = true;
  }
  const defaultUri = vscode.Uri.file(path.join(dir, `${baseName}.xlsx`));
  const saveUri = await vscode.window.showSaveDialog({
    defaultUri,
    filters: { "Excel Workbook": ["xlsx"] }
  });
  if (!saveUri) return;
  const buf = buildXlsx(parsed.headers, rows, baseName);
  fs.writeFileSync(saveUri.fsPath, buf);
  vscode.window.showInformationMessage(
    `SheetSnap: Exported ${rows.length} rows × ${parsed.headers.length} columns to ${path.basename(saveUri.fsPath)}${truncated ? ` (Free tier capped at ${FREE_XLSX_ROW_LIMIT} rows)` : ""}.`
  );
  if (truncated) {
    promptProUpgrade(`Your file has ${parsed.rows.length} rows (Free .xlsx export supports up to ${FREE_XLSX_ROW_LIMIT} rows).`);
  }
}

function getWebviewHtml(nonce, title, rawHeaders, rawRows, proActive) {
  const initialData = JSON.stringify({ headers: rawHeaders, rows: rawRows, pro: proActive, freeLimit: FREE_XLSX_ROW_LIMIT })
    .replace(/</g, "\\u003c");
  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; script-src 'nonce-${nonce}';" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>SheetSnap — ${title}</title>
  <style>
    :root { --bg:#070d19; --card:#0f172a; --border:#1e293b; --text:#f1f5f9; --muted:#94a3b8; --accent:#14b8a6; }
    * { box-sizing:border-box; margin:0; padding:0; }
    body { background:var(--bg); color:var(--text); font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",Inter,sans-serif; padding:16px; }
    .top { display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:12px; }
    .title { font-size:16px; font-weight:800; display:flex; align-items:center; gap:8px; }
    .badge { font-size:11px; padding:2px 8px; border-radius:999px; background:rgba(20,184,166,.15); color:#2dd4bf; border:1px solid rgba(20,184,166,.4); }
    .bar { background:var(--card); border:1px solid var(--border); border-radius:10px; padding:10px 12px; display:flex; flex-wrap:wrap; gap:12px; align-items:center; justify-content:space-between; margin-bottom:12px; }
    .opts { display:flex; flex-wrap:wrap; gap:12px; font-size:12.5px; color:#cbd5e1; align-items:center; }
    .opts label { display:inline-flex; align-items:center; gap:5px; cursor:pointer; }
    input[type="search"] { background:#060a14; color:#f1f5f9; border:1px solid var(--border); border-radius:6px; padding:5px 10px; font-size:12.5px; min-width:190px; }
    .btns { display:flex; flex-wrap:wrap; gap:7px; }
    button { border:1px solid #334155; background:#1e293b; color:#f1f5f9; border-radius:7px; padding:6px 11px; font-size:12px; font-weight:700; cursor:pointer; }
    button:hover { border-color:var(--accent); }
    button.primary { background:var(--accent); color:#042f2e; border-color:transparent; }
    .status { font-size:12.5px; color:#2dd4bf; margin-bottom:8px; }
    .tbl-wrap { max-height:calc(100vh - 155px); overflow:auto; border:1px solid var(--border); border-radius:10px; background:#060a14; }
    table { width:100%; border-collapse:collapse; font-size:12.5px; }
    th, td { border:1px solid #1e293b; padding:6px 10px; text-align:left; white-space:nowrap; }
    th { background:#0f172a; color:#2dd4bf; position:sticky; top:0; }
    tr:nth-child(even) td { background:#0b1120; }
  </style>
</head>
<body>
  <div class="top">
    <div class="title">SheetSnap Interactive Table <span class="badge" id="tierBadge"></span></div>
    <div class="btns">
      <button id="btnMd">Copy Markdown</button>
      <button id="btnJson">Copy JSON</button>
      <button id="btnSql">Copy SQL INSERT</button>
      <button id="btnCsv">Export CSV</button>
      <button id="btnXlsx" class="primary">Export Excel (.xlsx)</button>
      ${proActive ? '<button id="btnLic">Pro Active</button>' : '<button id="btnBuy" style="background:#6366f1;color:#fff;border-color:#6366f1">Unlock Pro ($9.99)</button><button id="btnLic">License Key</button>'}
    </div>
  </div>
  <div class="bar">
    <div class="opts">
      <input type="search" id="searchBox" placeholder="Filter rows..." />
      <label><input type="checkbox" id="oTrim" checked /> Trim spaces</label>
      <label><input type="checkbox" id="oEmpty" checked /> Drop empty</label>
      <label><input type="checkbox" id="oDedupe" /> Deduplicate</label>
      <label><input type="checkbox" id="oNums" /> Clean $/¥/€ numbers</label>
    </div>
  </div>
  <div class="status" id="status"></div>
  <div class="tbl-wrap"><table id="tbl"></table></div>

  <script nonce="${nonce}">
    const vscode = acquireVsCodeApi();
    const INIT = ${initialData};
    document.getElementById("tierBadge").textContent = INIT.pro ? "PRO UNLIMITED" : "FREE (100 rows .xlsx)";

    function cleanNow() {
      const trim = document.getElementById("oTrim").checked;
      const dropEmpty = document.getElementById("oEmpty").checked;
      const dedupe = document.getElementById("oDedupe").checked;
      const cleanNumbers = document.getElementById("oNums").checked;
      const q = document.getElementById("searchBox").value.trim().toLowerCase();

      const cleanCell = (v) => {
        let s = String(v ?? "");
        if (trim) s = s.replace(/\\u00a0/g, " ").replace(/\\s+/g, " ").trim();
        if (cleanNumbers) {
          const st = s.replace(/^[£€$¥₹₩]\\s*/, "").replace(/,/g, "").replace(/\\s*%$/, "").trim();
          if (/^-?\\d+(\\.\\d+)?$/.test(st) && s.length <= 24) s = st;
        }
        return s;
      };
      const headers = INIT.headers.map(cleanCell);
      const seen = new Set();
      const rows = [];
      for (const r of INIT.rows) {
        const nr = r.map(cleanCell);
        if (dropEmpty && nr.every(c => c === "")) continue;
        if (dedupe) { const sig = JSON.stringify(nr); if (seen.has(sig)) continue; seen.add(sig); }
        if (q && !nr.some(c => c.toLowerCase().includes(q))) continue;
        rows.push(nr);
      }
      return { headers, rows };
    }

    function render() {
      const { headers, rows } = cleanNow();
      const tbl = document.getElementById("tbl");
      tbl.replaceChildren();
      const thead = document.createElement("thead");
      const hr = document.createElement("tr");
      headers.forEach(h => { const th = document.createElement("th"); th.textContent = h; hr.appendChild(th); });
      thead.appendChild(hr); tbl.appendChild(thead);
      const tbody = document.createElement("tbody");
      rows.slice(0, 500).forEach(r => {
        const tr = document.createElement("tr");
        r.forEach(c => { const td = document.createElement("td"); td.textContent = c; tr.appendChild(td); });
        tbody.appendChild(tr);
      });
      tbl.appendChild(tbody);
      document.getElementById("status").textContent =
        "Showing " + Math.min(rows.length, 500) + " of " + rows.length + " rows × " + headers.length + " columns (100% local)";
    }

    ["searchBox","oTrim","oEmpty","oDedupe","oNums"].forEach(id => {
      const el = document.getElementById(id);
      el.oninput = render; el.onchange = render;
    });
    document.getElementById("btnMd").onclick = () => vscode.postMessage({ cmd: "copyMd", data: cleanNow() });
    document.getElementById("btnJson").onclick = () => vscode.postMessage({ cmd: "copyJson", data: cleanNow() });
    document.getElementById("btnSql").onclick = () => vscode.postMessage({ cmd: "copySql", data: cleanNow() });
    document.getElementById("btnCsv").onclick = () => vscode.postMessage({ cmd: "exportCsv", data: cleanNow() });
    document.getElementById("btnXlsx").onclick = () => vscode.postMessage({ cmd: "exportXlsx", data: cleanNow() });
    document.getElementById("btnLic").onclick = () => vscode.postMessage({ cmd: "license" });
    const buyBtn = document.getElementById("btnBuy");
    if (buyBtn) buyBtn.onclick = () => vscode.postMessage({ cmd: "buy" });
    render();
  </script>
</body>
</html>`;
}

function activate(context) {
  const statusBar = vscode.window.createStatusBarItem(vscode.StatusBarAlignment.Right, 91);
  statusBar.command = "sheetsnap.openMenu";
  statusBar.text = "$(table) SheetSnap";
  statusBar.tooltip = "SheetSnap — JSON, CSV, SQL & Markdown to Excel (.xlsx) (Click for Menu)";
  statusBar.show();
  context.subscriptions.push(statusBar);

  context.subscriptions.push(
    vscode.commands.registerCommand("sheetsnap.openMenu", async () => {
      const pro = isPro(context);
      const items = [
        { label: "$(table) Preview & Clean Interactive Table", detail: "Free · Filter, dedupe, clean currency & copy Markdown/JSON", cmd: "sheetsnap.previewTable" },
        { label: `$(file-binary) Export to Styled Excel (.xlsx)${pro ? "" : " · Free <=100 rows"}`, detail: "Convert JSON, CSV, SQL, XML, YAML or Markdown straight to .xlsx", cmd: "sheetsnap.exportXlsx" },
        { label: "$(file-text) Export to Excel-Safe UTF-8 CSV", detail: "Free · UTF-8 BOM CSV with clean headers & trimming", cmd: "sheetsnap.exportCsv" },
        pro
          ? { label: "$(verified) TableSnap Studio Pro Active", detail: "Unlimited rows + all 9 developer tools unlocked", cmd: null }
          : { label: "$(star-full) Unlock All 9 TableSnap Studio Tools — $9.99 Lifetime", detail: "67% off $29.99 · Early-bird lifetime license (5 devices)", cmd: "__buy" },
        { label: "$(key) Activate Pro License Key", detail: "Already purchased? Paste your Creem license key", cmd: "sheetsnap.activateLicense" }
      ];
      const pick = await vscode.window.showQuickPick(items, { placeHolder: "SheetSnap — Local Data to Excel (.xlsx) & Table Viewer" });
      if (!pick || !pick.cmd) return;
      if (pick.cmd === "__buy") vscode.env.openExternal(vscode.Uri.parse(CHECKOUT_URL));
      else vscode.commands.executeCommand(pick.cmd);
    }),

    vscode.commands.registerCommand("sheetsnap.previewTable", async (uri) => {
      try {
        const src = await readSource(uri);
        const parsed = autoParse(src.text, src.ext);
        const panel = vscode.window.createWebviewPanel(
          "sheetsnapPreview",
          `SheetSnap: ${src.baseName}`,
          vscode.ViewColumn.Beside,
          { enableScripts: true }
        );
        const nonce = String(Math.random()).slice(2) + String(Date.now());
        panel.webview.html = getWebviewHtml(nonce, src.baseName, parsed.headers, parsed.rows, isPro(context));
        panel.webview.onDidReceiveMessage(async (msg) => {
          if (msg.cmd === "copyMd") {
            await vscode.env.clipboard.writeText(toMarkdown(msg.data.headers, msg.data.rows));
            vscode.window.showInformationMessage("SheetSnap: Copied Markdown table to clipboard!");
          } else if (msg.cmd === "copyJson") {
            await vscode.env.clipboard.writeText(toJsonString(msg.data.headers, msg.data.rows));
            vscode.window.showInformationMessage("SheetSnap: Copied typed JSON to clipboard!");
          } else if (msg.cmd === "copySql") {
            if (!isPro(context) && msg.data.rows.length > FREE_XLSX_ROW_LIMIT) {
              return promptProUpgrade(`SQL INSERT generation for ${msg.data.rows.length} rows is a Pro feature.`);
            }
            await vscode.env.clipboard.writeText(toSqlInsert(msg.data.headers, msg.data.rows, src.baseName));
            vscode.window.showInformationMessage("SheetSnap: Copied SQL INSERT statements to clipboard!");
          } else if (msg.cmd === "exportCsv") {
            const saveUri = await vscode.window.showSaveDialog({
              defaultUri: vscode.Uri.file(path.join(src.dir, `${src.baseName}_clean.csv`)),
              filters: { "UTF-8 CSV": ["csv"] }
            });
            if (saveUri) {
              fs.writeFileSync(saveUri.fsPath, toCSV(msg.data.headers, msg.data.rows), "utf8");
              vscode.window.showInformationMessage(`SheetSnap: Saved ${path.basename(saveUri.fsPath)} (UTF-8 BOM).`);
            }
          } else if (msg.cmd === "exportXlsx") {
            await exportToXlsx(context, msg.data, src.baseName, src.dir);
          } else if (msg.cmd === "license") {
            vscode.commands.executeCommand("sheetsnap.activateLicense");
          } else if (msg.cmd === "buy") {
            vscode.env.openExternal(vscode.Uri.parse(CHECKOUT_URL));
          }
        });
      } catch (err) {
        vscode.window.showErrorMessage(`SheetSnap: ${err.message}`);
      }
    }),

    vscode.commands.registerCommand("sheetsnap.exportXlsx", async (uri) => {
      try {
        const src = await readSource(uri);
        const parsed = cleanTable(...Object.values(autoParse(src.text, src.ext)), { trim: true, dropEmpty: true });
        await exportToXlsx(context, parsed, src.baseName, src.dir);
      } catch (err) {
        vscode.window.showErrorMessage(`SheetSnap: ${err.message}`);
      }
    }),

    vscode.commands.registerCommand("sheetsnap.exportCsv", async (uri) => {
      try {
        const src = await readSource(uri);
        const parsed = cleanTable(...Object.values(autoParse(src.text, src.ext)), { trim: true, dropEmpty: true });
        const saveUri = await vscode.window.showSaveDialog({
          defaultUri: vscode.Uri.file(path.join(src.dir, `${src.baseName}_clean.csv`)),
          filters: { "UTF-8 CSV": ["csv"] }
        });
        if (!saveUri) return;
        fs.writeFileSync(saveUri.fsPath, toCSV(parsed.headers, parsed.rows), "utf8");
        vscode.window.showInformationMessage(`SheetSnap: Exported Excel-safe UTF-8 BOM CSV (${parsed.rows.length} rows).`);
      } catch (err) {
        vscode.window.showErrorMessage(`SheetSnap: ${err.message}`);
      }
    }),

    vscode.commands.registerCommand("sheetsnap.activateLicense", async () => {
      if (isPro(context)) {
        vscode.window.showInformationMessage("SheetSnap Pro is already active on this machine (Unlimited Lifetime License).");
        return;
      }
      const key = await vscode.window.showInputBox({
        prompt: "Enter your TableSnap Studio / SheetSnap Pro License Key (from Creem.io)",
        placeHolder: "XXXX-XXXX-XXXX-XXXX",
        ignoreFocusOut: true
      });
      if (!key) return;
      const res = await activateLicense(context, key);
      if (res.active) {
        vscode.window.showInformationMessage("SheetSnap Pro activated! Unlimited Excel (.xlsx) & SQL exports are now unlocked.");
      } else {
        const pick = await vscode.window.showErrorMessage(`Activation failed: ${res.error}`, "Buy Lifetime Pass ($9.99 Early-Bird (67% off $29.99))");
        if (pick) vscode.env.openExternal(vscode.Uri.parse(CHECKOUT_URL));
      }
    })
  );
}

function deactivate() {}

module.exports = { activate, deactivate };
