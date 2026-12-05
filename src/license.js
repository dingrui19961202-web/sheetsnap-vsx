"use strict";

const os = require("os");

const LICENSE_API_BASE = "https://tablesnap-license.tablesnap-studio.workers.dev";
const CHECKOUT_URL = "https://tablesnap-license.tablesnap-studio.workers.dev/buy?src=sheetsnap";
const FREE_XLSX_ROW_LIMIT = 100;
const STORAGE_KEY = "sheetsnap.pro.license";

function getLicenseState(context) {
  return context.globalState.get(STORAGE_KEY) || { active: false };
}

function isPro(context) {
  return Boolean(getLicenseState(context).active);
}

async function activateLicense(context, key) {
  const cleanKey = String(key || "").trim();
  if (!cleanKey) return { active: false, error: "Please enter a license key." };
  const resp = await fetch(`${LICENSE_API_BASE}/activate`, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "User-Agent": "SheetSnapVSX/1.0.0"
    },
    body: JSON.stringify({
      key: cleanKey,
      instance_name: `IDE-${os.hostname()}`.slice(0, 64)
    })
  });
  const data = await resp.json().catch(() => ({}));
  if (resp.ok && data.active) {
    const state = {
      active: true,
      key: cleanKey,
      instance_id: data.instance_id || "",
      activatedAt: Date.now()
    };
    await context.globalState.update(STORAGE_KEY, state);
    return { active: true };
  }
  return { active: false, error: data.error || "License key could not be verified." };
}

module.exports = {
  LICENSE_API_BASE,
  CHECKOUT_URL,
  FREE_XLSX_ROW_LIMIT,
  isPro,
  getLicenseState,
  activateLicense
};
