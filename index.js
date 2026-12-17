'use strict';

// Force IPv4 for DNS resolution — many cloud containers have broken IPv6 egress,
// which causes googleapis "Premature close" errors on the OAuth token endpoint.
// This must run before any network-facing modules are required.
const dns = require('dns');
if (typeof dns.setDefaultResultOrder === 'function') {
  dns.setDefaultResultOrder('ipv4first');
}

const express = require('express');
const { google } = require('googleapis');
const { parse } = require('csv-parse');
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');
const cron = require('node-cron');
const { Readable } = require('stream');
const crypto = require('crypto');
const https = require('https');

const app = express();
app.use(express.json());

// ─── ENV CONFIG ───────────────────────────────────────────────────────────────
const PORT = process.env.PORT || 3000;
const GOOGLE_CLIENT_EMAIL = process.env.GOOGLE_CLIENT_EMAIL;
const GOOGLE_PRIVATE_KEY = (process.env.GOOGLE_PRIVATE_KEY || '').replace(/\\n/g, '\n');
const GDRIVE_FOLDER_ID = process.env.GDRIVE_FOLDER_ID;
const INV_FILE_NAME = process.env.INV_FILE_NAME || 'InvData.csv';
const STORES_FILE_NAME = process.env.STORES_FILE_NAME || 'ListOfStores.xlsx';
const HAM_FILE_NAME = process.env.HAM_FILE_NAME || 'CMNV_HAM_Inventory.xlsx';
const REFRESH_INTERVAL_MINUTES = parseInt(process.env.REFRESH_INTERVAL_MINUTES || '10');
const LOGS_SHEET_ID = process.env.LOGS_SHEET_ID || '';
const ACTION_PLANS_SHEET_ID = process.env.ACTION_PLANS_SHEET_ID || '';
// CAMANAVA_SOND seasonal forecast sheet (standalone — not joined to inventory)
const SOND_SHEET_ID = process.env.SOND_SHEET_ID || '1WNJHvkRufcGm3dNSMI7SsGonv1Il2P5h94jm2lo1lu0';
const SOND_TAB = process.env.SOND_TAB || 'SONDSummary';   // consolidated tab; per-area tabs repeat these rows
// The SOND sheet is small (~1.5s to read), so it can refresh far more often than the
// 90MB inventory CSV. Edits to the sheet appear within this many minutes, unattended.
const SOND_REFRESH_MINUTES = parseInt(process.env.SOND_REFRESH_MINUTES || '2', 10);
const ANTHROPIC_API_KEY = process.env.ANTHROPIC_API_KEY || '';
const ANTHROPIC_MODEL = process.env.ANTHROPIC_MODEL || 'claude-haiku-4-5-20251001';
// Comma-separated list of usernames allowed to use the AI Assistant (case-insensitive).
// Defaults to just the owner. Override via env var AI_ALLOWED_USERS if you want to add teammates later.
const AI_ALLOWED_USERS = (process.env.AI_ALLOWED_USERS || 'carlm17').split(',').map(u => u.trim().toLowerCase()).filter(Boolean);
// How many rows per list (and per category/supplier rollup) go into the AI snapshot.
// 50 keeps the payload near ~30k tokens => ~5-8s replies. Raising this makes answers
// broader but slower and more expensive; 200 pushed it to ~155k tokens and timed out.
const AI_TOP_N = parseInt(process.env.AI_TOP_N || '25', 10);
// Bump this string whenever you deploy. /api/version reports it so you can confirm
// which build Railway is actually serving (stale deploys are otherwise invisible).
const BUILD_STAMP = 'ai-v7-retry';

// ─── IN-MEMORY CACHE ──────────────────────────────────────────────────────────
let cache = {
  ready: false,
  lastRefresh: null,
  lastFileHash: null,
  lastFileSize: null,
  lastModifiedTime: null,
  rows: [],
  storeMap: {},       // storeId -> { area, storeName, region }
  users: {},          // username -> { username, password, level, area }
  catMap: {},         // deptName (uppercase) -> catName
  upcMap: {},         // upc -> { sku, desc }
  top300: [],         // [{ area, storeNumber, storeName, rank, sku, desc }]
  ham: [],            // SOND HAM Inventory [{ storeNumber, storeName, sku, desc }]
  sond: { ready: false, rows: [], tab: null, tabs: [], lastRefresh: null, error: null },  // CAMANAVA_SOND sheet (standalone)
  storeSkuIndex: {},  // "storeNum_skuCode" -> enriched row (for fast lookup)
  actionPlansAging: {},  // "storeNumber|skuCode" -> { actionPlan, user, updatedAt, rowNum }
  actionPlansBlack: {},  // same shape as above
  kpis: {},
  // Derived per-category lists (criticalItems, overstockItems, agingItems,
  // blackInventoryItems, negativeSkuItems, deadStockItems, outOfStockItems,
  // storeAnalysis, supplierAnalysis) were removed in favor of on-demand
  // computation from `rows` — saves ~100-150 MB RAM.
  filterMeta: {},
  refreshing: false,
  error: null
};

// ─── GOOGLE DRIVE AUTH ────────────────────────────────────────────────────────
// Hand-rolled JWT → access_token exchange using ONLY Node built-ins (crypto + https).
// This bypasses gaxios/undici (whose transitive updates have caused
// "Premature close" errors on cloud containers). Forces IPv4 at the socket layer.
let tokenCache = { token: null, expiresAt: 0 };

function httpsRequest(opts, body) {
  return new Promise((resolve, reject) => {
    const req = https.request(opts, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        resolve({ status: res.statusCode, body: Buffer.concat(chunks).toString('utf8') });
      });
      res.on('error', reject);
    });
    req.on('error', reject);
    req.setTimeout(30000, () => req.destroy(new Error('OAuth request timeout after 30s')));
    if (body) req.write(body);
    req.end();
  });
}

async function getAccessToken() {
  // Return cached token if still valid (60s safety window before real expiry)
  if (tokenCache.token && tokenCache.expiresAt > Date.now() + 60000) {
    return tokenCache.token;
  }
  if (!GOOGLE_CLIENT_EMAIL || !GOOGLE_PRIVATE_KEY) {
    throw new Error('Missing GOOGLE_CLIENT_EMAIL or GOOGLE_PRIVATE_KEY');
  }
  // 1. Build signed JWT (RS256)
  const now = Math.floor(Date.now() / 1000);
  const header = { alg: 'RS256', typ: 'JWT' };
  const claims = {
    iss: GOOGLE_CLIENT_EMAIL,
    scope: 'https://www.googleapis.com/auth/drive https://www.googleapis.com/auth/spreadsheets',
    aud: 'https://oauth2.googleapis.com/token',
    exp: now + 3600,
    iat: now
  };
  const b64url = (o) => Buffer.from(JSON.stringify(o)).toString('base64url');
  const signingInput = b64url(header) + '.' + b64url(claims);
  const signature = crypto.createSign('RSA-SHA256').update(signingInput).sign(GOOGLE_PRIVATE_KEY).toString('base64url');
  const jwt = signingInput + '.' + signature;

  // 2. POST to Google's token endpoint (native https, IPv4)
  const body = 'grant_type=urn%3Aietf%3Aparams%3Aoauth%3Agrant-type%3Ajwt-bearer&assertion=' + encodeURIComponent(jwt);
  const res = await httpsRequest({
    hostname: 'oauth2.googleapis.com',
    port: 443,
    path: '/token',
    method: 'POST',
    family: 4,
    headers: {
      'Content-Type': 'application/x-www-form-urlencoded',
      'Content-Length': Buffer.byteLength(body),
      'Accept': 'application/json'
    }
  }, body);

  let data;
  try { data = JSON.parse(res.body); } catch (e) {
    throw new Error('OAuth response not JSON (HTTP ' + res.status + '): ' + res.body.slice(0, 200));
  }
  if (res.status !== 200 || !data.access_token) {
    throw new Error('OAuth token exchange failed (HTTP ' + res.status + '): ' + (data.error_description || data.error || res.body));
  }
  tokenCache.token = data.access_token;
  tokenCache.expiresAt = Date.now() + (data.expires_in * 1000);
  console.log('[Auth] Access token acquired via native OAuth (expires in ' + data.expires_in + 's)');
  return tokenCache.token;
}

async function getDriveClient() {
  const token = await getAccessToken();
  const auth = new google.auth.OAuth2();
  auth.setCredentials({ access_token: token });
  return google.drive({ version: 'v3', auth });
}

async function getSheetsClient() {
  const token = await getAccessToken();
  const auth = new google.auth.OAuth2();
  auth.setCredentials({ access_token: token });
  return google.sheets({ version: 'v4', auth });
}

// ─── ACTIVITY LOG (Google Sheets) ─────────────────────────────────────────────
// Appends a login row, returns the row number for later logout update
async function logLoginEvent(username, area) {
  if (!LOGS_SHEET_ID) { console.warn('[Logs] LOGS_SHEET_ID not set, skipping log'); return null; }
  try {
    const sheets = await getSheetsClient();
    const loginTime = new Date().toISOString();
    const resp = await sheets.spreadsheets.values.append({
      spreadsheetId: LOGS_SHEET_ID,
      range: 'A:E',
      valueInputOption: 'USER_ENTERED',
      insertDataOption: 'INSERT_ROWS',
      requestBody: { values: [[username, loginTime, '', '', area || 'All']] }
    });
    // Extract row number from updatedRange like "Logs!A5:E5"
    const updatedRange = resp.data.updates && resp.data.updates.updatedRange;
    let rowNum = null;
    if (updatedRange) {
      const m = updatedRange.match(/!\w?(\d+):/);
      if (m) rowNum = parseInt(m[1]);
    }
    return { rowNum, loginTime };
  } catch (e) {
    console.error('[Logs] Login log error:', e.message);
    return null;
  }
}

// Updates the logout time + duration for a given row
async function logLogoutEvent(rowNum, loginTimeISO, reason) {
  if (!LOGS_SHEET_ID || !rowNum) return;
  try {
    const sheets = await getSheetsClient();
    const logoutTime = new Date();
    const loginTime = new Date(loginTimeISO);
    const durationMs = logoutTime - loginTime;
    const mins = Math.floor(durationMs / 60000);
    const hrs = Math.floor(mins / 60);
    const remMins = mins % 60;
    let durationStr = hrs > 0 ? (hrs + 'h ' + remMins + 'm') : (mins + 'm');
    if (reason === 'auto-timeout') durationStr += ' (auto)';
    await sheets.spreadsheets.values.update({
      spreadsheetId: LOGS_SHEET_ID,
      range: 'C' + rowNum + ':D' + rowNum,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values: [[logoutTime.toISOString(), durationStr]] }
    });
  } catch (e) {
    console.error('[Logs] Logout log error:', e.message);
  }
}

// Reads all log rows
async function readLogs() {
  if (!LOGS_SHEET_ID) return [];
  try {
    const sheets = await getSheetsClient();
    const resp = await sheets.spreadsheets.values.get({
      spreadsheetId: LOGS_SHEET_ID,
      range: 'A2:E'
    });
    const rows = resp.data.values || [];
    return rows.map(r => ({
      user: r[0] || '',
      loginTime: r[1] || '',
      logoutTime: r[2] || '',
      duration: r[3] || '',
      area: r[4] || ''
    })).filter(r => r.user);
  } catch (e) {
    console.error('[Logs] Read error:', e.message);
    return [];
  }
}

// Clears all log rows (keeps header)
async function clearLogs() {
  if (!LOGS_SHEET_ID) return false;
  try {
    const sheets = await getSheetsClient();
    await sheets.spreadsheets.values.clear({
      spreadsheetId: LOGS_SHEET_ID,
      range: 'A2:E'
    });
    return true;
  } catch (e) {
    console.error('[Logs] Clear error:', e.message);
    return false;
  }
}

// ─── ACTION PLANS (Aging + Black Inventory) ──────────────────────────────────
// Storage: dedicated Google Sheet with tabs "AgingActionPlans" and "BlackActionPlans".
// Row schema (both tabs): A=Store#, B=StoreName, C=SKU, D=Description, E=Area, F=ActionPlan, G=User, H=UpdatedAt
const ACTION_PLAN_TABS = { aging: 'AgingActionPlans', black: 'BlackActionPlans' };
function actionPlanKey(storeNumber, skuCode) {
  return String(storeNumber || '').trim() + '|' + String(skuCode || '').trim();
}
async function loadActionPlans() {
  if (!ACTION_PLANS_SHEET_ID) {
    console.warn('[ActionPlans] ACTION_PLANS_SHEET_ID not set, skipping load');
    return;
  }
  try {
    const sheets = await getSheetsClient();
    for (const type of Object.keys(ACTION_PLAN_TABS)) {
      const tab = ACTION_PLAN_TABS[type];
      try {
        const resp = await sheets.spreadsheets.values.get({
          spreadsheetId: ACTION_PLANS_SHEET_ID,
          range: tab + '!A2:H'
        });
        const rows = resp.data.values || [];
        const map = {};
        rows.forEach((row, i) => {
          const storeNumber = (row[0] || '').toString().trim();
          const skuCode = (row[2] || '').toString().trim();
          const plan = (row[5] || '').toString();
          if (!storeNumber || !skuCode || !plan.trim()) return;
          map[actionPlanKey(storeNumber, skuCode)] = {
            storeNumber,
            storeName: (row[1] || '').toString(),
            skuCode,
            skuDesc: (row[3] || '').toString(),
            area: (row[4] || '').toString(),
            actionPlan: plan,
            user: (row[6] || '').toString(),
            updatedAt: (row[7] || '').toString(),
            rowNum: i + 2  // sheet row number (header is row 1)
          };
        });
        cache['actionPlans' + (type === 'aging' ? 'Aging' : 'Black')] = map;
        console.log('[ActionPlans] Loaded ' + Object.keys(map).length + ' ' + type + ' plans');
      } catch (e) {
        console.warn('[ActionPlans] Could not load tab "' + tab + '":', e.message);
      }
    }
  } catch (e) {
    console.error('[ActionPlans] Load error:', e.message);
  }
}

async function upsertActionPlan(type, entry) {
  if (!ACTION_PLANS_SHEET_ID) throw new Error('ACTION_PLANS_SHEET_ID not configured');
  const cacheKey = 'actionPlans' + (type === 'aging' ? 'Aging' : 'Black');
  const tab = ACTION_PLAN_TABS[type];
  if (!tab) throw new Error('Invalid type: ' + type);
  const key = actionPlanKey(entry.storeNumber, entry.skuCode);
  const now = new Date().toISOString();
  const existing = cache[cacheKey][key];
  const values = [[
    entry.storeNumber, entry.storeName || '', entry.skuCode,
    entry.skuDesc || '', entry.area || '', entry.actionPlan,
    entry.user || '', now
  ]];
  const sheets = await getSheetsClient();
  if (existing && existing.rowNum) {
    // Update in place
    await sheets.spreadsheets.values.update({
      spreadsheetId: ACTION_PLANS_SHEET_ID,
      range: tab + '!A' + existing.rowNum + ':H' + existing.rowNum,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values }
    });
    cache[cacheKey][key] = { ...existing, ...entry, updatedAt: now };
  } else {
    // Append new
    const resp = await sheets.spreadsheets.values.append({
      spreadsheetId: ACTION_PLANS_SHEET_ID,
      range: tab + '!A:H',
      valueInputOption: 'USER_ENTERED',
      insertDataOption: 'INSERT_ROWS',
      requestBody: { values }
    });
    const updatedRange = resp.data.updates && resp.data.updates.updatedRange;
    let rowNum = null;
    if (updatedRange) {
      const m = updatedRange.match(/!\w?(\d+):/);
      if (m) rowNum = parseInt(m[1]);
    }
    cache[cacheKey][key] = { ...entry, updatedAt: now, rowNum };
  }
  return cache[cacheKey][key];
}

async function deleteActionPlan(type, storeNumber, skuCode) {
  if (!ACTION_PLANS_SHEET_ID) throw new Error('ACTION_PLANS_SHEET_ID not configured');
  const cacheKey = 'actionPlans' + (type === 'aging' ? 'Aging' : 'Black');
  const tab = ACTION_PLAN_TABS[type];
  if (!tab) throw new Error('Invalid type: ' + type);
  const key = actionPlanKey(storeNumber, skuCode);
  const existing = cache[cacheKey][key];
  if (!existing || !existing.rowNum) return false;
  const sheets = await getSheetsClient();
  // Clear the row's content (leaves an empty row — safer than shifting all rows below)
  await sheets.spreadsheets.values.clear({
    spreadsheetId: ACTION_PLANS_SHEET_ID,
    range: tab + '!A' + existing.rowNum + ':H' + existing.rowNum
  });
  delete cache[cacheKey][key];
  return true;
}


// ─── NATIVE DRIVE API HELPERS ────────────────────────────────────────────────
// Hand-rolled Drive REST calls using native https + IPv4, bypassing gaxios/undici
// (which causes "Premature close" errors on some cloud containers like Railway).
async function driveList(q, fields, pageSize) {
  const token = await getAccessToken();
  const params = new URLSearchParams({
    q,
    fields: fields || 'files(id,name,size,modifiedTime,md5Checksum)',
    pageSize: String(pageSize || 5)
  });
  const res = await httpsRequest({
    hostname: 'www.googleapis.com',
    port: 443,
    path: '/drive/v3/files?' + params.toString(),
    method: 'GET',
    family: 4,
    headers: {
      'Authorization': 'Bearer ' + token,
      'Accept': 'application/json'
    }
  });
  if (res.status !== 200) {
    throw new Error('Drive list failed (HTTP ' + res.status + '): ' + res.body.slice(0, 300));
  }
  return JSON.parse(res.body);
}

function driveDownload(fileId) {
  return getAccessToken().then((token) => new Promise((resolve, reject) => {
    const req = https.request({
      hostname: 'www.googleapis.com',
      port: 443,
      path: '/drive/v3/files/' + encodeURIComponent(fileId) + '?alt=media',
      method: 'GET',
      family: 4,
      headers: {
        'Authorization': 'Bearer ' + token,
        'Accept': '*/*'
      }
    }, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => {
        const buf = Buffer.concat(chunks);
        if (res.statusCode !== 200) {
          reject(new Error('Drive download failed (HTTP ' + res.statusCode + '): ' + buf.toString('utf8').slice(0, 300)));
        } else {
          resolve(buf);
        }
      });
      res.on('error', reject);
    });
    req.on('error', reject);
    req.setTimeout(180000, () => req.destroy(new Error('Drive download timeout after 180s')));
    req.end();
  }));
}

// ─── FIND FILE IN FOLDER ──────────────────────────────────────────────────────
async function findFile(_drive, fileName) {
  const q = `'${GDRIVE_FOLDER_ID}' in parents and name='${fileName}' and trashed=false`;
  const data = await driveList(q);
  const files = data.files;
  if (!files || files.length === 0) return null;
  return files[0];
}

// ─── DOWNLOAD FILE AS BUFFER ──────────────────────────────────────────────────
async function downloadFileBuffer(_drive, fileId) {
  return driveDownload(fileId);
}

// ─── PARSE CSV FROM BUFFER ────────────────────────────────────────────────────
function parseCSV(buffer) {
  return new Promise((resolve, reject) => {
    const rows = [];
    // Stream the Buffer itself. buffer.toString('utf8') materialised a second copy of
    // the whole 90MB+ file as a UTF-16 JS string (~2x the bytes) before parsing began.
    const stream = Readable.from([buffer]);
    stream
      .pipe(parse({ columns: false, skip_empty_lines: true, trim: true, from_line: 1 }))
      .on('data', (row) => rows.push(row))
      .on('end', () => resolve(rows))
      .on('error', reject);
  });
}

// ─── PARSE STORES XLSX FROM BUFFER ───────────────────────────────────────────
function parseStoresXLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const storeMap = {};
  // Skip header row (row 0), data starts row 1
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length === 0) continue;
    const region = (row[0] || '').toString().trim();
    const area = (row[1] || '').toString().trim();
    let storeId = row[2];
    if (storeId === null || storeId === undefined) storeId = '';
    storeId = storeId.toString().trim();
    const storeName = (row[3] || '').toString().trim();
    const remarks = (row[4] || '').toString().trim();
    if (storeId) {
      const info = { region, area, storeName, remarks };
      storeMap[storeId] = info;
      // Also store without leading zeros and with padded zeros for fuzzy match
      const numStoreId = parseInt(storeId).toString();
      if (numStoreId !== storeId && numStoreId !== 'NaN') storeMap[numStoreId] = info;
    }
  }
  console.log('[Stores] Loaded ' + Object.keys(storeMap).length + ' store keys');
  // Log a sample
  const keys = Object.keys(storeMap).slice(0, 5);
  keys.forEach(k => console.log('[Stores] Sample: ' + k + ' -> ' + JSON.stringify(storeMap[k])));
  return storeMap;
}

// ─── PARSE USERS SHEET FROM XLSX ─────────────────────────────────────────────
function parseUsersXLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  // Find the "Users" sheet (case-insensitive)
  const usersSheetName = wb.SheetNames.find(n => n.toLowerCase().trim() === 'users');
  if (!usersSheetName) {
    console.warn('[Users] No "Users" sheet found. Available sheets: ' + wb.SheetNames.join(', '));
    return {};
  }
  const ws = wb.Sheets[usersSheetName];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const users = {};
  // Skip header row (row 0), data starts row 1
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length === 0) continue;
    const username = (row[0] || '').toString().trim();
    const password = (row[1] || '').toString().trim();
    const level = (row[2] || '').toString().trim().toLowerCase();
    const area = (row[3] || '').toString().trim();
    if (username) {
      users[username.toLowerCase()] = { username, password, level, area };
    }
  }
  console.log('[Users] Loaded ' + Object.keys(users).length + ' users from "' + usersSheetName + '" sheet');
  return users;
}

// ─── PARSE CATCODE SHEET FROM XLSX ───────────────────────────────────────────
function parseCatCodeXLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = wb.SheetNames.find(n => n.toLowerCase().trim() === 'catcode');
  if (!sheetName) {
    console.warn('[CatCode] No "CatCode" sheet found. Available sheets: ' + wb.SheetNames.join(', '));
    return {};
  }
  const ws = wb.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const catMap = {};
  // Skip header row (row 0)
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    const deptName = (row[0] || '').toString().trim().toUpperCase();
    const catName = (row[1] || '').toString().trim();
    if (deptName && catName) catMap[deptName] = catName;
  }
  console.log('[CatCode] Loaded ' + Object.keys(catMap).length + ' category mappings');
  return catMap;
}

// ─── PARSE UPC17 SHEET FROM XLSX ──────────────────────────────────────────────
function parseUPCXLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = wb.SheetNames.find(n => n.toLowerCase().trim() === 'upc17');
  if (!sheetName) {
    console.warn('[UPC] No "UPC17" sheet found. Available sheets: ' + wb.SheetNames.join(', '));
    return {};
  }
  const ws = wb.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const upcMap = {};
  // Skip header row (row 0). One row per UPC (multiple UPCs per SKU possible).
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 2) continue;
    const upc = (row[0] || '').toString().trim();
    const sku = (row[1] || '').toString().trim();
    const desc = (row[2] || '').toString().trim();
    if (upc && sku) upcMap[upc] = { sku, desc };
  }
  console.log('[UPC] Loaded ' + Object.keys(upcMap).length + ' UPC mappings');
  return upcMap;
}

// ─── PARSE TOP300 SHEET FROM XLSX ─────────────────────────────────────────────
// Columns: A=Area, B=Store Number, C=Store Name, D=Rank, E=SKU, F=Item_Description
function parseTop300XLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = wb.SheetNames.find(n => n.toLowerCase().trim() === 'top300');
  if (!sheetName) {
    console.warn('[Top300] No "Top300" sheet found. Available sheets: ' + wb.SheetNames.join(', '));
    return [];
  }
  const ws = wb.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  const items = [];
  // Skip header row (row 0)
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row || row.length < 5) continue;
    const area = (row[0] || '').toString().trim();
    const storeNumber = (row[1] || '').toString().trim();
    const storeName = (row[2] || '').toString().trim();
    const rankRaw = row[3];
    const rank = (rankRaw === '' || rankRaw == null) ? null : parseInt(rankRaw, 10);
    const sku = (row[4] || '').toString().trim();
    const desc = (row[5] || '').toString().trim();
    if (storeNumber && sku) items.push({ area, storeNumber, storeName, rank, sku, desc });
  }
  console.log('[Top300] Loaded ' + items.length + ' Top 300 entries');
  return items;
}

// ─── LOAD SOND HAM INVENTORY (background, non-blocking) ──────────────────────
// Separated from the main cache bootstrap so a missing/slow HAM file cannot
// delay "cache ready" — the app comes up first, HAM populates shortly after.
async function loadHamCache(drive) {
  if (!drive) return;
  try {
    const hamFile = await retryNet('findFile(' + HAM_FILE_NAME + ')', () => findFile(drive, HAM_FILE_NAME));
    if (!hamFile) {
      console.warn('[HAM] File not found in Drive folder: "' + HAM_FILE_NAME + '"');
      cache.ham = [];
      return;
    }
    const hamBuffer = await retryNet('download(' + HAM_FILE_NAME + ')', () => downloadFileBuffer(drive, hamFile.id));
    cache.ham = parseHamXLSX(hamBuffer);
  } catch (e) {
    console.warn('[HAM] Could not load HAM file:', e.message);
  }
}

// ─── PARSE SOND HAM INVENTORY XLSX ────────────────────────────────────────────
// Expected columns: Store ID, Store Name, SKU, Description (header-driven; falls
// back to column positions A..D if headers missing). Only these four fields are
// read — everything else is joined from InvData at request time.
function parseHamXLSX(buffer) {
  const wb = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = wb.SheetNames[0];
  if (!sheetName) {
    console.warn('[HAM] No sheets found in ' + HAM_FILE_NAME);
    return [];
  }
  const ws = wb.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  if (!data.length) return [];
  // Header detection — scan first row for known labels
  const headers = (data[0] || []).map(h => String(h || '').trim().toLowerCase());
  const isHeader = headers.some(h => /store|sku|desc/.test(h));
  let colStore = 0, colStoreName = 1, colSku = 2, colDesc = 3;
  if (isHeader) {
    headers.forEach((h, i) => {
      if (/^store\s*(id|number|#|code|no)/.test(h) || h === 'store') colStore = i;
      else if (/store\s*name/.test(h)) colStoreName = i;
      else if (/^sku(\s*code)?$/.test(h) || h === 'item' || h === 'item code') colSku = i;
      else if (/desc/.test(h)) colDesc = i;
    });
  }
  const items = [];
  for (let i = isHeader ? 1 : 0; i < data.length; i++) {
    const row = data[i];
    if (!row) continue;
    const storeNumber = (row[colStore] || '').toString().trim();
    const storeName = (row[colStoreName] || '').toString().trim();
    const sku = (row[colSku] || '').toString().trim();
    const desc = (row[colDesc] || '').toString().trim();
    if (storeNumber && sku) items.push({ storeNumber, storeName, sku, desc });
  }
  console.log('[HAM] Loaded ' + items.length + ' HAM entries from ' + sheetName);
  return items;
}


function num(val) {
  const n = parseFloat((val || '').toString().replace(/,/g, ''));
  return isNaN(n) ? 0 : n;
}

// ─── DATE PARSER ─────────────────────────────────────────────────────────────
function parseDate(val) {
  if (!val) return null;
  const s = val.toString().trim();
  if (!s || s === '0' || s === '00000000') return null;
  // Try common formats: MM/DD/YYYY, YYYY-MM-DD, M/D/YYYY, YYYYMMDD
  let d = new Date(s);
  if (!isNaN(d.getTime()) && d.getFullYear() > 2000 && d.getFullYear() < 2100) return d;
  // Try YYYYMMDD
  if (/^\d{8}$/.test(s)) {
    const y = parseInt(s.substr(0, 4));
    const m = parseInt(s.substr(4, 2)) - 1;
    const dy = parseInt(s.substr(6, 2));
    d = new Date(y, m, dy);
    if (!isNaN(d.getTime())) return d;
  }
  return null;
}

function formatDate(d) {
  if (!d) return '';
  if (typeof d === 'string') d = parseDate(d);
  if (!d) return '';
  const m = (d.getMonth() + 1).toString().padStart(2, '0');
  const dy = d.getDate().toString().padStart(2, '0');
  return m + '/' + dy + '/' + d.getFullYear();
}

function daysSince(d) {
  if (!d) return null;
  if (typeof d === 'string') d = parseDate(d);
  if (!d) return null;
  const ms = Date.now() - d.getTime();
  return Math.floor(ms / (1000 * 60 * 60 * 24));
}

// Human-readable status label mapping (shared between backend + frontend rendering)
const STATUS_LABELS = {
  Excluded: 'Promo Items',
  Negative: 'Negative Stock',
  OOS: 'OOS',
  Idle: 'Idle',
  Black: 'Black Inventory',
  P8NoSales: 'P8 Weeks No Sales',
  Aging: 'Aging',
  Overstock: 'Overstock',
  Critical: 'Critical',
  Healthy: 'Healthy',
  WellStocked: 'Well Stocked',
  Undetermined: 'Undetermined'
};
function statusLabel(code) { return STATUS_LABELS[code] || code || 'Undetermined'; }

// Standard item row (matches SKU Analysis column set) — used by all tabs that display
// per-SKU details: Critical, Out of Stock, Overstock, Aging, Black Inv, Negative SKU,
// P8 Weeks No Sales. Each endpoint can extend the returned object with tab-specific
// fields like `action`.
function standardItemRow(r) {
  let qtyCases;
  if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
  else if (r.stdPack > 0 && r.onHand !== 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
  else qtyCases = 'Per Piece';
  return {
    area: r.area,
    store: r.storeNumber + ' - ' + r.storeName,
    storeNumber: r.storeNumber,
    storeName: r.storeName,
    catName: r.catName || 'Uncategorized',
    skuCode: r.skuCode,
    skuDesc: r.skuDesc,
    supplier: r.supplierName,
    onHand: r.onHand,
    qtyCases,
    onHandValue: r.onHandValue,
    salesInvRatio: r.salesInvRatio,
    salesInvZone: r.salesInvZone,
    abc: r.abc || 'C',
    ads: r.ads != null ? +r.ads.toFixed(2) : 0,
    weeksToSell: r.skuWTS != null ? +r.skuWTS.toFixed(2) : null,
    daysCover: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
    p8ave: r.p8ave,
    lostSalesPerWeek: r.lostSalesPerWeek,
    ico: r.ico,
    poOrderGR: r.poOrderGR,
    trfOrderGR: r.trfOrderGR,
    dateLastOrdered: formatDate(r.dateLastOrdered),
    dateLastSold: formatDate(r.dateLastSold),
    dateLastReceived: formatDate(r.dateLastReceived),
    lastTransferIn: formatDate(r.lastTransferIn),
    lastTransferOut: formatDate(r.lastTransferOut)
  };
}

// ─── BUILD ANALYTICS FROM ROWS ────────────────────────────────────────────────
async function buildAnalytics(rawRows, storeMap, catMap = {}) {
  // rawRows[0] = header
  if (rawRows.length < 2) return null;

  const header = rawRows[0];
  // No slice() — that copied the whole 213k-element array. Loops below start at index 1.
  const dataRows = rawRows;   // kept for the sample-logging block only

  // Column index map (0-based, A=0)
  const COL = {
    regionCode: 0,   // A
    regionName: 1,   // B
    storeNumber: 2,  // C
    storeName: 3,    // D
    dept: 4,         // E
    deptName: 5,     // F
    subDept: 6,      // G
    subDeptName: 7,  // H
    cls: 8,          // I
    clsName: 9,      // J
    subCls: 10,      // K
    subClsName: 11,  // L
    brand: 12,       // M
    skuCode: 13,     // N
    skuDesc: 14,     // O
    skuStatus: 15,   // P
    onHand: 16,      // Q
    poOrderNet: 17,  // R
    trfOrderNet: 18, // S
    xdockNet: 19,    // T
    totalPONet: 20,  // U
    poOrderGR: 21,   // V
    trfOrderGR: 22,  // W
    xdockGR: 23,     // X
    wtsGross: 24,    // Y
    wtsAfterDeliv: 25, // Z
    currentWkSales: 26, // AA
    wk1: 27, wk2: 28, wk3: 29, wk4: 30,
    wk5: 31, wk6: 32, wk7: 33, wk8: 34,
    p8aveGross: 35,  // AJ (index 35)
    wtsNet: 36,      // AK
    wtsAftDelive: 37,// AL
    wk1net: 38, wk2net: 39, wk3net: 40, wk4net: 41,
    wk5net: 42, wk6net: 43, wk7net: 44, wk8net: 45,
    wkAveNet: 46,    // AU
    supplierCode: 47,// AV
    supplierName: 48,// AW
    avgCost: 49,     // AX
    buyUM: 50,       // AY
    stdPack: 51,     // AZ
    skuType: 52,     // BA
    merchGro: 53,    // BB
    onHandValue: 54, // BC
    poValue: 55,     // BD
    trfValue: 56,    // BE
    xdockValue: 57,  // BF
    total8wksGross: 58, // BG
    total8wksNet: 59,   // BH
    skuTyp: 60,      // BI
    ico: 61,         // BJ
    poType: 62,      // BK
    delivMode: 63,   // BL
    stsBatch: 64,    // BM
    stsNumber: 65,   // BN
    dateLastReceived: 66, // BO
    qtyLastReceived: 67,  // BP
    dateLastOrdered: 68,  // BQ
    setCode: 69,          // BR
    dateLastAdjusted: 70, // BS
    dateLastSold: 71,     // BT
    lastTransferOut: 72,  // BU = Transfer Out
    lastTransferIn: 73    // BV = Transfer In
  };

  // PRE-PASS: Build SKU price lookup (avg cost by SKU code, from rows that have stock/cost)
  const skuCostLookup = {};
  for (let _i = 1; _i < rawRows.length; _i++) {
    const row = rawRows[_i];
    if (!row || row.length < 10) continue;
    const skuCode = (row[COL.skuCode] || '').toString().trim();
    if (!skuCode) continue;
    const cost = num(row[COL.avgCost]);
    if (cost > 0 && !skuCostLookup[skuCode]) {
      skuCostLookup[skuCode] = cost;
    }
  }

  // Debug: sample of InvData store IDs
  const sampleStoreIds = new Set();
  for (let i = 1; i < Math.min(51, dataRows.length); i++) {   // from 1: index 0 is the header
    const row = dataRows[i];
    if (row && row[2]) sampleStoreIds.add(row[2].toString().trim());
    if (sampleStoreIds.size >= 10) break;
  }
  console.log('[InvData] Sample store IDs from CSV:', [...sampleStoreIds].join(', '));
  console.log('[Match] Testing lookups:');
  [...sampleStoreIds].slice(0, 5).forEach(sid => {
    const info = storeMap[sid] || storeMap[parseInt(sid).toString()];
    console.log('  Store "' + sid + '" -> ' + (info ? ('Area: ' + info.area + ' | Name: ' + info.storeName) : 'NOT FOUND'));
  });

  // Enrich rows and map store info
  // GLOBAL FILTER: Only include rows with STS Number (column BN)
  const enriched = [];
  let skippedNoSTS = 0;
  // Yield to the Node event loop periodically so HTTP requests (login, status,
  // page serves) stay responsive during the enrichment of ~100k+ rows.
  const YIELD_EVERY = 5000;
  const yieldToEventLoop = () => new Promise(r => setImmediate(r));
  // Share one string instance per distinct value. Store, supplier, department, class
  // and status repeat across all 213k rows; without this each row holds its own copy.
  // Measured on this dataset: ~44% less heap for the row array.
  const _pool = new Map();
  const S = (v) => {
    const s = (v == null ? '' : v).toString().trim();
    if (s.length > 60) return s;            // long, near-unique text: pooling just adds overhead
    const hit = _pool.get(s);
    if (hit !== undefined) return hit;
    _pool.set(s, s);
    return s;
  };
  let _processed = 0;
  for (let _i = 1; _i < rawRows.length; _i++) {
    const row = rawRows[_i];
    // Release each source row as we go. Nothing reads rawRows after this loop, so the
    // ~17 million parsed strings are reclaimed progressively instead of all at the end.
    rawRows[_i] = null;
    if (++_processed % YIELD_EVERY === 0) await yieldToEventLoop();
    if (!row || row.length < 10) continue;
    // STS Number filter - skip blank/empty STS rows
    const stsNumber = (row[COL.stsNumber] || '').toString().trim();
    if (!stsNumber) { skippedNoSTS++; continue; }
    const storeIdRaw = (row[COL.storeNumber] || '').toString().trim();
    const storeId = parseInt(storeIdRaw).toString();
    const storeInfo = storeMap[storeIdRaw] || storeMap[storeId] || {};
    const wtsNet = num(row[COL.wtsNet]);
    const onHand = num(row[COL.onHand]);
    const onHandValue = num(row[COL.onHandValue]);
    // P8 Ave/Week now reads Week Ave Sales Net Wholesale (column AU) instead of gross (AJ)
    const p8ave = num(row[COL.wkAveNet]);
    const wkAveNet = num(row[COL.wkAveNet]);
    const currentWkSales = num(row[COL.currentWkSales]);
    const totalPO = num(row[COL.totalPONet]);
    const poValue = num(row[COL.poValue]);
    const trfValue = num(row[COL.trfValue]);

    // ── DERIVED FIELDS (needed by the new status ladder) ────────────────
    const isZeroStock = onHand === 0;
    const skuCode = (row[COL.skuCode] || '').toString().trim();
    // Get avg cost from this row, fallback to SKU lookup from other stores
    let avgCost = num(row[COL.avgCost]);
    if (avgCost === 0 && skuCode && skuCostLookup[skuCode]) {
      avgCost = skuCostLookup[skuCode];
    }
    const dateLastSold = row[COL.dateLastSold] || '';
    const dateLastReceived = row[COL.dateLastReceived] || '';
    const dateLastOrdered = row[COL.dateLastOrdered] || '';
    const lastTransferIn = row[COL.lastTransferIn] || '';
    const lastTransferOut = row[COL.lastTransferOut] || '';
    const daysNoSales = daysSince(dateLastSold);
    const daysSinceReceived = daysSince(dateLastReceived);
    const daysSinceTransferIn = daysSince(lastTransferIn);
    // Most recent stock-in event (last received OR last transfer in, whichever is more recent)
    let daysSinceLastStockIn = null;
    if (daysSinceReceived != null && daysSinceTransferIn != null) daysSinceLastStockIn = Math.min(daysSinceReceived, daysSinceTransferIn);
    else if (daysSinceReceived != null) daysSinceLastStockIn = daysSinceReceived;
    else if (daysSinceTransferIn != null) daysSinceLastStockIn = daysSinceTransferIn;
    // Per-SKU days cover — the SINGLE source of truth for status math (uses our derived formula, not source wtsNet).
    const skuDaysCover = (wkAveNet > 0 && avgCost > 0) ? (onHandValue * 7) / (wkAveNet * avgCost) : null;
    // DOS = onHand / (p8ave / 7). Alternative expression; used for band gates.
    const _dos = p8ave > 0 ? (onHand / (p8ave / 7)) : null;
    const _merchP = (row[COL.merchGro] || '').toString().trim().toUpperCase() === 'P';

    // ── STATUS PRIORITY LADDER (first match wins, mutually exclusive) ──
    //  1 Excluded (Merch P)   — items excluded from all problem-status math
    //  2 Negative              — onHand < 0 (data error)
    //  3 OOS                   — onHand ≤ 0 AND was selling
    //  4 Idle                  — onHand ≤ 0 AND no sales history
    //  5 Black Inventory       — has stock, no sales ≥180d, last stock-in ≥180d ago
    //  6 P8 Weeks No Sales     — has stock, no sales ≥8 weeks (recent-delivery bucket)
    //  7 Aging                 — DOS > 180, last stock-in ≥365d / 1 year (strictly aged excess stock)
    //  8 Overstock             — DOS > 90, last stock-in ≥30d (over-cover including mid-zone items)
    //  9 Critical              — 0 < DOS < 14 (replenishment risk)
    // 10 Healthy               — 14 ≤ DOS ≤ 60 (target zone)
    // 11 Well Stocked          — DOS > 60 (catch-all: fresh deliveries with high cover)
    // 12 Undetermined          — anything remaining (should be near zero)
    let status;
    if (_merchP) status = 'Excluded';
    else if (onHand < 0) status = 'Negative';
    else if (onHand <= 0 && p8ave > 0) status = 'OOS';
    else if (onHand <= 0) status = 'Idle';
    else if ((daysNoSales == null || daysNoSales >= 180) && daysSinceLastStockIn != null && daysSinceLastStockIn >= 180) status = 'Black';
    else if (p8ave === 0 || (daysNoSales != null && daysNoSales >= 56)) status = 'P8NoSales';
    else if (_dos != null && _dos > 180 && daysSinceLastStockIn != null && daysSinceLastStockIn >= 365) status = 'Aging';
    else if (_dos != null && _dos > 90 && daysSinceLastStockIn != null && daysSinceLastStockIn >= 30) status = 'Overstock';
    else if (_dos != null && _dos > 0 && _dos < 14) status = 'Critical';
    else if (_dos != null && _dos >= 14 && _dos <= 60) status = 'Healthy';
    else if (_dos != null && _dos > 60) status = 'WellStocked';
    else status = 'Undetermined';

    // ── Derived boolean flags (kept for backward compat with existing endpoints) ──
    const isCritical       = status === 'Critical';
    const isOverstock      = status === 'Overstock';
    const isDeadStock      = status === 'P8NoSales';   // the "P8 Weeks No Sales" tab
    const isAging          = status === 'Aging';
    const isBlackInventory = status === 'Black';
    const isOutOfStock     = status === 'OOS';
    const isNegativeStock  = status === 'Negative';
    // Negative Promo — items with onHand < 0 that are also Merch Group P.
    // These would otherwise be hidden inside "Promo Items"; surfaced separately.
    const isNegativePromo  = _merchP && onHand < 0;
    const lostSalesPerWeek = isOutOfStock ? p8ave * avgCost : 0;

    // Sales/Inv Ratio (weekly %). Computed once, reused by both salesInvRatio
    // and salesInvZone fields below to keep per-row work minimal.
    const _sir = onHandValue > 0 ? +((wkAveNet * avgCost / onHandValue) * 100).toFixed(2) : null;
    // Parse stdPack once per row (previously parsed 3× inside the object literal).
    const _stdPack = num(row[COL.stdPack]);

    enriched.push({
      regionCode: row[COL.regionCode] || '',
      regionName: S(storeInfo.region || row[COL.regionName]),
      storeNumber: S(storeId),
      storeName: S(storeInfo.storeName || row[COL.storeName]),
      area: S(storeInfo.area),
      dept: S(row[COL.dept]),
      deptName: S(row[COL.deptName]),
      catName: S(catMap[(row[COL.deptName] || '').toString().trim().toUpperCase()]),
      subDept: S(row[COL.subDept]),
      subDeptName: S(row[COL.subDeptName]),
      cls: S(row[COL.cls]),
      clsName: S(row[COL.clsName]),
      subCls: S(row[COL.subCls]),
      subClsName: S(row[COL.subClsName]),
      brand: S(row[COL.brand]),
      skuCode: row[COL.skuCode] || '',
      skuDesc: row[COL.skuDesc] || '',
      skuStatus: S(row[COL.skuStatus]),
      onHand,
      onHandValue,
      avgCost,
      stdPack: _stdPack,
      // Pre-computed for sorting (numeric, null when "Per Piece"). Uses _stdPack
      // captured above to avoid parsing the column 3× per row.
      qtyCasesNum: (_stdPack > 0 && _stdPack !== onHand) ? (onHand / _stdPack) : null,
      ico: S(row[COL.ico]),
      merchGro: S((row[COL.merchGro] || '').toString().trim().toUpperCase()),
      poType: S(row[COL.poType]),   // column BK
      totalPO,
      poValue,
      trfValue,
      xdockValue: num(row[COL.xdockValue]),
      poOrderGR: num(row[COL.poOrderGR]),
      trfOrderGR: num(row[COL.trfOrderGR]),
      xdockGR: num(row[COL.xdockGR]),   // column X — XDock Alloc GR (units)
      currentWkSales,
      p8ave,
      wkAveNet,
      wtsNet: wtsNet === 0 && onHand > 0 && p8ave === 0 ? 999 : wtsNet,
      wtsGross: num(row[COL.wtsGross]),
      wtsAfterDeliv: num(row[COL.wtsAfterDeliv]),
      // Per-SKU metrics for SKU Analysis tab
      skuWTS: p8ave > 0 ? onHand / p8ave : null,
      skuDaysCover,
      // Sales/Inv Ratio + Zone — computed once via _sir helper above (avoids
      // per-row IIFE allocation which was noticeably slow on 100k+ rows).
      salesInvRatio: _sir,
      salesInvZone: _sir == null ? '—'
        : _sir <= 0 ? 'Dead'
        : _sir < 6 ? 'Overstocked'
        : _sir < 10 ? 'Watch'
        : _sir < 15.6 ? 'Healthy'
        : 'Excellent',
      supplierCode: S(row[COL.supplierCode]),
      supplierName: S(row[COL.supplierName]),
      delivMode: row[COL.delivMode] || '',
      dateLastSold,
      dateLastReceived,
      dateLastOrdered,
      lastTransferIn,
      lastTransferOut,
      daysNoSales,
      lostSalesPerWeek,
      isCritical,
      isOverstock,
      isDeadStock,
      isAging,
      isBlackInventory,
      isNegativeStock,
      isNegativePromo,
      isZeroStock,
      isOutOfStock,
      status,
      merchGroP: _merchP
    });
  }
  console.log('[Filter] STS Number filter: ' + enriched.length + ' rows kept, ' + skippedNoSTS + ' rows skipped (no STS Number)');

  // ── ABC ANALYSIS (per store) ─────────────────────────────────────────────
  // ADS (Average Daily Sales value) = (avgCost × wkAveNet) / 7  = aveWklySales / 7
  // Rank SKUs within EACH store by ADS descending, then classify by cumulative %:
  //   A = first 80% of total ADS (top contributors)
  //   B = next 15% (80% → 95%)
  //   C = remaining, plus any SKU with ADS == 0 or store with total ADS == 0
  const _abcByStore = {};
  for (const r of enriched) {
    r.ads = (r.wkAveNet > 0 && r.avgCost > 0) ? (r.wkAveNet * r.avgCost / 7) : 0;
    const key = r.storeNumber || '';
    if (!_abcByStore[key]) _abcByStore[key] = [];
    _abcByStore[key].push(r);
  }
  let _cA = 0, _cB = 0, _cC = 0;
  for (const storeKey in _abcByStore) {
    const rows = _abcByStore[storeKey];
    const totalADS = rows.reduce((s, r) => s + r.ads, 0);
    if (totalADS <= 0) {
      for (const r of rows) { r.abc = 'C'; _cC++; }
      continue;
    }
    rows.sort((a, b) => b.ads - a.ads);
    let cumulative = 0;
    for (const r of rows) {
      if (r.ads <= 0) { r.abc = 'C'; _cC++; continue; }
      cumulative += r.ads;
      const pct = (cumulative / totalADS) * 100;
      if (pct <= 80)      { r.abc = 'A'; _cA++; }
      else if (pct <= 95) { r.abc = 'B'; _cB++; }
      else                { r.abc = 'C'; _cC++; }
    }
  }
  console.log('[ABC] Per-store classification — A: ' + _cA + ', B: ' + _cB + ', C: ' + _cC);

  // ── KPIs ──────────────────────────────────────────────────────────────────
  const totalOnHandValue = enriched.reduce((s, r) => s + r.onHandValue, 0);
  const totalOnHand = enriched.reduce((s, r) => s + r.onHand, 0);
  const criticalCount = enriched.filter(r => r.isCritical).length;
  const overstockCount = enriched.filter(r => r.isOverstock).length;
  const deadStockCount = enriched.filter(r => r.isDeadStock).length;
  const agingCount = enriched.filter(r => r.isAging).length;
  const blackInventoryCount = enriched.filter(r => r.isBlackInventory).length;
  const negativeSkuCount = enriched.filter(r => r.isNegativeStock).length;
  const negativePromoCount = enriched.filter(r => r.isNegativePromo).length;
  const outOfStockCount = enriched.filter(r => r.isOutOfStock).length;
  // Value totals per category
  const overstockValue = enriched.filter(r => r.isOverstock).reduce((s, r) => s + r.onHandValue, 0);
  const agingValue = enriched.filter(r => r.isAging).reduce((s, r) => s + r.onHandValue, 0);
  const blackInventoryValue = enriched.filter(r => r.isBlackInventory).reduce((s, r) => s + r.onHandValue, 0);
  const deadStockValue = enriched.filter(r => r.isDeadStock).reduce((s, r) => s + r.onHandValue, 0);
  const negativeSkuValue = enriched.filter(r => r.isNegativeStock).reduce((s, r) => s + r.onHandValue, 0);
  const negativePromoValue = enriched.filter(r => r.isNegativePromo).reduce((s, r) => s + r.onHandValue, 0);
  const negativeSkuQty = enriched.filter(r => r.isNegativeStock).reduce((s, r) => s + r.onHand, 0);
  const negativePromoQty = enriched.filter(r => r.isNegativePromo).reduce((s, r) => s + r.onHand, 0);
  const totalLostSalesPerWeek = enriched.reduce((s, r) => s + r.lostSalesPerWeek, 0);
  const activeStores = new Set(enriched.map(r => r.storeNumber)).size;
  const activeSuppliers = new Set(enriched.map(r => r.supplierCode).filter(Boolean)).size;
  const totalPOValue = enriched.reduce((s, r) => s + r.poValue, 0);
  const totalTRFValue = enriched.reduce((s, r) => s + r.trfValue, 0);
  // Value-weighted Days Cover / Weeks-to-Sell (same formula used by Store & Supplier rollups)
  //   daysCover = (totalValue × 7) / Σ(wkAveNet × avgCost)
  //   avgWts    = daysCover / 7
  const totalWklSalesValue = enriched.reduce((s, r) => s + (r.wkAveNet * r.avgCost), 0);
  const daysCover = totalWklSalesValue > 0 ? (totalOnHandValue * 7) / totalWklSalesValue : 0;
  const avgWts = daysCover > 0 ? daysCover / 7 : 0;

  const kpis = {
    totalOnHandValue,
    totalOnHand,
    criticalCount,
    overstockCount,
    overstockValue,
    deadStockCount,
    deadStockValue,
    agingCount,
    agingValue,
    blackInventoryCount,
    blackInventoryValue,
    negativeSkuCount,
    negativePromoCount,
    negativeSkuValue,
    negativePromoValue,
    negativeSkuQty,
    negativePromoQty,
    outOfStockCount,
    totalLostSalesPerWeek,
    activeStores,
    activeSuppliers,
    totalPOValue,
    totalTRFValue,
    avgWts,
    daysCover,
    totalSKUs: enriched.length
  };

  // Derived per-category lists (criticalItems, overstockItems, agingItems, blackInventoryItems,
  // negativeSkuItems, deadStockItems, outOfStockItems, storeAnalysis, supplierAnalysis) removed
  // — computed on demand from cache.rows in each /api endpoint (Option-1 RAM cleanup).

  // ── FILTER METADATA ───────────────────────────────────────────────────────
  const uniq = (arr) => [...new Set(arr.filter(Boolean))].sort();
  const filterMeta = {
    regions: uniq(enriched.map(r => r.regionName)),
    areas: uniq(enriched.map(r => r.area)),
    stores: [...new Set(enriched.map(r => r.storeNumber))].sort((a, b) => a - b)
      .map(id => {
        const r = enriched.find(x => x.storeNumber === id);
        return { id, name: r ? r.storeName : id, area: r ? r.area : '' };
      }),
    depts: uniq(enriched.map(r => r.deptName)).filter(d => d.length > 0),
    subDepts: uniq(enriched.map(r => r.subDeptName)).filter(d => d.length > 0),
    classes: uniq(enriched.map(r => r.clsName)).filter(d => d.length > 0),
    suppliers: uniq(enriched.map(r => r.supplierName)).filter(d => d.length > 0),
    brands: uniq(enriched.map(r => r.brand)).filter(d => d.length > 0),
    skuStatuses: uniq(enriched.map(r => r.skuStatus)),
    categories: uniq(enriched.map(r => r.catName)).filter(d => d.length > 0),
    poTypes: uniq(enriched.map(r => r.poType)).filter(d => d.length > 0)
  };

  return { kpis, filterMeta, rows: enriched };
}

// Retry a network operation on transient errors (premature close, ECONNRESET, ETIMEDOUT, 5xx).
async function retryNet(label, fn, maxAttempts = 3) {
  let attempt = 0;
  let lastErr;
  while (attempt < maxAttempts) {
    attempt++;
    try {
      return await fn();
    } catch (e) {
      lastErr = e;
      const msg = (e && e.message) || '';
      const code = (e && e.code) || '';
      const status = e && e.response && e.response.status;
      const transient = /premature close|ECONNRESET|ETIMEDOUT|EAI_AGAIN|ENETUNREACH|socket hang up|network|EPIPE/i.test(msg)
        || /ECONNRESET|ETIMEDOUT|EAI_AGAIN|ENETUNREACH|EPIPE/i.test(code)
        || (status && status >= 500 && status < 600);
      if (!transient || attempt >= maxAttempts) throw e;
      const wait = 1000 * Math.pow(2, attempt - 1); // 1s, 2s, 4s
      console.warn(`[Cache] ${label} failed (attempt ${attempt}/${maxAttempts}): ${msg}. Retrying in ${wait}ms...`);
      await new Promise(r => setTimeout(r, wait));
    }
  }
  throw lastErr;
}

// ─── FAST USER LOAD ───────────────────────────────────────────────────────────
// Users used to load only after the full InvData.csv download, so after every
// Railway restart/wake every login got 503 "User data not loaded yet" until that
// finished. This fetches just ListOfStores.xlsx first so sign-in works within seconds.
let usersLoading = null;
function loadUsersEarly() {
  if (usersLoading) return usersLoading;
  usersLoading = (async () => {
    try {
      if (!GOOGLE_CLIENT_EMAIL || !GOOGLE_PRIVATE_KEY || !GDRIVE_FOLDER_ID) return;
      const t0 = Date.now();
      const drive = await getDriveClient();
      const f = await retryNet('findFile(' + STORES_FILE_NAME + ')', () => findFile(drive, STORES_FILE_NAME));
      if (!f) { console.warn('[Users] early load: stores file not found'); return; }
      const buf = await retryNet('download(' + STORES_FILE_NAME + ')', () => downloadFileBuffer(drive, f.id));
      const users = parseUsersXLSX(buf);
      if (Object.keys(users).length > 0 && Object.keys(cache.users).length === 0) {
        cache.users = users;
        console.log('[Users] early load ready in ' + (Date.now() - t0) + 'ms — sign-in available before inventory finishes');
      }
    } catch (e) {
      console.warn('[Users] early load failed:', e.message);
    } finally {
      usersLoading = null;
    }
  })();
  return usersLoading;
}

// ─── MAIN REFRESH FUNCTION ────────────────────────────────────────────────────
async function refreshData(force = false) {
  if (cache.refreshing) {
    console.log('[Cache] Refresh already in progress, skipping.');
    return;
  }
  cache.refreshing = true;
  console.log(`[Cache] Starting refresh at ${new Date().toISOString()}`);

  try {
    if (!GOOGLE_CLIENT_EMAIL || !GOOGLE_PRIVATE_KEY || !GDRIVE_FOLDER_ID) {
      throw new Error('Missing Google Drive credentials in environment variables.');
    }

    const drive = await getDriveClient();

    // Find InvData.csv
    const invFile = await retryNet('findFile(' + INV_FILE_NAME + ')', () => findFile(drive, INV_FILE_NAME));
    if (!invFile) throw new Error(`${INV_FILE_NAME} not found in folder.`);

    const modifiedTime = invFile.modifiedTime;
    const fileSize = invFile.size;

    if (!force && cache.ready &&
        cache.lastModifiedTime === modifiedTime &&
        cache.lastFileSize === fileSize) {
      console.log('[Cache] File unchanged, skipping reprocess.');
      cache.refreshing = false;
      return;
    }

    console.log(`[Cache] Downloading ${INV_FILE_NAME} (${Math.round(fileSize / 1024 / 1024)}MB)...`);
    const invBuffer = await retryNet('download(' + INV_FILE_NAME + ')', () => downloadFileBuffer(drive, invFile.id));

    const hash = crypto.createHash('md5').update(invBuffer).digest('hex');
    if (!force && cache.ready && cache.lastFileHash === hash) {
      console.log('[Cache] File hash unchanged, skipping reprocess.');
      cache.lastModifiedTime = modifiedTime;
      cache.refreshing = false;
      return;
    }

    // Find and parse ListOfStores.xlsx
    let storeMap = {};
    let usersMap = {};
    let catMap = {};
    let upcMap = {};
    let top300 = [];
    try {
      console.log('[Cache] Looking for ' + STORES_FILE_NAME + ' in folder ' + GDRIVE_FOLDER_ID);
      const storesFile = await retryNet('findFile(' + STORES_FILE_NAME + ')', () => findFile(drive, STORES_FILE_NAME));
      if (storesFile) {
        console.log('[Cache] Found stores file ID: ' + storesFile.id + ', downloading...');
        const storesBuffer = await retryNet('download(' + STORES_FILE_NAME + ')', () => downloadFileBuffer(drive, storesFile.id));
        storeMap = parseStoresXLSX(storesBuffer);
        usersMap = parseUsersXLSX(storesBuffer);
        catMap = parseCatCodeXLSX(storesBuffer);
        upcMap = parseUPCXLSX(storesBuffer);
        top300 = parseTop300XLSX(storesBuffer);
        console.log(`[Cache] Loaded ${Object.keys(storeMap).length} stores, ${Object.keys(usersMap).length} users, ${Object.keys(catMap).length} categories, ${Object.keys(upcMap).length} UPCs, ${top300.length} Top300 entries.`);
      } else {
        console.warn('[Cache] STORES FILE NOT FOUND! Searched name: "' + STORES_FILE_NAME + '" in folder: ' + GDRIVE_FOLDER_ID);
        // List all files in folder for debugging
        const allFiles = await driveList(
          `'${GDRIVE_FOLDER_ID}' in parents and trashed=false`,
          'files(id,name,mimeType)',
          20
        );
        console.warn('[Cache] Files in folder:');
        (allFiles.files || []).forEach(f => console.warn('  - "' + f.name + '" (type: ' + f.mimeType + ')'));
      }
    } catch (e) {
      console.warn('[Cache] Could not load stores file:', e.message);
    }

    console.log('[Cache] Parsing CSV...');
    const rawRows = await parseCSV(invBuffer);
    console.log(`[Cache] Parsed ${rawRows.length} rows.`);

    console.log('[Cache] Building analytics...');
    const analytics = await buildAnalytics(rawRows, storeMap, catMap);
    if (!analytics) throw new Error('Analytics build failed - no data.');

    // Atomic swap
    cache.rows = analytics.rows;
    cache.storeMap = storeMap;
    if (Object.keys(usersMap).length > 0) cache.users = usersMap;
    if (Object.keys(catMap).length > 0) cache.catMap = catMap;
    if (Object.keys(upcMap).length > 0) cache.upcMap = upcMap;
    if (top300.length > 0) cache.top300 = top300;
    // Build fast store_sku lookup index for Top 300 join (and any future cross-references)
    const storeSkuIndex = {};
    for (const r of analytics.rows) {
      const key = (r.storeNumber || '').toString().trim() + '_' + (r.skuCode || '').toString().trim();
      storeSkuIndex[key] = r;
    }
    cache.storeSkuIndex = storeSkuIndex;
    cache.kpis = analytics.kpis;
    // Derived per-category lists are computed on-demand from cache.rows
    // in each /api endpoint (see Option-1 RAM cleanup).
    cache.filterMeta = analytics.filterMeta;
    cache.lastFileHash = hash;
    cache.lastFileSize = fileSize;
    cache.lastModifiedTime = modifiedTime;
    cache.lastRefresh = new Date().toISOString();
    cache.ready = true;
    cache.error = null;

    console.log(`[Cache] Ready. ${analytics.rows.length} SKU rows loaded. Critical: ${analytics.kpis.criticalCount}, Overstock: ${analytics.kpis.overstockCount}`);

    // Load action plans in the background (don't block cache-ready signal)
    loadActionPlans().catch(e => console.warn('[ActionPlans] Background load failed:', e.message));

    // Load SOND HAM Inventory in the background — a missing or slow file must
    // not block the cache-ready signal (the "connecting to data source" screen
    // stays up while this promise is in flight).
    loadHamCache(drive).catch(e => console.warn('[HAM] Background load failed:', e.message));

    // Pre-build the AI snapshot now, while we're already off the request path.
    // Doing this per-request blocked the event loop for >60s on 213k rows, which
    // stopped even the timeout timers from firing.
    setImmediate(() => {
      try { warmAiContext(); }
      catch (e) { console.warn('[AI] warm failed:', e.message); }
    });
  } catch (err) {
    console.error('[Cache] Refresh error:', err.message);
    cache.error = err.message;
  } finally {
    cache.refreshing = false;
  }
}

// ─── BACKGROUND SCHEDULER ─────────────────────────────────────────────────────
// No background timers. Timers kept the container awake around the clock, and Railway
// bills for that; the team uses this occasionally, so data is refreshed on demand when
// a request arrives and the cache has gone stale. Set KEEP_AWAKE=1 to restore timers.
if (process.env.KEEP_AWAKE === '1') {
  cron.schedule(`*/${REFRESH_INTERVAL_MINUTES} * * * *`, () => refreshData(false));
  cron.schedule(`*/${SOND_REFRESH_MINUTES} * * * *`, () => loadSondData());
  console.log('[Cache] KEEP_AWAKE=1 — background refresh timers enabled');
} else {
  console.log('[Cache] on-demand refresh (no timers) — container may sleep when idle');
}

// Staleness check, run on API requests. Refreshes in the background and serves the
// existing data meanwhile, so only a genuinely cold start ever waits.
const ageMin = (iso) => iso ? (Date.now() - new Date(iso).getTime()) / 60000 : Infinity;
function touchData() {
  if (process.env.KEEP_AWAKE === '1') return;
  if (!cache.refreshing && ageMin(cache.lastRefresh) >= REFRESH_INTERVAL_MINUTES) {
    console.log('[Cache] stale on request — refreshing in background');
    refreshData(false);
  }
  if (!cache.sond.loading && ageMin(cache.sond.lastRefresh) >= SOND_REFRESH_MINUTES) {
    loadSondData();
  }
}
app.use((req, res, next) => {
  if (req.path.startsWith('/api/') && req.path !== '/api/version') touchData();
  next();
});

// ─── FILTER HELPER ────────────────────────────────────────────────────────────
function applyFilters(rows, filters = {}) {
  return rows.filter(r => {
    if (filters.region && r.regionName !== filters.region) return false;
    if (filters.area && r.area !== filters.area) return false;
    if (filters.store && r.storeNumber !== filters.store) return false;
    if (!catPass(filters, r.catName)) return false;
    if (filters.poType && r.poType !== filters.poType) return false;
    if (filters.dept && r.deptName !== filters.dept) return false;
    if (filters.subDept && r.subDeptName !== filters.subDept) return false;
    if (filters.cls && r.clsName !== filters.cls) return false;
    if (filters.supplier && r.supplierName !== filters.supplier) return false;
    if (filters.brand && r.brand !== filters.brand) return false;
    if (filters.skuStatus && r.skuStatus !== filters.skuStatus) return false;
    return true;
  });
}

// Category filter supports multiple categories (comma-separated) for the multi-select.
// Memoized by the category string so the hot row loop doesn't re-split per row.
let _catMemo = { key: null, set: null };
function catPass(filters, catName) {
  const c = filters.category;
  if (!c) return true;
  if (_catMemo.key !== c) _catMemo = { key: c, set: new Set(String(c).split(',').map(x => x.trim()).filter(Boolean)) };
  return _catMemo.set.size === 0 || _catMemo.set.has(catName);
}

// Resolve filters with session area-lock enforced. Non-admin users are forced to their area.
function resolveFilters(req) {
  const filters = { ...req.query };
  delete filters.token;
  const token = req.query.token || (req.headers['x-auth-token']) || '';
  const s = sessions[token];
  if (s && !s.isAdmin && s.area) {
    // Force area lock - override any area filter the client sent
    filters.area = s.area;
  }
  return filters;
}

// ─── API ROUTES ───────────────────────────────────────────────────────────────

// ─── SESSION / AUTH (Simple) ──────────────────────────────────────────────────
const sessions = {}; // token -> { username, level, area, created }

function makeToken() {
  return crypto.randomBytes(24).toString('hex');
}

app.post('/api/login', (req, res) => {
  const { username } = req.body || {};
  // Sheet passwords are trimmed on load; trim input too. Mobile keyboards/autofill
  // often append a trailing space, which caused random "Invalid password" failures.
  const password = ((req.body && req.body.password) || '').toString().trim();
  if (!username || !password) return res.status(400).json({ error: 'Username and password required' });
  if (Object.keys(cache.users).length === 0) {
    loadUsersEarly();   // kick a load if nothing is in flight
    return res.status(503).json({ error: 'Server is starting up. Retrying...', retry: true });
  }
  const user = cache.users[username.toString().toLowerCase().trim()];
  if (!user || user.password !== password) {
    return res.status(401).json({ error: 'Invalid username or password' });
  }
  const token = makeToken();
  const isAdmin = user.level === 'admin' || (user.area || '').toLowerCase() === 'all';
  const areaLabel = isAdmin ? 'All' : user.area;
  sessions[token] = {
    username: user.username,
    level: user.level,
    area: isAdmin ? '' : user.area,  // empty = all access
    isAdmin,
    created: Date.now(),
    lastActivity: Date.now()
  };
  // Log the login event (async, don't block response)
  logLoginEvent(user.username, areaLabel).then(result => {
    if (result && sessions[token]) {
      sessions[token].logRow = result.rowNum;
      sessions[token].loginTimeISO = result.loginTime;
    }
  });
  res.json({
    token,
    username: user.username,
    level: user.level,
    area: isAdmin ? '' : user.area,
    isAdmin,
    aiAllowed: AI_ALLOWED_USERS.includes((user.username || '').toLowerCase())
  });
});

app.post('/api/logout', (req, res) => {
  const token = (req.body && req.body.token) || '';
  const reason = (req.body && req.body.reason) || 'manual';
  const s = sessions[token];
  if (s) {
    if (s.logRow && s.loginTimeISO) {
      logLogoutEvent(s.logRow, s.loginTimeISO, reason);
    }
    delete sessions[token];
  }
  res.json({ ok: true });
});

// Heartbeat - client pings every minute to keep session alive
app.post('/api/heartbeat', (req, res) => {
  const token = (req.body && req.body.token) || '';
  const s = sessions[token];
  if (!s) return res.status(401).json({ error: 'Not logged in' });
  s.lastActivity = Date.now();
  res.json({ ok: true });
});

// Background task: check for inactive sessions every 60 seconds and auto-logout
const INACTIVITY_TIMEOUT_MS = 10 * 60 * 1000; // 10 minutes
setInterval(() => {
  const now = Date.now();
  for (const token of Object.keys(sessions)) {
    const s = sessions[token];
    const lastActive = s.lastActivity || s.created;
    if (now - lastActive > INACTIVITY_TIMEOUT_MS) {
      console.log('[Session] Auto-logout for inactive user: ' + s.username);
      if (s.logRow && s.loginTimeISO) {
        logLogoutEvent(s.logRow, s.loginTimeISO, 'auto-timeout');
      }
      delete sessions[token];
    }
  }
}, 60 * 1000);

app.get('/api/me', (req, res) => {
  const token = req.query.token || '';
  const s = sessions[token];
  if (!s) return res.status(401).json({ error: 'Not logged in' });
  res.json({ username: s.username, level: s.level, area: s.area, isAdmin: s.isAdmin, aiAllowed: AI_ALLOWED_USERS.includes((s.username || '').toLowerCase()) });
});

// UPC barcode lookup — returns the matching SKU & description
app.get('/api/upc-lookup', (req, res) => {
  const upc = (req.query.upc || '').toString().trim();
  if (!upc) return res.status(400).json({ error: 'UPC required' });
  if (!cache.upcMap || Object.keys(cache.upcMap).length === 0) {
    return res.status(503).json({ error: 'UPC database not loaded yet' });
  }
  const entry = cache.upcMap[upc];
  if (!entry) return res.status(404).json({ error: 'UPC not found', upc });
  res.json({ upc, sku: entry.sku, desc: entry.desc });
});

// Activity logs — admin only
function requireAdmin(req, res) {
  const token = req.query.token || (req.body && req.body.token) || '';
  const s = sessions[token];
  if (!s || !s.isAdmin) { res.status(403).json({ error: 'Admin access required' }); return null; }
  return s;
}

app.get('/api/logs', async (req, res) => {
  if (!requireAdmin(req, res)) return;
  const logs = await readLogs();
  // Most recent first
  logs.reverse();
  res.json(logs);
});

app.post('/api/logs/clear', async (req, res) => {
  if (!requireAdmin(req, res)) return;
  const ok = await clearLogs();
  res.json({ ok });
});

// Activity Log XLSX export (admin only)
app.get('/api/export-logs-xlsx', async (req, res) => {
  if (!requireAdmin(req, res)) return;
  const logs = await readLogs();
  logs.reverse();
  const data = logs.map(r => ({
    user: r.user,
    loginTime: r.loginTime,
    logoutTime: r.logoutTime,
    duration: r.duration,
    area: r.area
  }));
  const columns = [
    { header: 'User', key: 'user' },
    { header: 'Login Time', key: 'loginTime' },
    { header: 'Logout Time', key: 'logoutTime' },
    { header: 'Duration', key: 'duration' },
    { header: 'Area', key: 'area' }
  ];
  if (data.length === 0) return res.status(204).send('No logs');
  const filename = `Activity_Logs_${new Date().toISOString().split('T')[0]}.xlsx`;
  await writeStyledWorkbook(res, {
    sheetName: 'Activity Logs',
    title: 'Activity Logs — CAMANAVA Inventory Dashboard',
    columns, rows: data, filename
  });
});

app.get('/api/status', (req, res) => {
  res.json({
    ready: cache.ready,
    refreshing: cache.refreshing,
    lastRefresh: cache.lastRefresh,
    lastDataModified: cache.lastModifiedTime,   // Google Drive's own file-modified time
    error: cache.error,
    totalRows: cache.rows.length
  });
});

app.get('/api/kpis', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  if (Object.keys(filters).length === 0) return res.json(cache.kpis);
  const filtered = applyFilters(cache.rows, filters);
  const totalOnHandValue = filtered.reduce((s, r) => s + r.onHandValue, 0);
  const totalOnHand = filtered.reduce((s, r) => s + r.onHand, 0);
  const criticalCount = filtered.filter(r => r.isCritical).length;
  const overstockCount = filtered.filter(r => r.isOverstock).length;
  const deadStockCount = filtered.filter(r => r.isDeadStock).length;
  const agingCount = filtered.filter(r => r.isAging).length;
  const blackInventoryCount = filtered.filter(r => r.isBlackInventory).length;
  const outOfStockCount = filtered.filter(r => r.isOutOfStock).length;
  const overstockValue = filtered.filter(r => r.isOverstock).reduce((s, r) => s + r.onHandValue, 0);
  const agingValue = filtered.filter(r => r.isAging).reduce((s, r) => s + r.onHandValue, 0);
  const blackInventoryValue = filtered.filter(r => r.isBlackInventory).reduce((s, r) => s + r.onHandValue, 0);
  const deadStockValue = filtered.filter(r => r.isDeadStock).reduce((s, r) => s + r.onHandValue, 0);
  const negativeSkuCount = filtered.filter(r => r.isNegativeStock).length;
  const negativePromoCount = filtered.filter(r => r.isNegativePromo).length;
  const negativeSkuValue = filtered.filter(r => r.isNegativeStock).reduce((s, r) => s + r.onHandValue, 0);
  const negativePromoValue = filtered.filter(r => r.isNegativePromo).reduce((s, r) => s + r.onHandValue, 0);
  const negativeSkuQty = filtered.filter(r => r.isNegativeStock).reduce((s, r) => s + r.onHand, 0);
  const negativePromoQty = filtered.filter(r => r.isNegativePromo).reduce((s, r) => s + r.onHand, 0);
  const totalLostSalesPerWeek = filtered.reduce((s, r) => s + r.lostSalesPerWeek, 0);
  // Value-weighted: daysCover = (totalValue × 7) / Σ(wkAveNet × avgCost); avgWts = daysCover / 7
  const totalWklSalesValue = filtered.reduce((s, r) => s + (r.wkAveNet * r.avgCost), 0);
  const daysCover = totalWklSalesValue > 0 ? (totalOnHandValue * 7) / totalWklSalesValue : 0;
  const avgWts = daysCover > 0 ? daysCover / 7 : 0;
  res.json({
    totalOnHandValue, totalOnHand, criticalCount, overstockCount, deadStockCount,
    agingCount, blackInventoryCount,
    overstockValue, agingValue, blackInventoryValue, deadStockValue,
    negativeSkuCount, negativePromoCount,
    negativeSkuValue, negativePromoValue,
    negativeSkuQty, negativePromoQty,
    outOfStockCount, totalLostSalesPerWeek,
    activeStores: new Set(filtered.map(r => r.storeNumber)).size,
    activeSuppliers: new Set(filtered.map(r => r.supplierCode).filter(Boolean)).size,
    totalPOValue: filtered.reduce((s, r) => s + r.poValue, 0),
    totalTRFValue: filtered.reduce((s, r) => s + r.trfValue, 0),
    avgWts,
    daysCover,
    totalSKUs: filtered.length
  });
});

app.get('/api/filters', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  // Determine area scope: locked area for non-admin, or area query param
  const token = req.query.token || '';
  const s = sessions[token];
  let area = req.query.area || '';
  if (s && !s.isAdmin && s.area) area = s.area; // force locked area

  if (!area) return res.json(cache.filterMeta);

  // Return stores filtered to the selected area
  const storesInArea = cache.filterMeta.stores.filter(st => st.area === area);
  res.json({ ...cache.filterMeta, stores: storesInArea });
});

app.get('/api/critical', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isCritical)
    .sort((a, b) => a.wtsNet - b.wtsNet)
    .map(r => ({
      ...standardItemRow(r),
      wtsNet: r.wtsNet,
      currentWkSales: r.currentWkSales,
      totalPO: r.totalPO,
      action: r.totalPO > 0 ? 'PO Incoming' : r.p8ave > 0 ? 'URGENT: Place PO' : 'Review'
    }));
  res.json(filtered);
});

app.get('/api/overstock', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isOverstock)
    .sort((a, b) => b.wtsNet - a.wtsNet)
    .map(r => ({
      ...standardItemRow(r),
      wtsNet: r.wtsNet === 999 ? 'Dead Stock' : r.wtsNet.toFixed(1),
      action: r.wtsNet > 26 ? 'Consider Markdown' : 'Monitor / Transfer'
    }));
  res.json(filtered);
});

app.get('/api/aging', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isAging)
    .sort((a, b) => (b.skuDaysCover || 0) - (a.skuDaysCover || 0))
    .map(r => ({
      ...standardItemRow(r),
      action: 'For Stop Booking'
    }));
  res.json(filtered);
});

app.get('/api/blackinventory', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isBlackInventory)
    .sort((a, b) => b.onHandValue - a.onHandValue)
    .map(r => ({
      ...standardItemRow(r),
      action: 'Investigate / Liquidate'
    }));
  res.json(filtered);
});

app.get('/api/negativeskus', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isNegativeStock)
    .sort((a, b) => a.onHand - b.onHand)
    .map(r => ({ ...standardItemRow(r), storeName: r.storeNumber + ' - ' + r.storeName }));
  res.json(filtered);
});

// Negative Promo SKU — items with onHand < 0 that are also Merch Group P
// (which would otherwise be hidden inside the "Promo Items" status).
app.get('/api/negativepromoskus', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isNegativePromo)
    .sort((a, b) => a.onHand - b.onHand)
    .map(r => ({ ...standardItemRow(r), storeName: r.storeNumber + ' - ' + r.storeName }));
  res.json(filtered);
});

// ─── RICE STOCK REVIEW ────────────────────────────────────────────────────────
// Filters rows to Sub-Department = "Rice" (case-insensitive, trimmed).
// Returns pre-computed KPIs, status breakdown, top-10 affected stores, and item detail.
function isRice(r) {
  return String(r.subDeptName || '').trim().toLowerCase() === 'rice';
}
// Build a fast SKU → first UPC lookup once, cached on first use per refresh cycle.
let _skuUpcCache = { hash: null, map: null };
function getSkuUpcMap() {
  const upcMap = cache.upcMap || {};
  const currentHash = Object.keys(upcMap).length + ':' + cache.lastRefresh;
  if (_skuUpcCache.hash === currentHash && _skuUpcCache.map) return _skuUpcCache.map;
  const skuToUpc = {};
  for (const upc in upcMap) {
    const sku = (upcMap[upc] && upcMap[upc].sku) || '';
    if (sku && !skuToUpc[sku]) skuToUpc[sku] = upc;
  }
  _skuUpcCache = { hash: currentHash, map: skuToUpc };
  return skuToUpc;
}
// Classify incoming delivery based on available fields (PO / Transfer on order).
// Dataset lacks explicit Expected Delivery Date and PO Number — we detect this
// and mark date/PO fields as unavailable.
function classifyIncoming(r) {
  const poQty = Number(r.poOrderGR || 0);
  const trfQty = Number(r.trfOrderGR || 0);
  const totalIncoming = poQty + trfQty;
  if (totalIncoming > 0) return { status: 'Confirmed', qty: totalIncoming };
  return { status: 'No Incoming Delivery', qty: 0 };
}
// Simplified 3-tier priority (dataset has no Expected Date → no Overdue detection).
function classifyPriority(r, incoming) {
  const hasIncoming = incoming.qty > 0;
  if (r.isOutOfStock && !hasIncoming) return 1; // Immediate Action
  if (r.isCritical && !hasIncoming) return 2;   // Urgent Follow-Up
  if ((r.isOutOfStock || r.isCritical) && hasIncoming) return 3; // Monitor Delivery
  return 0; // Not affected
}
function recommendedAction(r, incoming, priority) {
  if (priority === 1) return 'Emergency replenishment / follow up supplier';
  if (priority === 2) return 'Follow up supplier / check nearby stores for transfer';
  if (priority === 3) return 'Monitor incoming delivery';
  if (r.isOverstock) return 'Review ordering level';
  return 'Monitor';
}

app.get('/api/rice-review', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const status = (req.query.status || '').toString().toLowerCase();

  // Pre-filter to Rice, then apply the shared filter helper.
  const riceRows = cache.rows.filter(isRice);
  let filtered = applyFilters(riceRows, filters);

  // Additional status filter (optional): oos | critical | overstock | normal | affected
  if (status === 'oos') filtered = filtered.filter(r => r.isOutOfStock);
  else if (status === 'critical') filtered = filtered.filter(r => r.isCritical);
  else if (status === 'overstock') filtered = filtered.filter(r => r.isOverstock);
  else if (status === 'affected') filtered = filtered.filter(r => r.isOutOfStock || r.isCritical);
  else if (status === 'normal') filtered = filtered.filter(r => !r.isOutOfStock && !r.isCritical && !r.isOverstock);

  const skuUpc = getSkuUpcMap();

  // ── KPIs ────────────────────────────────────────────────────────────────
  const totalItems = filtered.length;
  const oosCount = filtered.filter(r => r.isOutOfStock).length;
  const criticalCount = filtered.filter(r => r.isCritical).length;
  const affectedRows = filtered.filter(r => r.isOutOfStock || r.isCritical);
  const affectedStores = new Set(affectedRows.map(r => r.storeNumber)).size;
  const withIncoming = affectedRows.filter(r => classifyIncoming(r).qty > 0).length;
  const noIncoming = affectedRows.length - withIncoming;

  // ── STATUS BREAKDOWN (Chart 1) ──────────────────────────────────────────
  const statusBreakdown = [
    { label: 'Out of Stock', count: oosCount },
    { label: 'Critical', count: criticalCount },
    { label: 'Overstock', count: filtered.filter(r => r.isOverstock).length },
    { label: 'Normal', count: filtered.filter(r => !r.isOutOfStock && !r.isCritical && !r.isOverstock).length }
  ];

  // ── AFFECTED BY STORE (Chart 2, top 10) ─────────────────────────────────
  const storeAgg = {};
  for (const r of affectedRows) {
    const key = r.storeNumber + ' - ' + r.storeName;
    if (!storeAgg[key]) storeAgg[key] = { store: key, oos: 0, critical: 0 };
    if (r.isOutOfStock) storeAgg[key].oos++;
    if (r.isCritical) storeAgg[key].critical++;
  }
  const storesTop10 = Object.values(storeAgg)
    .sort((a, b) => (b.oos + b.critical) - (a.oos + a.critical))
    .slice(0, 10);

  // ── ITEMS (default: only affected, so table stays focused) ──────────────
  // If a status filter is applied we return that filtered set; otherwise
  // we default to affected items (spec: "primarily show Out-of-Stock and Critical").
  const itemsSource = status ? filtered : affectedRows;
  const items = itemsSource.map(r => {
    const incoming = classifyIncoming(r);
    const priority = classifyPriority(r, incoming);
    let stockStatus = 'Normal';
    if (r.isOutOfStock) stockStatus = 'OOS';
    else if (r.isCritical) stockStatus = 'Critical';
    else if (r.isOverstock) stockStatus = 'Overstock';
    return {
      priority,
      area: r.area,
      store: r.storeNumber + ' - ' + r.storeName,
      storeNumber: r.storeNumber,
      skuCode: r.skuCode,
      upc: skuUpc[r.skuCode] || '',
      skuDesc: r.skuDesc,
      supplier: r.supplierName,
      onHand: r.onHand,
      avgDailySales: r.p8ave > 0 ? +(r.p8ave / 7).toFixed(2) : 0,
      p8ave: r.p8ave,
      daysCover: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
      stockStatus,
      incomingStatus: incoming.status,
      incomingQty: incoming.qty,
      dateLastOrdered: formatDate(r.dateLastOrdered),
      action: recommendedAction(r, incoming, priority)
    };
  }).sort((a, b) => {
    // Default sort per spec: P1 → P2 → P3, then Avg Daily Sales desc, store, desc
    if (a.priority !== b.priority) {
      // Priority 0 goes last
      const ap = a.priority === 0 ? 99 : a.priority;
      const bp = b.priority === 0 ? 99 : b.priority;
      return ap - bp;
    }
    if (b.avgDailySales !== a.avgDailySales) return b.avgDailySales - a.avgDailySales;
    if (a.store !== b.store) return String(a.store).localeCompare(String(b.store));
    return String(a.skuDesc).localeCompare(String(b.skuDesc));
  });

  // ── ALERT MESSAGE (dynamic priority) ────────────────────────────────────
  let alert = '';
  if (oosCount === 0 && criticalCount === 0) {
    alert = 'No Rice items are currently Out of Stock or Critical. Stock levels are healthy.';
  } else {
    const parts = [];
    parts.push(oosCount + ' Rice ' + (oosCount === 1 ? 'item is' : 'items are') + ' Out of Stock');
    if (criticalCount > 0) parts.push(criticalCount + ' Critical');
    const combined = oosCount + criticalCount;
    if (noIncoming > 0) {
      alert = 'Immediate Action Required: ' + combined + ' Rice items are Out of Stock or Critical, and ' + noIncoming + ' have no recorded incoming delivery.';
    } else {
      alert = combined + ' Rice items are Out of Stock or Critical. All have incoming delivery recorded — monitor arrivals.';
    }
  }

  // Detect whether incoming-delivery info is available at all in this dataset
  const hasIncomingData = riceRows.some(r => Number(r.poOrderGR || 0) > 0 || Number(r.trfOrderGR || 0) > 0);

  res.json({
    kpis: { totalItems, oosCount, criticalCount, affectedStores, withIncoming, noIncoming },
    statusBreakdown,
    storesTop10,
    items,
    alert,
    dataAvailability: {
      hasIncomingQty: true,
      hasIncomingData,
      hasExpectedDate: false,
      hasPONumber: false,
      note: 'Expected Delivery Date and PO Number fields are not available in the current data source. Overdue detection is therefore unavailable.'
    }
  });
});

// Top 300 SKUs — joined with InvData via storeNumber + skuCode
app.get('/api/top300skus', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const top300 = cache.top300 || [];
  const idx = cache.storeSkuIndex || {};

  // Enforce area lock at the top300 level (since filters.area might be locked)
  const out = [];
  for (const t of top300) {
    // Apply area filter against the top300 entry's own area
    if (filters.area && t.area !== filters.area) continue;
    if (filters.store && t.storeNumber !== filters.store) continue;
    const key = (t.storeNumber || '').trim() + '_' + (t.sku || '').trim();
    const inv = idx[key];
    // Apply remaining filters against the joined InvData row
    if (filters.category && (!inv || !catPass(filters, inv.catName))) continue;
    if (filters.dept && (!inv || inv.deptName !== filters.dept)) continue;
    if (filters.subDept && (!inv || inv.subDeptName !== filters.subDept)) continue;
    if (filters.cls && (!inv || inv.clsName !== filters.cls)) continue;
    if (filters.supplier && (!inv || inv.supplierName !== filters.supplier)) continue;

    // Compute status — use unified status ladder from enriched row
    const status = inv ? statusLabel(inv.status) : 'Not Found';

    out.push({
      area: t.area,
      storeName: t.storeName ? (t.storeNumber + ' - ' + t.storeName) : (inv ? `${inv.storeNumber} - ${inv.storeName}` : t.storeNumber),
      rank: t.rank,
      sku: t.sku,
      itemDescription: t.desc || (inv ? inv.skuDesc : ''),
      supplier: inv ? inv.supplierName : '',
      onHand: inv ? inv.onHand : null,
      qtyCases: inv ? (inv.stdPack > 0 && inv.stdPack === inv.onHand ? 'Per Piece' : (inv.stdPack > 0 && inv.onHand !== 0 ? +(inv.onHand / inv.stdPack).toFixed(2) : 'Per Piece')) : null,
      // Ave Weekly Sales = wkAveNet × avgCost (weekly sales value in ₱)
      aveWklySales: inv ? +(inv.wkAveNet * inv.avgCost).toFixed(2) : null,
      invValue: inv ? inv.onHandValue : null,
      salesInvRatio: inv ? inv.salesInvRatio : null,
      salesInvZone: inv ? inv.salesInvZone : '—',
      p8ave: inv ? inv.p8ave : null,
      daysCover: inv ? inv.skuDaysCover : null,
      status,
      incomingPO: inv ? inv.poOrderGR : null,
      trfOnOrder: inv ? inv.trfOrderGR : null,
      abc: inv ? (inv.abc || 'C') : 'C',
      ads: inv && inv.ads != null ? +inv.ads.toFixed(2) : 0,
      lostSalesPerWeek: inv ? inv.lostSalesPerWeek : null,
      ico: inv ? inv.ico : '',
      dateLastSold: inv ? formatDate(inv.dateLastSold) : '',
      dateLastReceived: inv ? formatDate(inv.dateLastReceived) : '',
      lastTransferIn: inv ? formatDate(inv.lastTransferIn) : '',
      lastTransferOut: inv ? formatDate(inv.lastTransferOut) : ''
    });
  }
  res.json(out);
});

// SOND HAM Inventory — joins CMNV_HAM_Inventory.xlsx (store, sku, desc) to
// the enriched InvData index. Mirrors /api/top300skus; no rank column.
app.get('/api/ham-skus', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const ham = cache.ham || [];
  const idx = cache.storeSkuIndex || {};
  const storeMap = cache.storeMap || {};
  const out = [];
  for (const t of ham) {
    const key = (t.storeNumber || '').trim() + '_' + (t.sku || '').trim();
    const inv = idx[key];
    const storeMeta = storeMap[t.storeNumber] || {};
    const area = inv ? inv.area : (storeMeta.area || '');
    if (filters.area && area !== filters.area) continue;
    if (filters.store && t.storeNumber !== filters.store) continue;
    if (filters.category && (!inv || !catPass(filters, inv.catName))) continue;
    if (filters.dept && (!inv || inv.deptName !== filters.dept)) continue;
    if (filters.subDept && (!inv || inv.subDeptName !== filters.subDept)) continue;
    if (filters.cls && (!inv || inv.clsName !== filters.cls)) continue;
    if (filters.supplier && (!inv || inv.supplierName !== filters.supplier)) continue;
    const status = inv ? statusLabel(inv.status) : 'Not Found';
    out.push({
      area,
      storeName: t.storeName ? (t.storeNumber + ' - ' + t.storeName) : (inv ? `${inv.storeNumber} - ${inv.storeName}` : t.storeNumber),
      sku: t.sku,
      itemDescription: t.desc || (inv ? inv.skuDesc : ''),
      supplier: inv ? inv.supplierName : '',
      onHand: inv ? inv.onHand : null,
      qtyCases: inv ? (inv.stdPack > 0 && inv.stdPack === inv.onHand ? 'Per Piece' : (inv.stdPack > 0 && inv.onHand !== 0 ? +(inv.onHand / inv.stdPack).toFixed(2) : 'Per Piece')) : null,
      aveWklySales: inv ? +(inv.wkAveNet * inv.avgCost).toFixed(2) : null,
      invValue: inv ? inv.onHandValue : null,
      salesInvRatio: inv ? inv.salesInvRatio : null,
      salesInvZone: inv ? inv.salesInvZone : '—',
      p8ave: inv ? inv.p8ave : null,
      daysCover: inv ? inv.skuDaysCover : null,
      status,
      incomingPO: inv ? inv.poOrderGR : null,
      trfOnOrder: inv ? inv.trfOrderGR : null,
      abc: inv ? (inv.abc || 'C') : 'C',
      ads: inv && inv.ads != null ? +inv.ads.toFixed(2) : 0,
      lostSalesPerWeek: inv ? inv.lostSalesPerWeek : null,
      ico: inv ? inv.ico : '',
      dateLastSold: inv ? formatDate(inv.dateLastSold) : '',
      dateLastReceived: inv ? formatDate(inv.dateLastReceived) : '',
      lastTransferIn: inv ? formatDate(inv.lastTransferIn) : '',
      lastTransferOut: inv ? formatDate(inv.lastTransferOut) : ''
    });
  }
  res.json(out);
});

// SOND HAM Inventory — styled XLSX export with Items + two summary sheets.
// Dark-green header to match Supplier/Store Risk theme, autofilter on every sheet,
// honors on-screen sort via `order=storeNumber|sku,…`.
app.get('/api/ham/export-xlsx', async (req, res) => {
  if (!cache.ready) return res.status(503).send('Cache not ready');
  try {
    const filters = resolveFilters(req);
    const ham = cache.ham || [];
    const idx = cache.storeSkuIndex || {};
    const storeMap = cache.storeMap || {};

    // Build the detail rows (same join as /api/ham-skus)
    const rows = [];
    for (const t of ham) {
      const key = (t.storeNumber || '').trim() + '_' + (t.sku || '').trim();
      const inv = idx[key];
      const storeMeta = storeMap[t.storeNumber] || {};
      const area = inv ? inv.area : (storeMeta.area || '');
      if (filters.area && area !== filters.area) continue;
      if (filters.store && t.storeNumber !== filters.store) continue;
      if (filters.category && (!inv || !catPass(filters, inv.catName))) continue;
      if (filters.dept && (!inv || inv.deptName !== filters.dept)) continue;
      if (filters.supplier && (!inv || inv.supplierName !== filters.supplier)) continue;
      rows.push({
        storeNumber: t.storeNumber, area,
        storeName: t.storeName || (inv ? inv.storeName : ''),
        sku: t.sku,
        desc: t.desc || (inv ? inv.skuDesc : ''),
        supplier: inv ? inv.supplierName : '',
        abc: inv ? (inv.abc || 'C') : 'C',
        onHand: inv ? inv.onHand : null,
        qtyCases: inv && inv.stdPack > 0 && inv.onHand > 0 ? +(inv.onHand / inv.stdPack).toFixed(2) : null,
        aveWklySales: inv ? +(inv.wkAveNet * inv.avgCost).toFixed(2) : null,
        invValue: inv ? Math.round(inv.onHandValue || 0) : null,
        salesInvRatio: inv && inv.salesInvRatio != null ? +(+inv.salesInvRatio).toFixed(4) : null,
        p8ave: inv ? inv.p8ave : null,
        daysCover: inv && inv.skuDaysCover != null ? Math.round(inv.skuDaysCover) : null,
        status: inv ? statusLabel(inv.status) : 'Not Found',
        incomingPO: inv ? (inv.poOrderGR || 0) : 0,
        lostSalesPerWeek: inv ? Math.round(inv.lostSalesPerWeek || 0) : 0,
        dateLastSold: inv ? formatDate(inv.dateLastSold) : '',
        dateLastReceived: inv ? formatDate(inv.dateLastReceived) : ''
      });
    }

    // Honor on-screen sort: order=storeNumber|sku,storeNumber|sku,...
    const orderParam = String(req.query.order || '').trim();
    if (orderParam) {
      const rank = new Map();
      orderParam.split(',').forEach((k, i) => rank.set(k, i));
      rows.sort((a, b) => {
        const ka = a.storeNumber + '|' + a.sku, kb = b.storeNumber + '|' + b.sku;
        const ra = rank.has(ka) ? rank.get(ka) : 1e9;
        const rb = rank.has(kb) ? rank.get(kb) : 1e9;
        return ra - rb;
      });
    }

    const DARK_GREEN = 'FF0D3321';
    const HEADER_FONT = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    const TITLE_FONT = { bold: true, color: { argb: 'FFFFFFFF' }, size: 15 };
    const thin = { style: 'thin', color: { argb: 'FFBDBDBD' } };
    const border = { top: thin, bottom: thin, left: thin, right: thin };
    const dcFill = d => d == null ? null : (d < 7 || d > 90 ? 'FFFFCDD2' : d < 15 || d > 60 ? 'FFFFF3C4' : 'FFC8E6C9');

    const wb = new ExcelJS.Workbook();
    wb.creator = 'CAMANAVA Inventory Dashboard';
    wb.created = new Date();

    const scopeLabel = filters.store ? (storeMap[filters.store] ? filters.store + ' - ' + (storeMap[filters.store].storeName || '') : filters.store)
                     : filters.area ? filters.area
                     : 'CAMANAVA (All Stores)';
    const todayStr = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });

    // Helper: paint a title + subtitle banner spanning n columns, headers in row 3
    const writeHeader = (ws, cols, title, subtitle) => {
      const n = cols.length;
      ws.mergeCells(1, 1, 1, n);
      const t = ws.getCell(1, 1);
      t.value = title; t.font = TITLE_FONT;
      t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      t.alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getRow(1).height = 30;
      ws.mergeCells(2, 1, 2, n);
      const s = ws.getCell(2, 1); s.value = subtitle;
      s.font = { italic: true, size: 10, color: { argb: 'FF37474F' } };
      s.alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getRow(2).height = 20;
      cols.forEach(([h, w], i) => {
        const c = ws.getCell(3, i + 1); c.value = h;
        c.font = HEADER_FONT;
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
        c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        c.border = border;
        ws.getColumn(i + 1).width = w;
      });
      ws.getRow(3).height = 24;
      ws.views = [{ state: 'frozen', ySplit: 3 }];
      ws.autoFilter = { from: { row: 3, column: 1 }, to: { row: 3, column: n } };
    };

    // ── Sheet 1: Items ──────────────────────────────────────────────────────
    const ws1 = wb.addWorksheet('Items');
    const itemCols = [
      ['Area', 14], ['Store #', 10], ['Store Name', 24], ['ABC', 6],
      ['SKU', 14], ['Item Description', 38], ['Supplier', 24],
      ['On Hand', 10], ['Qty in Cases', 12], ['Ave Wkly Sales', 14],
      ['Inv Value', 14], ['Sales/Inv Ratio', 13], ['P8 Ave/Week', 12],
      ['Days Cover', 11], ['Status', 14], ['Incoming PO', 12],
      ['Lost Sales/Wk', 13], ['Last Sold', 12], ['Last Received', 12]
    ];
    writeHeader(ws1, itemCols, 'SOND HAM Inventory — ' + scopeLabel,
      'As of ' + todayStr + '  |  ' + rows.length + ' SKU-store rows');
    let r = 4;
    rows.forEach(x => {
      const vals = [x.area, x.storeNumber, x.storeName, x.abc, x.sku, x.desc, x.supplier,
        x.onHand, x.qtyCases, x.aveWklySales, x.invValue, x.salesInvRatio, x.p8ave,
        x.daysCover, x.status, x.incomingPO, x.lostSalesPerWeek, x.dateLastSold, x.dateLastReceived];
      vals.forEach((v, i) => {
        const c = ws1.getCell(r, i + 1);
        c.value = v == null ? '—' : v;
        c.border = border;
        if ([7, 8, 15].includes(i)) c.numFmt = '#,##0';
        if ([9, 10].includes(i)) c.numFmt = '₱#,##0';
        if (i === 11 && typeof v === 'number') c.numFmt = '0.00%';
        if (i === 12) c.numFmt = '#,##0.0';
        if (i === 13 && typeof v === 'number') {
          const fill = dcFill(v);
          if (fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
          c.numFmt = '#,##0" d"';
        }
        if (i === 16 && typeof v === 'number') {
          c.numFmt = '₱#,##0';
          if (v > 0) c.font = { color: { argb: 'FFC62828' }, bold: true };
        }
      });
      r++;
    });

    // ── Sheet 2: Summary per Store ──────────────────────────────────────────
    const byStore = new Map();
    rows.forEach(x => {
      const k = x.storeNumber;
      if (!byStore.has(k)) byStore.set(k, {
        area: x.area, storeNumber: x.storeNumber, storeName: x.storeName,
        skus: 0, onHand: 0, invValue: 0, aveWklySales: 0, lostSales: 0, incomingPO: 0,
        oos: 0, critical: 0, overstock: 0, dead: 0, notFound: 0, healthy: 0
      });
      const g = byStore.get(k);
      g.skus++;
      g.onHand += Number(x.onHand) || 0;
      g.invValue += Number(x.invValue) || 0;
      g.aveWklySales += Number(x.aveWklySales) || 0;
      g.lostSales += Number(x.lostSalesPerWeek) || 0;
      g.incomingPO += Number(x.incomingPO) || 0;
      if (x.status === 'Out of Stock') g.oos++;
      else if (x.status === 'Critical') g.critical++;
      else if (x.status === 'Overstock') g.overstock++;
      else if (x.status === 'Dead Stock' || x.status === 'Deadstock') g.dead++;
      else if (x.status === 'Not Found') g.notFound++;
      else g.healthy++;
    });
    const ws2 = wb.addWorksheet('Summary per Store');
    const storeCols = [
      ['Area', 14], ['Store #', 10], ['Store Name', 28], ['SKUs', 8],
      ['On Hand', 12], ['Inv Value', 14], ['Ave Wkly Sales', 14],
      ['Incoming PO', 12], ['Lost Sales/Wk', 14],
      ['OOS', 7], ['Critical', 9], ['Overstock', 10], ['Dead', 7], ['Healthy', 9], ['Not Found', 10]
    ];
    writeHeader(ws2, storeCols, 'Summary per Store — SOND HAM Inventory',
      'As of ' + todayStr + '  |  ' + byStore.size + ' stores  |  Scope: ' + scopeLabel);
    r = 4;
    [...byStore.values()].sort((a, b) => b.invValue - a.invValue).forEach(g => {
      const vals = [g.area, g.storeNumber, g.storeName, g.skus, Math.round(g.onHand),
        Math.round(g.invValue), Math.round(g.aveWklySales), Math.round(g.incomingPO),
        Math.round(g.lostSales), g.oos, g.critical, g.overstock, g.dead, g.healthy, g.notFound];
      vals.forEach((v, i) => {
        const c = ws2.getCell(r, i + 1);
        c.value = v; c.border = border;
        if ([3, 4, 7, 9, 10, 11, 12, 13, 14].includes(i)) c.numFmt = '#,##0';
        if ([5, 6, 8].includes(i)) c.numFmt = '₱#,##0';
        if (i === 8 && v > 0) c.font = { color: { argb: 'FFC62828' }, bold: true };
      });
      r++;
    });

    // ── Sheet 3: Summary per Item (per SKU, totals across all stores in scope) ─
    const bySku = new Map();
    rows.forEach(x => {
      const k = x.sku;
      if (!bySku.has(k)) bySku.set(k, {
        sku: x.sku, desc: x.desc, supplier: x.supplier,
        stores: 0, onHand: 0, invValue: 0, aveWklySales: 0, lostSales: 0, incomingPO: 0,
        oos: 0, critical: 0, overstock: 0, dead: 0, notFound: 0, healthy: 0
      });
      const g = bySku.get(k);
      g.stores++;
      g.onHand += Number(x.onHand) || 0;
      g.invValue += Number(x.invValue) || 0;
      g.aveWklySales += Number(x.aveWklySales) || 0;
      g.lostSales += Number(x.lostSalesPerWeek) || 0;
      g.incomingPO += Number(x.incomingPO) || 0;
      if (x.status === 'Out of Stock') g.oos++;
      else if (x.status === 'Critical') g.critical++;
      else if (x.status === 'Overstock') g.overstock++;
      else if (x.status === 'Dead Stock' || x.status === 'Deadstock') g.dead++;
      else if (x.status === 'Not Found') g.notFound++;
      else g.healthy++;
    });
    const ws3 = wb.addWorksheet('Summary per Item');
    const skuCols = [
      ['SKU', 14], ['Item Description', 40], ['Supplier', 24], ['Stores', 8],
      ['On Hand', 12], ['Inv Value', 14], ['Ave Wkly Sales', 14],
      ['Incoming PO', 12], ['Lost Sales/Wk', 14],
      ['OOS', 7], ['Critical', 9], ['Overstock', 10], ['Dead', 7], ['Healthy', 9], ['Not Found', 10]
    ];
    writeHeader(ws3, skuCols, 'Summary per Item — SOND HAM Inventory',
      'As of ' + todayStr + '  |  ' + bySku.size + ' SKUs  |  Scope: ' + scopeLabel);
    r = 4;
    [...bySku.values()].sort((a, b) => b.invValue - a.invValue).forEach(g => {
      const vals = [g.sku, g.desc, g.supplier, g.stores, Math.round(g.onHand),
        Math.round(g.invValue), Math.round(g.aveWklySales), Math.round(g.incomingPO),
        Math.round(g.lostSales), g.oos, g.critical, g.overstock, g.dead, g.healthy, g.notFound];
      vals.forEach((v, i) => {
        const c = ws3.getCell(r, i + 1);
        c.value = v; c.border = border;
        if ([3, 4, 7, 9, 10, 11, 12, 13, 14].includes(i)) c.numFmt = '#,##0';
        if ([5, 6, 8].includes(i)) c.numFmt = '₱#,##0';
        if (i === 8 && v > 0) c.font = { color: { argb: 'FFC62828' }, bold: true };
      });
      r++;
    });

    const fname = 'SOND_HAM_Inventory_' + scopeLabel.replace(/[^A-Za-z0-9 _-]/g, '').replace(/\s+/g, '_') +
      '_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    await wb.xlsx.write(res); res.end();
  } catch (e) {
    console.error('[HAM export]', e.message);
    res.status(500).send('Export failed: ' + e.message);
  }
});

// Top 300 SKU Store Metrics — KPI per store ranked best to worst
// Score formula: (OOS% × 0.6) + (Critical% × 0.4). Lower is better.
app.get('/api/top300-store-metrics', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const top300 = cache.top300 || [];
  const idx = cache.storeSkuIndex || {};

  // Group by store
  const byStore = {};
  for (const t of top300) {
    if (filters.area && t.area !== filters.area) continue;
    if (filters.store && t.storeNumber !== filters.store) continue;
    const key = (t.storeNumber || '').trim() + '_' + (t.sku || '').trim();
    const inv = idx[key];
    if (filters.category && (!inv || !catPass(filters, inv.catName))) continue;
    if (filters.supplier && (!inv || inv.supplierName !== filters.supplier)) continue;

    const storeKey = t.storeNumber;
    if (!byStore[storeKey]) {
      byStore[storeKey] = {
        storeNumber: t.storeNumber,
        storeName: t.storeName || (inv ? inv.storeName : ''),
        area: t.area || (inv ? inv.area : ''),
        total: 0, oos: 0, critical: 0, overstock: 0, deadStock: 0, notFound: 0, healthy: 0
      };
    }
    const s = byStore[storeKey];
    s.total++;
    if (!inv) s.notFound++;
    else if (inv.isOutOfStock) s.oos++;
    else if (inv.isCritical) s.critical++;
    else if (inv.isDeadStock) s.deadStock++;
    else if (inv.isOverstock) s.overstock++;
    else s.healthy++;
  }

  // Calculate percentages and combined score (lower = better)
  const result = Object.values(byStore).map(s => {
    const oosPct = s.total > 0 ? (s.oos / s.total) * 100 : 0;
    const criticalPct = s.total > 0 ? (s.critical / s.total) * 100 : 0;
    const healthyPct = s.total > 0 ? (s.healthy / s.total) * 100 : 0;
    // Treat Not Found as missing data (not a stockout) — counts toward total but excluded from problem score
    const score = (oosPct * 0.6) + (criticalPct * 0.4);
    return { ...s, oosPct, criticalPct, healthyPct, score };
  });

  // Sort ascending (best stores first)
  result.sort((a, b) => a.score - b.score);
  result.forEach((r, i) => r.rank = i + 1);
  res.json(result);
});

app.get('/api/deadstock', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isDeadStock)
    .sort((a, b) => b.onHandValue - a.onHandValue)
    .map(r => ({
      ...standardItemRow(r),
      weeksToSell: r.p8ave > 0 ? r.onHand / r.p8ave : null,
      action: 'No Sales 8 Wks - Review/Markdown'
    }));
  res.json(filtered);
});

app.get('/api/outofstock', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const filtered = applyFilters(cache.rows, filters).filter(r => r.isOutOfStock)
    .sort((a, b) => b.lostSalesPerWeek - a.lostSalesPerWeek)
    .map(r => ({
      ...standardItemRow(r),
      stdPack: r.stdPack,
      invValue: r.onHandValue,
      status: 'OOS'
    }));
  res.json(filtered);
});

// SKU Analysis endpoint — server-side pagination/sorting/searching
// ABC Analysis summary for SKU Analysis tab — respects outer filters (area/store/dept)
// but ignores status/abc/search filters so the breakdown is always the full picture.
app.get('/api/skus-abc-summary', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const { status, abc, search, page, pageSize, sortBy, sortDir, token, ...filters } = req.query;
  const s = sessions[token || ''];
  if (s && !s.isAdmin && s.area) filters.area = s.area;
  const rows = applyFilters(cache.rows, filters);
  const agg = { A: { count: 0, value: 0 }, B: { count: 0, value: 0 }, C: { count: 0, value: 0 } };
  let totalCount = 0, totalValue = 0;
  // Per-store breakdown — same computation as the cards, grouped by store.
  // % is of THAT store's total valuation (ABC is ranked per store).
  const stores = {};
  for (const r of rows) {
    const cls = (r.abc || 'C').toUpperCase();
    const v = Number(r.onHandValue) || 0;
    if (agg[cls]) { agg[cls].count++; agg[cls].value += v; }
    totalCount++;
    totalValue += v;
    const k = r.storeNumber;
    if (!stores[k]) stores[k] = { area: r.area, storeNumber: r.storeNumber, storeName: r.storeName, count: 0, value: 0,
      A: { count: 0, value: 0 }, B: { count: 0, value: 0 }, C: { count: 0, value: 0 } };
    const g = stores[k];
    g.count++; g.value += v;
    if (g[cls]) { g[cls].count++; g[cls].value += v; }
  }
  const pct = (v) => totalValue > 0 ? +((v / totalValue) * 100).toFixed(2) : 0;
  const byStore = Object.values(stores).map(g => {
    const sp = (x) => g.value > 0 ? +((x / g.value) * 100).toFixed(2) : 0;
    ['A', 'B', 'C'].forEach(c => { g[c].pct = sp(g[c].value); });
    return g;
  }).sort((a, b) => b.value - a.value);
  res.json({
    A: { ...agg.A, pct: pct(agg.A.value) },
    B: { ...agg.B, pct: pct(agg.B.value) },
    C: { ...agg.C, pct: pct(agg.C.value) },
    total: { count: totalCount, value: totalValue },
    byStore
  });
});

// House-brand matchers — one place to tweak the criteria if the brand list expands.
// Pure Basics is identified by description / brand text; Monte Sierra by its supplier name.
const HOUSE_BRANDS = {
  purebasics:  { label: 'Pure Basics',  match: r =>
    ((r.brand || '') + ' ' + (r.skuDesc || '')).toUpperCase().includes('PURE BASIC') },
  montesierra: { label: 'Monte Sierra', match: r =>
    (r.supplierName || '').toUpperCase().includes('MONTE SIERRA IMPORTS OPC') }
};
function houseMatcher(key) {
  const h = HOUSE_BRANDS[String(key).toLowerCase()];
  return h ? h.match : () => true;
}

app.get('/api/skus', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const { page = '1', pageSize = '100', sortBy = '', sortDir = 'asc', search = '', status = '', abc = '', house = '', token, ...filters } = req.query;
  // Enforce area lock for non-admin users
  const s = sessions[token || ''];
  if (s && !s.isAdmin && s.area) filters.area = s.area;
  let rows = applyFilters(cache.rows, filters);
  // Focus Brand filter — Pure Basics (brand/desc text) and Monte Sierra (supplier)
  if (house) rows = rows.filter(houseMatcher(house));
  // Status filter
  // SKU Analysis status filter — matches internal status codes from buildAnalytics.
  // Legacy short codes (critical/oos/overstock/deadstock/normal) also supported
  // for backward compatibility with any older cached links.
  if (status) {
    const legacy = {
      critical: 'Critical', oos: 'OOS', overstock: 'Overstock',
      deadstock: 'P8NoSales', normal: null  // 'normal' → any non-problem status
    };
    if (legacy.hasOwnProperty(status)) {
      const target = legacy[status];
      if (target === null) {
        rows = rows.filter(r => ['Healthy','WellStocked','Undetermined'].includes(r.status));
      } else {
        rows = rows.filter(r => r.status === target);
      }
    } else {
      // Direct match on internal status code
      rows = rows.filter(r => r.status === status);
    }
  }

  // ABC filter (per-store classification computed at cache-build time)
  if (abc) {
    const target = abc.toString().toUpperCase();
    if (target === 'A' || target === 'B' || target === 'C') {
      rows = rows.filter(r => (r.abc || 'C') === target);
    }
  }

  // Search across SKU code + description + supplier + store name
  if (search) {
    const q = search.toLowerCase();
    rows = rows.filter(r =>
      (r.skuCode || '').toLowerCase().includes(q) ||
      (r.skuDesc || '').toLowerCase().includes(q) ||
      (r.supplierName || '').toLowerCase().includes(q) ||
      (r.storeName || '').toLowerCase().includes(q)
    );
  }

  // Sort
  if (sortBy) {
    // Map frontend sort keys to actual raw row fields where they differ
    // Map frontend sort keys to raw enriched-row fields where they differ
    const sortFieldMap = {
      invValue: 'onHandValue',
      weeksToSell: 'skuWTS',
      daysCover: 'skuDaysCover',
      aveWklySales: 'ads'   // aveWklySales = ADS × 7, so ads gives identical order
    };
    const field = sortFieldMap[sortBy] || sortBy;
    const dir = sortDir === 'desc' ? -1 : 1;
    rows = [...rows].sort((a, b) => {
      let av = a[field], bv = b[field];
      // Nulls always at bottom regardless of direction
      const aNull = (av == null || av === '');
      const bNull = (bv == null || bv === '');
      if (aNull && bNull) return 0;
      if (aNull) return 1;
      if (bNull) return -1;
      if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
      return String(av).localeCompare(String(bv)) * dir;
    });
  }

  const total = rows.length;
  const p = Math.max(1, parseInt(page));
  const ps = Math.min(500, Math.max(10, parseInt(pageSize)));
  const start = (p - 1) * ps;
  const pageRows = rows.slice(start, start + ps).map(r => {
    let qtyCases;
    if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
    else if (r.stdPack > 0 && r.onHand > 0) qtyCases = (r.onHand / r.stdPack).toFixed(2);
    else if (r.onHand === 0) qtyCases = '0';
    else qtyCases = 'Per Piece';
    return {
      storeNumber: r.storeNumber,
      storeName: r.storeName,
      area: r.area,
      skuCode: r.skuCode,
      skuDesc: r.skuDesc,
      supplierName: r.supplierName,
      onHand: r.onHand,
      qtyCases,
      qtyCasesNum: r.qtyCasesNum,
      stdPack: r.stdPack,
      invValue: r.onHandValue,
      salesInvRatio: r.salesInvRatio,
      salesInvZone: r.salesInvZone,
      weeksToSell: r.skuWTS,
      skuWTS: r.skuWTS,
      daysCover: r.skuDaysCover,
      skuDaysCover: r.skuDaysCover,
      abc: r.abc || 'C',
      ads: r.ads != null ? +r.ads.toFixed(2) : 0,
      aveWklySales: (r.wkAveNet > 0 && r.avgCost > 0) ? +(r.wkAveNet * r.avgCost).toFixed(2) : 0,
      p8ave: r.p8ave,
      status: statusLabel(r.status),
      lostSalesPerWeek: r.lostSalesPerWeek,
      ico: r.ico,
      poOrderGR: r.poOrderGR,
      trfOrderGR: r.trfOrderGR,
      xdockGR: r.xdockGR,
      dateLastOrdered: formatDate(r.dateLastOrdered),
      dateLastSold: formatDate(r.dateLastSold),
      dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn),
      lastTransferOut: formatDate(r.lastTransferOut)
    };
  });

  res.json({ total, page: p, pageSize: ps, totalPages: Math.ceil(total / ps), rows: pageRows });
});

// Risk-matrix scope — comma-separated catName values the caller wants to keep
// (e.g. "FOOD 1,FOOD 2,NON FOOD"). Matched case-insensitively and tolerant of
// spaces/dashes (so "NONFOOD" and "NON-FOOD" line up with "NON FOOD").
function parseCategoriesFilter(q) {
  const raw = (q.categories || '').toString().trim();
  if (!raw) return null;
  const norm = s => (s || '').toString().toUpperCase().replace(/[-\s]+/g, '');
  const wanted = new Set(raw.split(',').map(norm).filter(Boolean));
  return (r) => wanted.has(norm(r.catName));
}

app.get('/api/stores', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  let filtered = applyFilters(cache.rows, filters);
  const catMatch = parseCategoriesFilter(req.query);
  if (catMatch) filtered = filtered.filter(catMatch);
  const storeGroups = {};
  for (const r of filtered) {
    const key = r.storeNumber;
    if (!storeGroups[key]) storeGroups[key] = { storeNumber: r.storeNumber, storeName: r.storeName, area: r.area, region: r.regionName, totalValue: 0, totalOnHand: 0, criticalCount: 0, overstockCount: 0, deadCount: 0, oosCount: 0, totalSKUs: 0, totalSales: 0, totalLostSales: 0, totalWklSalesValue: 0, totalPoOrder: 0, totalTrfOrder: 0 };
    const g = storeGroups[key];
    g.totalValue += r.onHandValue; g.totalOnHand += r.onHand; g.totalSKUs++;
    g.totalSales += r.currentWkSales;
    g.totalLostSales += r.lostSalesPerWeek;
    g.totalWklSalesValue += (r.wkAveNet * r.avgCost);
    g.totalPoOrder += (+r.poValue || 0);
    g.totalTrfOrder += (+r.trfValue || 0);
    if (r.merchGro !== 'P') g.nonPCount = (g.nonPCount || 0) + 1;
    if (r.isCritical && r.merchGro !== 'P') g.criticalCount++;
    if (r.isOverstock) g.overstockCount++;
    if (r.isDeadStock) g.deadCount++;
    if (r.isOutOfStock && r.merchGro !== 'P') g.oosCount++;
  }
  const result = Object.values(storeGroups).map(g => {
    const total = g.totalSKUs || 1;
    const nonP = g.nonPCount || 1;
    // All percentages use nonP as denominator (Merch P excluded uniformly).
    g.criticalPct = (g.criticalCount / nonP) * 100;
    g.oosPct = (g.oosCount / nonP) * 100;
    g.overstockPct = (g.overstockCount / nonP) * 100;
    g.deadPct = (g.deadCount / nonP) * 100;
    g.daysCover = g.totalWklSalesValue > 0 ? (g.totalValue * 7) / g.totalWklSalesValue : null;
    g.weeksToSell = g.daysCover != null ? g.daysCover / 7 : null;
    g.totalOnOrder = (g.totalPoOrder || 0) + (g.totalTrfOrder || 0);
    return g;
  }).sort((a, b) => b.totalValue - a.totalValue);
  res.json(result);
});

app.get('/api/stores/export-risk-xlsx', async (req, res) => {
  try {
    if (!cache.ready) return res.status(503).send('Cache not ready');
    const filters = resolveFilters(req);
    let rows = applyFilters(cache.rows, filters);
    const catMatch = parseCategoriesFilter(req.query);
    if (catMatch) rows = rows.filter(catMatch);

    const scopeLabel = 'CAMANAVA';
    const title = scopeLabel + ' Store Risk Matrix';

    const g = {};
    for (const r of rows) {
      const k = r.storeNumber; if (k == null) continue;
      if (!g[k]) g[k] = { storeNumber: r.storeNumber, storeName: r.storeName, area: r.area,
        totalSKUs: 0, totalValue: 0, totalLostSales: 0, totalWklSalesValue: 0,
        critical: 0, oos: 0, overstock: 0, dead: 0, nonP: 0 };
      const s = g[k];
      s.totalSKUs++;
      s.totalValue += r.onHandValue || 0;
      s.totalLostSales += r.lostSalesPerWeek || 0;
      s.totalWklSalesValue += (r.wkAveNet || 0) * (r.avgCost || 0);
      if (r.merchGro !== 'P') s.nonP++;
      if (r.isCritical && r.merchGro !== 'P') s.critical++;
      if (r.isOutOfStock && r.merchGro !== 'P') s.oos++;
      if (r.isOverstock) s.overstock++;
      if (r.isDeadStock) s.dead++;
    }
    let stores = Object.values(g).map(s => {
      const d = s.nonP || 1;
      s.criticalPct = (s.critical / d) * 100;
      s.oosPct = (s.oos / d) * 100;
      s.overstockPct = (s.overstock / d) * 100;
      s.deadPct = (s.dead / d) * 100;
      s.daysCover = s.totalWklSalesValue > 0 ? (s.totalValue * 7) / s.totalWklSalesValue : null;
      return s;
    });
    const orderParam = (req.query.order || '').toString().trim();
    if (orderParam) {
      const rank = {};
      orderParam.split(',').forEach((c, i) => { rank[c] = i; });
      const big = 1e9;
      stores.sort((a, b) => (rank[a.storeNumber] == null ? big : rank[a.storeNumber]) - (rank[b.storeNumber] == null ? big : rank[b.storeNumber]));
    } else {
      stores.sort((a, b) => b.totalValue - a.totalValue);
    }

    const DARK_GREEN = 'FF1B5E20';
    const thin = { style: 'thin', color: { argb: 'FFBDBDBD' } };
    const border = { top: thin, bottom: thin, left: thin, right: thin };
    const bandCrit = p => p == null ? null : (p > 10 ? 'FFFFCDD2' : p >= 5 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandOos = p => p == null ? null : (p > 7 ? 'FFFFCDD2' : p >= 3 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandOver = p => p == null ? null : (p > 20 ? 'FFFFCDD2' : p >= 10 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandDead = p => p == null ? null : (p > 7 ? 'FFFFCDD2' : p >= 3 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandDC = d => d == null ? null : (d < 7 || d > 90 ? 'FFFFCDD2' : d < 15 || d > 60 ? 'FFFFF3C4' : 'FFC8E6C9');

    const wb = new ExcelJS.Workbook();
    wb.creator = 'CAMANAVA Inventory Dashboard';
    wb.created = new Date();
    const ws = wb.addWorksheet('Store Risk');

    const sCols = [['Store #', 10], ['Store Name', 28], ['Area', 18], ['SKUs', 10],
      ['Days Cover', 12], ['Critical %', 11], ['OOS %', 10],
      ['Overstock %', 12], ['Dead %', 10], ['Lost Sales/Wk', 15]];
    const nCols = sCols.length;

    ws.mergeCells(1, 1, 1, nCols);
    const t = ws.getCell(1, 1);
    t.value = title;
    t.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 15 };
    t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    t.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(1).height = 30;

    ws.mergeCells(2, 1, 2, nCols);
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const categoriesIn = (req.query.categories || 'all categories').toString();
    const sub = ws.getCell(2, 1);
    sub.value = 'As of ' + today + '  |  Scope: ' + scopeLabel + '  |  Categories: ' + categoriesIn +
                '  |  ' + stores.length + ' stores';
    sub.font = { italic: true, size: 10, color: { argb: 'FF37474F' } };
    sub.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(2).height = 20;

    sCols.forEach(([h, w], i) => {
      const c = ws.getCell(3, i + 1); c.value = h;
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      c.border = border;
      ws.getColumn(i + 1).width = w;
    });
    ws.getRow(3).height = 24;

    let r = 4;
    stores.forEach(s => {
      const vals = [s.storeNumber, s.storeName, s.area, s.totalSKUs,
        s.daysCover == null ? null : Math.round(s.daysCover),
        +s.criticalPct.toFixed(1), +s.oosPct.toFixed(1),
        +s.overstockPct.toFixed(1), +s.deadPct.toFixed(1),
        Math.round(s.totalLostSales)];
      vals.forEach((v, i) => {
        const c = ws.getCell(r, i + 1);
        c.value = v == null ? '—' : v;
        c.border = border;
        if (i === 3 || i === 4) c.numFmt = '#,##0';
        if (i >= 5 && i <= 8) {
          c.value = v == null ? 0 : v / 100; c.numFmt = '0.0%';
          const fill = i === 5 ? bandCrit(v) : i === 6 ? bandOos(v) : i === 7 ? bandOver(v) : bandDead(v);
          if (fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        }
        if (i === 9) { c.numFmt = '₱#,##0'; c.font = { color: { argb: 'FFC62828' }, bold: true }; }
        if (i === 4 && s.daysCover != null) {
          const fill = bandDC(s.daysCover);
          if (fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        }
      });
      r++;
    });

    ws.views = [{ state: 'frozen', ySplit: 3 }];
    const fname = scopeLabel.replace(/[^A-Za-z0-9 _-]/g, '').replace(/\s+/g, '_') + '_Store_Risk_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    await wb.xlsx.write(res); res.end();
  } catch (e) {
    console.error('[Store Risk export]', e.message);
    res.status(500).send('Export failed: ' + e.message);
  }
});

// SKUs for one supplier (used by the Supplier Risk Matrix expand-row). Honours
// every top-bar filter plus the risk-matrix category scope.
app.get('/api/suppliers/:code/skus', (req, res) => {
  if (!cache.ready) return res.status(503).json({ error: 'Cache not ready' });
  const code = String(req.params.code || '').trim();
  if (!code) return res.status(400).json({ error: 'supplier code required' });
  const filters = resolveFilters(req);
  let rows = applyFilters(cache.rows, filters).filter(r => r.supplierCode === code);
  const catMatch = parseCategoriesFilter(req.query);
  if (catMatch) rows = rows.filter(catMatch);
  const out = rows.map(r => {
    let qtyCases = null;
    if (r.stdPack > 0 && r.onHand > 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
    return {
      storeNumber: r.storeNumber, storeName: r.storeName, area: r.area,
      skuCode: r.skuCode, skuDesc: r.skuDesc, catName: r.catName,
      abc: r.abc || 'C',
      onHand: r.onHand, qtyCases,
      invValue: Math.round(r.onHandValue || 0),
      salesInvRatio: r.salesInvRatio == null ? null : +(+r.salesInvRatio).toFixed(4),
      skuWTS: r.skuWTS == null ? null : +r.skuWTS.toFixed(1),
      daysCover: r.skuDaysCover == null ? null : Math.round(r.skuDaysCover),
      p8ave: r.p8ave, ads: r.ads || 0,
      status: statusLabel(r.status),
      lostSalesPerWeek: Math.round(r.lostSalesPerWeek || 0),
      poOrderGR: r.poOrderGR || 0, trfOrderGR: r.trfOrderGR || 0,
      dateLastSold: formatDate(r.dateLastSold),
      dateLastReceived: formatDate(r.dateLastReceived)
    };
  }).sort((a, b) => (b.invValue || 0) - (a.invValue || 0));
  res.json({ ready: true, supplierCode: code, rows: out });
});

// Styled XLSX export of the Supplier Risk Matrix with per-supplier SKU detail
// grouped via Excel outline levels (click the +/- at the left margin to collapse).
app.get('/api/suppliers/export-risk-xlsx', async (req, res) => {
  try {
    if (!cache.ready) return res.status(503).send('Cache not ready');
    const filters = resolveFilters(req);
    let rows = applyFilters(cache.rows, filters);
    const catMatch = parseCategoriesFilter(req.query);
    if (catMatch) rows = rows.filter(catMatch);

    // Title: "<Store Code> - <Store Name> Supplier Risk Matrix" when a single
    // store is in scope, "CAMANAVA Supplier Risk Matrix" otherwise
    let scopeLabel = 'CAMANAVA';
    const storeCode = (filters.store || '').toString().trim();
    if (storeCode) {
      const first = rows.find(r => r.storeNumber === storeCode);
      scopeLabel = first ? storeCode + ' - ' + first.storeName : storeCode;
    }
    const title = scopeLabel + ' Supplier Risk Matrix';

    // Build the risk aggregates + per-supplier SKU list in one pass
    const g = {};
    for (const r of rows) {
      const k = r.supplierCode; if (!k) continue;
      if (!g[k]) g[k] = { supplierCode: k, supplierName: r.supplierName,
        totalSKUs: 0, totalValue: 0, totalP8Ave: 0, totalLostSales: 0,
        totalWklSalesValue: 0, critical: 0, oos: 0, overstock: 0, dead: 0, nonP: 0, skus: [] };
      const s = g[k];
      s.totalSKUs++;
      s.totalValue += r.onHandValue || 0;
      s.totalP8Ave += r.p8ave || 0;
      s.totalLostSales += r.lostSalesPerWeek || 0;
      s.totalWklSalesValue += (r.wkAveNet || 0) * (r.avgCost || 0);
      if (r.merchGro !== 'P') s.nonP++;
      if (r.isCritical && r.merchGro !== 'P') s.critical++;
      if (r.isOutOfStock && r.merchGro !== 'P') s.oos++;
      if (r.isOverstock) s.overstock++;
      if (r.isDeadStock) s.dead++;
      s.skus.push(r);
    }
    let suppliers = Object.values(g).map(s => {
      const d = s.nonP || 1;
      s.criticalPct = (s.critical / d) * 100;
      s.oosPct = (s.oos / d) * 100;
      s.overstockPct = (s.overstock / d) * 100;
      s.deadPct = (s.dead / d) * 100;
      s.daysCover = s.totalWklSalesValue > 0 ? (s.totalValue * 7) / s.totalWklSalesValue : null;
      return s;
    });
    // Honour on-screen order when the client provides it; otherwise default to totalValue desc
    const orderParam = (req.query.order || '').toString().trim();
    if (orderParam) {
      const rank = {};
      orderParam.split(',').forEach((c, i) => { rank[c] = i; });
      const big = 1e9;
      suppliers.sort((a, b) => (rank[a.supplierCode] == null ? big : rank[a.supplierCode]) - (rank[b.supplierCode] == null ? big : rank[b.supplierCode]));
    } else {
      suppliers.sort((a, b) => b.totalValue - a.totalValue);
    }
    const mode = (req.query.mode || 'detail').toString() === 'summary' ? 'summary' : 'detail';

    const DARK_GREEN = 'FF1B5E20', TEAL = 'FF1B7F78';
    const thin = { style: 'thin', color: { argb: 'FFBDBDBD' } };
    const border = { top: thin, bottom: thin, left: thin, right: thin };
    const bandCrit = p => p == null ? null : (p > 10 ? 'FFFFCDD2' : p >= 5 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandOos = p => p == null ? null : (p > 7 ? 'FFFFCDD2' : p >= 3 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandOver = p => p == null ? null : (p > 20 ? 'FFFFCDD2' : p >= 10 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandDead = p => p == null ? null : (p > 7 ? 'FFFFCDD2' : p >= 3 ? 'FFFFF3C4' : 'FFC8E6C9');
    const bandDC = d => d == null ? null : (d < 7 || d > 90 ? 'FFFFCDD2' : d < 15 || d > 60 ? 'FFFFF3C4' : 'FFC8E6C9');

    const wb = new ExcelJS.Workbook();
    wb.creator = 'CAMANAVA Inventory Dashboard';
    wb.created = new Date();
    const ws = wb.addWorksheet('Supplier Risk');
    ws.properties.outlineProperties = { summaryBelow: false, summaryRight: false };

    const sCols = [['Supplier', 32], ['SKUs', 9], ['Inv Value', 16], ['P8 Ave/Week', 13],
      ['Days Cover', 12], ['Critical %', 11], ['OOS %', 10], ['Overstock %', 12],
      ['Dead %', 10], ['Lost Sales/Wk', 15]];
    const iCols = [['SKU', 14], ['Description', 38], ['Store', 24], ['Area', 14], ['Category', 12],
      ['ABC', 7], ['On Hand', 11], ['Qty in Cases', 13], ['Inv Value', 15],
      ['Sales/Inv Ratio', 13], ['WTS', 9], ['Days Cover', 12],
      ['P8 Ave/Week', 13], ['Status', 15], ['Lost Sales/Wk', 14],
      ['PO On Order', 12], ['Trf On Order', 12], ['Last Sold', 13], ['Last Received', 14]];
    const nCols = mode === 'summary' ? sCols.length : Math.max(sCols.length, iCols.length);

    // Title + context lines
    ws.mergeCells(1, 1, 1, nCols);
    const t = ws.getCell(1, 1);
    t.value = title;
    t.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 15 };
    t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    t.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(1).height = 30;
    ws.mergeCells(2, 1, 2, nCols);
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const categoriesIn = (req.query.categories || 'all categories').toString();
    const sub = ws.getCell(2, 1);
    sub.value = 'As of ' + today + '  |  Scope: ' + scopeLabel + '  |  Categories: ' + categoriesIn +
                '  |  ' + suppliers.length + ' suppliers' +
                (mode === 'detail' ? '  |  Click the +/- at the left margin to expand each supplier’s SKUs' : '');
    sub.font = { italic: true, size: 10, color: { argb: 'FF37474F' } };
    sub.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(2).height = 20;

    // Supplier-level header (row 3)
    sCols.forEach(([h, w], i) => {
      const c = ws.getCell(3, i + 1); c.value = h;
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      c.border = border;
      ws.getColumn(i + 1).width = w;
    });
    ws.getRow(3).height = 24;

    let r = 4;
    suppliers.forEach(s => {
      const sv = [s.supplierName, s.totalSKUs, Math.round(s.totalValue),
        +s.totalP8Ave.toFixed(2), s.daysCover == null ? null : Math.round(s.daysCover),
        +s.criticalPct.toFixed(1), +s.oosPct.toFixed(1),
        +s.overstockPct.toFixed(1), +s.deadPct.toFixed(1),
        Math.round(s.totalLostSales)];
      sv.forEach((v, i) => {
        const c = ws.getCell(r, i + 1);
        c.value = v == null ? '—' : v;
        c.border = border;
        if (i === 1 || i === 4) c.numFmt = '#,##0';
        if (i === 2) { c.numFmt = '₱#,##0'; c.font = { color: { argb: 'FF1B5E20' }, bold: true }; }
        if (i === 3) c.numFmt = '#,##0.00';
        if (i >= 5 && i <= 8) {
          c.value = v == null ? 0 : v / 100; c.numFmt = '0.0%';
          const fill = i === 5 ? bandCrit(v) : i === 6 ? bandOos(v) : i === 7 ? bandOver(v) : bandDead(v);
          if (fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        }
        if (i === 9) { c.numFmt = '₱#,##0'; c.font = { color: { argb: 'FFC62828' }, bold: true }; }
        if (i === 4 && s.daysCover != null) {
          const fill = bandDC(s.daysCover);
          if (fill) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        }
      });
      r++;
      if (mode === 'summary') return; // skip SKU detail in summary mode
      // Item header — level 1
      iCols.forEach(([h, w], i) => {
        const c = ws.getCell(r, i + 1); c.value = h;
        c.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TEAL } };
        c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        c.border = border;
        if (!ws.getColumn(i + 1).width || ws.getColumn(i + 1).width < w) ws.getColumn(i + 1).width = w;
      });
      ws.getRow(r).outlineLevel = 1;
      r++;
      // SKU rows — level 1
      s.skus.sort((a, b) => (b.onHandValue || 0) - (a.onHandValue || 0)).forEach(k => {
        const qtyCases = (k.stdPack > 0 && k.onHand > 0) ? +(k.onHand / k.stdPack).toFixed(2) : null;
        const vals = [k.skuCode, k.skuDesc, k.storeName, k.area, k.catName,
          k.abc || 'C', k.onHand, qtyCases, Math.round(k.onHandValue || 0),
          k.salesInvRatio == null ? null : +(+k.salesInvRatio).toFixed(4),
          k.skuWTS == null ? null : +k.skuWTS.toFixed(1),
          k.skuDaysCover == null ? null : Math.round(k.skuDaysCover),
          k.p8ave, statusLabel(k.status),
          Math.round(k.lostSalesPerWeek || 0),
          k.poOrderGR || 0, k.trfOrderGR || 0,
          formatDate(k.dateLastSold), formatDate(k.dateLastReceived)];
        vals.forEach((v, i) => {
          const c = ws.getCell(r, i + 1);
          c.value = (v == null || v === '') ? '—' : v;
          c.border = border;
          if ([6, 11, 14, 15, 16].indexOf(i) >= 0) c.numFmt = '#,##0';
          if ([7, 10, 12].indexOf(i) >= 0) c.numFmt = '#,##0.##';
          if (i === 8) c.numFmt = '₱#,##0';
          if (i === 9) c.numFmt = '0.00%';
          if (i === 14 && (k.lostSalesPerWeek || 0) > 0) c.font = { bold: true, color: { argb: 'FFC62828' } };
        });
        ws.getRow(r).outlineLevel = 1;
        r++;
      });
    });

    ws.views = [{ state: 'frozen', ySplit: 3 }];
    const modeTag = mode === 'summary' ? 'Supplier_Only' : 'Supplier_with_SKU';
    const fname = scopeLabel.replace(/[^A-Za-z0-9 _-]/g, '').replace(/\s+/g, '_') + '_Supplier_Risk_' + modeTag + '_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    await wb.xlsx.write(res); res.end();
  } catch (e) {
    console.error('[Supplier Risk export]', e.message);
    res.status(500).send('Export failed: ' + e.message);
  }
});

app.get('/api/suppliers', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  let filtered = applyFilters(cache.rows, filters);
  const catMatch = parseCategoriesFilter(req.query);
  if (catMatch) filtered = filtered.filter(catMatch);
  const supplierGroups = {};
  for (const r of filtered) {
    if (!r.supplierCode) continue;
    const key = r.supplierCode;
    if (!supplierGroups[key]) supplierGroups[key] = { supplierCode: r.supplierCode, supplierName: r.supplierName, totalValue: 0, totalOnHand: 0, criticalCount: 0, overstockCount: 0, deadCount: 0, oosCount: 0, totalSKUs: 0, totalSales: 0, totalLostSales: 0, totalWklSalesValue: 0, totalP8Ave: 0 };
    const g = supplierGroups[key];
    g.totalValue += r.onHandValue; g.totalOnHand += r.onHand; g.totalSKUs++;
    g.totalSales += r.currentWkSales;
    g.totalLostSales += r.lostSalesPerWeek;
    g.totalWklSalesValue += (r.wkAveNet * r.avgCost);
    g.totalP8Ave += r.p8ave;
    if (r.merchGro !== 'P') g.nonPCount = (g.nonPCount || 0) + 1;
    if (r.isCritical && r.merchGro !== 'P') g.criticalCount++;
    if (r.isOverstock) g.overstockCount++;
    if (r.isDeadStock) g.deadCount++;
    if (r.isOutOfStock && r.merchGro !== 'P') g.oosCount++;
  }
  const result = Object.values(supplierGroups).map(g => {
    const total = g.totalSKUs || 1;
    const nonP = g.nonPCount || 1;
    // All percentages use nonP as denominator (Merch P excluded uniformly).
    g.criticalPct = (g.criticalCount / nonP) * 100;
    g.oosPct = (g.oosCount / nonP) * 100;
    g.overstockPct = (g.overstockCount / nonP) * 100;
    g.deadPct = (g.deadCount / nonP) * 100;
    g.daysCover = g.totalWklSalesValue > 0 ? (g.totalValue * 7) / g.totalWklSalesValue : null;
    g.weeksToSell = g.daysCover != null ? g.daysCover / 7 : null;
    return g;
  }).sort((a, b) => b.totalValue - a.totalValue).slice(0, 100);
  res.json(result);
});

// Category aggregates for the Overview chart
app.get('/api/categories', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  // Don't filter by category for this endpoint (it would zero out other categories)
  delete filters.category;
  const rows = applyFilters(cache.rows, filters);
  const catGroups = {};
  for (const r of rows) {
    if (!r.catName) continue;
    if (!catGroups[r.catName]) catGroups[r.catName] = { catName: r.catName, totalValue: 0, totalSKUs: 0, criticalCount: 0, oosCount: 0, overstockCount: 0, deadCount: 0 };
    const g = catGroups[r.catName];
    g.totalValue += r.onHandValue;
    g.totalSKUs++;
    if (r.isCritical) g.criticalCount++;
    if (r.isOutOfStock) g.oosCount++;
    if (r.isOverstock) g.overstockCount++;
    if (r.isDeadStock) g.deadCount++;
  }
  res.json(Object.values(catGroups).sort((a, b) => b.totalValue - a.totalValue));
});

// Per-store aggregation for Black Inventory, Aging, Overstock — powers the
// "Problem Inventory by Store" section on the Overview tab.
app.get('/api/overview-store-issues', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const rows = applyFilters(cache.rows, filters);
  const groups = {};
  for (const r of rows) {
    if (!r.isBlackInventory && !r.isAging && !r.isOverstock) continue;
    const key = r.storeNumber;
    if (!groups[key]) {
      groups[key] = {
        storeNumber: r.storeNumber, storeName: r.storeName, area: r.area,
        blackCount: 0, blackOnHand: 0, blackValue: 0,
        agingCount: 0, agingOnHand: 0, agingValue: 0,
        overstockCount: 0, overstockOnHand: 0, overstockValue: 0
      };
    }
    const g = groups[key];
    if (r.isBlackInventory) { g.blackCount++; g.blackOnHand += r.onHand; g.blackValue += r.onHandValue; }
    if (r.isAging)          { g.agingCount++; g.agingOnHand += r.onHand; g.agingValue += r.onHandValue; }
    if (r.isOverstock)      { g.overstockCount++; g.overstockOnHand += r.onHand; g.overstockValue += r.onHandValue; }
  }
  const stores = Object.values(groups).map(g => {
    g.totalProblemValue = g.blackValue + g.agingValue + g.overstockValue;
    g.totalProblemOnHand = g.blackOnHand + g.agingOnHand + g.overstockOnHand;
    return g;
  }).sort((a, b) => b.totalProblemValue - a.totalProblemValue);

  // Global totals across the filtered scope
  const totals = {
    blackCount: stores.reduce((s, g) => s + g.blackCount, 0),
    blackOnHand: stores.reduce((s, g) => s + g.blackOnHand, 0),
    blackValue: stores.reduce((s, g) => s + g.blackValue, 0),
    agingCount: stores.reduce((s, g) => s + g.agingCount, 0),
    agingOnHand: stores.reduce((s, g) => s + g.agingOnHand, 0),
    agingValue: stores.reduce((s, g) => s + g.agingValue, 0),
    overstockCount: stores.reduce((s, g) => s + g.overstockCount, 0),
    overstockOnHand: stores.reduce((s, g) => s + g.overstockOnHand, 0),
    overstockValue: stores.reduce((s, g) => s + g.overstockValue, 0),
    affectedStores: stores.length
  };
  res.json({ stores, totals });
});

// ─── AGING & BLACK INVENTORY SUMMARY REPORT ──────────────────────────────────
// Per-area top-10 for Aging and Black Inventory (top-10 is computed WITHIN
// each area, never globally, so smaller areas still surface).
app.get('/api/aging-black-summary', (req, res) => {
  if (!cache.ready) return res.json({ error: 'Cache not ready' });
  const filters = resolveFilters(req);
  const rows = applyFilters(cache.rows, filters);

  // ── KPIs ────────────────────────────────────────────────────────────────
  const totalValuation = rows.reduce((s, r) => s + (r.onHandValue || 0), 0);
  const totalOnHand = rows.reduce((s, r) => s + (r.onHand || 0), 0);
  const agingRows = rows.filter(r => r.isAging);
  const blackRows = rows.filter(r => r.isBlackInventory);
  const agingValue = agingRows.reduce((s, r) => s + (r.onHandValue || 0), 0);
  const blackValue = blackRows.reduce((s, r) => s + (r.onHandValue || 0), 0);
  const agingCount = agingRows.length;
  const blackCount = blackRows.length;
  const agingPct = totalValuation > 0 ? (agingValue / totalValuation * 100) : 0;
  const blackPct = totalValuation > 0 ? (blackValue / totalValuation * 100) : 0;
  const problemPct = totalValuation > 0 ? ((agingValue + blackValue) / totalValuation * 100) : 0;

  // ── PER-AREA BREAKDOWN (for chart + area totals) ────────────────────────
  const areaAgg = {};
  for (const r of rows) {
    const key = r.area || '(Unknown)';
    if (!areaAgg[key]) areaAgg[key] = { area: key, totalValue: 0, agingValue: 0, blackValue: 0, agingCount: 0, blackCount: 0 };
    const g = areaAgg[key];
    g.totalValue += r.onHandValue || 0;
    if (r.isAging) { g.agingValue += r.onHandValue || 0; g.agingCount++; }
    if (r.isBlackInventory) { g.blackValue += r.onHandValue || 0; g.blackCount++; }
  }
  const byArea = Object.values(areaAgg)
    .map(g => ({
      ...g,
      agingPct: g.totalValue > 0 ? (g.agingValue / g.totalValue * 100) : 0,
      blackPct: g.totalValue > 0 ? (g.blackValue / g.totalValue * 100) : 0
    }))
    .sort((a, b) => (b.agingValue + b.blackValue) - (a.agingValue + a.blackValue));

  // ── TOP 10 PER AREA (Aging & Black separately) ──────────────────────────
  const toItem = (r, type) => {
    let qtyCases;
    if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
    else if (r.stdPack > 0 && r.onHand !== 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
    else qtyCases = 'Per Piece';
    // Join existing action plan (if any) — key: storeNumber|skuCode
    const cacheKey = type === 'aging' ? 'actionPlansAging' : 'actionPlansBlack';
    const key = String(r.storeNumber || '').trim() + '|' + String(r.skuCode || '').trim();
    const plan = (cache[cacheKey] || {})[key];
    return {
      area: r.area,
      store: r.storeNumber + ' - ' + r.storeName,
      storeNumber: r.storeNumber,
      storeName: r.storeName,
      skuCode: r.skuCode,
      skuDesc: r.skuDesc,
      supplier: r.supplierName,
      qtyCases,
      onHand: r.onHand,
      onHandValue: r.onHandValue,
      weeksToSell: r.p8ave > 0 ? +(r.onHand / r.p8ave).toFixed(2) : null,
      p8ave: r.p8ave,
      dateLastReceived: formatDate(r.dateLastReceived),
      dateLastSold: formatDate(r.dateLastSold),
      actionPlan: plan ? plan.actionPlan : '',
      actionPlanUser: plan ? plan.user : '',
      actionPlanUpdatedAt: plan ? plan.updatedAt : ''
    };
  };
  const groupTop10 = (source, type) => {
    const grouped = {};
    for (const r of source) {
      const key = r.area || '(Unknown)';
      if (!grouped[key]) grouped[key] = [];
      grouped[key].push(r);
    }
    const out = [];
    for (const area of Object.keys(grouped).sort()) {
      const top = grouped[area]
        .sort((a, b) => (b.onHandValue || 0) - (a.onHandValue || 0))
        .slice(0, 10)
        .map(r => toItem(r, type));
      out.push(...top);
    }
    return out;
  };
  const agingItems = groupTop10(agingRows, 'aging');
  const blackItems = groupTop10(blackRows, 'black');

  res.json({
    kpis: {
      totalValuation, totalOnHand,
      agingValue, agingCount, agingPct,
      blackValue, blackCount, blackPct,
      problemValue: agingValue + blackValue,
      problemPct,
      areasScope: Object.keys(areaAgg).length
    },
    byArea,
    agingItems,
    blackItems
  });
});

// ─── ACTION PLAN API (Aging + Black Inventory) ──────────────────────────────
// Returns { aging: {key: plan, ...}, black: {key: plan, ...} }
app.get('/api/action-plans', (req, res) => {
  const token = req.query.token || '';
  const s = sessions[token];
  if (!s) return res.status(401).json({ error: 'Not logged in' });
  res.json({
    aging: cache.actionPlansAging || {},
    black: cache.actionPlansBlack || {},
    configured: !!ACTION_PLANS_SHEET_ID
  });
});

// Save or update an action plan
app.post('/api/action-plans/:type', async (req, res) => {
  const token = (req.body && req.body.token) || req.query.token || '';
  const s = sessions[token];
  if (!s) return res.status(401).json({ error: 'Not logged in' });
  const type = req.params.type;
  if (type !== 'aging' && type !== 'black') return res.status(400).json({ error: 'Invalid type' });
  if (!ACTION_PLANS_SHEET_ID) return res.status(503).json({ error: 'ACTION_PLANS_SHEET_ID not configured' });
  const body = req.body || {};
  if (!body.storeNumber || !body.skuCode) return res.status(400).json({ error: 'storeNumber and skuCode required' });
  const plan = (body.actionPlan || '').toString().trim();
  if (!plan) return res.status(400).json({ error: 'actionPlan cannot be empty' });
  try {
    const saved = await upsertActionPlan(type, {
      storeNumber: String(body.storeNumber).trim(),
      storeName: body.storeName || '',
      skuCode: String(body.skuCode).trim(),
      skuDesc: body.skuDesc || '',
      area: body.area || '',
      actionPlan: plan,
      user: s.username
    });
    res.json({ ok: true, entry: saved });
  } catch (e) {
    console.error('[ActionPlans] Save error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// Delete an action plan
app.delete('/api/action-plans/:type', async (req, res) => {
  const token = (req.body && req.body.token) || req.query.token || '';
  const s = sessions[token];
  if (!s) return res.status(401).json({ error: 'Not logged in' });
  const type = req.params.type;
  if (type !== 'aging' && type !== 'black') return res.status(400).json({ error: 'Invalid type' });
  if (!ACTION_PLANS_SHEET_ID) return res.status(503).json({ error: 'ACTION_PLANS_SHEET_ID not configured' });
  const body = req.body || {};
  if (!body.storeNumber || !body.skuCode) return res.status(400).json({ error: 'storeNumber and skuCode required' });
  try {
    const ok = await deleteActionPlan(type, String(body.storeNumber).trim(), String(body.skuCode).trim());
    res.json({ ok });
  } catch (e) {
    console.error('[ActionPlans] Delete error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/refresh', async (req, res) => {
  refreshData(true);
  res.json({ message: 'Refresh triggered' });
});

// ─── EXPORT CSV ───────────────────────────────────────────────────────────────
// ─── STYLED XLSX HELPER ───────────────────────────────────────────────────────
// Generates a dark green header workbook and streams to response.
// columns: [{ header, key, width?, format? ('currency'|'integer'|'decimal'|'date'|'text'|'percent') }]
async function writeStyledWorkbook(res, opts) {
  const { sheetName, title, columns, rows, filename } = opts;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'CAMANAVA Inventory Dashboard';
  wb.created = new Date();
  const ws = wb.addWorksheet(sheetName || 'Data');
  const DARK_GREEN = 'FF1B5E20';

  // Title row (merged)
  ws.mergeCells(1, 1, 1, columns.length);
  const titleCell = ws.getCell(1, 1);
  // Format: "{Sheet Name} Report as of {Month Day, Year}" — e.g., "Out of Stock Report as of June 27, 2026"
  const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
  const baseTitle = title || sheetName;
  // Strip any trailing "—" segment from passed-in title; use sheetName as the report subject
  const reportName = sheetName || baseTitle;
  titleCell.value = reportName + ' Report as of ' + today;
  titleCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 13, name: 'Calibri' };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 26;

  // Set columns + header row
  ws.columns = columns.map(c => ({ header: c.header, key: c.key, width: c.width || Math.max(12, c.header.length + 2) }));
  const headerRow = ws.getRow(2);
  columns.forEach((c, i) => { headerRow.getCell(i + 1).value = c.header; });
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: 'Calibri' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } }
    };
  });
  headerRow.height = 22;

  // Number formats per column type
  const numFmtMap = {
    currency: '"₱"#,##0.00',
    decimal: '#,##0.00',
    integer: '#,##0',
    percent: '0.0"%"',
    date: 'mm/dd/yyyy',
    text: '@'
  };

  // Add data rows + auto-size columns based on content
  const maxWidths = columns.map(c => c.header.length);
  const dateRegex = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/;
  for (const r of rows) {
    const rowObj = {};
    columns.forEach((c, i) => {
      let v = r[c.key];
      // Date type: parse "MM/DD/YYYY" string to Date so Excel formats it as date
      if (c.format === 'date' && typeof v === 'string' && v) {
        const m = v.match(dateRegex);
        if (m) {
          let [_, mm, dd, yy] = m;
          if (yy.length === 2) yy = '20' + yy;
          v = new Date(parseInt(yy), parseInt(mm) - 1, parseInt(dd));
        }
      } else if ((c.format === 'currency' || c.format === 'decimal' || c.format === 'integer' || c.format === 'percent') && v != null && v !== '') {
        v = Number(v);
        if (!Number.isFinite(v)) v = null;
      }
      rowObj[c.key] = v;
      const dispLen = (v == null) ? 0 : (v instanceof Date ? 10 : String(v).length);
      if (dispLen > maxWidths[i]) maxWidths[i] = dispLen;
    });
    ws.addRow(rowObj);
  }

  // Apply number formats and auto-adjust widths (capped at 50)
  ws.columns.forEach((col, i) => {
    const c = columns[i];
    if (c && c.format && numFmtMap[c.format]) col.numFmt = numFmtMap[c.format];
    if (!c.width) col.width = Math.min(50, Math.max(10, maxWidths[i] + 2));
  });

  // Freeze title + header, enable autoFilter
  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 2 }];
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: columns.length } };

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  await wb.xlsx.write(res);
  res.end();
}

// Apply tab search across common displayed fields
function applyTableSearch(rows, search) {
  if (!search) return rows;
  const q = search.toLowerCase().trim();
  return rows.filter(r => {
    return Object.values(r).some(v => v != null && String(v).toLowerCase().includes(q));
  });
}

// Unified styled XLSX export for all tabs (replaces the old CSV endpoint)
app.get('/api/export/:type', async (req, res) => {
  if (!cache.ready) return res.status(503).send('Cache not ready');
  const type = req.params.type;
  const filters = resolveFilters(req);
  const search = req.query.search || '';
  const today = new Date().toISOString().split('T')[0];
  const baseRows = applyFilters(cache.rows, filters);

  // Build (rows, columns, sheetName, title) per type
  let data, columns, sheetName, title;

  if (type === 'critical') {
    sheetName = 'Critical';
    title = 'Critical Stock — CAMANAVA Inventory';
    data = baseRows.filter(r => r.isCritical).sort((a, b) => a.wtsNet - b.wtsNet).map(r => ({
      store: `${r.storeNumber} - ${r.storeName}`, area: r.area, skuCode: r.skuCode, skuDesc: r.skuDesc, supplier: r.supplierName,
      onHand: r.onHand, onHandValue: r.onHandValue, salesInvRatio: r.salesInvRatio, salesInvZone: r.salesInvZone,
      currentWkSales: r.currentWkSales, p8ave: r.p8ave, wtsNet: r.wtsNet,
      totalPO: r.totalPO, dateLastSold: formatDate(r.dateLastSold), dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn), lastTransferOut: formatDate(r.lastTransferOut),
      action: r.poOrderGR > 0 || r.trfOrderGR > 0 ? 'PO Incoming' : 'URGENT: Place PO'
    }));
    columns = [
      { header: 'Store', key: 'store' }, { header: 'Area', key: 'area' },
      { header: 'SKU Code', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' }, { header: 'Inv Value', key: 'onHandValue', format: 'currency' },
      { header: 'Sales/Inv Ratio', key: 'salesInvRatio', format: 'decimal' },
      { header: 'Cur Wk Sales', key: 'currentWkSales', format: 'integer' }, { header: 'P8 Ave/Week', key: 'p8ave', format: 'decimal' },
      { header: 'WTS Net', key: 'wtsNet', format: 'decimal' }, { header: 'Total PO', key: 'totalPO', format: 'integer' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' }, { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Transfer In', key: 'lastTransferIn', format: 'date' }, { header: 'Transfer Out', key: 'lastTransferOut', format: 'date' },
      { header: 'Action', key: 'action' }
    ];
  }
  else if (type === 'overstock') {
    sheetName = 'Overstock';
    title = 'Overstock Items — CAMANAVA Inventory';
    data = baseRows.filter(r => r.isOverstock).sort((a, b) => b.wtsNet - a.wtsNet).map(r => ({
      store: `${r.storeNumber} - ${r.storeName}`, area: r.area, skuCode: r.skuCode, skuDesc: r.skuDesc, supplier: r.supplierName,
      onHand: r.onHand,
      qtyCases: r.stdPack > 0 && r.stdPack === r.onHand ? 'Per Piece' : (r.stdPack > 0 && r.onHand !== 0 ? +(r.onHand / r.stdPack).toFixed(2) : 'Per Piece'),
      onHandValue: r.onHandValue, salesInvRatio: r.salesInvRatio, salesInvZone: r.salesInvZone,
      p8ave: r.p8ave, wtsNet: r.wtsNet,
      dateLastSold: formatDate(r.dateLastSold), dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn), lastTransferOut: formatDate(r.lastTransferOut),
      action: r.wtsNet > 26 ? 'Consider Markdown' : 'Monitor / Transfer'
    }));
    columns = [
      { header: 'Store', key: 'store' }, { header: 'Area', key: 'area' },
      { header: 'SKU Code', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' }, { header: 'Qty in Cases', key: 'qtyCases' },
      { header: 'Inv Value', key: 'onHandValue', format: 'currency' },
      { header: 'Sales/Inv Ratio', key: 'salesInvRatio', format: 'decimal' },
      { header: 'P8 Ave/Week', key: 'p8ave', format: 'decimal' }, { header: 'WTS Net', key: 'wtsNet', format: 'decimal' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' }, { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Transfer In', key: 'lastTransferIn', format: 'date' }, { header: 'Transfer Out', key: 'lastTransferOut', format: 'date' },
      { header: 'Action', key: 'action' }
    ];
  }
  else if (type === 'aging') {
    sheetName = 'Aging';
    title = 'Aging Items — CAMANAVA Inventory';
    data = baseRows.filter(r => r.isAging).sort((a, b) => (b.skuDaysCover || 0) - (a.skuDaysCover || 0)).map(r => ({
      store: `${r.storeNumber} - ${r.storeName}`, area: r.area, skuCode: r.skuCode, skuDesc: r.skuDesc, supplier: r.supplierName,
      onHand: r.onHand,
      qtyCases: r.stdPack > 0 && r.stdPack === r.onHand ? 'Per Piece' : (r.stdPack > 0 && r.onHand !== 0 ? +(r.onHand / r.stdPack).toFixed(2) : 'Per Piece'),
      onHandValue: r.onHandValue, salesInvRatio: r.salesInvRatio, salesInvZone: r.salesInvZone,
      p8ave: r.p8ave, daysCover: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
      dateLastSold: formatDate(r.dateLastSold), dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn), lastTransferOut: formatDate(r.lastTransferOut),
      action: 'For Stop Booking'
    }));
    columns = [
      { header: 'Store', key: 'store' }, { header: 'Area', key: 'area' },
      { header: 'SKU Code', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' }, { header: 'Qty in Cases', key: 'qtyCases' },
      { header: 'Inv Value', key: 'onHandValue', format: 'currency' },
      { header: 'Sales/Inv Ratio', key: 'salesInvRatio', format: 'decimal' },
      { header: 'P8 Ave/Week', key: 'p8ave', format: 'decimal' }, { header: 'Days Cover', key: 'daysCover', format: 'integer' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' }, { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Transfer In', key: 'lastTransferIn', format: 'date' }, { header: 'Transfer Out', key: 'lastTransferOut', format: 'date' },
      { header: 'Action', key: 'action' }
    ];
  }
  else if (type === 'blackinventory') {
    sheetName = 'Black Inventory';
    title = 'Black Inventory — CAMANAVA Inventory';
    data = baseRows.filter(r => r.isBlackInventory).sort((a, b) => b.onHandValue - a.onHandValue).map(r => ({
      store: `${r.storeNumber} - ${r.storeName}`, area: r.area, skuCode: r.skuCode, skuDesc: r.skuDesc, supplier: r.supplierName,
      onHand: r.onHand,
      qtyCases: r.stdPack > 0 && r.stdPack === r.onHand ? 'Per Piece' : (r.stdPack > 0 && r.onHand !== 0 ? +(r.onHand / r.stdPack).toFixed(2) : 'Per Piece'),
      onHandValue: r.onHandValue, salesInvRatio: r.salesInvRatio, salesInvZone: r.salesInvZone,
      p8ave: r.p8ave, daysCover: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
      dateLastSold: formatDate(r.dateLastSold), dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn), lastTransferOut: formatDate(r.lastTransferOut),
      action: 'Investigate / Liquidate'
    }));
    columns = [
      { header: 'Store', key: 'store' }, { header: 'Area', key: 'area' },
      { header: 'SKU Code', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' }, { header: 'Qty in Cases', key: 'qtyCases' },
      { header: 'Inv Value', key: 'onHandValue', format: 'currency' },
      { header: 'Sales/Inv Ratio', key: 'salesInvRatio', format: 'decimal' },
      { header: 'P8 Ave/Week', key: 'p8ave', format: 'decimal' }, { header: 'Days Cover', key: 'daysCover', format: 'integer' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' }, { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Transfer In', key: 'lastTransferIn', format: 'date' }, { header: 'Transfer Out', key: 'lastTransferOut', format: 'date' },
      { header: 'Action', key: 'action' }
    ];
  }
  else if (type === 'deadstock') {
    sheetName = 'P8 Weeks No Sales';
    title = 'P8 Weeks No Sales — CAMANAVA Inventory';
    data = baseRows.filter(r => r.isDeadStock).sort((a, b) => b.onHandValue - a.onHandValue).map(r => ({
      store: `${r.storeNumber} - ${r.storeName}`, area: r.area, skuCode: r.skuCode, skuDesc: r.skuDesc, supplier: r.supplierName,
      onHand: r.onHand,
      qtyCases: r.stdPack > 0 && r.stdPack === r.onHand ? 'Per Piece' : (r.stdPack > 0 && r.onHand !== 0 ? +(r.onHand / r.stdPack).toFixed(2) : 'Per Piece'),
      onHandValue: r.onHandValue,
      salesInvRatio: r.salesInvRatio, salesInvZone: r.salesInvZone,
      weeksToSell: r.p8ave > 0 ? r.onHand / r.p8ave : null,
      daysCover: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
      dateLastSold: formatDate(r.dateLastSold), dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn), lastTransferOut: formatDate(r.lastTransferOut),
      action: r.onHandValue > 10000 ? 'High-Value Review' : 'Markdown / Liquidate'
    }));
    columns = [
      { header: 'Store', key: 'store' }, { header: 'Area', key: 'area' },
      { header: 'SKU Code', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' }, { header: 'Qty in Cases', key: 'qtyCases' },
      { header: 'Inv Value', key: 'onHandValue', format: 'currency' },
      { header: 'Sales/Inv Ratio', key: 'salesInvRatio', format: 'decimal' },
      { header: 'WTS', key: 'weeksToSell', format: 'decimal' }, { header: 'Days Cover', key: 'daysCover', format: 'integer' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' }, { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Transfer In', key: 'lastTransferIn', format: 'date' }, { header: 'Transfer Out', key: 'lastTransferOut', format: 'date' },
      { header: 'Action', key: 'action' }
    ];
  }
  else if (type === 'outofstock') {
    sheetName = 'Out of Stock';
    title = 'Out of Stock';
    data = baseRows.filter(r => r.isOutOfStock).sort((a, b) => b.lostSalesPerWeek - a.lostSalesPerWeek).map(r => {
      let qtyCases;
      if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
      else if (r.stdPack > 0 && r.onHand !== 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
      else qtyCases = 'Per Piece';
      return {
        storeNumber: r.storeNumber, storeName: r.storeName, area: r.area,
        skuCode: r.skuCode, skuDesc: r.skuDesc, supplier: r.supplierName,
        onHand: r.onHand, stdPack: r.stdPack, qtyCases, invValue: r.onHandValue,
        salesInvRatio: r.salesInvRatio,
        salesInvZone: r.salesInvZone,
        p8ave: r.p8ave, weeksToSell: r.skuWTS != null ? +r.skuWTS.toFixed(2) : null,
        daysCover: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
        status: 'OOS', lostSalesPerWeek: r.lostSalesPerWeek,
        ico: r.ico, poOrderGR: r.poOrderGR, trfOrderGR: r.trfOrderGR,
        dateLastSold: formatDate(r.dateLastSold), dateLastReceived: formatDate(r.dateLastReceived),
        lastTransferIn: formatDate(r.lastTransferIn), lastTransferOut: formatDate(r.lastTransferOut)
      };
    });
    columns = [
      { header: 'Store #', key: 'storeNumber' }, { header: 'Store Name', key: 'storeName' }, { header: 'Area', key: 'area' },
      { header: 'SKU Code', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' }, { header: 'Std Pack', key: 'stdPack', format: 'integer' },
      { header: 'Qty Cases', key: 'qtyCases' }, { header: 'Inv Value', key: 'invValue', format: 'currency' },
      { header: 'Sales/Inv Ratio', key: 'salesInvRatio', format: 'decimal' },
      { header: 'P8 Ave/Week', key: 'p8ave', format: 'decimal' }, { header: 'WTS', key: 'weeksToSell', format: 'decimal' },
      { header: 'Days Cover', key: 'daysCover', format: 'integer' }, { header: 'Status', key: 'status' },
      { header: 'Lost Sales/Wk', key: 'lostSalesPerWeek', format: 'currency' }, { header: 'ICO', key: 'ico' },
      { header: 'PO On Order', key: 'poOrderGR', format: 'integer' }, { header: 'Trf On Order', key: 'trfOrderGR', format: 'integer' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' }, { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Transfer In', key: 'lastTransferIn', format: 'date' }, { header: 'Transfer Out', key: 'lastTransferOut', format: 'date' }
    ];
  }
  else if (type === 'stores') {
    sheetName = 'Stores';
    title = 'Store Analysis — CAMANAVA Inventory';
    // Aggregate from filtered rows (respects area lock)
    const groups = {};
    for (const r of baseRows) {
      const k = r.storeNumber;
      if (!groups[k]) groups[k] = { storeNumber: r.storeNumber, storeName: r.storeName, area: r.area, totalValue: 0, totalOnHand: 0, totalSKUs: 0, criticalCount: 0, overstockCount: 0, deadCount: 0, oosCount: 0, totalLostSales: 0, totalWklSalesValue: 0, nonPCount: 0, totalPoOrder: 0, totalTrfOrder: 0 };
      const g = groups[k];
      g.totalValue += r.onHandValue; g.totalOnHand += r.onHand; g.totalSKUs++;
      g.totalLostSales += r.lostSalesPerWeek;
      g.totalWklSalesValue += (r.wkAveNet * r.avgCost);
      g.totalPoOrder += (+r.poValue || 0);
      g.totalTrfOrder += (+r.trfValue || 0);
      if (r.merchGro !== 'P') g.nonPCount++;
      if (r.isCritical && r.merchGro !== 'P') g.criticalCount++;
      if (r.isOverstock) g.overstockCount++;
      if (r.isDeadStock) g.deadCount++;
      if (r.isOutOfStock && r.merchGro !== 'P') g.oosCount++;
    }
    data = Object.values(groups).map(g => {
      const daysCover = g.totalWklSalesValue > 0 ? (g.totalValue * 7) / g.totalWklSalesValue : null;
      return {
        storeNumber: g.storeNumber, storeName: g.storeName, area: g.area,
        totalValue: g.totalValue, totalOnHand: g.totalOnHand, totalSKUs: g.totalSKUs,
        weeksToSell: daysCover != null ? +(daysCover / 7).toFixed(2) : null,
        daysCover: daysCover != null ? Math.round(daysCover) : null,
        totalPoOrder: g.totalPoOrder, totalTrfOrder: g.totalTrfOrder,
        totalOnOrder: (g.totalPoOrder || 0) + (g.totalTrfOrder || 0),
        oosCount: g.oosCount, totalLostSales: g.totalLostSales,
        criticalCount: g.criticalCount, overstockCount: g.overstockCount, deadCount: g.deadCount
      };
    }).sort((a, b) => b.totalValue - a.totalValue);
    columns = [
      { header: 'Store #', key: 'storeNumber' }, { header: 'Name', key: 'storeName' }, { header: 'Area', key: 'area' },
      { header: 'Inv Value', key: 'totalValue', format: 'currency' }, { header: 'On Hand', key: 'totalOnHand', format: 'integer' },
      { header: 'SKUs', key: 'totalSKUs', format: 'integer' },
      { header: 'WTS', key: 'weeksToSell', format: 'decimal' }, { header: 'Days Cover', key: 'daysCover', format: 'integer' },
      { header: 'Total P.O. On Order', key: 'totalPoOrder', format: 'currency' },
      { header: 'Total TRF On Order', key: 'totalTrfOrder', format: 'currency' },
      { header: 'Total On Order', key: 'totalOnOrder', format: 'currency' },
      { header: 'OOS', key: 'oosCount', format: 'integer' }, { header: 'Lost Sales/Wk', key: 'totalLostSales', format: 'currency' },
      { header: 'Critical', key: 'criticalCount', format: 'integer' }, { header: 'Overstock', key: 'overstockCount', format: 'integer' },
      { header: 'Dead', key: 'deadCount', format: 'integer' }
    ];
  }
  else if (type === 'suppliers') {
    sheetName = 'Suppliers';
    title = 'Supplier Analysis — CAMANAVA Inventory';
    const groups = {};
    for (const r of baseRows) {
      if (!r.supplierCode) continue;
      const k = r.supplierCode;
      if (!groups[k]) groups[k] = { supplierCode: r.supplierCode, supplierName: r.supplierName, totalValue: 0, totalOnHand: 0, totalSKUs: 0, criticalCount: 0, overstockCount: 0, deadCount: 0, oosCount: 0, totalWklSalesValue: 0, totalP8Ave: 0, nonPCount: 0 };
      const g = groups[k];
      g.totalValue += r.onHandValue; g.totalOnHand += r.onHand; g.totalSKUs++;
      g.totalWklSalesValue += (r.wkAveNet * r.avgCost);
      g.totalP8Ave += r.p8ave;
      if (r.merchGro !== 'P') g.nonPCount++;
      if (r.isCritical && r.merchGro !== 'P') g.criticalCount++;
      if (r.isOverstock) g.overstockCount++;
      if (r.isDeadStock) g.deadCount++;
      if (r.isOutOfStock && r.merchGro !== 'P') g.oosCount++;
    }
    data = Object.values(groups).map(g => {
      const daysCover = g.totalWklSalesValue > 0 ? (g.totalValue * 7) / g.totalWklSalesValue : null;
      return {
        supplierCode: g.supplierCode, supplierName: g.supplierName,
        totalValue: g.totalValue, totalP8Ave: +g.totalP8Ave.toFixed(2), totalOnHand: g.totalOnHand, totalSKUs: g.totalSKUs,
        weeksToSell: daysCover != null ? +(daysCover / 7).toFixed(2) : null,
        daysCover: daysCover != null ? Math.round(daysCover) : null,
        oosCount: g.oosCount,
        criticalCount: g.criticalCount, overstockCount: g.overstockCount, deadCount: g.deadCount
      };
    }).sort((a, b) => b.totalValue - a.totalValue);
    columns = [
      { header: 'Code', key: 'supplierCode' }, { header: 'Name', key: 'supplierName' },
      { header: 'Inv Value', key: 'totalValue', format: 'currency' },
      { header: 'P8 Ave/Wk', key: 'totalP8Ave', format: 'decimal' },
      { header: 'On Hand', key: 'totalOnHand', format: 'integer' },
      { header: 'SKUs', key: 'totalSKUs', format: 'integer' },
      { header: 'WTS', key: 'weeksToSell', format: 'decimal' }, { header: 'Days Cover', key: 'daysCover', format: 'integer' },
      { header: 'OOS', key: 'oosCount', format: 'integer' },
      { header: 'Critical', key: 'criticalCount', format: 'integer' }, { header: 'Overstock', key: 'overstockCount', format: 'integer' },
      { header: 'Dead', key: 'deadCount', format: 'integer' }
    ];
  }
  else if (type === 'agingblack') {
    // Combined Aging + Black Inventory report, single sheet (top-10 per area for each)
    sheetName = 'Aging & Black Summary';
    title = 'Aging & Black Inventory Summary — Top 10 per Area';
    const groupTop10 = (source) => {
      const grouped = {};
      for (const r of source) {
        const key = r.area || '(Unknown)';
        if (!grouped[key]) grouped[key] = [];
        grouped[key].push(r);
      }
      const out = [];
      for (const area of Object.keys(grouped).sort()) {
        const top = grouped[area]
          .sort((a, b) => (b.onHandValue || 0) - (a.onHandValue || 0))
          .slice(0, 10);
        out.push(...top);
      }
      return out;
    };
    const toRow = (r, category) => {
      let qtyCases;
      if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
      else if (r.stdPack > 0 && r.onHand !== 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
      else qtyCases = 'Per Piece';
      const planCacheKey = category === 'Aging' ? 'actionPlansAging' : 'actionPlansBlack';
      const planKey = String(r.storeNumber || '').trim() + '|' + String(r.skuCode || '').trim();
      const plan = (cache[planCacheKey] || {})[planKey];
      return {
        category,
        area: r.area,
        store: r.storeNumber + ' - ' + r.storeName,
        skuCode: r.skuCode,
        skuDesc: r.skuDesc,
        supplier: r.supplierName,
        qtyCases,
        onHandValue: r.onHandValue,
        weeksToSell: r.p8ave > 0 ? +(r.onHand / r.p8ave).toFixed(2) : null,
        p8ave: r.p8ave,
        dateLastReceived: formatDate(r.dateLastReceived),
        dateLastSold: formatDate(r.dateLastSold),
        actionPlan: plan ? plan.actionPlan : '',
        actionPlanUser: plan ? plan.user : '',
        actionPlanUpdatedAt: plan ? plan.updatedAt : ''
      };
    };
    const agingTop = groupTop10(baseRows.filter(r => r.isAging)).map(r => toRow(r, 'Aging'));
    const blackTop = groupTop10(baseRows.filter(r => r.isBlackInventory)).map(r => toRow(r, 'Black Inventory'));
    data = [...agingTop, ...blackTop];
    columns = [
      { header: 'Category', key: 'category' }, { header: 'Area', key: 'area' }, { header: 'Store', key: 'store' },
      { header: 'SKU', key: 'skuCode' }, { header: 'Description', key: 'skuDesc' }, { header: 'Supplier', key: 'supplier' },
      { header: 'Qty in Cases', key: 'qtyCases' },
      { header: 'Inv Value', key: 'onHandValue', format: 'currency' },
      { header: 'Weeks to Sell', key: 'weeksToSell', format: 'decimal' },
      { header: 'P8 Ave/Week', key: 'p8ave', format: 'decimal' },
      { header: 'Last Received', key: 'dateLastReceived', format: 'date' },
      { header: 'Last Sold', key: 'dateLastSold', format: 'date' },
      { header: 'Action Plan', key: 'actionPlan' },
      { header: 'Action Plan User', key: 'actionPlanUser' },
      { header: 'Action Plan Updated', key: 'actionPlanUpdatedAt' }
    ];
  }
  else if (type === 'problem-inv') {
    sheetName = 'Problem Inventory by Store';
    title = 'Problem Inventory by Store — Black Inv, Aging, Overstock';
    const groups = {};
    for (const r of baseRows) {
      if (!r.isBlackInventory && !r.isAging && !r.isOverstock) continue;
      const key = r.storeNumber;
      if (!groups[key]) groups[key] = {
        storeNumber: r.storeNumber, storeName: r.storeName, area: r.area,
        blackCount: 0, blackOnHand: 0, blackValue: 0,
        agingCount: 0, agingOnHand: 0, agingValue: 0,
        overstockCount: 0, overstockOnHand: 0, overstockValue: 0
      };
      const g = groups[key];
      if (r.isBlackInventory) { g.blackCount++; g.blackOnHand += r.onHand; g.blackValue += r.onHandValue; }
      if (r.isAging)          { g.agingCount++; g.agingOnHand += r.onHand; g.agingValue += r.onHandValue; }
      if (r.isOverstock)      { g.overstockCount++; g.overstockOnHand += r.onHand; g.overstockValue += r.onHandValue; }
    }
    data = Object.values(groups).map(g => {
      g.totalProblemValue = g.blackValue + g.agingValue + g.overstockValue;
      return g;
    }).sort((a, b) => b.totalProblemValue - a.totalProblemValue);
    columns = [
      { header: 'Store #', key: 'storeNumber' }, { header: 'Store Name', key: 'storeName' }, { header: 'Area', key: 'area' },
      { header: 'Black Inv SKUs', key: 'blackCount', format: 'integer' },
      { header: 'Black Inv On Hand', key: 'blackOnHand', format: 'integer' },
      { header: 'Black Inv Value', key: 'blackValue', format: 'currency' },
      { header: 'Aging SKUs', key: 'agingCount', format: 'integer' },
      { header: 'Aging On Hand', key: 'agingOnHand', format: 'integer' },
      { header: 'Aging Value', key: 'agingValue', format: 'currency' },
      { header: 'Overstock SKUs', key: 'overstockCount', format: 'integer' },
      { header: 'Overstock On Hand', key: 'overstockOnHand', format: 'integer' },
      { header: 'Overstock Value', key: 'overstockValue', format: 'currency' },
      { header: 'Total Problem Value', key: 'totalProblemValue', format: 'currency' }
    ];
  }
  else if (type === 'rice') {
    sheetName = 'Rice Stock Review';
    title = 'Rice Stock Review — CAMANAVA Inventory';
    const status = (req.query.status || '').toString().toLowerCase();
    const skuUpc = getSkuUpcMap();
    let rice = baseRows.filter(isRice);
    if (status === 'oos') rice = rice.filter(r => r.isOutOfStock);
    else if (status === 'critical') rice = rice.filter(r => r.isCritical);
    else if (status === 'overstock') rice = rice.filter(r => r.isOverstock);
    else if (status === 'affected') rice = rice.filter(r => r.isOutOfStock || r.isCritical);
    else if (status === 'normal') rice = rice.filter(r => !r.isOutOfStock && !r.isCritical && !r.isOverstock);
    // Default (no status): affected items only, matching the on-screen default
    const source = status ? rice : rice.filter(r => r.isOutOfStock || r.isCritical);
    data = source.map(r => {
      const incoming = classifyIncoming(r);
      const priority = classifyPriority(r, incoming);
      let stockStatus = 'Normal';
      if (r.isOutOfStock) stockStatus = 'OOS';
      else if (r.isCritical) stockStatus = 'Critical';
      else if (r.isOverstock) stockStatus = 'Overstock';
      const priorityLabel = priority === 1 ? 'P1 · Immediate Action'
        : priority === 2 ? 'P2 · Urgent Follow-Up'
        : priority === 3 ? 'P3 · Monitor Delivery'
        : '—';
      return {
        priority: priorityLabel,
        area: r.area,
        store: r.storeNumber + ' - ' + r.storeName,
        skuCode: r.skuCode,
        upc: skuUpc[r.skuCode] || '',
        skuDesc: r.skuDesc,
        supplier: r.supplierName,
        onHand: r.onHand,
        stockStatus,
        incomingStatus: incoming.status,
        incomingQty: incoming.qty,
        dateLastOrdered: formatDate(r.dateLastOrdered),
        action: recommendedAction(r, incoming, priority)
      };
    }).sort((a, b) => {
      // Same priority ordering as the on-screen table
      const pa = a.priority.startsWith('P') ? parseInt(a.priority[1]) : 99;
      const pb = b.priority.startsWith('P') ? parseInt(b.priority[1]) : 99;
      if (pa !== pb) return pa - pb;
      if (a.store !== b.store) return String(a.store).localeCompare(String(b.store));
      return String(a.skuDesc).localeCompare(String(b.skuDesc));
    });
    columns = [
      { header: 'Priority', key: 'priority' }, { header: 'Area', key: 'area' }, { header: 'Store', key: 'store' },
      { header: 'SKU', key: 'skuCode' }, { header: 'UPC', key: 'upc' }, { header: 'Description', key: 'skuDesc' },
      { header: 'Supplier', key: 'supplier' },
      { header: 'On Hand', key: 'onHand', format: 'integer' },
      { header: 'Stock Status', key: 'stockStatus' },
      { header: 'Incoming Status', key: 'incomingStatus' },
      { header: 'Incoming Qty', key: 'incomingQty', format: 'integer' },
      { header: 'Date Last Ordered', key: 'dateLastOrdered', format: 'date' },
      { header: 'Recommended Action', key: 'action' }
    ];
    // Custom filename per spec (Rice_Stock_Review_YYYY-MM-DD.xlsx)
    const filename = 'Rice_Stock_Review_' + today + '.xlsx';
    data = applyTableSearch(data, search);
    if (!data || data.length === 0) return res.status(204).send('No data');
    return writeStyledWorkbook(res, { sheetName, title, columns, rows: data, filename });
  }
  else {
    return res.status(404).send('Unknown export type');
  }

  // Apply tab search filter (so the export matches what the user sees)
  data = applyTableSearch(data, search);
  if (!data || data.length === 0) return res.status(204).send('No data');

  const filename = `${sheetName.replace(/[^a-zA-Z0-9]+/g, '_')}_${today}.xlsx`;
  await writeStyledWorkbook(res, { sheetName, title, columns, rows: data, filename });
});

// SKU Analysis Excel export — respects all filters, sort, search, and status
app.get('/api/export-skus-xlsx', async (req, res) => {
  if (!cache.ready) return res.status(503).send('Cache not ready');
  const { sortBy = '', sortDir = 'asc', search = '', status = '', house = '', token, ...filters } = req.query;
  const s = sessions[token || ''];
  if (s && !s.isAdmin && s.area) filters.area = s.area;

  let rows = applyFilters(cache.rows, filters);
  if (house) rows = rows.filter(houseMatcher(house));
  // SKU Analysis status filter — matches internal status codes from buildAnalytics.
  // Legacy short codes (critical/oos/overstock/deadstock/normal) also supported
  // for backward compatibility with any older cached links.
  if (status) {
    const legacy = {
      critical: 'Critical', oos: 'OOS', overstock: 'Overstock',
      deadstock: 'P8NoSales', normal: null  // 'normal' → any non-problem status
    };
    if (legacy.hasOwnProperty(status)) {
      const target = legacy[status];
      if (target === null) {
        rows = rows.filter(r => ['Healthy','WellStocked','Undetermined'].includes(r.status));
      } else {
        rows = rows.filter(r => r.status === target);
      }
    } else {
      // Direct match on internal status code
      rows = rows.filter(r => r.status === status);
    }
  }

  if (search) {
    const q = search.toLowerCase();
    rows = rows.filter(r =>
      (r.skuCode || '').toLowerCase().includes(q) ||
      (r.skuDesc || '').toLowerCase().includes(q) ||
      (r.supplierName || '').toLowerCase().includes(q) ||
      (r.storeName || '').toLowerCase().includes(q)
    );
  }

  if (sortBy) {
    const sortFieldMap = { invValue: 'onHandValue', weeksToSell: 'skuWTS', daysCover: 'skuDaysCover', aveWklySales: 'ads' };
    const field = sortFieldMap[sortBy] || sortBy;
    const dir = sortDir === 'desc' ? -1 : 1;
    rows = [...rows].sort((a, b) => {
      let av = a[field], bv = b[field];
      const aNull = (av == null || av === '');
      const bNull = (bv == null || bv === '');
      if (aNull && bNull) return 0;
      if (aNull) return 1;
      if (bNull) return -1;
      if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
      return String(av).localeCompare(String(bv)) * dir;
    });
  }

  // Build workbook
  const wb = new ExcelJS.Workbook();
  wb.creator = 'CAMANAVA Inventory Dashboard';
  wb.created = new Date();
  const ws = wb.addWorksheet('SKU Analysis');

  // Dark green brand color #1B5E20, white font for title + header
  const DARK_GREEN = 'FF1B5E20';
  const headers = [
    { header: 'Store #', key: 'storeNumber', width: 10 },
    { header: 'Store Name', key: 'storeName', width: 24 },
    { header: 'ABC', key: 'abc', width: 6 },
    { header: 'Area', key: 'area', width: 18 },
    { header: 'SKU Code', key: 'skuCode', width: 14 },
    { header: 'Description', key: 'skuDesc', width: 36 },
    { header: 'Supplier', key: 'supplierName', width: 28 },
    { header: 'On Hand', key: 'onHand', width: 10 },
    { header: 'Std Pack', key: 'stdPack', width: 10 },
    { header: 'Qty Cases', key: 'qtyCases', width: 10 },
    { header: 'Inv Value', key: 'invValue', width: 14 },
    { header: 'Sales/Inv Ratio', key: 'salesInvRatio', width: 14 },
    { header: 'P8 Ave/Week', key: 'p8ave', width: 12 },
    { header: 'P8 Ave Sales/Week', key: 'aveWklySales', width: 16 },
    { header: 'WTS', key: 'weeksToSell', width: 10 },
    { header: 'Days Cover', key: 'daysCover', width: 12 },
    { header: 'Status', key: 'status', width: 12 },
    { header: 'Lost Sales/Wk', key: 'lostSalesPerWeek', width: 14 },
    { header: 'ICO', key: 'ico', width: 8 },
    { header: 'PO On Order', key: 'poOrderGR', width: 14 },
    { header: 'Trf On Order', key: 'trfOrderGR', width: 14 },
    { header: 'XDock Alloc', key: 'xdockGR', width: 13 },
    { header: 'Date Last Ordered', key: 'dateLastOrdered', width: 16 },
    { header: 'Last Sold', key: 'dateLastSold', width: 14 },
    { header: 'Last Received', key: 'dateLastReceived', width: 14 },
    { header: 'Transfer In', key: 'lastTransferIn', width: 16 },
    { header: 'Transfer Out', key: 'lastTransferOut', width: 16 }
  ];

  // ── Title row (merged) ──
  const todayStr = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
  const titleText = 'SKU Analysis Report as of ' + todayStr;
  ws.mergeCells(1, 1, 1, headers.length);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = titleText;
  titleCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 13, name: 'Calibri' };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 26;

  // ── Header row ──
  ws.columns = headers;
  const headerRow = ws.getRow(2);
  headers.forEach((h, i) => { headerRow.getCell(i + 1).value = h.header; });
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: 'Calibri' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } }
    };
  });
  headerRow.height = 20;

  // ── Data rows ──
  for (const r of rows) {
    let qtyCases;
    if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
    else if (r.stdPack > 0 && r.onHand > 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
    else if (r.onHand === 0) qtyCases = 0;
    else qtyCases = 'Per Piece';
    ws.addRow({
      storeNumber: r.storeNumber,
      storeName: r.storeName,
      abc: r.abc || 'C',
      area: r.area,
      skuCode: r.skuCode,
      skuDesc: r.skuDesc,
      supplierName: r.supplierName,
      onHand: r.onHand,
      stdPack: r.stdPack,
      qtyCases,
      invValue: +(r.onHandValue || 0).toFixed(2),
      salesInvRatio: r.salesInvRatio,
      salesInvZone: r.salesInvZone,
      p8ave: +(r.p8ave || 0).toFixed(2),
      aveWklySales: (r.wkAveNet > 0 && r.avgCost > 0) ? +(r.wkAveNet * r.avgCost).toFixed(2) : 0,
      weeksToSell: r.skuWTS != null ? +r.skuWTS.toFixed(2) : null,
      daysCover: r.skuDaysCover != null ? +r.skuDaysCover.toFixed(0) : null,
      status: statusLabel(r.status),
      lostSalesPerWeek: +(r.lostSalesPerWeek || 0).toFixed(2),
      ico: r.ico,
      poOrderGR: r.poOrderGR,
      trfOrderGR: r.trfOrderGR,
      xdockGR: r.xdockGR,
      dateLastOrdered: formatDate(r.dateLastOrdered),
      dateLastSold: formatDate(r.dateLastSold),
      dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn),
      lastTransferOut: formatDate(r.lastTransferOut)
    });
  }

  // Freeze the title + header rows
  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 2 }];
  // AutoFilter on the header row
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: headers.length } };

  // Number formats on currency/qty columns
  const formatMap = { invValue: '#,##0.00', p8ave: '#,##0.00', lostSalesPerWeek: '#,##0.00', weeksToSell: '#,##0.00', daysCover: '#,##0', onHand: '#,##0', poOrderGR: '#,##0', trfOrderGR: '#,##0', xdockGR: '#,##0' };
  ws.columns.forEach(col => { if (formatMap[col.key]) col.numFmt = formatMap[col.key]; });

  // Stream the workbook
  const filename = `SKU_Analysis_${new Date().toISOString().split('T')[0]}.xlsx`;
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  await wb.xlsx.write(res);
  res.end();
});

// Negative SKU Excel export — items with onHand < 0
// Shared XLSX renderer for Negative SKU / Negative Promo — differs only in filter + sheet name
async function writeNegativeSkusXlsx(res, filterFn, sheetName, titlePrefix, filters) {
  let rows = applyFilters(cache.rows, filters).filter(filterFn);
  rows.sort((a, b) => a.onHand - b.onHand);
  const wb = new ExcelJS.Workbook();
  wb.creator = 'CAMANAVA Inventory Dashboard';
  wb.created = new Date();
  const ws = wb.addWorksheet(sheetName);
  const DARK_GREEN = 'FF1B5E20';
  const headers = [
    { header: 'Store Name', key: 'storeName', width: 26 },
    { header: 'SKU', key: 'skuCode', width: 14 },
    { header: 'Description', key: 'skuDesc', width: 36 },
    { header: 'Supplier', key: 'supplier', width: 28 },
    { header: 'On Hand', key: 'onHand', width: 12 },
    { header: 'Qty in Cases', key: 'qtyCases', width: 14 },
    { header: 'Inv Value', key: 'onHandValue', width: 14 },
    { header: 'Sales/Inv Ratio', key: 'salesInvRatio', width: 14 },
    { header: 'Zone', key: 'salesInvZone', width: 12 },
    { header: 'P8 Ave/Week', key: 'p8ave', width: 12 },
    { header: 'Last Sold', key: 'dateLastSold', width: 14 },
    { header: 'Last Received', key: 'dateLastReceived', width: 14 }
  ];
  ws.mergeCells(1, 1, 1, headers.length);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = titlePrefix + ' as of ' + new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
  titleCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 13, name: 'Calibri' };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 26;
  ws.columns = headers;
  const headerRow = ws.getRow(2);
  headers.forEach((h, i) => { headerRow.getCell(i + 1).value = h.header; });
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: 'Calibri' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });
  for (const r of rows) {
    let qtyCases;
    if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
    else if (r.stdPack > 0 && r.onHand !== 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
    else qtyCases = 'Per Piece';
    ws.addRow({
      storeName: r.storeNumber + ' - ' + r.storeName,
      skuCode: r.skuCode,
      skuDesc: r.skuDesc,
      supplier: r.supplierName,
      onHand: r.onHand,
      qtyCases,
      onHandValue: r.onHandValue,
      salesInvRatio: r.salesInvRatio,
      salesInvZone: r.salesInvZone,
      p8ave: r.p8ave,
      dateLastSold: formatDate(r.dateLastSold),
      dateLastReceived: formatDate(r.dateLastReceived)
    });
  }
  const filename = sheetName.replace(/[^a-zA-Z0-9]+/g, '_') + '_' + new Date().toISOString().split('T')[0] + '.xlsx';
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  await wb.xlsx.write(res);
  res.end();
}

app.get('/api/export-negativepromoskus-xlsx', async (req, res) => {
  if (!cache.ready) return res.status(503).send('Cache not ready');
  const filters = resolveFilters(req);
  return writeNegativeSkusXlsx(res, r => r.isNegativePromo, 'Negative Promo SKU', 'Negative Promo SKU Report', filters);
});

app.get('/api/export-negativeskus-xlsx', async (req, res) => {
  if (!cache.ready) return res.status(503).send('Cache not ready');
  const filters = resolveFilters(req);
  let rows = applyFilters(cache.rows, filters).filter(r => r.isNegativeStock);
  rows.sort((a, b) => a.onHand - b.onHand);

  const wb = new ExcelJS.Workbook();
  wb.creator = 'CAMANAVA Inventory Dashboard';
  wb.created = new Date();
  const ws = wb.addWorksheet('Negative SKU');
  const DARK_GREEN = 'FF1B5E20';

  const headers = [
    { header: 'Store Name', key: 'storeName', width: 26 },
    { header: 'SKU', key: 'skuCode', width: 14 },
    { header: 'Description', key: 'skuDesc', width: 36 },
    { header: 'Supplier', key: 'supplier', width: 28 },
    { header: 'On Hand', key: 'onHand', width: 12 },
    { header: 'Qty in Cases', key: 'qtyCases', width: 14 },
    { header: 'Inv Value', key: 'onHandValue', width: 14 },
    { header: 'Sales/Inv Ratio', key: 'salesInvRatio', width: 14 },
    { header: 'P8 Ave/Week', key: 'p8ave', width: 12 },
    { header: 'Last Sold', key: 'dateLastSold', width: 14 },
    { header: 'Last Received', key: 'dateLastReceived', width: 14 }
  ];

  ws.mergeCells(1, 1, 1, headers.length);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = 'Negative SKU Report as of ' + new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
  titleCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 13, name: 'Calibri' };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 26;

  ws.columns = headers;
  const headerRow = ws.getRow(2);
  headers.forEach((h, i) => { headerRow.getCell(i + 1).value = h.header; });
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: 'Calibri' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } }
    };
  });
  headerRow.height = 20;

  for (const r of rows) {
    let qtyCases;
    if (r.stdPack > 0 && r.stdPack === r.onHand) qtyCases = 'Per Piece';
    else if (r.stdPack > 0 && r.onHand !== 0) qtyCases = +(r.onHand / r.stdPack).toFixed(2);
    else qtyCases = 'Per Piece';
    ws.addRow({
      storeName: `${r.storeNumber} - ${r.storeName}`,
      skuCode: r.skuCode,
      skuDesc: r.skuDesc,
      supplier: r.supplierName,
      onHand: r.onHand,
      qtyCases,
      onHandValue: +(r.onHandValue || 0).toFixed(2),
      p8ave: +(r.p8ave || 0).toFixed(2),
      dateLastSold: formatDate(r.dateLastSold),
      dateLastReceived: formatDate(r.dateLastReceived),
      lastTransferIn: formatDate(r.lastTransferIn),
      lastTransferOut: formatDate(r.lastTransferOut)
    });
  }

  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 2 }];
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: headers.length } };

  const formatMap = { onHand: '#,##0', onHandValue: '#,##0.00', p8ave: '#,##0.00' };
  ws.columns.forEach(col => { if (formatMap[col.key]) col.numFmt = formatMap[col.key]; });

  const filename = `Negative_SKU_${new Date().toISOString().split('T')[0]}.xlsx`;
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  await wb.xlsx.write(res);
  res.end();
});

// Top 300 SKU Excel export — joined data, dark green styled
app.get('/api/export-top300-xlsx', async (req, res) => {
  if (!cache.ready) return res.status(503).send('Cache not ready');
  const filters = resolveFilters(req);
  const top300 = cache.top300 || [];
  const idx = cache.storeSkuIndex || {};
  const rows = [];
  for (const t of top300) {
    if (filters.area && t.area !== filters.area) continue;
    if (filters.store && t.storeNumber !== filters.store) continue;
    const key = (t.storeNumber || '').trim() + '_' + (t.sku || '').trim();
    const inv = idx[key];
    if (filters.category && (!inv || !catPass(filters, inv.catName))) continue;
    if (filters.supplier && (!inv || inv.supplierName !== filters.supplier)) continue;
    const status = inv ? statusLabel(inv.status) : 'Not Found';
    rows.push({
      area: t.area,
      storeName: t.storeName ? (t.storeNumber + ' - ' + t.storeName) : (inv ? `${inv.storeNumber} - ${inv.storeName}` : t.storeNumber),
      rank: t.rank,
      sku: t.sku,
      itemDescription: t.desc || (inv ? inv.skuDesc : ''),
      supplier: inv ? inv.supplierName : '',
      onHand: inv ? inv.onHand : null,
      qtyCases: inv ? (inv.stdPack > 0 && inv.stdPack === inv.onHand ? 'Per Piece' : (inv.stdPack > 0 && inv.onHand !== 0 ? +(inv.onHand / inv.stdPack).toFixed(2) : 'Per Piece')) : null,
      aveWklySales: inv ? +(inv.wkAveNet * inv.avgCost).toFixed(2) : null,
      invValue: inv ? inv.onHandValue : null,
      salesInvRatio: inv && inv.salesInvRatio != null ? inv.salesInvRatio : null,
      salesInvZone: inv ? inv.salesInvZone : '—',
      p8ave: inv ? +(inv.p8ave || 0).toFixed(2) : null,
      daysCover: inv && inv.skuDaysCover != null ? +inv.skuDaysCover.toFixed(0) : null,
      status,
      incomingPO: inv ? inv.poOrderGR : null,
      trfOnOrder: inv ? inv.trfOrderGR : null,
      abc: inv ? (inv.abc || 'C') : 'C',
      ads: inv && inv.ads != null ? +inv.ads.toFixed(2) : 0,
      lostSalesPerWeek: inv ? +(inv.lostSalesPerWeek || 0).toFixed(2) : null,
      ico: inv ? inv.ico : '',
      dateLastSold: inv ? formatDate(inv.dateLastSold) : '',
      dateLastReceived: inv ? formatDate(inv.dateLastReceived) : '',
      lastTransferIn: inv ? formatDate(inv.lastTransferIn) : '',
      lastTransferOut: inv ? formatDate(inv.lastTransferOut) : ''
    });
  }

  const wb = new ExcelJS.Workbook();
  wb.creator = 'CAMANAVA Inventory Dashboard';
  wb.created = new Date();
  const ws = wb.addWorksheet('Top 300 SKU');
  const DARK_GREEN = 'FF1B5E20';
  const headers = [
    { header: 'Area', key: 'area', width: 18 },
    { header: 'Store Name', key: 'storeName', width: 24 },
    { header: 'ABC', key: 'abc', width: 6 },
    { header: 'Rank', key: 'rank', width: 8 },
    { header: 'SKU', key: 'sku', width: 14 },
    { header: 'Item Description', key: 'itemDescription', width: 36 },
    { header: 'Supplier', key: 'supplier', width: 28 },
    { header: 'On Hand', key: 'onHand', width: 10 },
    { header: 'Qty in Cases', key: 'qtyCases', width: 12 },
    { header: 'Ave Weekly Sales', key: 'aveWklySales', width: 16 },
    { header: 'Inv Value', key: 'invValue', width: 14 },
    { header: 'Sales/Inv Ratio', key: 'salesInvRatio', width: 14 },
    { header: 'Zone', key: 'salesInvZone', width: 12 },
    { header: 'P8 Ave/Week', key: 'p8ave', width: 12 },
    { header: 'Days Cover', key: 'daysCover', width: 12 },
    { header: 'Status', key: 'status', width: 12 },
    { header: 'Incoming PO', key: 'incomingPO', width: 12 },
    { header: 'Lost Sales/Wk', key: 'lostSalesPerWeek', width: 14 },
    { header: 'ICO', key: 'ico', width: 8 },
    { header: 'Last Sold', key: 'dateLastSold', width: 14 },
    { header: 'Last Received', key: 'dateLastReceived', width: 14 },
    { header: 'Transfer In', key: 'lastTransferIn', width: 14 },
    { header: 'Transfer Out', key: 'lastTransferOut', width: 14 }
  ];
  ws.mergeCells(1, 1, 1, headers.length);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = 'Top 300 SKU Report as of ' + new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
  titleCell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 13, name: 'Calibri' };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 26;

  ws.columns = headers;
  const headerRow = ws.getRow(2);
  headers.forEach((h, i) => { headerRow.getCell(i + 1).value = h.header; });
  headerRow.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11, name: 'Calibri' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } }
    };
  });
  headerRow.height = 20;

  for (const r of rows) ws.addRow(r);
  ws.views = [{ state: 'frozen', xSplit: 0, ySplit: 2 }];
  ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: headers.length } };

  const formatMap = { onHand: '#,##0', p8ave: '#,##0.00', daysCover: '#,##0', incomingPO: '#,##0', lostSalesPerWeek: '#,##0.00', rank: '#,##0' };
  ws.columns.forEach(col => { if (formatMap[col.key]) col.numFmt = formatMap[col.key]; });

  const filename = `Top_300_SKU_${new Date().toISOString().split('T')[0]}.xlsx`;
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
  await wb.xlsx.write(res);
  res.end();
});

// ─── SOND SEASONAL FORECAST ───────────────────────────────────────────────────
// Standalone: reads the CAMANAVA_SOND Google Sheet only. Nothing here touches the
// inventory pipeline. Columns follow the A..AB reference supplied by the owner.
const SOND_MONTHS = [
  { key: 'aug', label: 'August',    short: 'Aug', month: 8,  fc: 10, rc: 11 },
  { key: 'sep', label: 'September', short: 'Sep', month: 9,  fc: 13, rc: 14 },
  { key: 'oct', label: 'October',   short: 'Oct', month: 10, fc: 16, rc: 17 },
  { key: 'nov', label: 'November',  short: 'Nov', month: 11, fc: 19, rc: 20 },
  { key: 'dec', label: 'December',  short: 'Dec', month: 12, fc: 22, rc: 23 }
];
// Z (25) = Total Forecast (Cases), AA (26) = Total Received (Cases) — authoritative totals
const SOND_COL = { area: 1, storeCode: 2, storeName: 3, sku: 4, desc: 5, vendor: 6, category: 7, skuStatus: 8, sts: 9, totFc: 25, totRc: 26 };

function sondNum(v) {
  if (v == null) return 0;
  const n = parseFloat(String(v).replace(/[, %]/g, ''));
  return isNaN(n) ? 0 : n;
}
// Month lifecycle drives the colouring: upcoming months are never marked short.
function sondMonthState(m) {
  const now = new Date();
  const cur = now.getMonth() + 1;
  if (cur > m.month) return 'closed';
  if (cur === m.month) return 'current';
  return 'upcoming';
}
// Target is 100%. Over-delivery is called out separately — it is excess stock, not success.
function sondBand(pct, state, f, r) {
  // Forecast deliberately zero but stock arrived anyway — a supplier commitment breach.
  // December is forecast at zero on purpose, so this is the signal to watch there.
  if ((f === 0 || f == null) && r > 0) return 'unplanned';
  if (state === 'upcoming') return 'upcoming';
  if (pct == null) return 'none';
  if (pct > 120) return 'over';
  if (pct >= 100) return 'met';
  if (pct >= 90) return 'close';
  return 'short';
}
function sondPct(f, r) { return f > 0 ? +((r / f) * 100).toFixed(1) : null; }
// Forecasts are fractional cases (season total ends .64), so keep 2dp rather than
// rounding each value — rounding per row drifts once summed over thousands of rows.
function sond2(n) { return +(+n || 0).toFixed(2); }

async function loadSondData() {
  if (!SOND_SHEET_ID) { cache.sond.error = 'SOND_SHEET_ID not set'; return; }
  if (cache.sond.loading) return;          // on-demand refresh can fire from several requests at once
  cache.sond.loading = true;
  try {
    const t0 = Date.now();
    const sheets = await getSheetsClient();
    const meta = await sheets.spreadsheets.get({ spreadsheetId: SOND_SHEET_ID, fields: 'sheets(properties(title,index))' });
    const tabs = (meta.data.sheets || []).map(s => s.properties.title);
    if (!tabs.length) throw new Error('No tabs found in SOND sheet');
    // Pinned to SONDSummary — the consolidated tab. The per-area tabs hold the same
    // rows, so reading more than one would double count. Override with SOND_TAB if renamed.
    const want = (SOND_TAB || 'SONDSummary').toLowerCase();
    const tab = tabs.find(t => t.toLowerCase() === want)
             || tabs.find(t => t.toLowerCase().replace(/\s+/g, '') === want.replace(/\s+/g, ''))
             || tabs.find(t => /consolidat|master|summary/i.test(t))
             || tabs[0];
    if (tab.toLowerCase() !== want) console.warn('[SOND] tab "' + (SOND_TAB || 'SONDSummary') + '" not found; using "' + tab + '"');
    // UNFORMATTED_VALUE is essential: the default (FORMATTED_VALUE) returns what the cell
    // *displays*, so 100.33 shown as "100" arrives as 100 and the totals drift low.
    const resp = await sheets.spreadsheets.values.get({
      spreadsheetId: SOND_SHEET_ID,
      range: "'" + tab + "'!A1:AB",
      valueRenderOption: 'UNFORMATTED_VALUE'
    });
    const values = resp.data.values || [];
    // Header row is whichever of the first rows carries "Store Code"
    let hdrIdx = values.findIndex(r => (r || []).some(c => String(c).trim().toLowerCase() === 'store code'));
    if (hdrIdx < 0) hdrIdx = 0;
    const rows = [];
    const skipped = [];
    for (let i = hdrIdx + 1; i < values.length; i++) {
      const r = values[i] || [];
      const storeCode = String(r[SOND_COL.storeCode] == null ? '' : r[SOND_COL.storeCode]).trim();
      const sku = String(r[SOND_COL.sku] == null ? '' : r[SOND_COL.sku]).trim();
      if (storeCode.toLowerCase() === 'store code') continue;   // repeated header inside the tab
      if (!storeCode || !sku) {
        // Keep a record: a dropped row with a forecast would explain a low total
        const fsum = [10, 13, 16, 19, 22].reduce((a, k) => a + sondNum(r[k]), 0);
        if (fsum > 0) skipped.push({ line: i + 1, storeCode, sku, forecast: +fsum.toFixed(2), raw: (r[1] || '') + ' | ' + (r[3] || '') + ' | ' + (r[5] || '') });
        continue;
      }
      const rec = {
        area: String(r[SOND_COL.area] || '').trim(),
        storeCode, storeName: String(r[SOND_COL.storeName] || '').trim(),
        sku, desc: String(r[SOND_COL.desc] || '').trim(),
        vendor: String(r[SOND_COL.vendor] || '').trim(),
        category: String(r[SOND_COL.category] || '').trim(),
        skuStatus: String(r[SOND_COL.skuStatus] || '').trim(),
        sts: String(r[SOND_COL.sts] || '').trim(),
        m: {}
      };
      let tf = 0, tr = 0;
      for (const mo of SOND_MONTHS) {
        const f = sondNum(r[mo.fc]), rc = sondNum(r[mo.rc]);
        rec.m[mo.key] = { f, r: rc };
        tf += f; tr += rc;
      }
      // Percentages are always recomputed, never read from the sheet's % columns.
      // Totals come from the sheet's own Total columns (Z / AA) — these are the
      // figures the business reconciles against. The summed months are kept alongside
      // for diagnostics, because the two disagree on some rows.
      rec.sumF = tf; rec.sumR = tr;
      rec.totalF = sondNum(r[SOND_COL.totFc]);
      rec.totalR = sondNum(r[SOND_COL.totRc]);
      rows.push(rec);
    }
    const grand = rows.reduce((a, x) => a + x.sumF, 0);
    const sheetGrand = rows.reduce((a, x) => a + x.totalF, 0);
    // Where do the summed months diverge from the sheet total? Report the worst offenders.
    let divRows = 0, zeroZ = 0;
    const divSample = [];
    rows.forEach(x => {
      const d = +(x.sumF - x.totalF).toFixed(2);
      if (Math.abs(d) > 0.5) {
        divRows++;
        if (x.totalF === 0 && x.sumF > 0) zeroZ++;
        if (divSample.length < 8) divSample.push(x.storeName + '/' + x.sku +
          ' months=' + SOND_MONTHS.map(m => x.m[m.key].f).join('+') + '=' + x.sumF.toFixed(2) + ' Z=' + x.totalF.toFixed(2));
      }
    });
    console.log('[SOND] rows where months != sheet total: ' + divRows + ' of ' + rows.length +
      '  (of those, Z is zero on ' + zeroZ + ')');
    divSample.forEach(s => console.log('[SOND]   diverge: ' + s));
    cache.sond.divergence = { rows: divRows, zeroTotalRows: zeroZ, sample: divSample };
    cache.sond = { ready: true, rows, tab, tabs, skipped, lastRefresh: new Date().toISOString(), error: null, loading: true };
    console.log('[SOND] loaded ' + rows.length + ' rows from tab "' + tab + '" of ' + tabs.length +
      ' (' + tabs.join(', ') + ') in ' + (Date.now() - t0) + 'ms');
    console.log('[SOND] total forecast: sheet col Z=' + sheetGrand.toFixed(2) + ' (used)  summed months=' + grand.toFixed(2) +
      '  skipped rows carrying forecast=' + skipped.length);
    // Per-area totals, to compare against the raw sheet at a glance
    const byArea = {};
    rows.forEach(x => { byArea[x.area] = (byArea[x.area] || 0) + x.totalF; });
    Object.keys(byArea).sort().forEach(a => console.log('[SOND]   area ' + a + ': ' + byArea[a].toFixed(2)));
    // Duplicate store+SKU rows would inflate every total — check explicitly
    const seen = new Map();
    let dupRows = 0, dupForecast = 0;
    const dupSample = [];
    rows.forEach(x => {
      const k = x.storeCode + '|' + x.sku;
      if (seen.has(k)) {
        dupRows++; dupForecast += x.totalF;
        if (dupSample.length < 8) dupSample.push(x.storeName + ' / ' + x.sku + ' (' + x.totalF.toFixed(2) + ')');
      } else seen.set(k, true);
    });
    console.log('[SOND] duplicate store+SKU rows: ' + dupRows + '  forecast in duplicates: ' + dupForecast.toFixed(2));
    if (dupSample.length) console.log('[SOND]   dup sample: ' + dupSample.join(', '));
    // Top stores, so a single store can be compared against the raw sheet
    const byStore = {};
    rows.forEach(x => { const k = x.storeName || x.storeCode; byStore[k] = (byStore[k] || 0) + x.totalF; });
    Object.entries(byStore).sort((a, b) => b[1] - a[1]).slice(0, 12)
      .forEach(([n, v]) => console.log('[SOND]   store ' + n + ': ' + v.toFixed(2)));
    cache.sond.dups = { rows: dupRows, forecast: sond2(dupForecast), sample: dupSample };
  } catch (e) {
    cache.sond.error = e.message;
    cache.sond.ready = cache.sond.rows.length > 0;
    console.warn('[SOND] load failed:', e.message);
  } finally {
    cache.sond.loading = false;
  }
}

function sondFiltered(req) {
  const q = req.query || {};
  const s = sessions[q.token || ''];
  let rows = cache.sond.rows;
  const area = (q.area || '').trim();
  // Store accepts a single code or a comma-separated list, so SOND can be sliced to
  // "the three stores I'm reviewing" without one request per store.
  const storeList = (q.store || '').split(',').map(x => x.trim()).filter(Boolean);
  const storeSet = storeList.length ? new Set(storeList) : null;
  const vendor = (q.vendor || '').trim();
  const category = (q.category || '').trim();
  const search = (q.search || '').trim().toLowerCase();
  // Area lock for non-admins, applied only when their area exists in the SOND sheet
  let lock = '';
  if (s && !s.isAdmin && s.area) {
    const areas = new Set(cache.sond.rows.map(r => r.area));
    if (areas.has(s.area)) lock = s.area;
  }
  const useArea = lock || area;
  return rows.filter(r =>
    (!useArea || r.area === useArea) &&
    (!storeSet || storeSet.has(r.storeCode)) &&
    (!vendor || r.vendor === vendor) &&
    (!category || r.category === category) &&
    (!search || (r.sku + ' ' + r.desc + ' ' + r.storeName + ' ' + r.vendor).toLowerCase().includes(search))
  );
}

function sondSummary(req) {
  if (!cache.sond.ready) {
    if (!cache.sond.error) loadSondData();
    return { ready: false, error: cache.sond.error || 'SOND data loading, try again shortly' };
  }
  const rows = sondFiltered(req);
  const months = SOND_MONTHS.map(mo => {
    const state = sondMonthState(mo);
    let f = 0, r = 0;
    for (const x of rows) { f += x.m[mo.key].f; r += x.m[mo.key].r; }
    f = sond2(f); r = sond2(r);
    const pct = sondPct(f, r);
    return { key: mo.key, label: mo.label, short: mo.short, state, forecast: f, received: r, pct, band: sondBand(pct, state, f, r) };
  });
  // Running totals across the network, same rule as the per-row version
  let mcf = 0, mcr = 0;
  months.forEach(m => {
    if (m.state === 'upcoming') { m.cumForecast = null; m.cumReceived = null; m.cumPct = null; m.cumBand = 'upcoming'; return; }
    mcf += m.forecast; mcr += m.received;
    m.cumForecast = sond2(mcf); m.cumReceived = sond2(mcr);
    m.cumPct = sondPct(m.cumForecast, m.cumReceived);
    m.cumBand = sondBand(m.cumPct, 'closed', m.cumForecast, m.cumReceived);
  });
  const backlogTotal = sond2(Math.max(0, mcf - mcr));
  const totF = rows.reduce((a, x) => a + x.totalF, 0);
  const totR = rows.reduce((a, x) => a + x.totalR, 0);
  // System on hand, joined from the live inventory cache on storeNumber + skuCode.
  // Counted once per store+SKU so a duplicated SOND row cannot double it.
  const invIdx = cache.storeSkuIndex || {};
  const invReady = cache.ready && Object.keys(invIdx).length > 0;
  // Resolved once per row here, then simply summed by every rollup below — the rollups
  // each re-iterate `rows`, so a shared "already counted" set would zero out later passes.
  const seenSoh = new Set();
  let sohNoPack = 0;
  for (const x of rows) {
    if (!invReady) { x._soh = null; x._po = null; x._trf = null; continue; }
    const k = x.storeCode + '|' + x.sku;
    if (seenSoh.has(k)) { x._soh = 0; x._po = 0; x._trf = 0; continue; }
    seenSoh.add(k);
    const inv = invIdx[x.storeCode + '_' + x.sku];
    // SOND is expressed in cases, so convert on-hand and incoming units with the SKU's
    // standard pack. No stdPack means pack size is unknown — contributes 0 rather than
    // a wrong number.
    if (!inv) { x._soh = 0; x._po = 0; x._trf = 0; continue; }
    const pack = Number(inv.stdPack) || 0;
    x._soh = pack > 0 ? (Number(inv.onHand) || 0) / pack : 0;
    x._po  = pack > 0 ? (Number(inv.poOrderGR) || 0) / pack : 0;
    x._trf = pack > 0 ? (Number(inv.trfOrderGR) || 0) / pack : 0;
    if (pack <= 0 && (Number(inv.onHand) || 0) !== 0) sohNoPack++;
  }
  // Per-store rollup
  const g = {};
  for (const x of rows) {
    const k = x.storeCode;
    if (!g[k]) { g[k] = { area: x.area, storeCode: x.storeCode, storeName: x.storeName, skus: 0, soh: 0, poCs: 0, trfCs: 0, totalF: 0, totalR: 0, m: {} };
      SOND_MONTHS.forEach(mo => { g[k].m[mo.key] = { f: 0, r: 0 }; }); }
    const row = g[k];
    row.skus++;
    row.soh += (x._soh || 0); row.poCs += (x._po || 0); row.trfCs += (x._trf || 0);
    row.totalF += x.totalF; row.totalR += x.totalR;
    SOND_MONTHS.forEach(mo => { row.m[mo.key].f += x.m[mo.key].f; row.m[mo.key].r += x.m[mo.key].r; });
  }
  const storeRows = Object.values(g);
  // Per-item rollup (same shape as stores, keyed by SKU across the filtered stores)
  const gi = {};
  for (const x of rows) {
    const k = x.sku;
    if (!gi[k]) { gi[k] = { sku: x.sku, desc: x.desc, vendor: x.vendor, category: x.category,
      skuStatus: x.skuStatus, sts: x.sts, stores: 0, soh: 0, poCs: 0, trfCs: 0, totalF: 0, totalR: 0, m: {} };
      SOND_MONTHS.forEach(mo => { gi[k].m[mo.key] = { f: 0, r: 0 }; }); }
    const row = gi[k];
    row.stores++;
    row.soh += (x._soh || 0); row.poCs += (x._po || 0); row.trfCs += (x._trf || 0);
    row.totalF += x.totalF; row.totalR += x.totalR;
    SOND_MONTHS.forEach(mo => { row.m[mo.key].f += x.m[mo.key].f; row.m[mo.key].r += x.m[mo.key].r; });
  }
  const finish = (row) => {
    SOND_MONTHS.forEach(mo => {
      const c = row.m[mo.key];
      c.f = sond2(c.f); c.r = sond2(c.r);
      c.pct = sondPct(c.f, c.r);
      c.band = sondBand(c.pct, sondMonthState(mo), c.f, c.r);
      c.share = row.totalF > 0 ? +((c.f / row.totalF) * 100).toFixed(1) : 0;
    });
    row.totalF = sond2(row.totalF); row.totalR = sond2(row.totalR);
    row.pct = sondPct(row.totalF, row.totalR);
    row.band = sondBand(row.pct, 'closed', row.totalF, row.totalR);
    // months where nothing was committed but stock still arrived
    row.unplanned = SOND_MONTHS.filter(mo => row.m[mo.key].f === 0 && row.m[mo.key].r > 0).map(mo => mo.short);
    // Running totals. A delivery that slipped into the next month still counts toward the
    // combined commitment, so late deliveries no longer look like over-delivery.
    // Upcoming months are excluded — their forecast is not due yet.
    let cf = 0, cr = 0;
    SOND_MONTHS.forEach(mo => {
      const c = row.m[mo.key];
      if (sondMonthState(mo) === 'upcoming') { c.cumF = null; c.cumR = null; c.cumPct = null; c.cumBand = 'upcoming'; return; }
      cf += c.f; cr += c.r;
      c.cumF = sond2(cf); c.cumR = sond2(cr);
      c.cumPct = sondPct(c.cumF, c.cumR);
      c.cumBand = sondBand(c.cumPct, 'closed', c.cumF, c.cumR);
    });
    // Cases still owed across every month due so far. Floored at zero — being ahead is
    // not a debt; the cumulative % above 100 already says that.
    row.backlog = sond2(Math.max(0, cf - cr));
    row.dueF = sond2(cf); row.dueR = sond2(cr);
    if (row.soh != null) row.soh = sond2(row.soh);   // cases, 2dp like every other quantity
    if (row.poCs != null) row.poCs = sond2(row.poCs);
    if (row.trfCs != null) row.trfCs = sond2(row.trfCs);
    // Season forecast against what is physically on hand, both in cases.
    // Positive variance = more stock on hand than the whole season calls for.
    const _soh = row.soh || 0;
    row.sohVar = sond2(_soh - row.totalF);
    row.sohCover = row.totalF > 0 ? +((_soh / row.totalF) * 100).toFixed(1) : null;
    return row;
  };
  const items = Object.values(gi).map(finish).sort((a, b) => b.totalF - a.totalF);
  // Generic rollup for the Vendor and Category views — same month matrix, different key
  const rollup = (keyFn, keyField) => {
    const gg = {};
    for (const x of rows) {
      const k = (keyFn(x) || '').trim() || '(blank)';
      if (!gg[k]) {
        gg[k] = { [keyField]: k, soh: 0, poCs: 0, trfCs: 0, totalF: 0, totalR: 0, m: {}, _sku: new Set(), _store: new Set() };
        SOND_MONTHS.forEach(mo => { gg[k].m[mo.key] = { f: 0, r: 0 }; });
      }
      const row = gg[k];
      row._sku.add(x.sku); row._store.add(x.storeCode);
      row.soh += (x._soh || 0); row.poCs += (x._po || 0); row.trfCs += (x._trf || 0);
      row.totalF += x.totalF; row.totalR += x.totalR;
      SOND_MONTHS.forEach(mo => { row.m[mo.key].f += x.m[mo.key].f; row.m[mo.key].r += x.m[mo.key].r; });
    }
    return Object.values(gg).map(row => {
      row.skus = row._sku.size; row.stores = row._store.size;
      delete row._sku; delete row._store;
      return finish(row);
    }).sort((a, b) => b.totalF - a.totalF);
  };
  const vendors = rollup(x => x.vendor, 'vendor');
  const categories = rollup(x => x.category, 'category');
  // Zero-received alert: closed or current months where forecast existed and nothing arrived
  let missed = 0, unplanned = 0, unplannedCases = 0;
  for (const x of rows) {
    let hasMissed = false, hasUnplanned = false;
    for (const mo of SOND_MONTHS) {
      const c = x.m[mo.key];
      if (c.f === 0 && c.r > 0) { hasUnplanned = true; unplannedCases += c.r; }
      if (sondMonthState(mo) === 'upcoming') continue;
      if (c.f > 0 && c.r === 0) hasMissed = true;
    }
    if (hasMissed) missed++;
    if (hasUnplanned) unplanned++;
  }
  return {
    ready: true,
    lastRefresh: cache.sond.lastRefresh,
    tab: cache.sond.tab,
    rowCount: rows.length,
    sohReady: invReady,
    diag: {
      tab: cache.sond.tab,
      tabs: cache.sond.tabs,
      sheetTotalForecast: sond2(totF),                                   // column Z — what is displayed
      summedTotalForecast: sond2(rows.reduce((a, x) => a + x.sumF, 0)),  // months added up
      divergentRows: (cache.sond.divergence || {}).rows || 0,
      divergentZeroTotal: (cache.sond.divergence || {}).zeroTotalRows || 0,
      divergentSample: (cache.sond.divergence || {}).sample || [],
      skippedRowsWithForecast: (cache.sond.skipped || []).length,
      skippedSample: (cache.sond.skipped || []).slice(0, 5),
      duplicateRows: (cache.sond.dups || {}).rows || 0,
      duplicateForecast: (cache.sond.dups || {}).forecast || 0,
      duplicateSample: (cache.sond.dups || {}).sample || []
    },
    months,
    total: { forecast: sond2(totF), received: sond2(totR), pct: sondPct(totF, totR) },
    missedSkus: missed,
    backlogTotal,
    dueForecast: sond2(mcf), dueReceived: sond2(mcr),
    unplannedSkus: unplanned,
    unplannedCases: sond2(unplannedCases),
    stores: storeRows.map(finish).sort((a, b) => b.totalF - a.totalF),
    items, vendors, categories,
    areas: [...new Set(cache.sond.rows.map(r => r.area))].filter(Boolean).sort(),
    storeList: [...new Map(cache.sond.rows.map(r => [r.storeCode, r.storeName])).entries()]
      .map(([code, name]) => ({ code, name })).sort((a, b) => a.name.localeCompare(b.name))
  };
}

app.get('/api/sond/summary', (req, res) => res.json(sondSummary(req)));

// ─── SOND ANALYSIS (store groups, expandable to SKU detail) ───────────────────
// Groups are returned alone; the SKU rows load per store on expand, so a 21k-row
// sheet does not ship to the browser up front.
function sondInvOf(x) {
  const inv = (cache.storeSkuIndex || {})[x.storeCode + '_' + x.sku];
  return inv || null;
}

// Whole-store inventory valuation (every SKU, not just the SOND ones) so the SOND
// slice can be shown as a share of the store. Memoised per cache refresh — this walks
// all ~213k rows and the analysis tab is opened repeatedly.
const storeValMemo = { key: null, map: null };
function storeValuationMap() {
  const key = cache.lastRefresh || '';
  if (storeValMemo.key === key && storeValMemo.map) return storeValMemo.map;
  const map = {};
  for (const r of (cache.rows || [])) {
    const k = (r.storeNumber || '').toString().trim();
    map[k] = (map[k] || 0) + (Number(r.onHandValue) || 0);
  }
  storeValMemo.key = key; storeValMemo.map = map;
  return map;
}

function sondAnalysisData(req) {
  if (!cache.sond.ready) return { ready: false, error: cache.sond.error || 'SOND data loading' };
  const rows = sondFiltered(req);
  const invReady = cache.ready && Object.keys(cache.storeSkuIndex || {}).length > 0;
  const g = {};
  const seen = new Set();
  for (const x of rows) {
    const k = x.storeCode;
    if (!g[k]) g[k] = { area: x.area, storeCode: x.storeCode, storeName: x.storeName,
      skus: 0, soh: 0, poCs: 0, trfCs: 0, incomingCs: 0, incomingVal: 0,
      valuation: 0, matched: 0, seasonF: 0, seasonR: 0 };
    const row = g[k];
    const dedupe = k + '|' + x.sku;
    if (seen.has(dedupe)) continue;       // duplicated sheet rows must not double-count
    seen.add(dedupe);
    row.skus++;
    row.seasonF += x.totalF; row.seasonR += x.totalR;   // sheet columns Z / AA
    const inv = sondInvOf(x);
    if (inv) {
      row.matched++;
      const pack = Number(inv.stdPack) || 0;
      if (pack > 0) row.soh += (Number(inv.onHand) || 0) / pack;   // cases
      row.valuation += Number(inv.onHandValue) || 0;
      // Incoming = PO + TRF, in cases and in peso value, same source as the matrix views
      if (pack > 0) row.incomingCs += ((Number(inv.poOrderGR) || 0) + (Number(inv.trfOrderGR) || 0)) / pack;
      row.incomingVal += (Number(inv.poValue) || 0) + (Number(inv.trfValue) || 0);
    }
  }
  const svm = storeValuationMap();
  const stores = Object.values(g).map(r => {
    r.soh = sond2(r.soh);
    r.valuation = Math.round(r.valuation);
    r.storeTotalVal = Math.round(svm[r.storeCode] || 0);
    r.pctOfTotal = r.storeTotalVal > 0 ? +((r.valuation / r.storeTotalVal) * 100).toFixed(2) : null;
    r.seasonF = sond2(r.seasonF); r.seasonR = sond2(r.seasonR);
    r.seasonPct = sondPct(r.seasonF, r.seasonR);
    r.seasonBand = sondBand(r.seasonPct, 'closed', r.seasonF, r.seasonR);
    // On hand against season forecast — both in cases
    r.sohPct = r.seasonF > 0 ? +((r.soh / r.seasonF) * 100).toFixed(1) : null;
    r.incomingCs = sond2(r.incomingCs);
    r.incomingVal = Math.round(r.incomingVal);
    return r;
  });
  // Honour the table's current sort when the client passes sortKey/sortDir; default to
  // valuation descending (matches the on-screen default) when none is specified.
  const sortKey = (req.query.sortKey || 'valuation').toString();
  const sortDir = (req.query.sortDir || 'desc').toString() === 'asc' ? 1 : -1;
  stores.sort((a, b) => {
    const av = a[sortKey], bv = b[sortKey];
    const an = (av == null || av === ''), bn = (bv == null || bv === '');
    if (an && bn) return 0;
    if (an) return 1;
    if (bn) return -1;
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * sortDir;
    return String(av).localeCompare(String(bv)) * sortDir;
  });
  const sumVal = stores.reduce((a, r) => a + r.valuation, 0);
  const sumStoreTotal = stores.reduce((a, r) => a + r.storeTotalVal, 0);
  return {
    ready: true, invReady,
    stores,
    totals: {
      stores: stores.length,
      skus: stores.reduce((a, r) => a + r.skus, 0),
      soh: sond2(stores.reduce((a, r) => a + r.soh, 0)),
      valuation: Math.round(sumVal),
      seasonF: sond2(stores.reduce((a, r) => a + r.seasonF, 0)),
      seasonR: sond2(stores.reduce((a, r) => a + r.seasonR, 0)),
      seasonPct: sondPct(stores.reduce((a, r) => a + r.seasonF, 0), stores.reduce((a, r) => a + r.seasonR, 0)),
      incomingCs: sond2(stores.reduce((a, r) => a + (r.incomingCs || 0), 0)),
      incomingVal: Math.round(stores.reduce((a, r) => a + (r.incomingVal || 0), 0)),
      storeTotalVal: Math.round(sumStoreTotal),
      pctOfTotal: sumStoreTotal > 0 ? +((sumVal / sumStoreTotal) * 100).toFixed(2) : null
    }
  };
}

app.get('/api/sond/analysis', (req, res) => res.json(sondAnalysisData(req)));

function sondAnalysisSkus(req, store) {
  const rows = sondFiltered(req).filter(x => x.storeCode === store);
  const seen = new Set();
  const out = [];
  for (const x of rows) {
    if (seen.has(x.sku)) continue;
    seen.add(x.sku);
    const inv = sondInvOf(x);
    let seasonF = 0, seasonR = 0, dueF = 0, dueR = 0;
    SOND_MONTHS.forEach(mo => {
      seasonF += x.m[mo.key].f; seasonR += x.m[mo.key].r;
      if (sondMonthState(mo) !== 'upcoming') { dueF += x.m[mo.key].f; dueR += x.m[mo.key].r; }
    });
    let qtyCases = null;
    if (inv) {
      const pack = Number(inv.stdPack) || 0;
      qtyCases = pack > 0 ? +((Number(inv.onHand) || 0) / pack).toFixed(2) : null;
    }
    out.push({
      sku: x.sku, desc: x.desc, vendor: x.vendor, category: x.category,
      abc: inv ? (inv.abc || 'C') : null,
      onHand: inv ? inv.onHand : null,
      qtyCases,
      invValue: inv ? Math.round(inv.onHandValue || 0) : null,
      daysCover: inv && inv.skuDaysCover != null ? Math.round(inv.skuDaysCover) : null,
      p8ave: inv ? inv.p8ave : null,
      status: inv ? statusLabel(inv.status) : null,
      poOrderGR: inv ? inv.poOrderGR : null,
      trfOrderGR: inv ? inv.trfOrderGR : null,
      seasonF: sond2(x.totalF), seasonR: sond2(x.totalR),
      pct: sondPct(x.totalF, x.totalR),
      backlog: sond2(Math.max(0, dueF - dueR)),
      // On hand against season forecast, same rule as the group table
      sohPct: (qtyCases != null && x.totalF > 0) ? +((qtyCases / x.totalF) * 100).toFixed(1) : null,
      inInventory: !!inv
    });
  }
  out.sort((a, b) => (b.invValue || 0) - (a.invValue || 0));
  return out;
}

app.get('/api/sond/analysis/skus', (req, res) => {
  if (!cache.sond.ready) return res.json({ ready: false, error: 'SOND data loading' });
  const store = (req.query.store || '').trim();
  if (!store) return res.status(400).json({ error: 'store required' });
  res.json({ ready: true, store, rows: sondAnalysisSkus(req, store) });
});

// SOND Analysis export — sheet 1 the store summary, sheet 2 every SKU grouped under
// its store's summary row. Styling matches the other SOND exports.
app.get('/api/sond/analysis/export-xlsx', async (req, res) => {
  try {
    const d = sondAnalysisData(req);
    if (!d.ready) return res.status(503).send(d.error || 'SOND data not ready');
    const DARK_GREEN = 'FF1B5E20', TEAL = 'FF1B7F78', GREY = 'FFECEFF1';
    const thin = { style: 'thin', color: { argb: 'FFBDBDBD' } };
    const border = { top: thin, bottom: thin, left: thin, right: thin };
    const bandFill = (pct) => {
      if (pct == null) return null;
      if (pct > 120) return 'FFBBDEFB';
      if (pct >= 100) return 'FFC8E6C9';
      if (pct >= 90) return 'FFFFF3C4';
      return 'FFFFCDD2';
    };
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const scope = req.query.area ? 'Area: ' + req.query.area : 'All areas';

    const wb = new ExcelJS.Workbook();
    wb.creator = 'CAMANAVA Inventory Dashboard';
    wb.created = new Date();

    // Shared header block: merged title, context line, then column headers
    const header = (ws, cols, subtitle, skipColHeaders) => {
      ws.mergeCells(1, 1, 1, cols.length);
      const t = ws.getCell(1, 1);
      t.value = 'CAMANAVA SOND Forecast Status (SOND Analysis)';
      t.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 15 };
      t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      t.alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getRow(1).height = 30;
      ws.mergeCells(2, 1, 2, cols.length);
      const s = ws.getCell(2, 1);
      s.value = subtitle;
      s.font = { italic: true, size: 10, color: { argb: 'FF37474F' } };
      s.alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getRow(2).height = 20;
      cols.forEach(([label, , width], i) => {
        ws.getColumn(i + 1).width = width;
        if (skipColHeaders) return;     // Per Item repeats headers inside each store block
        const c = ws.getCell(3, i + 1);
        c.value = label;
        c.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
        c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        c.border = border;
      });
      if (!skipColHeaders) ws.getRow(3).height = 24;
    };

    // ── Sheet 1: per store
    const sCols = [
      ['Area', 'area', 18], ['Store Code', 'storeCode', 12], ['Store Name', 'storeName', 30],
      ['No. of SKUs', 'skus', 12], ['System On Hand (CS)', 'soh', 18], ['Valuation', 'valuation', 18],
      ['Season Forecast', 'seasonF', 16], ['Season Received', 'seasonR', 16], ['%', 'seasonPct', 10],
      ['% On Hand vs Fcst', 'sohPct', 15],
      ['Incoming Order (CS)', 'incomingCs', 16], ['Incoming Order Value', 'incomingVal', 18],
      ['% of Total Val.', 'pctOfTotal', 15]
    ];
    const ws1 = wb.addWorksheet('SOND Analysis');
    // Store summary rows are at outline level 0; their SKUs sit at level 1, so Excel's
    // left-margin +/- buttons collapse each store's items to just the store row.
    ws1.properties.outlineProperties = { summaryBelow: false, summaryRight: false };
    header(ws1, sCols, 'As of ' + today + '  |  ' + scope + '  |  ' + d.totals.stores + ' stores  |  ' +
      d.totals.skus.toLocaleString() + ' SKUs  |  Valuation ₱' + d.totals.valuation.toLocaleString() +
      '  |  ' + (d.totals.pctOfTotal == null ? '-' : d.totals.pctOfTotal + '%') + ' of total inventory value  |  ' +
      'Click the +/- at the left margin to expand each store’s SKUs');
    // Item columns for the grouped detail block beneath each store
    const iCols = [
      ['SKU', 'sku', 14], ['Description', 'desc', 38], ['Vendor', 'vendor', 30], ['Category', 'category', 12],
      ['ABC', 'abc', 7], ['On Hand', 'onHand', 11], ['Qty in Cases', 'qtyCases', 13], ['Inv Value', 'invValue', 15],
      ['Days Cover', 'daysCover', 12], ['P8 Ave/Week', 'p8ave', 13], ['Status', 'status', 15],
      ['PO On Order', 'poOrderGR', 12], ['Trf On Order', 'trfOrderGR', 12],
      ['Season Fcst', 'seasonF', 13], ['Season Recd', 'seasonR', 13], ['%', 'pct', 9],
      ['% On Hand vs Fcst', 'sohPct', 15], ['Backlog', 'backlog', 12]
    ];
    let r1 = 4;
    d.stores.forEach(s => {
      const vals = [s.area, s.storeCode, s.storeName, s.skus, s.soh, s.valuation, s.seasonF, s.seasonR,
                    s.seasonPct == null ? null : s.seasonPct / 100,
                    s.sohPct == null ? null : s.sohPct / 100,
                    s.incomingCs || 0, s.incomingVal || 0,
                    s.pctOfTotal == null ? null : s.pctOfTotal / 100];
      vals.forEach((v, i) => {
        const c = ws1.getCell(r1, i + 1);
        c.value = v == null ? '—' : v;
        c.border = border;
        if (i === 3) c.numFmt = '#,##0';
        if (i === 4 || i === 6 || i === 7 || i === 10) c.numFmt = '#,##0.##';
        if (i === 5) { c.numFmt = '₱#,##0'; c.font = { color: { argb: 'FF1B5E20' }, bold: true }; }
        if (i === 8) { c.numFmt = '0.0%'; const f = bandFill(s.seasonPct); if (f) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: f } }; }
        if (i === 9) { c.numFmt = '0.0%'; c.font = { color: { argb: (s.sohPct != null && s.sohPct >= 100) ? 'FF1B5E20' : 'FFC62828' }, bold: true }; }
        if (i === 11) { c.numFmt = '₱#,##0'; c.font = { color: { argb: 'FF1B5E20' }, bold: true }; }
        if (i === 12) c.numFmt = '0.00%';
      });
      r1++;
      // Item sub-header (level 1 — collapses with the SKU rows below it)
      iCols.forEach(([label], i) => {
        const c = ws1.getCell(r1, i + 1);
        c.value = label;
        c.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2E5E3A' } };
        c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        c.border = border;
      });
      ws1.getRow(r1).outlineLevel = 1;
      r1++;
      // SKU rows, also at outline level 1 — each store's detail collapses together
      const skus = sondAnalysisSkus(req, s.storeCode);
      skus.forEach(k => {
        const vals = [k.sku, k.desc, k.vendor, k.category, k.abc, k.onHand, k.qtyCases, k.invValue,
                      k.daysCover, k.p8ave, k.status, k.poOrderGR, k.trfOrderGR,
                      k.seasonF, k.seasonR, k.pct == null ? null : k.pct / 100,
                      k.sohPct == null ? null : k.sohPct / 100, k.backlog];
        vals.forEach((v, i) => {
          const c = ws1.getCell(r1, i + 1);
          c.value = (v == null || v === '') ? '—' : v;
          c.border = border;
          if ([5, 8, 9, 11, 12].indexOf(i) >= 0) c.numFmt = '#,##0';
          if ([6, 9, 13, 14, 17].indexOf(i) >= 0) c.numFmt = '#,##0.##';
          if (i === 7) c.numFmt = '₱#,##0';
          if (i === 15) { c.numFmt = '0.0%'; const f = bandFill(k.pct); if (f) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: f } }; }
          if (i === 16) { c.numFmt = '0.0%'; c.font = { bold: true, color: { argb: (k.sohPct != null && k.sohPct >= 100) ? 'FF1B5E20' : 'FFC62828' } }; }
          if (i === 17 && k.backlog > 0) c.font = { bold: true, color: { argb: 'FFC62828' } };
          if (!k.inInventory) c.fill = c.fill || { type: 'pattern', pattern: 'solid', fgColor: { argb: GREY } };
        });
        ws1.getRow(r1).outlineLevel = 1;
        r1++;
      });
    });
    const tsohPct = (() => {
      const f = d.stores.reduce((a, s) => a + (s.seasonF || 0), 0);
      const o = d.stores.reduce((a, s) => a + (s.soh || 0), 0);
      return f > 0 ? +((o / f) * 100).toFixed(1) : null;
    })();
    const tr = ws1.getRow(r1);
    [['TOTAL (' + d.totals.stores + ' stores)', 1], [d.totals.skus, 4], [d.totals.soh, 5], [d.totals.valuation, 6],
     [d.totals.seasonF, 7], [d.totals.seasonR, 8],
     [d.totals.seasonPct == null ? null : d.totals.seasonPct / 100, 9],
     [tsohPct == null ? null : tsohPct / 100, 10],
     [d.totals.incomingCs || 0, 11], [d.totals.incomingVal || 0, 12],
     [d.totals.pctOfTotal == null ? null : d.totals.pctOfTotal / 100, 13]].forEach(([v, col]) => {
      const c = ws1.getCell(r1, col);
      c.value = v == null ? '—' : v;
      if (col === 4) c.numFmt = '#,##0';
      if (col === 5 || col === 7 || col === 8 || col === 11) c.numFmt = '#,##0.##';
      if (col === 6 || col === 12) c.numFmt = '₱#,##0';
      if (col === 9 || col === 10) c.numFmt = '0.0%';
      if (col === 13) c.numFmt = '0.00%';
    });
    for (let i = 1; i <= sCols.length; i++) {
      const c = ws1.getCell(r1, i);
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      c.border = border;
    }
    tr.height = 20;
    ws1.views = [{ state: 'frozen', ySplit: 3 }];
    ws1.autoFilter = { from: { row: 3, column: 1 }, to: { row: 3, column: sCols.length } };

    const fname = 'CAMANAVA_SOND_Analysis_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    await wb.xlsx.write(res);
    res.end();
  } catch (e) {
    console.error('[SOND analysis export]', e.message);
    res.status(500).send('Export failed: ' + e.message);
  }
});

// Styled XLSX export — one sheet per view, matching the on-screen month matrix.
const SOND_VIEW_DEFS = {
  item:     { label: 'Per Items',      key: 'items',      cols: [['SKU','sku',14],['Description','desc',36],['Vendor','vendor',30],['Category','category',12],['SKU Status','skuStatus',11],['STS Tagging','sts',12],['Stores','stores',9],['System On Hand (CS)','soh',15],['PO On Order (CS)','poCs',15],['TRF On Order (CS)','trfCs',15]] },
  store:    { label: 'Per Store',      key: 'stores',     cols: [['Area','area',18],['Store Code','storeCode',12],['Store','storeName',30],['SKUs','skus',9],['System On Hand (CS)','soh',15],['PO On Order (CS)','poCs',15],['TRF On Order (CS)','trfCs',15]] },
  vendor:   { label: 'Per Vendor',     key: 'vendors',    cols: [['Vendor','vendor',38],['SKUs','skus',9],['Stores','stores',9],['System On Hand (CS)','soh',15],['PO On Order (CS)','poCs',15],['TRF On Order (CS)','trfCs',15]] },
  category: { label: 'Per Category',   key: 'categories', cols: [['Category','category',20],['SKUs','skus',9],['Stores','stores',9]] }
};

app.get('/api/sond/export-xlsx', async (req, res) => {
  try {
    const d = sondSummary(req);
    if (!d.ready) return res.status(503).send(d.error || 'SOND data not ready');
    const view = SOND_VIEW_DEFS[req.query.view] ? req.query.view : 'item';
    const def = SOND_VIEW_DEFS[view];
    const rows = d[def.key] || [];
    const DARK_GREEN = 'FF1B5E20';
    const MONTH_FILL = { aug: 'FFC62828', sep: 'FF2E7D32', oct: 'FF7CB342', nov: 'FFF9A825', dec: 'FF1565C0' };
    const BAND_FILL = { met: 'FFC8E6C9', close: 'FFFFF3C4', short: 'FFFFCDD2', over: 'FFBBDEFB', unplanned: 'FFE1BEE7', upcoming: 'FFF5F5F5', none: 'FFF5F5F5' };
    const thin = { style: 'thin', color: { argb: 'FFBDBDBD' } };
    const border = { top: thin, bottom: thin, left: thin, right: thin };

    const wb = new ExcelJS.Workbook();
    wb.creator = 'CAMANAVA Inventory Dashboard';
    wb.created = new Date();
    const ws = wb.addWorksheet('SOND ' + def.label);
    const nLead = def.cols.length;
    const nCols = nLead + d.months.length * 4 + 1 + 3 + 2;   // 4/month + backlog + grand total + fcst-vs-on-hand

    // Row 1 — title
    ws.mergeCells(1, 1, 1, nCols);
    const t = ws.getCell(1, 1);
    t.value = 'CAMANAVA SOND Forecast Status (' + def.label + ')';
    t.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 15, name: 'Calibri' };
    t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    t.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(1).height = 30;

    // Row 2 — context line
    ws.mergeCells(2, 1, 2, nCols);
    const sub = ws.getCell(2, 1);
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const scope = (req.query.area ? 'Area: ' + req.query.area : 'All areas');
    sub.value = 'As of ' + today + '  |  ' + scope + '  |  Season forecast ' + d.total.forecast.toLocaleString() +
      ' cases, received ' + d.total.received.toLocaleString() + ' cases (' + (d.total.pct == null ? '—' : d.total.pct + '%') +
      ')  |  Target 100%  |  Unplanned deliveries: ' + d.unplannedSkus;
    sub.font = { italic: true, size: 10, color: { argb: 'FF37474F' } };
    sub.alignment = { vertical: 'middle', horizontal: 'center' };
    ws.getRow(2).height = 20;

    // Row 3 — month group header, Row 4 — sub header
    let c = 1;
    def.cols.forEach(([h]) => {
      ws.mergeCells(3, c, 4, c);
      const cell = ws.getCell(3, c);
      cell.value = h;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = border;
      ws.getColumn(c).width = def.cols[c - 1][2];
      c++;
    });
    d.months.forEach(m => {
      ws.mergeCells(3, c, 3, c + 3);
      const g = ws.getCell(3, c);
      g.value = m.label + (m.state === 'current' ? ' (in progress)' : (m.state === 'upcoming' ? ' (upcoming)' : ''));
      g.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
      g.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: MONTH_FILL[m.key] } };
      g.alignment = { vertical: 'middle', horizontal: 'center' };
      g.border = border;
      ['Forecast', 'Received', 'Received %', 'Cum %'].forEach((lbl, i) => {
        const h = ws.getCell(4, c + i);
        h.value = lbl;
        h.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
        h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: MONTH_FILL[m.key] } };
        h.alignment = { vertical: 'middle', horizontal: 'center' };
        h.border = border;
        ws.getColumn(c + i).width = 13;
      });
      c += 4;
    });
    // Backlog sits between the months and the grand total, matching the on-screen table
    ws.mergeCells(3, c, 4, c);
    const bkh = ws.getCell(3, c);
    bkh.value = 'Backlog';
    bkh.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    bkh.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC62828' } };
    bkh.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    bkh.border = border;
    ws.getColumn(c).width = 12;
    c += 1;
    ws.mergeCells(3, c, 3, c + 2);
    const gt = ws.getCell(3, c);
    gt.value = 'Grand Total';
    gt.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    gt.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    gt.alignment = { vertical: 'middle', horizontal: 'center' };
    gt.border = border;
    ['Total Forecast', 'Total Received', 'Received %'].forEach((lbl, i) => {
      const h = ws.getCell(4, c + i);
      h.value = lbl;
      h.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
      h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
      h.alignment = { vertical: 'middle', horizontal: 'center' };
      h.border = border;
      ws.getColumn(c + i).width = 15;
    });
    c += 3;
    // Forecast vs On Hand group
    ws.mergeCells(3, c, 3, c + 1);
    const vh = ws.getCell(3, c);
    vh.value = 'Forecast vs On Hand';
    vh.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    vh.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF6A3FB5' } };
    vh.alignment = { vertical: 'middle', horizontal: 'center' };
    vh.border = border;
    ['Variance (CS)', 'On Hand %'].forEach((lbl, i) => {
      const h = ws.getCell(4, c + i);
      h.value = lbl;
      h.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
      h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF6A3FB5' } };
      h.alignment = { vertical: 'middle', horizontal: 'center' };
      h.border = border;
      ws.getColumn(c + i).width = 14;
    });
    ws.getRow(3).height = 22;
    ws.getRow(4).height = 20;

    // Data rows
    let r = 5;
    rows.forEach(row => {
      let cc = 1;
      def.cols.forEach(([, key]) => {
        const cell = ws.getCell(r, cc);
        cell.value = row[key] == null ? '' : row[key];
        if (typeof row[key] === 'number') cell.numFmt = (key === 'soh') ? '#,##0.##' : '#,##0';
        cell.border = border;
        cc++;
      });
      d.months.forEach(m => {
        const mc = row.m[m.key];
        const f = ws.getCell(r, cc); f.value = mc.f; f.numFmt = '#,##0.##'; f.border = border;
        const rc = ws.getCell(r, cc + 1); rc.value = mc.r; rc.numFmt = '#,##0.##'; rc.border = border;
        const pc = ws.getCell(r, cc + 2);
        if (mc.f === 0 && mc.r > 0) { pc.value = 'Unplanned'; pc.font = { bold: true, color: { argb: 'FF6A1B9A' } }; }
        else if (mc.f === 0) { pc.value = 'No forecast'; pc.font = { italic: true, color: { argb: 'FF9E9E9E' }, size: 9 }; }
        else { pc.value = (mc.pct || 0) / 100; pc.numFmt = '0.0%'; }   // real percentage
        pc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BAND_FILL[mc.band] || 'FFFFFFFF' } };
        pc.alignment = { horizontal: 'right' };
        pc.border = border;
        const cum = ws.getCell(r, cc + 3);
        if (mc.cumPct == null) { cum.value = '—'; cum.font = { italic: true, color: { argb: 'FF9E9E9E' }, size: 9 }; }
        else { cum.value = mc.cumPct / 100; cum.numFmt = '0.0%'; cum.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BAND_FILL[mc.cumBand] || 'FFFFFFFF' } }; }
        cum.alignment = { horizontal: 'right' };
        cum.border = border;
        cc += 4;
      });
      const bk = ws.getCell(r, cc);
      bk.value = row.backlog || 0; bk.numFmt = '#,##0.##'; bk.border = border;
      if (row.backlog > 0) { bk.font = { bold: true, color: { argb: 'FFC62828' } }; bk.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCDD2' } }; }
      cc += 1;
      const tf = ws.getCell(r, cc); tf.value = row.totalF; tf.numFmt = '#,##0.##'; tf.border = border;
      const tr = ws.getCell(r, cc + 1); tr.value = row.totalR; tr.numFmt = '#,##0.##'; tr.border = border;
      const tp = ws.getCell(r, cc + 2);
      if (row.totalF === 0) { tp.value = 'No forecast'; tp.font = { italic: true, color: { argb: 'FF9E9E9E' }, size: 9 }; }
      else { tp.value = (row.pct || 0) / 100; tp.numFmt = '0.0%'; tp.font = { bold: true }; }
      tp.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BAND_FILL[row.band] || 'FFFFFFFF' } };
      tp.border = border;
      const vv = ws.getCell(r, cc + 3);
      vv.value = row.sohVar == null ? 0 : row.sohVar;
      vv.numFmt = '+#,##0.##;-#,##0.##;0';
      vv.font = { color: { argb: (row.sohVar || 0) < 0 ? 'FFC62828' : 'FF1B5E20' }, bold: true };
      vv.border = border;
      const vc = ws.getCell(r, cc + 4);
      if (row.sohCover == null) { vc.value = '—'; vc.font = { italic: true, color: { argb: 'FF9E9E9E' }, size: 9 }; }
      else { vc.value = row.sohCover / 100; vc.numFmt = '0.0%'; }
      vc.border = border;
      r++;
    });

    // Totals row
    const totRow = r;
    ws.mergeCells(totRow, 1, totRow, nLead);
    const tl = ws.getCell(totRow, 1);
    tl.value = 'TOTAL (' + rows.length + ' ' + def.label.replace('Per ', '').toLowerCase() + ')';
    tl.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    tl.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: DARK_GREEN } };
    tl.alignment = { horizontal: 'left', indent: 1 };
    tl.border = border;
    let tc = nLead + 1;
    d.months.forEach(m => {
      const f = ws.getCell(totRow, tc); f.value = m.forecast; f.numFmt = '#,##0.##';
      const rr = ws.getCell(totRow, tc + 1); rr.value = m.received; rr.numFmt = '#,##0.##';
      const pp = ws.getCell(totRow, tc + 2);
      if (m.forecast === 0) pp.value = '—'; else { pp.value = (m.pct || 0) / 100; pp.numFmt = '0.0%'; }
      [f, rr, pp].forEach(x => { x.font = { bold: true }; x.border = border;
        x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F5E9' } }; });
      const cu = ws.getCell(totRow, tc + 3);
      if (m.cumPct == null) cu.value = '—'; else { cu.value = m.cumPct / 100; cu.numFmt = '0.0%'; }
      cu.font = { bold: true }; cu.border = border;
      cu.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F5E9' } };
      tc += 4;
    });
    const bkt = ws.getCell(totRow, tc); bkt.value = d.backlogTotal || 0; bkt.numFmt = '#,##0.##';
    bkt.font = { bold: true, color: { argb: 'FFC62828' } }; bkt.border = border;
    bkt.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCDD2' } };
    tc += 1;
    const gf = ws.getCell(totRow, tc); gf.value = d.total.forecast; gf.numFmt = '#,##0.##';
    const gr = ws.getCell(totRow, tc + 1); gr.value = d.total.received; gr.numFmt = '#,##0.##';
    const gp = ws.getCell(totRow, tc + 2); gp.value = (d.total.pct || 0) / 100; gp.numFmt = '0.0%';
    [gf, gr, gp].forEach(x => { x.font = { bold: true }; x.border = border;
      x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC8E6C9' } }; });
    ws.getRow(totRow).height = 20;

    // Visuals: data bars on the season totals, so volume is readable at a glance
    if (rows.length) {
      const colLetter = (n) => { let s = ''; while (n > 0) { const m2 = (n - 1) % 26; s = String.fromCharCode(65 + m2) + s; n = Math.floor((n - 1) / 26); } return s; };
      const fCol = colLetter(nLead + d.months.length * 4 + 2);
      const rCol = colLetter(nLead + d.months.length * 4 + 3);
      // dataBar needs an explicit cfvo range or ExcelJS throws while writing
      const bar = (argb) => ({ type: 'dataBar', gradient: false, color: { argb },
        cfvo: [{ type: 'min' }, { type: 'max' }], minLength: 0, maxLength: 100 });
      ws.addConditionalFormatting({ ref: fCol + '5:' + fCol + (totRow - 1), rules: [bar('FF1B5E20')] });
      ws.addConditionalFormatting({ ref: rCol + '5:' + rCol + (totRow - 1), rules: [bar('FF1565C0')] });
    }

    // Legend
    const legRow = totRow + 2;
    ws.getCell(legRow, 1).value = 'Legend:';
    ws.getCell(legRow, 1).font = { bold: true, size: 10 };
    [['Met (100%+)', 'met'], ['Close (90-99%)', 'close'], ['Short (<90%)', 'short'],
     ['Over-delivered (>120%)', 'over'], ['Unplanned (no forecast)', 'unplanned'], ['Upcoming month', 'upcoming']]
      .forEach(([lbl, band], i) => {
        const cell = ws.getCell(legRow, 2 + i);
        cell.value = lbl;
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BAND_FILL[band] } };
        cell.font = { size: 9 };
        cell.alignment = { horizontal: 'center' };
        cell.border = border;
      });

    ws.views = [{ state: 'frozen', xSplit: nLead, ySplit: 4 }];
    ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4, column: nCols } };

    const fname = 'CAMANAVA_SOND_' + def.label.replace(/\s+/g, '_') + '_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="' + fname + '"');
    await wb.xlsx.write(res);
    res.end();
  } catch (e) {
    console.error('[SOND export]', e.message);
    res.status(500).send('Export failed: ' + e.message);
  }
});

app.post('/api/sond/reload', async (req, res) => {
  await loadSondData();
  res.json({ ok: !cache.sond.error, error: cache.sond.error, rows: cache.sond.rows.length, lastRefresh: cache.sond.lastRefresh });
});

// ─── AI ASSISTANT ─────────────────────────────────────────────────────────────
// Builds a compact JSON snapshot of the currently-filtered dataset so the model
// can answer questions without receiving 10k+ rows.
function buildAiContext(rows, filters, topCount) {
  topCount = topCount || AI_TOP_N;
  const areaLabel = filters.area || 'ALL AREAS';
  const storeCount = new Set(rows.map(r => r.storeNumber)).size;
  const totalSKUs = rows.length;
  const totalValue = rows.reduce((s, r) => s + (r.onHandValue || 0), 0);
  const totalPO = rows.reduce((s, r) => s + (r.poValue || 0), 0);
  const totalTRF = rows.reduce((s, r) => s + (r.trfValue || 0), 0);
  const totalLostSales = rows.reduce((s, r) => s + (r.lostSalesPerWeek || 0), 0);
  const statusCounts = {};
  for (const r of rows) {
    const s = r.status || 'Unknown';
    statusCounts[s] = (statusCounts[s] || 0) + 1;
  }
  const storeGroups = {};
  for (const r of rows) {
    const k = r.storeNumber;
    if (!storeGroups[k]) storeGroups[k] = { store: r.storeName, area: r.area, invValue: 0, po: 0, trf: 0, critical: 0, oos: 0, aging: 0, overstock: 0, dead: 0, lostSalesWk: 0, wklySalesValue: 0 };
    const g = storeGroups[k];
    g.invValue += r.onHandValue || 0;
    g.po += r.poValue || 0;
    g.trf += r.trfValue || 0;
    g.lostSalesWk += r.lostSalesPerWeek || 0;
    g.wklySalesValue += (r.wkAveNet || 0) * (r.avgCost || 0);
    if (r.isCritical && r.merchGro !== 'P') g.critical++;
    if (r.isOutOfStock && r.merchGro !== 'P') g.oos++;
    if (r.status === 'Aging') g.aging++;
    if (r.isOverstock) g.overstock++;
    if (r.isDeadStock) g.dead++;
  }
  const stores = Object.values(storeGroups).map(g => ({
    ...g,
    invValue: Math.round(g.invValue),
    po: Math.round(g.po),
    trf: Math.round(g.trf),
    lostSalesWk: Math.round(g.lostSalesWk),
    wklySales: Math.round(g.wklySalesValue),
    daysCover: g.wklySalesValue > 0 ? Math.round((g.invValue * 7) / g.wklySalesValue) : null,
    wklySalesValue: undefined
  })).sort((a, b) => b.wklySales - a.wklySales);
  const cut = (s, n) => (s == null ? '' : String(s).slice(0, n));
  const compact = (r) => ({
    st: cut(r.storeName, 24), sk: r.skuCode, d: cut(r.skuDesc, 34),
    dp: cut(r.deptName, 18), ct: cut(r.catName, 18), sup: cut(r.supplierName, 22),
    stat: r.status, oh: r.onHand,
    dc: r.skuDaysCover != null ? Math.round(r.skuDaysCover) : null,
    ls: Math.round(r.lostSalesPerWeek || 0),
    iv: Math.round(r.onHandValue || 0),
    ws: +(r.wkAveNet || 0).toFixed(1),
    po: +r.poOrderGR || 0, trf: +r.trfOrderGR || 0
  });
  const N = topCount;
  // Single-pass bounded top-N. Avoids copying + fully sorting ~300k rows eight times,
  // which blocked the event loop for tens of seconds on Railway's shared CPU.
  function topN(filterFn, scoreFn, n) {
    const heap = [];      // kept sorted descending by score, max length n
    let cutoff = -Infinity;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (filterFn && !filterFn(r)) continue;
      const sc = scoreFn(r);
      if (heap.length === n && sc <= cutoff) continue;   // fast reject, the common case
      // binary insert
      let lo = 0, hi = heap.length;
      while (lo < hi) { const mid = (lo + hi) >> 1; if (heap[mid].s > sc) lo = mid + 1; else hi = mid; }
      heap.splice(lo, 0, { s: sc, r });
      if (heap.length > n) heap.pop();
      if (heap.length === n) cutoff = heap[heap.length - 1].s;
    }
    return heap.map(x => compact(x.r));
  }
  const topCritical  = topN(r => r.lostSalesPerWeek > 0, r => r.lostSalesPerWeek || 0, N);
  const topOOS       = topN(r => r.isOutOfStock && r.merchGro !== 'P', r => (r.wkAveNet || 0) * (r.avgCost || 0), N);
  const topOverstock = topN(r => r.isOverstock, r => r.onHandValue || 0, N);
  const topAging     = topN(r => r.status === 'Aging', r => r.onHandValue || 0, N);
  const topDead      = topN(r => r.isDeadStock, r => r.onHandValue || 0, N);
  const topBlack     = topN(r => r.status === 'Black', r => r.onHandValue || 0, N);
  const topNeg       = topN(r => r.onHand < 0, r => -(r.onHand || 0), N);
  const catGroups = {};
  for (const r of rows) {
    const key = (r.catName || 'UNCATEGORIZED') + '||' + (r.deptName || 'UNKNOWN');
    if (!catGroups[key]) catGroups[key] = { category: r.catName || 'UNCATEGORIZED', dept: r.deptName || 'UNKNOWN', skuCount: 0, invValue: 0, wklySalesValue: 0, lostSalesWk: 0, critical: 0, oos: 0 };
    const g = catGroups[key];
    g.skuCount++;
    g.invValue += r.onHandValue || 0;
    g.wklySalesValue += (r.wkAveNet || 0) * (r.avgCost || 0);
    g.lostSalesWk += r.lostSalesPerWeek || 0;
    if (r.isCritical && r.merchGro !== 'P') g.critical++;
    if (r.isOutOfStock && r.merchGro !== 'P') g.oos++;
  }
  const categories = Object.values(catGroups)
    .map(g => ({ ...g, invValue: Math.round(g.invValue), wklySalesValue: Math.round(g.wklySalesValue), lostSalesWk: Math.round(g.lostSalesWk) }))
    .sort((a, b) => b.wklySalesValue - a.wklySalesValue)
    .slice(0, N);   // ~700 exist; sending all blew the context budget
  const supGroups = {};
  for (const r of rows) {
    const key = r.supplierName || 'UNKNOWN';
    if (!supGroups[key]) supGroups[key] = { supplier: key, skuCount: 0, invValue: 0, wklySalesValue: 0, lostSalesWk: 0, critical: 0, oos: 0, po: 0 };
    const g = supGroups[key];
    g.skuCount++;
    g.invValue += r.onHandValue || 0;
    g.wklySalesValue += (r.wkAveNet || 0) * (r.avgCost || 0);
    g.lostSalesWk += r.lostSalesPerWeek || 0;
    g.po += r.poValue || 0;
    if (r.isCritical && r.merchGro !== 'P') g.critical++;
    if (r.isOutOfStock && r.merchGro !== 'P') g.oos++;
  }
  const suppliers = Object.values(supGroups)
    .map(g => ({ ...g, invValue: Math.round(g.invValue), wklySalesValue: Math.round(g.wklySalesValue), lostSalesWk: Math.round(g.lostSalesWk), po: Math.round(g.po) }))
    .sort((a, b) => b.wklySalesValue - a.wklySalesValue)
    .slice(0, N);   // ~630 exist; sending all blew the context budget
  const topSellers = topN(null, r => (r.wkAveNet || 0) * (r.avgCost || 0), N);
  return {
    filter: { area: areaLabel },
    snapshot: {
      asOf: new Date().toISOString(),
      totalStores: storeCount, totalSKUs,
      totalInventoryValue: Math.round(totalValue),
      totalPOValue: Math.round(totalPO),
      totalTRFValue: Math.round(totalTRF),
      totalLostSalesPerWeek: Math.round(totalLostSales),
      statusCounts
    },
    stores, categories, suppliers, topSellers,
    topCriticalSKUs: topCritical, topOOS, topOverstock, topAging, topDead, topBlack, topNegative: topNeg,
    _fieldMap: {
      st: 'store', sk: 'skuCode', d: 'desc', dp: 'dept (Food2)', ct: 'category (Food1)',
      sup: 'supplier', stat: 'status', oh: 'onHand', dc: 'daysCover',
      ls: 'lostSalesPerWeek (peso)', iv: 'invValue (peso)', ws: 'weeklyAvgSales (units)',
      po: 'poOrderGR (units)', trf: 'trfOrderGR (units)'
    },
    _note: 'Food1 = category (catName, broader), Food2 = department (deptName, specific). SKU lists use compact field names — see _fieldMap.'
  };
}

// Transient upstream failures worth retrying: 529 overloaded, 429 rate limit,
// 500/502/503 server errors, and network resets. Anthropic returns 529 fairly often
// at peak times; a short backoff almost always clears it.
function isTransient(err) {
  const m = (err && err.message) || '';
  return /overloaded|rate_limit|529|429|500|502|503|ECONNRESET|ETIMEDOUT|socket hang up|fetch failed/i.test(m);
}
const sleep = (ms) => new Promise(r => setTimeout(r, ms));

async function askClaude(question, context, systemPrompt) {
  const MAX_TRIES = 3;
  let lastErr;
  for (let attempt = 1; attempt <= MAX_TRIES; attempt++) {
    try {
      return await askClaudeOnce(question, context, systemPrompt);
    } catch (e) {
      lastErr = e;
      if (attempt === MAX_TRIES || !isTransient(e)) break;
      const wait = 700 * Math.pow(2, attempt - 1);   // 700ms, 1.4s
      console.warn('[askClaude] attempt ' + attempt + ' failed (' + e.message + ') - retrying in ' + wait + 'ms');
      await sleep(wait);
    }
  }
  if (isTransient(lastErr)) {
    throw new Error('Claude is busy right now (' + lastErr.message + '). Tried ' + MAX_TRIES + ' times - tap Send again in a moment.');
  }
  throw lastErr;
}

function askClaudeOnce(question, context, systemPrompt) {
  if (!ANTHROPIC_API_KEY) return Promise.reject(new Error('ANTHROPIC_API_KEY env var is empty on Railway.'));
  const ctxBytes = JSON.stringify(context).length;
  console.log('[askClaude] POST ' + Math.round(ctxBytes / 1024) + 'KB (~' + Math.round(ctxBytes / 3500) + 'k tokens) model=' + ANTHROPIC_MODEL);
  const body = JSON.stringify({
    model: ANTHROPIC_MODEL,
    max_tokens: 1500,
    system: systemPrompt,
    messages: [{
      role: 'user',
      content: 'Here is the current inventory snapshot (JSON):\n' + JSON.stringify(context) + '\n\nQuestion: ' + question
    }]
  });
  // Use global fetch (undici). Raw https.request hung on large POST bodies from Railway
  // while tiny ones succeeded; undici streams the body correctly.
  const t0 = Date.now();
  const ac = new AbortController();
  const killer = setTimeout(() => ac.abort(), 15000);   // per-attempt; retries wrap this
  return fetch('https://api.anthropic.com/v1/messages', {
    method: 'POST',
    signal: ac.signal,
    headers: {
      'content-type': 'application/json',
      'x-api-key': ANTHROPIC_API_KEY,
      'anthropic-version': '2023-06-01'
    },
    body
  }).then(async (r) => {
    clearTimeout(killer);
    const txt = await r.text();
    console.log('[askClaude] HTTP ' + r.status + ' in ' + (Date.now() - t0) + 'ms, ' + txt.length + 'B');
    let parsed;
    try { parsed = JSON.parse(txt); }
    catch (e) { throw new Error('Non-JSON from Claude (HTTP ' + r.status + '): ' + txt.slice(0, 150)); }
    if (parsed.error) throw new Error('Claude API ' + r.status + ' ' + (parsed.error.type || '') + ': ' + (parsed.error.message || 'unknown'));
    if (!r.ok) throw new Error('Claude API HTTP ' + r.status);
    const text = (parsed.content && parsed.content[0] && parsed.content[0].text) || '';
    return { answer: text, usage: parsed.usage };
  }).catch((e) => {
    clearTimeout(killer);
    if (e.name === 'AbortError') throw new Error('Claude API attempt timed out at 15s (' + Math.round(ctxBytes/1024) + 'KB payload)');
    throw new Error(e.message + (e.cause ? ' | cause: ' + (e.cause.code || e.cause.message) : ''));
  });
}

const SYSTEM_ASK = 'You are the inventory analyst for CAMANAVA, a chain of 31 stores. The user monitors this on mobile and wants concise, actionable answers.\n\nDATA DEFINITIONS (always use these):\n- "Weekly sales" = the per-store peso weekly sales = stores[].wklySales. NEVER derive from lostSalesWk (lost sales are separate).\n- "Inv Value" = stores[].invValue.\n- "PO Value" / "TRF Value" = stores[].po / stores[].trf.\n- "Days Cover" = stores[].daysCover (already computed).\n- "Lost Sales/Wk" = stores[].lostSalesWk (potential weekly revenue lost to OOS/critical - this is NOT weekly sales).\n- Food1 = category (catName). Food2 = department (deptName). Both in categories[].\n- SKU-level lists use compact fields - refer to _fieldMap.\n\nStyle rules:\n- Reply in under 150 words unless asked for detail.\n- Use short bullets, not paragraphs.\n- Always cite specific numbers, store names, or SKU codes from the JSON snapshot.\n- Currency is Philippine peso - format as "P1.2M", "P850K", or "P4,500".\n- If the data does not contain enough to answer, say so plainly - do not invent numbers.\n- No preamble ("Great question!", "Based on the data..."). Start with the answer.';

const SYSTEM_BRIEF = 'You are the inventory analyst for CAMANAVA, a chain of 31 stores. Write a MORNING BRIEF for the owner to read on their phone.\n\nFormat - exactly 4 to 6 short lines, each starting with an emoji:\n[RED] for critical/urgent issues\n[YEL] for medium-priority watch items\n[GRN] for good news or incoming relief\n[WARN] for anomalies or dead pipelines\n\nEach line: one specific fact with numbers + store name(s). Under 20 words per line. No fluff, no preamble, no closing summary.';

// Hard deadline so a slow/hung upstream always produces an error the UI can show.
function withDeadline(promise, ms, label) {
  return Promise.race([
    promise,
    new Promise((_, rej) => setTimeout(() => rej(new Error(label + ' exceeded ' + (ms / 1000) + 's deadline')), ms))
  ]);
}

function requireAdminForAI(req, res) {
  const token = req.query.token || (req.headers['x-auth-token']) || (req.body && req.body.token) || '';
  const s = sessions[token];
  if (!s) { res.status(401).json({ error: 'Login required' }); return null; }
  const uname = (s.username || '').toLowerCase();
  if (!AI_ALLOWED_USERS.includes(uname)) { res.status(403).json({ error: 'AI Assistant is restricted to the account owner' }); return null; }
  return s;
}

// ─── PWA (installable app) ────────────────────────────────────────────────────
// Served from code so deployment stays a single-file upload; the icon is read from
// Inv_icon.png sitting next to index.js.
app.get('/manifest.webmanifest', (req, res) => {
  res.setHeader('Content-Type', 'application/manifest+json');
  res.json({
    name: 'CAMANAVA Inventory Dashboard',
    short_name: 'CMNV INV',
    description: 'Inventory analysis and SOND seasonal monitoring for 31 CAMANAVA stores',
    start_url: '/',
    scope: '/',
    display: 'standalone',
    orientation: 'any',
    background_color: '#0d1117',
    theme_color: '#1b5e20',
    icons: [
      { src: '/icon.png', sizes: '1254x1254', type: 'image/png', purpose: 'any' },
      { src: '/icon.png', sizes: '1254x1254', type: 'image/png', purpose: 'maskable' }
    ]
  });
});

app.get('/icon.png', (req, res) => {
  const p = require('path').join(__dirname, 'Inv_icon.png');
  res.setHeader('Cache-Control', 'public, max-age=604800');
  res.sendFile(p, (err) => {
    if (err) { console.warn('[PWA] Inv_icon.png not found next to index.js'); if (!res.headersSent) res.status(404).end(); }
  });
});

// Service worker. Deliberately network-first for pages and never caches /api, so a
// Railway deploy is picked up immediately instead of serving a stale shell.
app.get('/sw.js', (req, res) => {
  res.setHeader('Content-Type', 'application/javascript');
  res.setHeader('Cache-Control', 'no-cache');
  res.send([
    "const CACHE = 'cmnv-inv-v1';",
    "self.addEventListener('install', e => { self.skipWaiting(); });",
    "self.addEventListener('activate', e => { e.waitUntil(caches.keys().then(ks => Promise.all(",
    "  ks.filter(k => k !== CACHE).map(k => caches.delete(k)))).then(() => self.clients.claim())); });",
    "self.addEventListener('fetch', e => {",
    "  const u = new URL(e.request.url);",
    "  if (e.request.method !== 'GET' || u.origin !== location.origin) return;",
    "  if (u.pathname.startsWith('/api/')) return;                 // always live",
    "  if (u.pathname === '/icon.png' || u.pathname === '/manifest.webmanifest') {",
    "    e.respondWith(caches.open(CACHE).then(c => c.match(e.request).then(hit =>",
    "      hit || fetch(e.request).then(r => { c.put(e.request, r.clone()); return r; }))));",
    "    return;",
    "  }",
    "  e.respondWith(fetch(e.request).then(r => {",
    "    const copy = r.clone();",
    "    caches.open(CACHE).then(c => c.put(e.request, copy));",
    "    return r;",
    "  }).catch(() => caches.match(e.request)));                   // offline fallback",
    "});"
  ].join('\n'));
});

// Public build stamp — no secrets, just booleans. Lets you confirm from a phone browser
// which build Railway is serving, without a token or devtools.
app.get('/api/version', (req, res) => {
  res.json({
    build: BUILD_STAMP,
    aiTopN: AI_TOP_N,
    apiKeySet: !!ANTHROPIC_API_KEY,
    model: ANTHROPIC_MODEL,
    cacheReady: !!cache.ready,
    rows: (cache.rows && cache.rows.length) || 0,
    serverTime: new Date().toISOString(),
    // Memory readout, to compare Railway usage before and after the slimming work
    memory: (() => {
      const m = process.memoryUsage();
      const mb = (n) => Math.round(n / 1048576);
      return { heapUsedMB: mb(m.heapUsed), heapTotalMB: mb(m.heapTotal), rssMB: mb(m.rss), externalMB: mb(m.external) };
    })(),
    uptimeMin: Math.round(process.uptime() / 60),
    keepAwake: process.env.KEEP_AWAKE === '1',
    lastRefresh: cache.lastRefresh,
    sondLastRefresh: cache.sond.lastRefresh
  });
});

// Diagnostic: reports whether the API key is configured and pings Claude with a tiny "hi" call.
// Owner-only so it doesn't leak config details.
app.get('/api/ai-status', async (req, res) => {
  try {
    if (!requireAdminForAI(req, res)) return;
    const status = {
      build: BUILD_STAMP,
      apiKeySet: !!ANTHROPIC_API_KEY,
      apiKeyPrefix: ANTHROPIC_API_KEY ? ANTHROPIC_API_KEY.slice(0, 12) + '...' : null,
      model: ANTHROPIC_MODEL,
      aiTopN: AI_TOP_N,
      allowedUsers: AI_ALLOWED_USERS,
      rows: (cache.rows && cache.rows.length) || 0,
      contextKB: null,
      contextTokens: null,
      contextBuildMs: null,
      pingResult: null,
      pingMs: null,
      pingError: null
    };
    // Report the real payload size for this user's data — the last unknown.
    try {
      const f = resolveFilters(req);
      const t = Date.now();
      const ctx = getAiContext(applyFilters(cache.rows, f), f, 'full');
      status.contextBuildMs = Date.now() - t;
      const b = JSON.stringify(ctx).length;
      status.contextKB = Math.round(b / 1024);
      status.contextTokens = Math.round(b / 3500) + 'k';
    } catch (e) { status.contextKB = 'ERROR: ' + e.message; }
    if (!ANTHROPIC_API_KEY) { return res.json(status); }
    const t0 = Date.now();
    try {
      const { answer } = await askClaude('Reply with just the word: PONG', { test: true }, 'You are a test. Reply with only PONG.');
      status.pingResult = answer.trim().slice(0, 40);
      status.pingMs = Date.now() - t0;
    } catch (e) {
      status.pingError = e.message;
      status.pingMs = Date.now() - t0;
    }
    res.json(status);
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

app.post('/api/ask', async (req, res) => {
  try {
    if (!requireAdminForAI(req, res)) return;
    if (!cache.ready) return res.status(503).json({ error: 'Cache not ready' });
    const question = (req.body && req.body.question || '').toString().slice(0, 500).trim();
    if (!question) return res.status(400).json({ error: 'Empty question' });
    const filters = resolveFilters(req);
    const tFilter = Date.now();
    const rows = applyFilters(cache.rows, filters);
    const tCtx = Date.now();
    const context = getAiContext(rows, filters, 'full');
    const tApi = Date.now();
    const { answer, usage } = await withDeadline(askClaude(question, context, SYSTEM_ASK), 55000, 'ask');
    console.log('[ask] rows=' + rows.length + ' filter=' + (tCtx - tFilter) + 'ms ctx=' + (tApi - tCtx) + 'ms api=' + (Date.now() - tApi) + 'ms');
    res.json({ answer, usage, area: filters.area || null });
  } catch (e) {
    console.error('[ask]', e.message);
    res.status(500).json({ error: e.message });
  }
});

// Slim context for Morning Brief — highlights only, ~5-8k tokens instead of ~35k.
// Faster response (~3-5s instead of ~15-20s) and cheaper. Brief is a summary, not a deep query.
function buildAiBriefContext(rows, filters) {
  const full = buildAiContext(rows, filters, 15);   // build small lists directly, don't build big then slice
  return {
    filter: full.filter,
    snapshot: full.snapshot,
    stores: full.stores,           // per-store rollup (31 rows)
    topCriticalSKUs: full.topCriticalSKUs,
    topOOS: full.topOOS.slice(0, 20),
    topAging: full.topAging.slice(0, 20),
    categories: full.categories.slice(0, 15),
    suppliers: full.suppliers.slice(0, 15),
    _fieldMap: full._fieldMap,
    _note: full._note
  };
}

// Memoize built contexts — repeated questions against the same data reuse the work.
// Invalidated whenever the Drive cache refreshes.
const aiCtxMemo = new Map();   // "AREA|lastRefresh|kind" -> context
function aiKey(filters, kind) { return (filters.area || 'ALL') + '|' + (cache.lastRefresh || '') + '|' + kind; }

// Called once per cache refresh, off the request path.
function warmAiContext() {
  const t0 = Date.now();
  aiCtxMemo.clear();
  const filters = {};
  const rows = cache.rows;
  aiCtxMemo.set(aiKey(filters, 'full'), buildAiContext(rows, filters));
  aiCtxMemo.set(aiKey(filters, 'brief'), buildAiBriefContext(rows, filters));
  const bytes = JSON.stringify(aiCtxMemo.get(aiKey(filters, 'full'))).length;
  console.log('[AI] context warmed in ' + (Date.now() - t0) + 'ms for ' + rows.length +
              ' rows (' + Math.round(bytes / 1024) + 'KB, ~' + Math.round(bytes / 3500) + 'k tokens)');
}

function getAiContext(rows, filters, kind) {
  const key = aiKey(filters, kind);
  let ctx = aiCtxMemo.get(key);
  if (ctx) return ctx;
  // Not prewarmed (an area-filtered request, or first call before warm finished).
  const t0 = Date.now();
  ctx = kind === 'brief' ? buildAiBriefContext(rows, filters) : buildAiContext(rows, filters);
  console.log('[AI] built ' + kind + ' context on demand in ' + (Date.now() - t0) + 'ms (' + rows.length + ' rows)');
  if (aiCtxMemo.size > 12) aiCtxMemo.clear();
  aiCtxMemo.set(key, ctx);
  return ctx;
}

app.get('/api/morning-brief', async (req, res) => {
  try {
    if (!requireAdminForAI(req, res)) return;
    if (!cache.ready) return res.status(503).json({ error: 'Cache not ready' });
    const filters = resolveFilters(req);
    const tFilter = Date.now();
    const rows = applyFilters(cache.rows, filters);
    const tCtx = Date.now();
    const context = getAiContext(rows, filters, 'brief');
    const tApi = Date.now();
    console.log('[morning-brief] rows=' + rows.length + ' filter=' + (tCtx - tFilter) + 'ms ctx=' + (tApi - tCtx) + 'ms');
    const question = 'Write the morning brief for today. Focus on what changed, what needs attention, and any incoming relief. Rank by lost-sales impact.';
    const { answer, usage } = await withDeadline(askClaude(question, context, SYSTEM_BRIEF), 55000, 'morning-brief');
    res.json({ answer, usage, area: filters.area || null, generatedAt: new Date().toISOString() });
  } catch (e) {
    console.error('[morning-brief]', e.message);
    res.status(500).json({ error: e.message });
  }
});

// ─── FRONTEND HTML ────────────────────────────────────────────────────────────
app.get('*', (req, res) => {
  res.send(`<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>CAMANAVA Inventory Dashboard</title>
<link rel="manifest" href="/manifest.webmanifest"/>
<meta name="theme-color" content="#1b5e20"/>
<meta name="mobile-web-app-capable" content="yes"/>
<meta name="apple-mobile-web-app-capable" content="yes"/>
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent"/>
<meta name="apple-mobile-web-app-title" content="CMNV INV"/>
<link rel="icon" type="image/png" href="/icon.png"/>
<link rel="apple-touch-icon" href="/icon.png"/>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chartjs-plugin-datalabels@2.2.0/dist/chartjs-plugin-datalabels.min.js"></script>
<script src="https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js"></script>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;500;600;700&display=swap" rel="stylesheet"/>
<style>
/* DARK theme (default) */
:root {
  --bg: #0d1117;
  --bg2: #161b22;
  --bg3: #1c2128;
  --border: #30363d;
  --text: #e6edf3;
  --text1: #e6edf3;
  --text2: #8b949e;
  --green: #1a7f37;
  --green-light: #2ea043;
  --green-bright: #3fb950;
  --green-dim: #0d4a1f;
  --red: #da3633;
  --red-light: #f85149;
  --red-dim: #4a1a1a;
  --yellow: #d29922;
  --yellow-light: #e3b341;
  --yellow-dim: #4a3200;
  --blue: #1f6feb;
  --blue-light: #388bfd;
  --blue-dim: #0d2a5e;
  --accent: #2ea043;
  --hover-tint: rgba(255,255,255,0.03);
  --pill-alpha: 0.15;
  --radius: 8px;
  --shadow: 0 4px 24px rgba(0,0,0,0.4);
}
/* LIGHT theme override — activated by data-theme="light" on <html> or <body> */
:root[data-theme="light"], body[data-theme="light"] {
  --bg: #f6f8fa;
  --bg2: #ffffff;
  --bg3: #eef1f4;
  --border: #d0d7de;
  --text: #24292f;
  --text1: #24292f;
  --text2: #57606a;
  --green: #1a7f37;
  --green-light: #2c974b;
  --green-bright: #1f883d;
  --green-dim: #dcffe4;
  --red: #cf222e;
  --red-light: #d1242f;
  --red-dim: #ffebe9;
  --yellow: #9a6700;
  --yellow-light: #bf8700;
  --yellow-dim: #fff8c5;
  --blue: #0969da;
  --blue-light: #218bff;
  --blue-dim: #ddf4ff;
  --accent: #1f883d;
  --hover-tint: rgba(0,0,0,0.04);
  --pill-alpha: 0.18;
  --shadow: 0 4px 24px rgba(140,149,159,0.25);
}
* { margin:0; padding:0; box-sizing:border-box; }
body { font-family:'IBM Plex Sans',sans-serif; background:var(--bg); color:var(--text); min-height:100vh; }
a { color: var(--green-bright); }

/* HEADER */
.header {
  background: var(--bg2);
  border-bottom: 1px solid var(--border);
  padding: 0 24px;
  height: 60px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  position: sticky; top: 0; z-index: 100;
}
.header-logo {
  display: flex; align-items: center; gap: 12px;
}
.header-logo .dot {
  width: 10px; height: 10px; border-radius: 50%;
  background: var(--green-bright);
  box-shadow: 0 0 8px var(--green-bright);
  animation: pulse 2s infinite;
}
@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:0.4} }
.header-logo h1 { font-size: 15px; font-weight: 600; letter-spacing: 0.5px; color: var(--text); }
.header-logo span { font-family:'IBM Plex Mono',monospace; font-size:11px; color:var(--text2); }
.header-right { display:flex; align-items:center; gap:12px; }
.refresh-info { font-size:11px; color:var(--text2); font-family:'IBM Plex Mono',monospace; }
.btn { padding:6px 14px; border-radius:var(--radius); border:1px solid var(--border); background:var(--bg3); color:var(--text); font-size:12px; cursor:pointer; transition:all 0.2s; font-family:'IBM Plex Sans',sans-serif; }
.btn:hover { border-color:var(--green-bright); color:var(--green-bright); }
.btn-green { background:var(--green); border-color:var(--green-light); color:#fff; }
.btn-green:hover { background:var(--green-light); color:#fff; }
.btn-sm { padding:4px 10px; font-size:11px; }

/* LOGIN SCREEN */
#login-screen {
  position:fixed; inset:0; background:var(--bg); z-index:10000;
  display:flex; align-items:center; justify-content:center;
}
.login-box {
  background:var(--bg2); border:1px solid var(--border); border-radius:12px;
  padding:32px; width:340px; max-width:90vw;
  display:flex; flex-direction:column; gap:14px;
  box-shadow:0 8px 40px rgba(0,0,0,0.5);
}
.login-logo { display:flex; align-items:center; gap:10px; justify-content:center; }
.login-logo span { font-family:'IBM Plex Mono',monospace; font-size:16px; font-weight:700; color:var(--text); letter-spacing:0.5px; }
.login-subtitle { text-align:center; font-size:12px; color:var(--text2); margin-bottom:6px; }
.login-input {
  width:100%; padding:10px 12px; border-radius:var(--radius);
  border:1px solid var(--border); background:var(--bg3); color:var(--text);
  font-size:13px; font-family:'IBM Plex Sans',sans-serif;
}
.login-input:focus { outline:none; border-color:var(--green-bright); }
.login-btn {
  width:100%; padding:11px; border-radius:var(--radius); border:none;
  background:var(--green); color:#fff; font-size:14px; font-weight:600; cursor:pointer;
  font-family:'IBM Plex Sans',sans-serif; margin-top:4px; transition:background 0.2s;
}
.login-btn:hover { background:var(--green-light); }
.login-btn:disabled { opacity:0.6; cursor:not-allowed; }
.login-error { color:var(--red-light); font-size:12px; min-height:16px; text-align:center; }

/* CAMERA MODAL */
#camera-modal {
  position:fixed; inset:0; background:rgba(0,0,0,0.85); z-index:10002;
  display:flex; align-items:center; justify-content:center;
}
.camera-box {
  background:var(--bg2); border:1px solid var(--border); border-radius:12px;
  padding:16px; width:min(400px, 95vw);
  display:flex; flex-direction:column; gap:10px;
}
.camera-header { display:flex; justify-content:space-between; align-items:center; }
#camera-reader { border-radius:8px; overflow:hidden; background:#000; min-height:240px; }
#camera-reader video { width:100% !important; border-radius:8px; }
.camera-status { font-size:12px; color:var(--text2); text-align:center; font-family:'IBM Plex Mono',monospace; }
.camera-hint { font-size:11px; color:var(--text2); text-align:center; }

/* INACTIVITY MODAL */
#inactivity-modal {
  position:fixed; inset:0; background:rgba(0,0,0,0.7); z-index:10001;
  display:flex; align-items:center; justify-content:center;
  backdrop-filter:blur(4px);
}
.inactivity-box {
  background:var(--bg2); border:1px solid var(--yellow); border-radius:12px;
  padding:32px; width:380px; max-width:90vw; text-align:center;
  display:flex; flex-direction:column; gap:14px;
  box-shadow:0 8px 40px rgba(0,0,0,0.6);
}
.inactivity-icon { font-size:48px; }
.inactivity-title { font-size:18px; font-weight:700; color:var(--yellow-light); }
.inactivity-text { font-size:13px; color:var(--text); line-height:1.5; }
.inactivity-text span { font-weight:700; color:var(--red-light); font-family:'IBM Plex Mono',monospace; font-size:16px; }
#loading-overlay {
  position:fixed; inset:0; background:var(--bg); z-index:9999;
  display:flex; flex-direction:column; align-items:center; justify-content:center; gap:16px;
}
.loader-bar {
  width:300px; height:3px; background:var(--border); border-radius:2px; overflow:hidden;
}
.loader-bar-fill {
  height:100%; background:var(--green-bright); border-radius:2px;
  animation: loadbar 2s ease-in-out infinite;
}
@keyframes loadbar { 0%{width:0;margin-left:0} 50%{width:60%;margin-left:20%} 100%{width:0;margin-left:100%} }
.loader-text { font-family:'IBM Plex Mono',monospace; font-size:13px; color:var(--text2); }

/* LAYOUT */
.main { display:flex; height:calc(100vh - 60px); }

/* SIDEBAR (deprecated - using top filter bar) */
.filter-select {
  width:100%; padding:6px 8px; border-radius:var(--radius);
  border:1px solid var(--border); background:var(--bg3); color:var(--text);
  font-size:12px; font-family:'IBM Plex Sans',sans-serif; cursor:pointer;
}
.filter-select:focus { outline:none; border-color:var(--green-bright); }

/* Top Filter Bar */
.filter-bar {
  background: var(--bg2);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 10px 14px;
  display: flex;
  flex-wrap: wrap;
  gap: 12px;
  align-items: flex-end;
}
.fb-group { display: flex; flex-direction: column; gap: 4px; flex: 1; min-width: 140px; max-width: 220px; }
.fb-group label { font-size: 10px; text-transform: uppercase; letter-spacing: 0.8px; color: var(--text2); font-weight: 600; }
.fb-group .filter-select { width: 100%; }
.fb-actions { display: flex; align-items: center; gap: 10px; margin-left: auto; flex-wrap: wrap; }
.fb-actions .active-filters { display: flex; flex-wrap: wrap; gap: 4px; max-width: 400px; }

/* Searchable Dropdown */
.search-dropdown { position:relative; }
.sd-trigger {
  width:100%; padding:6px 8px; border-radius:var(--radius);
  border:1px solid var(--border); background:var(--bg3); color:var(--text);
  font-size:12px; font-family:'IBM Plex Sans',sans-serif; cursor:pointer;
  display:flex; align-items:center; justify-content:space-between; gap:4px;
  text-align:left;
}
.sd-trigger:hover { border-color:var(--green-bright); }
.sd-trigger .sd-arrow { font-size:10px; color:var(--text2); }
.sd-trigger.has-value { border-color:var(--green-bright); color:var(--green-bright); }
.sd-panel {
  position:absolute; top:100%; left:0; right:0; z-index:50;
  background:var(--bg3); border:1px solid var(--border); border-radius:var(--radius);
  margin-top:2px; box-shadow:0 6px 18px rgba(0,0,0,0.5);
  display:none; max-height:280px; overflow:hidden;
  display:flex; flex-direction:column;
}
.search-dropdown.open .sd-panel { display:flex; }
.sd-search {
  width:100%; padding:6px 8px; border:none; border-bottom:1px solid var(--border);
  background:var(--bg2); color:var(--text); font-size:12px; outline:none;
  font-family:'IBM Plex Sans',sans-serif;
}
.sd-options { overflow-y:auto; max-height:240px; }
.sd-option {
  padding:6px 10px; font-size:12px; cursor:pointer; color:var(--text);
  border-bottom:1px solid rgba(48,54,61,0.4);
  white-space:nowrap; overflow:hidden; text-overflow:ellipsis;
}
.sd-option:hover { background:var(--green-dim); color:var(--green-bright); }
.sd-option.selected { background:var(--green); color:#fff; }
.sd-option.empty-state { color:var(--text2); font-style:italic; cursor:default; }
.sd-option.empty-state:hover { background:transparent; color:var(--text2); }
.filter-search {
  width:100%; padding:6px 8px; border-radius:var(--radius);
  border:1px solid var(--border); background:var(--bg3); color:var(--text);
  font-size:12px; font-family:'IBM Plex Sans',sans-serif;
}
.filter-search:focus { outline:none; border-color:var(--green-bright); }
.sidebar-divider { height:1px; background:var(--border); margin:4px 0; }
.active-filters { display:flex; flex-wrap:wrap; gap:4px; }
.filter-tag {
  display:inline-flex; align-items:center; gap:4px;
  background:var(--green-dim); border:1px solid var(--green);
  color:var(--green-bright); font-size:10px; padding:2px 6px; border-radius:4px;
}
.filter-tag button { background:none; border:none; color:var(--green-bright); cursor:pointer; font-size:10px; padding:0; }

/* CONTENT */
.content { flex:1; overflow-y:auto; padding:20px; display:flex; flex-direction:column; gap:20px; }

/* NAV TABS */
.tabs { display:flex; flex-wrap:wrap; gap:2px; border-bottom:1px solid var(--border); padding-bottom:0; row-gap:0; }
.tab {
  padding:8px 16px; font-size:13px; cursor:pointer;
  border-bottom:2px solid transparent; color:var(--text2);
  transition:all 0.2s; white-space:nowrap;
}
.tab:hover { color:var(--text); }
.tab.active { color:var(--green-bright); border-bottom-color:var(--green-bright); }

/* KPI CARDS */
.kpi-grid { display:grid; grid-template-columns:repeat(auto-fill,minmax(180px,1fr)); gap:12px; }
.kpi-card {
  background:var(--bg2); border:1px solid var(--border); border-radius:var(--radius);
  padding:16px; display:flex; flex-direction:column; gap:6px;
  transition:border-color 0.2s;
}
.kpi-card:hover { border-color:var(--green-bright); }
.kpi-label { font-size:10px; text-transform:uppercase; letter-spacing:0.8px; color:var(--text2); font-weight:600; }
.kpi-value { font-size:22px; font-weight:700; font-family:'IBM Plex Mono',monospace; color:var(--text); }
.kpi-sub { font-size:11px; color:var(--text2); }
.kpi-card.red { border-left:3px solid var(--red); }
.kpi-card.yellow { border-left:3px solid var(--yellow); }
.kpi-card.green { border-left:3px solid var(--green-bright); }
.kpi-card.blue { border-left:3px solid var(--blue); }
.kpi-card.red .kpi-value { color:var(--red-light); }
.kpi-card.yellow .kpi-value { color:var(--yellow-light); }
.kpi-card.green .kpi-value { color:var(--green-bright); }
.kpi-card.blue .kpi-value { color:var(--blue-light); }

/* SECTION */
.section { background:var(--bg2); border:1px solid var(--border); border-radius:var(--radius); overflow:hidden; }
.section-header {
  padding:12px 16px; border-bottom:1px solid var(--border);
  display:flex; align-items:center; justify-content:space-between;
}
.section-title { font-size:13px; font-weight:600; }
.section-actions { display:flex; gap:8px; align-items:center; }
.badge { padding:2px 8px; border-radius:12px; font-size:11px; font-weight:600; }
.badge-red { background:var(--red-dim); color:var(--red-light); }
.badge-yellow { background:var(--yellow-dim); color:var(--yellow-light); }
.badge-green { background:var(--green-dim); color:var(--green-bright); }
.badge-blue { background:var(--blue-dim); color:var(--blue-light); }

/* TABLE */
.table-wrap { overflow-x:auto; max-height:420px; overflow-y:auto; }
table { width:100%; border-collapse:collapse; font-size:12px; }
thead th {
  position:sticky; top:0; z-index:2;
  background:#1a4731; color:#fff;
  padding:8px 12px; text-align:left;
  font-size:11px; font-weight:600; text-transform:uppercase; letter-spacing:0.5px;
  white-space:nowrap; cursor:pointer; user-select:none;
}
thead th:hover { background:#1f5c3d; }
tbody tr { border-bottom:1px solid var(--border); transition:background 0.1s; }
tbody tr:hover { background:var(--bg3); }
tbody td { padding:7px 12px; white-space:nowrap; color:var(--text); }
tbody td.mono { font-family:'IBM Plex Mono',monospace; font-size:11px; }
.action-badge {
  padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; white-space:nowrap;
}
.action-urgent { background:var(--red-dim); color:var(--red-light); }
.action-po { background:var(--blue-dim); color:var(--blue-light); }
.action-monitor { background:var(--yellow-dim); color:var(--yellow-light); }
.action-review { background:var(--bg3); color:var(--text2); }
.action-markdown { background:#3a1a4a; color:#c084fc; }

/* SUMMARY PANELS (Negative SKU) */
.summary-grid {
  display: grid; grid-template-columns: 1fr 1fr; gap: 12px;
  margin-bottom: 14px;
}
.summary-card {
  background: var(--bg2); border: 1px solid var(--border); border-radius: 8px;
  overflow: hidden; display: flex; flex-direction: column;
}
.summary-card-title {
  background: var(--bg3); padding: 8px 12px; font-size: 12px; font-weight: 600;
  color: var(--text2); text-transform: uppercase; letter-spacing: 0.5px;
  border-bottom: 1px solid var(--border);
}
.summary-card-body { max-height: 240px; overflow-y: auto; overflow-x: auto; }
.summary-table { width: 100%; border-collapse: collapse; font-size: 11px; }
.summary-table th {
  background: var(--bg3); color: var(--text2); text-align: left;
  padding: 6px 10px; font-weight: 600; font-size: 10px; text-transform: uppercase;
  letter-spacing: 0.3px; cursor: pointer; user-select: none;
  border-bottom: 1px solid var(--border); position: sticky; top: 0; z-index: 1;
}
.summary-table th:hover { color: var(--text); }
.summary-table td { padding: 6px 10px; border-bottom: 1px solid var(--border); }
.summary-table tbody tr:hover { background: var(--bg3); }
.summary-table .num { font-family: 'IBM Plex Mono', monospace; text-align: right; }
.summary-table .neg { color: var(--red-light); font-weight: 600; }
.summary-table tfoot td {
  background: var(--bg3); font-weight: 700; border-top: 2px solid var(--green-bright);
  color: var(--text);
}
@media (max-width: 900px) {
  .summary-grid { grid-template-columns: 1fr; gap: 10px; }
  .summary-card-body { max-height: 200px; }
}

/* RISK PILLS */
.totals-pill {
  display:inline-flex; align-items:center; gap:10px;
  margin-left:12px; padding:4px 12px;
  background:var(--bg3); border:1px solid var(--border); border-radius:6px;
  font-size:11px; font-weight:500; color:var(--text2);
  font-family:'IBM Plex Mono',monospace;
}
.totals-pill .tp-label { color:var(--text2); }
.totals-pill .tp-value { color:var(--text); font-weight:700; }
.totals-pill .tp-value.green { color:var(--green-bright); }
.risk-pill {
  display:inline-flex; align-items:center; gap:4px;
  padding:3px 8px; border-radius:12px; font-size:11px; font-weight:600;
  font-family:'IBM Plex Mono',monospace; min-width:60px; justify-content:center;
}
.risk-low { background:rgba(63,185,80,0.15); color:#3fb950; border:1px solid rgba(63,185,80,0.3); }
.risk-med { background:rgba(227,179,65,0.15); color:#e3b341; border:1px solid rgba(227,179,65,0.3); }
.risk-high { background:rgba(248,81,73,0.15); color:#f85149; border:1px solid rgba(248,81,73,0.3); }
.risk-none { background:var(--bg3); color:var(--text2); }

/* Sort indicator */
.sort-ind { font-size:9px; margin-left:2px; opacity:0.5; }
.sort-ind.asc::after { content:'▲'; opacity:1; }
.sort-ind.desc::after { content:'▼'; opacity:1; }

/* Status badges in SKU table */
.status-critical { background:rgba(248,81,73,0.15); color:#f85149; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-oos { background:rgba(248,81,73,0.25); color:#f85149; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-overstock { background:rgba(227,179,65,0.15); color:#e3b341; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-aging { background:rgba(210,153,34,0.15); color:#d29922; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-black { background:rgba(48,54,61,0.6); color:#e6edf3; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; border:1px solid #30363d; }
.status-p8 { background:rgba(139,148,158,0.2); color:#c9d1d9; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-dead { background:rgba(139,148,158,0.2); color:#8b949e; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-idle { background:rgba(110,118,129,0.2); color:#8b949e; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; font-style:italic; }
.status-negative { background:rgba(218,54,51,0.3); color:#f85149; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:700; border:1px solid #da3633; }
.status-excluded { background:rgba(88,166,255,0.1); color:#8b949e; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:500; font-style:italic; }
.status-wellstocked { background:rgba(63,185,80,0.10); color:#7ce38b; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-healthy { background:rgba(63,185,80,0.15); color:#3fb950; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }
.status-normal { background:rgba(63,185,80,0.15); color:#3fb950; padding:2px 8px; border-radius:4px; font-size:10px; font-weight:600; }

/* SEARCH IN TABLE */
.table-search {
  padding:6px 10px; border-radius:var(--radius);
  border:1px solid var(--border); background:var(--bg3); color:var(--text);
  font-size:12px; width:180px; font-family:'IBM Plex Sans',sans-serif;
}
.table-search:focus { outline:none; border-color:var(--green-bright); }

/* CHARTS */
.charts-grid { display:grid; grid-template-columns:1fr 1fr; gap:16px; }
@media(max-width:900px){ .charts-grid { grid-template-columns:1fr; } }
.chart-card { background:var(--bg2); border:1px solid var(--border); border-radius:var(--radius); padding:16px; }
.chart-title { font-size:12px; font-weight:600; color:var(--text2); text-transform:uppercase; letter-spacing:0.5px; margin-bottom:12px; }
canvas { max-height:260px; }

/* ============ MOBILE / TABLET RESPONSIVE ============ */
@media (max-width: 900px) {
  /* Prevent content area from scrolling horizontally; tabs handle their own */
  .content { overflow-x: hidden; min-width: 0; }
  .main { overflow-x: hidden; }

  /* Header: compact and stack-friendly */
  .header { padding: 8px 10px; flex-wrap: wrap; gap: 8px; }
  .header-logo h1 { font-size: 13px; }
  .header-logo span { font-size: 10px; }
  .header-right { gap: 6px; flex-wrap: wrap; }
  .refresh-info { font-size: 10px; }
  #user-info { font-size: 10px; max-width: 100%; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }

  /* Buttons bigger touch target */
  .btn { padding: 8px 12px; font-size: 12px; min-height: 36px; }
  .btn-sm { padding: 6px 10px; font-size: 11px; min-height: 32px; }

  /* Content padding */
  .content { padding: 10px; gap: 12px; }
  .main { height: calc(100vh - 90px); }

  /* TABS: WRAP to multiple rows on mobile so all tabs are always visible */
  .tabs {
    display: flex !important;
    flex-wrap: wrap !important;
    gap: 4px !important;
    overflow: visible !important;
    border-bottom: 1px solid var(--border);
    padding-bottom: 4px;
    /* Remove any mask/gradient */
    -webkit-mask-image: none !important;
    mask-image: none !important;
  }
  .tab {
    white-space: nowrap;
    padding: 8px 12px;
    font-size: 12px;
    min-height: 36px;
    border: 1px solid var(--border);
    border-bottom: 1px solid var(--border) !important;
    border-radius: 6px;
    background: var(--bg3);
    flex: 0 0 auto;
  }
  .tab.active {
    background: var(--green);
    border-color: var(--green-light);
    color: #fff !important;
    border-bottom: 1px solid var(--green-light) !important;
  }

  /* FILTER BAR: stack as 2-column grid */
  .filter-bar { padding: 10px; gap: 8px; }
  .fb-group { flex: 1 1 calc(50% - 4px); min-width: 0; max-width: none; }
  .fb-actions { width: 100%; margin-left: 0; justify-content: space-between; }
  .filter-select { font-size: 13px; padding: 8px 10px; min-height: 38px; }

  /* KPI GRID: 2 columns on mobile */
  .kpi-grid { grid-template-columns: repeat(2, 1fr); gap: 8px; }
  .kpi-card { padding: 10px; }
  .kpi-label { font-size: 10px; }
  .kpi-value { font-size: 18px; }
  .kpi-sub { font-size: 9px; }

  /* SECTION HEADER: stack title + actions */
  .section-header {
    flex-direction: column; align-items: stretch; gap: 8px;
  }
  .section-title { font-size: 13px; flex-wrap: wrap; }
  .section-actions { flex-wrap: wrap; gap: 6px; }
  .section-actions .table-search { width: 100%; min-height: 38px; }
  .totals-pill { margin-left: 0; margin-top: 4px; font-size: 10px; padding: 4px 8px; }

  /* TABLES: smaller font, allow horizontal scroll */
  table { font-size: 11px; }
  table th, table td { padding: 6px 8px; }
  .table-wrap { -webkit-overflow-scrolling: touch; max-height: 70vh; }

  /* PAGINATION: bigger taps, wrap */
  .pagination { flex-wrap: wrap; gap: 4px; padding: 8px 0; }
  .page-btn { min-width: 36px; min-height: 36px; font-size: 12px; }
  .page-info { width: 100%; text-align: center; font-size: 11px; padding: 4px 0; }

  /* MODALS: full-width on small screens */
  .login-box, .inactivity-box { width: min(360px, 95vw); padding: 24px; }
  .camera-box { width: 95vw; padding: 12px; }
  #camera-reader { min-height: 60vw; max-height: 70vh; }

  /* SKU Analysis controls stack better */
  #sku-status-filter { width: 100% !important; }
  #sku-upc-input { width: 100% !important; }
  #sku-upc-msg { display: block; width: 100%; }
}

/* Top 300 SKU Blitz — Status by Store chart (responsive) */
.blitz-chart { width: 100%; }
.blitz-row {
  display: grid;
  grid-template-columns: 170px 1fr 130px;
  gap: 8px;
  align-items: center;
  padding: 3px 0;
  font-size: 11px;
  line-height: 1.1;
}
.blitz-row .blitz-store {
  color: var(--text1);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
.blitz-row .blitz-bar {
  height: 18px;
  background: var(--hover-tint);
  border-radius: 3px;
  display: flex;
  overflow: hidden;
}
.blitz-row .blitz-stats { text-align: right; font-family: monospace; font-size: 11px; }
.blitz-row .blitz-stats .lbl { color: var(--text2); }
.blitz-row .blitz-stats .oos { color: #f85149; font-weight: 700; }
.blitz-row .blitz-stats .crit { color: #e3b341; font-weight: 700; }
/* Tablet */
@media (max-width: 900px) {
  .blitz-row { grid-template-columns: 130px 1fr 115px; font-size: 10px; gap: 6px; }
  .blitz-row .blitz-bar { height: 16px; }
  .blitz-row .blitz-stats { font-size: 10px; }
}
/* Phone — stack store label above bar so full store name is visible */
@media (max-width: 600px) {
  .blitz-row {
    grid-template-columns: 1fr auto;
    grid-template-areas: "store stats" "bar bar";
    row-gap: 3px;
    padding: 6px 0;
    border-bottom: 1px solid var(--border);
  }
  .blitz-row .blitz-store { grid-area: store; font-size: 11px; font-weight: 600; }
  .blitz-row .blitz-bar   { grid-area: bar; height: 18px; }
  .blitz-row .blitz-stats { grid-area: stats; font-size: 11px; }
}

/* Phone (narrow) — extra tightening */
@media (max-width: 480px) {
  .header-logo h1 { font-size: 12px; }
  .kpi-grid { grid-template-columns: 1fr 1fr; gap: 6px; }
  .kpi-value { font-size: 16px; }
  .fb-group { flex: 1 1 100%; } /* one filter per row */
  table { font-size: 10px; }
  table th, table td { padding: 5px 6px; }
  .tab { padding: 10px 10px; font-size: 11px; }
  .charts-grid canvas { max-height: 220px; }
  .login-input { font-size: 16px; } /* avoid iOS zoom-on-focus */
  .filter-select, .table-search { font-size: 16px; } /* iOS no-zoom */
}

/* TOUCH DEVICE: remove hover-only effects */
@media (hover: none) {
  .kpi-card:hover { border-color: var(--border); } /* don't latch hover state */
  .btn:hover { border-color: var(--border); color: var(--text); }
}

/* STATUS BAR */
.status-bar {
  background:var(--bg3); border:1px solid var(--border); border-radius:var(--radius);
  padding:8px 16px; display:flex; align-items:center; gap:16px; font-size:11px; color:var(--text2);
}
.status-dot { width:8px; height:8px; border-radius:50%; flex-shrink:0; }
.status-dot.green { background:var(--green-bright); box-shadow:0 0 6px var(--green-bright); }
.status-dot.yellow { background:var(--yellow-light); }
.status-dot.red { background:var(--red-light); }

/* PAGINATION */
.pagination { display:flex; align-items:center; gap:8px; padding:10px 16px; border-top:1px solid var(--border); font-size:12px; }
.page-btn { padding:4px 10px; border-radius:4px; border:1px solid var(--border); background:var(--bg3); color:var(--text); cursor:pointer; font-size:12px; }
.page-btn:hover { border-color:var(--green-bright); }
.page-btn.active { background:var(--green); border-color:var(--green-light); color:#fff; }
.page-info { color:var(--text2); }

/* EMPTY STATE */
.empty { padding:40px; text-align:center; color:var(--text2); font-size:13px; }

/* WTS HEATMAP */
.heatmap-grid { display:grid; gap:3px; padding:16px; }
.heatmap-row { display:flex; align-items:center; gap:6px; font-size:11px; }
.heatmap-label { width:140px; text-align:right; color:var(--text2); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.heatmap-bar { flex:1; height:20px; border-radius:3px; position:relative; }
.heatmap-bar span { position:absolute; right:6px; top:50%; transform:translateY(-50%); font-size:10px; font-weight:600; font-family:'IBM Plex Mono',monospace; color:#fff; }

/* SCROLLBAR */
::-webkit-scrollbar { width:6px; height:6px; }
::-webkit-scrollbar-track { background:var(--bg); }
::-webkit-scrollbar-thumb { background:var(--border); border-radius:3px; }
::-webkit-scrollbar-thumb:hover { background:var(--text2); }

/* ═══════════════════════════════════════════════════════════════════════════
   CORPORATE THEME — Deep forest green + sage + amber accent
   This block overrides every CSS variable set above; no dark/light swap.
   Every component declared with var(--xxx) inherits the new colours. */
:root, :root[data-theme="light"], body[data-theme="light"] {
  --bg:         #f6f8f4;
  --bg1:        #ffffff;
  --bg2:        #f0f3ec;
  --bg3:        #e6ebe0;
  --text:       #0d3321;
  --text1:      #0d3321;
  --text2:      #556b5a;
  --muted:      #6b7a6e;
  --border:     #d7dcd4;
  --border-strong: #b7c1b5;
  --green-bright: #2a7a50;
  --green-dim:    #eaf2e4;
  --green:        #0d3321;
  --green-dark:   #0d3321;
  --red-light: #b93028;
  --red:       #b93028;
  --yellow-light: #9c7c00;
  --yellow:       #9c7c00;
  --blue: #2a7a50;
  --accent-yellow: #f5c518;
  --sidebar-bg: #0d3321;
  --sidebar-hover: #164d33;
  --sidebar-text: #d7e8d8;
  --sidebar-muted: #8fb09a;
}
html, body { background: var(--bg); color: var(--text); }

/* ── App shell: sidebar + content ── */
#app.app-shell { display: flex; flex-direction: row; min-height: 100vh; }
.sidebar {
  width: 230px; min-width: 230px; background: var(--sidebar-bg); color: var(--sidebar-text);
  display: flex; flex-direction: column; border-right: 3px solid var(--accent-yellow);
  position: sticky; top: 0; height: 100vh; z-index: 70;
  transition: transform 220ms ease, min-width 220ms ease, width 220ms ease;
}
.sidebar-brand {
  padding: 16px 16px 14px; border-bottom: 1px solid rgba(255,255,255,0.08);
  display: flex; align-items: center; gap: 10px;
}
.sidebar-brand { padding: 18px 16px 16px; }
.sidebar-brand img { width: 42px; height: 42px; border-radius: 8px; background: #fff; padding: 2px; object-fit: contain; flex-shrink: 0; }
.sidebar-brand .t1 { font-size: 18px; font-weight: 800; color: #ffffff; letter-spacing: 0.6px; line-height: 1.1; }
.sidebar-brand .t2 { font-size: 13px; color: var(--accent-yellow); font-weight: 600; letter-spacing: 1.5px; margin-top: 3px; text-transform: uppercase; }
.sidebar-nav { flex: 1; overflow-y: auto; padding: 8px 0 12px; }
.sidebar-nav::-webkit-scrollbar { width: 4px; }
.sidebar-nav::-webkit-scrollbar-thumb { background: rgba(255,255,255,0.12); border-radius: 2px; }
.nav-section { font-size: 10px; color: #6b9077; text-transform: uppercase; letter-spacing: 1px; padding: 12px 18px 4px; }
.nav-item {
  display: flex; align-items: center; gap: 10px; padding: 9px 18px;
  color: var(--sidebar-text); font-size: 13px; cursor: pointer; user-select: none;
  border-left: 3px solid transparent; transition: background 120ms, border-color 120ms;
}
.nav-item .nav-ico { width: 18px; text-align: center; color: var(--sidebar-muted); font-size: 14px; flex-shrink: 0; }
.nav-item:hover { background: var(--sidebar-hover); }
.nav-item.active { background: var(--sidebar-hover); color: #fff; border-left-color: var(--accent-yellow); font-weight: 600; }
.nav-item.active .nav-ico { color: var(--accent-yellow); }
.sidebar-foot {
  padding: 12px 16px; border-top: 1px solid rgba(255,255,255,0.08);
  display: flex; align-items: center; gap: 10px;
}
.sidebar-foot .avatar { width: 30px; height: 30px; background: #2a7a50; border-radius: 50%; display: flex; align-items: center; justify-content: center; color: #fff; font-weight: 700; font-size: 12px; }
.sidebar-foot .name { font-size: 12px; color: #fff; font-weight: 500; }
.sidebar-foot .role { font-size: 10px; color: var(--sidebar-muted); }

/* Content pane sits next to the sidebar. Column flex: header on top, scroll area below. */
.app-main { flex: 1; min-width: 0; display: flex; flex-direction: column; height: 100vh; overflow: hidden; }
.app-shell .main { display: block; height: auto; flex: 1; min-height: 0; overflow-y: auto; }
.app-shell .content { height: auto; padding: 20px; }
.app-shell header.header {
  position: static; flex-shrink: 0; height: 56px;
  background: #ffffff; color: var(--text); border-bottom: 1px solid var(--border);
  box-shadow: none; padding: 10px 20px; gap: 12px;
}
/* Remove the big header-logo block — brand lives in the sidebar now */
.app-shell .header .header-logo { display: none; }
.app-shell .header h1 { color: var(--text); font-size: 15px; letter-spacing: 0.2px; }
.app-shell .header-logo .dot { background: var(--accent-yellow); box-shadow: 0 0 6px rgba(245,197,24,0.5); }
.app-shell #header-sub { color: var(--text2); }

/* Sidebar toggle button in the header */
.sidebar-toggle {
  background: none; border: 1px solid var(--border); border-radius: 6px;
  width: 34px; height: 34px; cursor: pointer; color: var(--text);
  display: flex; align-items: center; justify-content: center; font-size: 18px;
}
.sidebar-toggle:hover { background: var(--green-dim); border-color: var(--green-bright); color: var(--green-bright); }

/* Hide the old horizontal tab strip — navigation lives in the sidebar now */
.app-shell .tabs { display: none !important; }

/* Primary buttons become corporate green */
.btn-green { background: var(--sidebar-bg); color: #fff; border-color: var(--sidebar-bg); }
.btn-green:hover { background: var(--green-bright); border-color: var(--green-bright); color: #fff; }

/* Cards get a crisp white surface and a thin border */
.section, .kpi-card { background: var(--bg1); border: 1px solid var(--border); border-radius: 10px; }
.kpi-card { border-left: 4px solid var(--sidebar-bg); }
.kpi-card.green { border-left-color: var(--green-bright); }
.kpi-card.yellow { border-left-color: var(--accent-yellow); }
.kpi-card.red { border-left-color: var(--red-light); }
.kpi-card.blue { border-left-color: var(--sidebar-bg); }

/* Table headers use deep green; badges use sage tint */
table thead th, thead th { background: var(--sidebar-bg) !important; color: #fff !important; border-color: rgba(0,0,0,0.25) !important; }
.badge-blue, .badge-green { background: var(--green-dim); color: var(--green-bright); }

/* Sidebar collapsed state (icon rail, 56px) */
.app-shell.sidebar-collapsed .sidebar { width: 56px; min-width: 56px; }
.app-shell.sidebar-collapsed .sidebar-brand { padding: 14px 10px; justify-content: center; }
.app-shell.sidebar-collapsed .sidebar-brand .t1,
.app-shell.sidebar-collapsed .sidebar-brand .t2,
.app-shell.sidebar-collapsed .nav-section,
.app-shell.sidebar-collapsed .nav-item span:not(.nav-ico),
.app-shell.sidebar-collapsed .sidebar-foot .name,
.app-shell.sidebar-collapsed .sidebar-foot .role { display: none; }
.app-shell.sidebar-collapsed .nav-item { padding: 10px 0; justify-content: center; }
.app-shell.sidebar-collapsed .sidebar-foot { padding: 12px 10px; justify-content: center; }

/* ── Mobile: sidebar slides over, backdrop dims the page ── */
.sidebar-backdrop {
  display: none; position: fixed; inset: 0; background: rgba(13,51,33,0.55); z-index: 60;
}
/* Sidebar foot logout button — primary way to log out on phones */
.sidebar-logout {
  background: transparent; border: 1px solid rgba(255,255,255,0.18); color: #fff;
  padding: 4px 10px; border-radius: 5px; font-size: 11px; cursor: pointer;
  margin-left: 4px; white-space: nowrap;
}
.sidebar-logout:hover { background: rgba(255,255,255,0.08); border-color: var(--accent-yellow); color: var(--accent-yellow); }
@media (max-width: 860px) {
  .app-shell .sidebar {
    position: fixed; top: 0; left: 0; height: 100vh;
    transform: translateX(-100%); box-shadow: 4px 0 16px rgba(0,0,0,0.25);
  }
  .app-shell.sidebar-open .sidebar { transform: translateX(0); }
  .app-shell.sidebar-open .sidebar-backdrop { display: block; }
  .app-shell.sidebar-collapsed .sidebar { width: 240px; min-width: 240px; }
  .app-shell.sidebar-collapsed .sidebar-brand { padding: 16px 16px 14px; justify-content: flex-start; }
  .app-shell.sidebar-collapsed .sidebar-brand .t1,
  .app-shell.sidebar-collapsed .sidebar-brand .t2,
  .app-shell.sidebar-collapsed .nav-section,
  .app-shell.sidebar-collapsed .nav-item span:not(.nav-ico),
  .app-shell.sidebar-collapsed .sidebar-foot .name,
  .app-shell.sidebar-collapsed .sidebar-foot .role { display: inline; }
  .app-shell.sidebar-collapsed .nav-item { padding: 9px 18px; justify-content: flex-start; }
  .app-shell .header h1 { font-size: 13px; }
  .app-shell .header-right .btn { padding: 4px 8px; font-size: 11px; }
  /* Declutter the mobile header: hide user chip + Logout here, since both live in the
     sidebar foot on phones. Keep Refresh (critical) as an icon-sized button. */
  .app-shell .header-right #user-info,
  .app-shell .header-right .refresh-info,
  .app-shell .header-right .btn[onclick="doLogout()"] { display: none; }
  .content { padding: 10px; }
}

/* ═══════════════════════════════════════════════════════════════════════════
   Option B — Comfortable sizing.
   Chosen as the baseline: matches Excel/Sheets body size (13px), tables scan
   cleanly without crowding, phones still show several rows per screen. */
body, .app-shell { font-size: 14px; }
.app-shell .nav-item { font-size: 14px; }
.app-shell .nav-section { font-size: 12px; letter-spacing: 0.8px; }
.app-shell .sidebar-foot .name { font-size: 14px; }
.app-shell .sidebar-foot .role { font-size: 12px; }
.app-shell .header h1 { font-size: 17px; }
.app-shell .section-header .section-title { font-size: 17px; }
.app-shell .kpi-card .kpi-label { font-size: 12px; }
.app-shell .kpi-card [style*="font-size:22px"],
.app-shell .kpi-card [style*="font-size: 22px"] { font-size: 24px !important; }
.app-shell .section .section-title + div,
.app-shell .section-actions { font-size: 12px; }
.app-shell .filter-bar label,
.app-shell .filter-bar .fb-group label,
.app-shell .fb-group label { font-size: 12px; letter-spacing: 0.3px; }
.app-shell .filter-select,
.app-shell .filter-bar input,
.app-shell .table-search { font-size: 13px; }
.app-shell table, .app-shell table th, .app-shell table td,
.app-shell .section table { font-size: 13px; }
.app-shell .table-wrap table thead th { font-size: 12px; padding: 10px 11px; letter-spacing: 0.3px; }
.app-shell .table-wrap table tbody td { padding: 9px 10px; }
.app-shell .badge { font-size: 11px; padding: 3px 9px; }
.app-shell .btn { font-size: 13px; }
.app-shell .btn-sm { font-size: 12px; padding: 6px 11px; }
.app-shell .page-info { font-size: 12px; }
.app-shell .page-btn { font-size: 12px; padding: 5px 10px; }
.app-shell #header-sub,
.app-shell #user-info,
.app-shell .refresh-info { font-size: 12px; display: inline-flex; align-items: center; gap: 7px; padding: 4px 10px; background: var(--bg2); border: 1px solid var(--border); border-radius: 14px; color: var(--text); font-family: inherit; }
.app-shell .freshness-dot { width: 9px; height: 9px; border-radius: 50%; background: #B4B2A9; flex-shrink: 0; box-shadow: 0 0 0 2px rgba(0,0,0,0.04); }
.app-shell .refresh-info.fresh { background: #EAF3DE; border-color: #97C459; color: #173404; }
.app-shell .refresh-info.fresh .freshness-dot { background: #639922; box-shadow: 0 0 6px rgba(99,153,34,0.5); }
.app-shell .refresh-info.stale { background: #FAEEDA; border-color: #EF9F27; color: #633806; }
.app-shell .refresh-info.stale .freshness-dot { background: #EF9F27; box-shadow: 0 0 6px rgba(239,159,39,0.55); }
.app-shell .refresh-info.old { background: #FCEBEB; border-color: #E24B4A; color: #501313; }
.app-shell .refresh-info.old .freshness-dot { background: #A32D2D; box-shadow: 0 0 6px rgba(163,45,45,0.55); animation: pulse 2s infinite; }

/* Let tables fill the available vertical space — remove the arbitrary 500-620px
   cap in favour of a viewport-relative height. The sticky table headers make the
   scrolling container feel like a pinned pane rather than a cropped card. */
.app-shell .table-wrap { max-height: calc(100vh - 260px) !important; min-height: 240px; }
.app-shell .section { display: flex; flex-direction: column; }

/* ═══════════════════════════════════════════════════════════════════════════
   Crisp, sharp colour overrides.
   Replace every translucent pill/badge/cell with a SOLID background + dark text
   from the same hue family — at WCAG AA contrast on pale fills. The theme now
   never relies on 10–20% alpha washes that disappear in bright light. */

/* Status pills (SKU status column) */
.app-shell .status-critical    { background: #FFCDD2 !important; color: #8B1F1F !important; border: 1px solid #F09595 !important; }
.app-shell .status-oos         { background: #F09595 !important; color: #4A0F0F !important; border: 1px solid #E24B4A !important; }
.app-shell .status-overstock   { background: #FFE0B2 !important; color: #7A4B00 !important; border: 1px solid #F2B86B !important; }
.app-shell .status-aging       { background: #FAEEDA !important; color: #633806 !important; border: 1px solid #EF9F27 !important; }
.app-shell .status-p8          { background: #E0E0E0 !important; color: #2C2C2A !important; border: 1px solid #B4B2A9 !important; }
.app-shell .status-dead        { background: #D3D1C7 !important; color: #2C2C2A !important; border: 1px solid #888780 !important; }
.app-shell .status-idle        { background: #F1EFE8 !important; color: #5F5E5A !important; border: 1px solid #B4B2A9 !important; font-style: normal !important; }
.app-shell .status-excluded    { background: #E6F1FB !important; color: #042C53 !important; border: 1px solid #85B7EB !important; font-style: normal !important; }
.app-shell .status-wellstocked { background: #C0DD97 !important; color: #173404 !important; border: 1px solid #97C459 !important; }
.app-shell .status-healthy     { background: #C0DD97 !important; color: #173404 !important; border: 1px solid #639922 !important; }
.app-shell .status-normal      { background: #C0DD97 !important; color: #173404 !important; border: 1px solid #639922 !important; }
.app-shell .status-critical, .app-shell .status-oos,
.app-shell .status-overstock, .app-shell .status-aging,
.app-shell .status-p8, .app-shell .status-dead, .app-shell .status-idle,
.app-shell .status-excluded, .app-shell .status-wellstocked,
.app-shell .status-healthy, .app-shell .status-normal {
  font-size: 11px !important; font-weight: 700 !important; padding: 3px 9px !important; border-radius: 10px !important;
}

/* Store Risk Matrix pills (Days Cover / Critical % / OOS % / Overstock %) */
.app-shell .risk-pill { font-size: 12px !important; font-weight: 700 !important; padding: 4px 10px !important; border-radius: 10px !important; letter-spacing: 0.1px; }
.app-shell .risk-low  { background: #C0DD97 !important; color: #173404 !important; border: 1px solid #639922 !important; }
.app-shell .risk-med  { background: #FAC775 !important; color: #633806 !important; border: 1px solid #BA7517 !important; }
.app-shell .risk-high { background: #F09595 !important; color: #501313 !important; border: 1px solid #E24B4A !important; }
.app-shell .risk-none { background: #E6EBE0 !important; color: #2C2C2A !important; border: 1px solid #B4B2A9 !important; }

/* Area badges and SKU-count badges */
.app-shell .badge-blue  { background: #0d3321 !important; color: #ffffff !important; border: 1px solid #0d3321 !important; font-weight: 700 !important; }
.app-shell .badge-green { background: #C0DD97 !important; color: #173404 !important; border: 1px solid #639922 !important; font-weight: 700 !important; }
.app-shell .badge-amber, .app-shell .badge-yellow { background: #FAC775 !important; color: #633806 !important; border: 1px solid #BA7517 !important; font-weight: 700 !important; }
.app-shell .badge-red   { background: #F09595 !important; color: #501313 !important; border: 1px solid #E24B4A !important; font-weight: 700 !important; }

/* ABC letter pill in SKU rows */
.app-shell .abc-pill[data-abc="A"] { background: #C0DD97 !important; color: #173404 !important; border: 1px solid #639922 !important; }
.app-shell .abc-pill[data-abc="B"] { background: #FAC775 !important; color: #633806 !important; border: 1px solid #BA7517 !important; }
.app-shell .abc-pill[data-abc="C"] { background: #E0E0E0 !important; color: #2C2C2A !important; border: 1px solid #888780 !important; }
.app-shell .abc-pill { font-weight: 700 !important; }

/* SOND month-band sub-headers and cells — switch pale tints to solid */
.app-shell .sond-matrix td.cell-met       { background: #DFEDD2 !important; }
.app-shell .sond-matrix td.cell-close     { background: #FFE5A8 !important; }
.app-shell .sond-matrix td.cell-short     { background: #FBC7C7 !important; }
.app-shell .sond-matrix td.cell-over      { background: #B5D4F4 !important; }
.app-shell .sond-matrix td.cell-unplanned { background: #CFBFF2 !important; }
.app-shell .sond-matrix .b-met   { color: #173404 !important; font-weight: 700; }
.app-shell .sond-matrix .b-close { color: #633806 !important; font-weight: 700; }
.app-shell .sond-matrix .b-short { color: #501313 !important; font-weight: 700; }
.app-shell .sond-matrix .b-over  { color: #042C53 !important; font-weight: 700; }
.app-shell .sond-matrix .b-unplanned { color: #26215C !important; font-weight: 700; }

/* ABC Analysis table group tints */
.app-shell #abcstore-table .g-t { background: #E6F1FB !important; }
.app-shell #abcstore-table .g-a { background: #EAF3DE !important; }
.app-shell #abcstore-table .g-b { background: #FAEEDA !important; }
.app-shell #abcstore-table .g-c { background: #FCEBEB !important; }
.app-shell #abcstore-table tr.abc-total td.g-t { background: #B5D4F4 !important; color: #042C53 !important; font-weight: 700; }
.app-shell #abcstore-table tr.abc-total td.g-a { background: #C0DD97 !important; color: #173404 !important; font-weight: 700; }
.app-shell #abcstore-table tr.abc-total td.g-b { background: #FAC775 !important; color: #633806 !important; font-weight: 700; }
.app-shell #abcstore-table tr.abc-total td.g-c { background: #F09595 !important; color: #501313 !important; font-weight: 700; }

/* Monetary green values, lost sales red — bump weight for crispness */
.app-shell table td[style*="color:var(--green-bright)"],
.app-shell table td[style*="color: var(--green-bright)"] { color: #1a6d3d !important; font-weight: 700 !important; }
.app-shell table td[style*="color:var(--red-light)"],
.app-shell table td[style*="color: var(--red-light)"] { color: #b93028 !important; font-weight: 700 !important; }

/* Numbers in table cells get a tabular rhythm */
.app-shell table td.mono, .app-shell table td.num { font-family: 'JetBrains Mono', 'IBM Plex Mono', Consolas, monospace !important; font-variant-numeric: tabular-nums; }

/* Kill the AI Brief gradient — sharp solid card instead */
.app-shell #ai-brief-card { background: #ffffff !important; border: 1px solid var(--border) !important; border-left: 4px solid var(--sidebar-bg) !important; }

/* Alternating zebra on tables for scanability — no translucent */
.app-shell .table-wrap tbody tr:nth-child(even) td { background: #f6f8f4; }
.app-shell .table-wrap tbody tr:hover td { background: #EAF2E4 !important; }

/* Status dot in the "Cache ready" strip — solid bright green */
.app-shell .cache-status, .app-shell .cache-ready-strip { background: #EAF2E4 !important; color: #0d3321 !important; border: 1px solid #C0DD97 !important; }

/* Phones: trim one notch so several rows stay on screen without zoom */
@media (max-width: 480px) {
  .app-shell table, .app-shell table th, .app-shell table td { font-size: 12px; }
  .app-shell .table-wrap table thead th { padding: 7px 8px; }
  .app-shell .table-wrap table tbody td { padding: 7px 8px; }
  .app-shell .nav-item { font-size: 15px; padding: 11px 18px; }
  .app-shell .header h1 { font-size: 15px; }
  .app-shell .table-wrap { max-height: calc(100vh - 230px) !important; }
}
</style>
</head>
<body>

<div id="camera-modal" style="display:none;">
  <div class="camera-box">
    <div class="camera-header">
      <div style="font-size:14px;font-weight:600;">📷 Scan Barcode</div>
      <button onclick="closeCameraScan()" style="background:none;border:none;color:var(--text);font-size:22px;cursor:pointer;line-height:1;">×</button>
    </div>
    <div id="camera-reader" style="width:100%;"></div>
    <div class="camera-status" id="camera-status">Initializing camera...</div>
    <div class="camera-hint">Point your camera at the barcode</div>
  </div>
</div>

<div id="inactivity-modal" style="display:none;">
  <div class="inactivity-box">
    <div class="inactivity-icon">⏰</div>
    <div class="inactivity-title">Session expiring soon</div>
    <div class="inactivity-text">You will be logged out in <span id="inactivity-countdown">60</span> seconds due to inactivity.</div>
    <button class="login-btn" onclick="stayLoggedIn()">Stay Logged In</button>
  </div>
</div>

<div id="login-screen" style="display:none;">
  <div class="login-box">
    <div class="login-logo">
      <div class="dot" style="width:12px;height:12px;border-radius:50%;background:#3fb950;box-shadow:0 0 10px #3fb950;"></div>
      <span>CAMANAVA INVENTORY</span>
    </div>
    <div class="login-subtitle">Sign in to continue</div>
    <input type="text" id="login-username" class="login-input" placeholder="Username" autocomplete="username"/>
    <input type="password" id="login-password" class="login-input" placeholder="Password" autocomplete="current-password"/>
    <div class="login-error" id="login-error"></div>
    <button class="login-btn" id="login-btn" onclick="doLogin()">Sign In</button>
  </div>
</div>

<div id="loading-overlay">
  <div style="display:flex;align-items:center;gap:10px;">
    <div class="dot" style="width:10px;height:10px;border-radius:50%;background:#3fb950;box-shadow:0 0 8px #3fb950;animation:pulse 1s infinite;"></div>
    <span style="font-family:'IBM Plex Mono',monospace;font-size:14px;font-weight:600;color:#e6edf3;">CAMANAVA INVENTORY</span>
  </div>
  <div class="loader-bar"><div class="loader-bar-fill"></div></div>
  <div class="loader-text" id="loading-msg">Connecting to data source...</div>
</div>

<div id="app" class="app-shell" style="display:none;">

<aside class="sidebar" id="sidebar">
  <div class="sidebar-brand">
    <img src="/icon.png" alt=""/>
    <div>
      <div class="t1">CAMANAVA</div>
      <div class="t2">Inventory</div>
    </div>
  </div>
  <nav class="sidebar-nav" id="sidebar-nav">
    <div class="nav-section">Dashboard</div>
    <div class="nav-item active" data-tab="overview" onclick="showTab('overview')"><span class="nav-ico">▦</span><span>Overview</span></div>

    <div class="nav-section">Problem status</div>
    <div class="nav-item" data-tab="outofstock" onclick="showTab('outofstock')"><span class="nav-ico">⊘</span><span>Out of Stock</span></div>
    <div class="nav-item" data-tab="critical" onclick="showTab('critical')"><span class="nav-ico">!</span><span>Critical</span></div>
    <div class="nav-item" data-tab="overstock" onclick="showTab('overstock')"><span class="nav-ico">⬢</span><span>Overstock</span></div>
    <div class="nav-item" data-tab="aging" onclick="showTab('aging')"><span class="nav-ico">◴</span><span>Aging</span></div>
    <div class="nav-item" data-tab="blackinv" onclick="showTab('blackinv')"><span class="nav-ico">◼</span><span>Black Inventory</span></div>
    <div class="nav-item" data-tab="negsku" onclick="showTab('negsku')"><span class="nav-ico">△</span><span>Negative SKU</span></div>
    <div class="nav-item" data-tab="deadstock" onclick="showTab('deadstock')"><span class="nav-ico">☠</span><span>P8 Weeks No Sales</span></div>

    <div class="nav-section">Analysis</div>
    <div class="nav-item" data-tab="stores" onclick="showTab('stores')"><span class="nav-ico">⌂</span><span>Stores</span></div>
    <div class="nav-item" data-tab="suppliers" onclick="showTab('suppliers')"><span class="nav-ico">▤</span><span>Suppliers</span></div>
    <div class="nav-item" data-tab="skus" onclick="showTab('skus')"><span class="nav-ico">⚲</span><span>SKU Analysis</span></div>
    <div class="nav-item" data-tab="top300" onclick="showTab('top300')"><span class="nav-ico">★</span><span>Top 300 Blitz</span></div>
    <div class="nav-item" data-tab="ricereview" onclick="showTab('ricereview')"><span class="nav-ico">◉</span><span>Rice Stock Review</span></div>
    <div class="nav-item" data-tab="agingblack" onclick="showTab('agingblack')"><span class="nav-ico">◐</span><span>Aging &amp; Black Summary</span></div>
    <div class="nav-item" data-tab="sond" onclick="showTab('sond')"><span class="nav-ico">◆</span><span>SOND</span></div>
    <div class="nav-item" data-tab="ham" onclick="showTab('ham')"><span class="nav-ico">◈</span><span>SOND HAM Inventory</span></div>
    <div class="nav-item" data-tab="focusbrand" onclick="showTab('focusbrand')"><span class="nav-ico">⬚</span><span>Focus Brand</span></div>

    <div class="nav-section" id="nav-section-system">System</div>
    <div class="nav-item" data-tab="logs" id="nav-logs" style="display:none;" onclick="showTab('logs')"><span class="nav-ico">⚑</span><span>Activity Log</span></div>
  </nav>
  <div class="sidebar-foot">
    <div class="avatar" id="sidebar-avatar">CM</div>
    <div style="flex:1;min-width:0;">
      <div class="name" id="sidebar-username">–</div>
      <div class="role" id="sidebar-role">–</div>
    </div>
    <button class="sidebar-logout" onclick="doLogout()" title="Log out">⇠</button>
  </div>
</aside>
<div class="sidebar-backdrop" onclick="toggleSidebar(false)"></div>

<div class="app-main">
<header class="header">
  <button class="sidebar-toggle" onclick="toggleSidebar()" title="Show / hide navigation" aria-label="Toggle navigation">☰</button>
  <div class="header-logo">
    <div class="dot"></div>
    <div>
      <h1>CAMANAVA INVENTORY DASHBOARD</h1>
      <span id="header-sub">Loading...</span>
    </div>
  </div>
  <div class="header-right">
    <span id="user-info" style="font-size:11px;color:var(--text2);font-family:'IBM Plex Mono',monospace;"></span>
    <div class="refresh-info" id="refresh-info" title="When the raw data was last saved to Google Drive">
      <span class="freshness-dot" id="freshness-dot"></span>
      <span id="freshness-text">Data updated –</span>
    </div>
    <button class="btn btn-green" onclick="triggerRefresh()">↺ Refresh</button>
    <button class="btn" onclick="doLogout()">Logout</button>
  </div>
</header>

<div class="main">

  <!-- SIDEBAR FILTERS -->
  <!-- MAIN CONTENT (full width now) -->
  <main class="content">

    <!-- TOP FILTER BAR -->
    <div class="filter-bar">
      <div class="fb-group">
        <label>Area</label>
        <select class="filter-select" id="f-area" onchange="applyFilter('area',this.value)">
          <option value="">All Areas</option>
        </select>
      </div>
      <div class="fb-group">
        <label>Category</label>
        <div class="cat-ms" id="f-category-ms" style="position:relative;display:inline-block;">
          <button type="button" class="filter-select" id="f-category-btn" onclick="toggleCategoryPop(event)" style="text-align:left;cursor:pointer;min-width:170px;">All Categories</button>
          <div id="f-category-pop" style="display:none;position:absolute;top:100%;left:0;z-index:9999;background:#111418;border:1px solid #30363d;border-radius:6px;box-shadow:0 8px 24px rgba(0,0,0,0.6);min-width:220px;max-width:300px;max-height:340px;overflow:hidden;margin-top:2px;">
            <div style="padding:8px;border-bottom:1px solid #30363d;display:flex;gap:4px;background:#161b22;">
              <input type="text" id="f-category-search" placeholder="Search..." oninput="filterCategoryPop(this.value)" style="flex:1;padding:6px 8px;font-size:12px;background:#0d1117;border:1px solid #30363d;border-radius:4px;color:#e6edf3;">
              <button type="button" onclick="resetCategoryMS();applyFilter('category','');" style="padding:4px 10px;font-size:11px;background:#21262d;border:1px solid #30363d;color:#e6edf3;border-radius:4px;cursor:pointer;">Clear</button>
            </div>
            <div id="f-category-list" style="max-height:280px;overflow-y:auto;padding:4px 0;background:#111418;"></div>
          </div>
        </div>
      </div>
      <div class="fb-group">
        <label>Store</label>
        <select class="filter-select" id="f-store" onchange="applyFilter('store',this.value)">
          <option value="">All Stores</option>
        </select>
      </div>
      <div class="fb-group">
        <label>Department</label>
        <select class="filter-select" id="f-dept" onchange="applyFilter('dept',this.value)">
          <option value="">All Departments</option>
        </select>
      </div>
      <div class="fb-group">
        <label>Sub-Department</label>
        <select class="filter-select" id="f-subdept" onchange="applyFilter('subDept',this.value)">
          <option value="">All Sub-Depts</option>
        </select>
      </div>
      <div class="fb-group">
        <label>Class</label>
        <select class="filter-select" id="f-cls" onchange="applyFilter('cls',this.value)">
          <option value="">All Classes</option>
        </select>
      </div>
      <div class="fb-group">
        <label>PO Type</label>
        <select class="filter-select" id="f-potype" onchange="applyFilter('poType',this.value)">
          <option value="">All PO Types</option>
        </select>
      </div>
      <div class="fb-group">
        <label>Supplier</label>
        <select class="filter-select" id="f-supplier" onchange="applyFilter('supplier',this.value)">
          <option value="">All Suppliers</option>
        </select>
      </div>
      <div class="fb-actions">
        <div class="active-filters" id="active-filters"></div>
        <button class="btn btn-sm" onclick="clearFilters()">✕ Clear</button>
      </div>
    </div>

    <!-- STATUS BAR -->
    <div class="status-bar" id="status-bar">
      <div class="status-dot green" id="status-dot"></div>
      <span id="status-text">Ready</span>
      <span style="margin-left:auto;" id="status-rows">–</span>
    </div>

    <!-- TABS -->
    <div class="tabs">
      <div class="tab active" onclick="showTab('overview')">Overview</div>
      <div class="tab" onclick="showTab('outofstock')">🚫 Out of Stock</div>
      <div class="tab" onclick="showTab('critical')">⚠ Critical</div>
      <div class="tab" onclick="showTab('overstock')">📦 Overstock</div>
      <div class="tab" onclick="showTab('aging')">📅 Aging</div>
      <div class="tab" onclick="showTab('blackinv')">⬛ Black Inventory</div>
      <div class="tab" onclick="showTab('negsku')">⚠️ Negative SKU</div>
      <div class="tab" onclick="showTab('deadstock')">💀 P8 Weeks No Sales</div>
      <div class="tab" onclick="showTab('stores')">🏪 Stores</div>
      <div class="tab" onclick="showTab('suppliers')">🏭 Suppliers</div>
      <div class="tab" onclick="showTab('skus')">🔍 SKU Analysis</div>
      <div class="tab" onclick="showTab('top300')">⭐ Top 300 SKU Blitz</div>
      <div class="tab" onclick="showTab('ricereview')">🌾 Rice Stock Review</div>
      <div class="tab" onclick="showTab('focusbrand')">🏷 Focus Brand</div>
      <div class="tab" onclick="showTab('agingblack')">📉 Aging & Black Summary</div>
      <div class="tab" onclick="showTab('sond')">🎄 SOND</div>
      <div class="tab" onclick="showTab('ham')">🍖 SOND HAM Inventory</div>
      <div class="tab" id="tab-btn-logs" onclick="showTab('logs')" style="display:none;">🔐 Activity Log</div>
    </div>

    <!-- OVERVIEW TAB -->
    <div id="tab-overview">
      <!-- AI MORNING BRIEF -->
      <div class="section" id="ai-brief-card" style="margin-bottom:8px;background:linear-gradient(135deg,rgba(88,166,255,0.08),rgba(88,166,255,0.02));border:1px solid rgba(88,166,255,0.25);">
        <div class="section-header" style="padding-bottom:6px;">
          <div class="section-title" style="font-size:14px;">🤖 AI Morning Brief
            <span id="ai-brief-time" style="font-size:10px;color:var(--text2);font-weight:400;margin-left:6px;"></span>
            <span id="ai-brief-build" style="font-size:9px;color:var(--text2);font-weight:400;margin-left:6px;opacity:0.8;"></span>
          </div>
          <div class="section-actions">
            <button class="btn btn-sm" id="ai-brief-refresh" onclick="loadMorningBrief(true)" title="Regenerate">↻ Refresh</button>
          </div>
        </div>
        <div id="ai-brief-body" style="padding:6px 4px 4px;font-size:13px;line-height:1.7;color:var(--text1);white-space:pre-wrap;">Tap Refresh to generate your daily inventory brief.</div>
      </div>

      <div class="kpi-grid" id="kpi-grid">
        <div class="kpi-card"><div class="kpi-label">Loading...</div></div>
      </div>

      <!-- STORE RISK MATRIX -->
      <div class="section" style="margin-top:4px;">
        <div class="section-header">
          <div class="section-title">📊 Store Risk Matrix
            <span style="font-size:10px;color:var(--text2);margin-left:8px;">
              <span style="color:#3fb950;">🟢 Low</span> &nbsp;
              <span style="color:#e3b341;">🟡 Medium</span> &nbsp;
              <span style="color:#f85149;">🔴 High</span>
            </span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search store..." oninput="searchTable('risk-matrix-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportStoreRiskExcel()">⬇ Export Excel</button>
            <button class="btn btn-sm" id="store-risk-png-btn" onclick="exportStoreRiskPNG()">📷 Export PNG</button>
          </div>
        </div>
        <div class="table-wrap" style="max-height:520px;">
          <table id="risk-matrix-table">
            <thead><tr>
              <th onclick="sortRiskTable(0)">Store #</th>
              <th onclick="sortRiskTable(1)">Store Name</th>
              <th onclick="sortRiskTable(2)">Area</th>
              <th onclick="sortRiskTable(3)">SKUs</th>
              <th onclick="sortRiskTable(4)" title="Avg days of inventory at current sales pace">Days Cover</th>
              <th onclick="sortRiskTable(5)" title="< 2 weeks supply / Total SKUs">Critical %</th>
              <th onclick="sortRiskTable(6)" title="Out of Stock / Total SKUs">OOS %</th>
              <th onclick="sortRiskTable(7)" title="> 12 weeks supply / Total SKUs">Overstock %</th>
              <th onclick="sortRiskTable(8)" title="No sales 8 weeks / Total SKUs">Dead %</th>
              <th onclick="sortRiskTable(9)">Lost Sales/Wk</th>
            </tr></thead>
            <tbody id="risk-matrix-body"></tbody>
          </table>
        </div>
      </div>

      <!-- TOP 300 SKU STORE PERFORMANCE -->
      <div class="section" style="margin-top:4px;">
        <div class="section-header">
          <div class="section-title">🎯 Top 300 SKU Store Performance
            <span style="font-size:10px;color:var(--text2);margin-left:8px;">
              Score = (OOS% × 0.6) + (Critical% × 0.4) &nbsp;|&nbsp;
              <span style="color:#3fb950;">🟢 Best</span> &nbsp;
              <span style="color:#e3b341;">🟡 Watch</span> &nbsp;
              <span style="color:#f85149;">🔴 Worst</span>
            </span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search store..." oninput="searchTable('top300-perf-table',this.value)"/>
          </div>
        </div>
        <div class="table-wrap" style="max-height:520px;">
          <table id="top300-perf-table">
            <thead><tr>
              <th onclick="sortTop300Perf(0)">Rank</th>
              <th onclick="sortTop300Perf(1)">Store #</th>
              <th onclick="sortTop300Perf(2)">Store Name</th>
              <th onclick="sortTop300Perf(3)">Area</th>
              <th onclick="sortTop300Perf(4)" title="Top 300 entries matched against InvData for this store">SKUs</th>
              <th onclick="sortTop300Perf(5)" title="Out of Stock in Top 300 / Total">OOS %</th>
              <th onclick="sortTop300Perf(6)" title="Critical (WTS < 2 wks) in Top 300 / Total">Critical %</th>
              <th onclick="sortTop300Perf(7)" title="Healthy in Top 300 / Total">Healthy %</th>
              <th onclick="sortTop300Perf(8)" title="(OOS% × 0.6) + (Critical% × 0.4)">Score</th>
            </tr></thead>
            <tbody id="top300-perf-body"></tbody>
          </table>
        </div>
      </div>

      <div class="charts-grid" style="margin-top:4px;">
        <div class="chart-card">
          <div class="chart-title">Top 10 Stores by Inventory Value</div>
          <canvas id="chart-stores"></canvas>
        </div>
        <div class="chart-card">
          <div class="chart-title">Top 10 Suppliers by Inventory Value</div>
          <canvas id="chart-suppliers"></canvas>
        </div>
        <div class="chart-card">
          <div class="chart-title">Inventory Value by Category</div>
          <canvas id="chart-categories"></canvas>
        </div>
        <div class="chart-card">
          <div class="chart-title">Inventory Risk Distribution</div>
          <canvas id="chart-risk"></canvas>
        </div>
      </div>

      <!-- STORE-LEVEL PROBLEM INVENTORY (Black Inv, Aging, Overstock) -->
      <div class="section" style="margin-top:4px;">
        <div class="section-header">
          <div class="section-title">🏪 Problem Inventory by Store
            <span style="font-size:10px;color:var(--text2);margin-left:8px;">On-Hand qty and Inventory Value across Black Inventory, Aging, and Overstock</span>
          </div>
          <div class="section-actions">
            <button class="btn btn-sm" onclick="exportProblemInventory()" id="problem-inv-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <!-- Summary KPI strip -->
        <div class="kpi-grid" id="problem-inv-kpis" style="margin-bottom:12px;"></div>
        <!-- Three side-by-side charts -->
        <div class="summary-grid" style="grid-template-columns:1fr 1fr 1fr;margin-bottom:12px;">
          <div class="summary-card">
            <div class="summary-card-title" style="color:#f85149;">⬛ Black Inventory — Top 10 Stores by Value</div>
            <div class="summary-card-body" id="problem-blackinv-chart" style="min-height:260px;"></div>
          </div>
          <div class="summary-card">
            <div class="summary-card-title" style="color:#e3b341;">📅 Aging — Top 10 Stores by Value</div>
            <div class="summary-card-body" id="problem-aging-chart" style="min-height:260px;"></div>
          </div>
          <div class="summary-card">
            <div class="summary-card-title" style="color:#d29922;">📦 Overstock — Top 10 Stores by Value</div>
            <div class="summary-card-body" id="problem-overstock-chart" style="min-height:260px;"></div>
          </div>
        </div>
        <!-- Combined table: per-store breakdown -->
        <div class="table-wrap" style="max-height:520px;overflow:auto;">
          <table id="problem-inv-table">
            <thead><tr>
              <th data-field="storeNumber" onclick="sortTable('problem-inv-table',0)">Store #</th>
              <th data-field="storeName" onclick="sortTable('problem-inv-table',1)">Store Name</th>
              <th data-field="area" onclick="sortTable('problem-inv-table',2)">Area</th>
              <th data-field="blackCount" onclick="sortTable('problem-inv-table',3)" style="color:#f85149;">Black Inv SKUs</th>
              <th data-field="blackOnHand" onclick="sortTable('problem-inv-table',4)" style="color:#f85149;">Black Inv On Hand</th>
              <th data-field="blackValue" onclick="sortTable('problem-inv-table',5)" style="color:#f85149;">Black Inv Value</th>
              <th data-field="agingCount" onclick="sortTable('problem-inv-table',6)" style="color:#e3b341;">Aging SKUs</th>
              <th data-field="agingOnHand" onclick="sortTable('problem-inv-table',7)" style="color:#e3b341;">Aging On Hand</th>
              <th data-field="agingValue" onclick="sortTable('problem-inv-table',8)" style="color:#e3b341;">Aging Value</th>
              <th data-field="overstockCount" onclick="sortTable('problem-inv-table',9)" style="color:#d29922;">Overstock SKUs</th>
              <th data-field="overstockOnHand" onclick="sortTable('problem-inv-table',10)" style="color:#d29922;">Overstock On Hand</th>
              <th data-field="overstockValue" onclick="sortTable('problem-inv-table',11)" style="color:#d29922;">Overstock Value</th>
              <th data-field="totalProblemValue" onclick="sortTable('problem-inv-table',12)">Total Problem Value</th>
            </tr></thead>
            <tbody id="problem-inv-body"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- CRITICAL TAB -->
    <div id="tab-critical" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">⚠ Critical Stock <span class="badge badge-red" id="critical-count">0</span></div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('critical-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('critical')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="critical-table">
            <thead><tr>
              <th data-field="store" onclick="sortTable('critical-table',0)">Store</th>
              <th data-field="area" onclick="sortTable('critical-table',1)">Area</th>
              <th data-field="skuCode" onclick="sortTable('critical-table',2)">SKU Code</th>
              <th data-field="skuDesc" onclick="sortTable('critical-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('critical-table',4)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('critical-table',5)">On Hand</th>
              <th data-field="onHandValue" onclick="sortTable('critical-table',6)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('critical-table',7)">Sales/Inv Ratio</th>
              <th data-field="currentWkSales" onclick="sortTable('critical-table',8)">Cur Wk Sales</th>
              <th data-field="p8ave" onclick="sortTable('critical-table',9)">P8 Ave/Week</th>
              <th data-field="wtsNet" onclick="sortTable('critical-table',10)">WTS Net</th>
              <th data-field="totalPO" onclick="sortTable('critical-table',11)">Total PO</th>
              <th data-field="dateLastSold" onclick="sortTable('critical-table',12)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('critical-table',13)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('critical-table',14)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('critical-table',15)">Transfer Out</th>
              <th>Action</th>
            </tr></thead>
            <tbody id="critical-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="critical-pagination"></div>
      </div>
    </div>

    <!-- OVERSTOCK TAB -->
    <div id="tab-overstock" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">📦 Overstock Items <span class="badge badge-yellow" id="overstock-count">0</span>
            <span class="totals-pill" id="overstock-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('overstock-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('overstock')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="overstock-table">
            <thead><tr>
              <th data-field="store" onclick="sortTable('overstock-table',0)">Store</th>
              <th data-field="area" onclick="sortTable('overstock-table',1)">Area</th>
              <th data-field="skuCode" onclick="sortTable('overstock-table',2)">SKU Code</th>
              <th data-field="skuDesc" onclick="sortTable('overstock-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('overstock-table',4)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('overstock-table',5)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('overstock-table',6)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('overstock-table',7)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('overstock-table',8)">Sales/Inv Ratio</th>
              <th data-field="p8ave" onclick="sortTable('overstock-table',9)">P8 Ave/Week</th>
              <th data-field="wtsNet" onclick="sortTable('overstock-table',10)">WTS Net</th>
              <th data-field="dateLastSold" onclick="sortTable('overstock-table',11)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('overstock-table',12)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('overstock-table',13)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('overstock-table',14)">Transfer Out</th>
              <th>Action</th>
            </tr></thead>
            <tbody id="overstock-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="overstock-pagination"></div>
      </div>
    </div>

    <!-- AGING TAB -->
    <div id="tab-aging" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">📅 Aging Items <span class="badge badge-yellow" id="aging-count">0</span>
            <span class="totals-pill" id="aging-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('aging-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('aging')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="aging-table">
            <thead><tr>
              <th data-field="store" onclick="sortTable('aging-table',0)">Store</th>
              <th data-field="area" onclick="sortTable('aging-table',1)">Area</th>
              <th data-field="skuCode" onclick="sortTable('aging-table',2)">SKU Code</th>
              <th data-field="skuDesc" onclick="sortTable('aging-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('aging-table',4)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('aging-table',5)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('aging-table',6)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('aging-table',7)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('aging-table',8)">Sales/Inv Ratio</th>
              <th data-field="p8ave" onclick="sortTable('aging-table',9)">P8 Ave/Week</th>
              <th data-field="daysCover" onclick="sortTable('aging-table',10)">Days Cover</th>
              <th data-field="dateLastSold" onclick="sortTable('aging-table',11)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('aging-table',12)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('aging-table',13)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('aging-table',14)">Transfer Out</th>
              <th>Action</th>
            </tr></thead>
            <tbody id="aging-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="aging-pagination"></div>
      </div>
    </div>

    <!-- BLACK INVENTORY TAB -->
    <div id="tab-blackinv" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">⬛ Black Inventory <span class="badge badge-red" id="blackinv-count">0</span>
            <span class="totals-pill" id="blackinv-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('blackinv-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('blackinventory')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="blackinv-table">
            <thead><tr>
              <th data-field="store" onclick="sortTable('blackinv-table',0)">Store</th>
              <th data-field="area" onclick="sortTable('blackinv-table',1)">Area</th>
              <th data-field="skuCode" onclick="sortTable('blackinv-table',2)">SKU Code</th>
              <th data-field="skuDesc" onclick="sortTable('blackinv-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('blackinv-table',4)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('blackinv-table',5)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('blackinv-table',6)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('blackinv-table',7)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('blackinv-table',8)">Sales/Inv Ratio</th>
              <th data-field="p8ave" onclick="sortTable('blackinv-table',9)">P8 Ave/Week</th>
              <th data-field="daysCover" onclick="sortTable('blackinv-table',10)">Days Cover</th>
              <th data-field="dateLastSold" onclick="sortTable('blackinv-table',11)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('blackinv-table',12)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('blackinv-table',13)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('blackinv-table',14)">Transfer Out</th>
              <th>Action</th>
            </tr></thead>
            <tbody id="blackinv-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="blackinv-pagination"></div>
      </div>
    </div>

    <!-- NEGATIVE SKU TAB -->
    <div id="tab-negsku" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">⚠️ Negative SKU <span class="badge badge-red" id="negsku-count">0</span>
            <span class="totals-pill" id="negsku-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('negsku-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportNegativeSKUsExcel()" id="negsku-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <!-- Summary panels: Store + Category -->
        <div class="summary-grid">
          <div class="summary-card">
            <div class="summary-card-title">📍 Summary by Store</div>
            <div class="summary-card-body">
              <table class="summary-table">
                <thead><tr>
                  <th onclick="sortSummary('store',0)">Store</th>
                  <th onclick="sortSummary('store',1)">On Hand</th>
                  <th onclick="sortSummary('store',2)">Inv Value</th>
                  <th onclick="sortSummary('store',3)">Count</th>
                </tr></thead>
                <tbody id="negsku-summary-store"></tbody>
              </table>
            </div>
          </div>
          <div class="summary-card">
            <div class="summary-card-title">🗂 Summary by Category</div>
            <div class="summary-card-body">
              <table class="summary-table">
                <thead><tr>
                  <th onclick="sortSummary('category',0)">Category</th>
                  <th onclick="sortSummary('category',1)">On Hand</th>
                  <th onclick="sortSummary('category',2)">Inv Value</th>
                  <th onclick="sortSummary('category',3)">Count</th>
                </tr></thead>
                <tbody id="negsku-summary-cat"></tbody>
              </table>
            </div>
          </div>
        </div>
        <div class="table-wrap">
          <table id="negsku-table">
            <thead><tr>
              <th data-field="storeName" onclick="sortTable('negsku-table',0)">Store Name</th>
              <th data-field="skuCode" onclick="sortTable('negsku-table',1)">SKU</th>
              <th data-field="skuDesc" onclick="sortTable('negsku-table',2)">Description</th>
              <th data-field="supplier" onclick="sortTable('negsku-table',3)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('negsku-table',4)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('negsku-table',5)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('negsku-table',6)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('negsku-table',7)">Sales/Inv Ratio</th>
              <th data-field="p8ave" onclick="sortTable('negsku-table',8)">P8 Ave/Week</th>
              <th data-field="dateLastSold" onclick="sortTable('negsku-table',9)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('negsku-table',10)">Last Received</th>
            </tr></thead>
            <tbody id="negsku-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="negsku-pagination"></div>
      </div>

      <!-- NEGATIVE PROMO SKU (Merch Group P items with negative stock) -->
      <div class="section" style="margin-top:12px;">
        <div class="section-header">
          <div class="section-title">🎁 Negative Promo SKU <span class="badge badge-yellow" id="negpromo-count">0</span>
            <span class="totals-pill" id="negpromo-totals"></span>
            <span style="font-size:11px;color:var(--text2);margin-left:8px;font-weight:normal;">Promo items with onHand &lt; 0 — normally hidden inside "Promo Items"</span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('negpromo-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportNegativePromoSKUsExcel()" id="negpromo-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <div class="summary-grid">
          <div class="summary-card">
            <div class="summary-card-title">📍 Summary by Store</div>
            <div class="summary-card-body">
              <table class="summary-table">
                <thead><tr>
                  <th>Store</th>
                  <th>On Hand</th>
                  <th>Inv Value</th>
                  <th>Count</th>
                </tr></thead>
                <tbody id="negpromo-summary-store"></tbody>
              </table>
            </div>
          </div>
          <div class="summary-card">
            <div class="summary-card-title">🗂 Summary by Category</div>
            <div class="summary-card-body">
              <table class="summary-table">
                <thead><tr>
                  <th>Category</th>
                  <th>On Hand</th>
                  <th>Inv Value</th>
                  <th>Count</th>
                </tr></thead>
                <tbody id="negpromo-summary-cat"></tbody>
              </table>
            </div>
          </div>
        </div>
        <div class="table-wrap">
          <table id="negpromo-table">
            <thead><tr>
              <th data-field="storeName" onclick="sortTable('negpromo-table',0)">Store Name</th>
              <th data-field="skuCode" onclick="sortTable('negpromo-table',1)">SKU</th>
              <th data-field="skuDesc" onclick="sortTable('negpromo-table',2)">Description</th>
              <th data-field="supplier" onclick="sortTable('negpromo-table',3)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('negpromo-table',4)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('negpromo-table',5)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('negpromo-table',6)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('negpromo-table',7)">Sales/Inv Ratio</th>
              <th data-field="p8ave" onclick="sortTable('negpromo-table',8)">P8 Ave/Week</th>
              <th data-field="dateLastSold" onclick="sortTable('negpromo-table',9)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('negpromo-table',10)">Last Received</th>
            </tr></thead>
            <tbody id="negpromo-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="negpromo-pagination"></div>
      </div>
    </div>

    <!-- DEAD STOCK TAB -->
    <div id="tab-deadstock" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">💀 P8 Weeks No Sales <span class="badge badge-red" id="deadstock-count">0</span>
            <span class="totals-pill" id="deadstock-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('deadstock-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('deadstock')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="deadstock-table">
            <thead><tr>
              <th data-field="store" onclick="sortTable('deadstock-table',0)">Store</th>
              <th data-field="area" onclick="sortTable('deadstock-table',1)">Area</th>
              <th data-field="skuCode" onclick="sortTable('deadstock-table',2)">SKU Code</th>
              <th data-field="skuDesc" onclick="sortTable('deadstock-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('deadstock-table',4)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('deadstock-table',5)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('deadstock-table',6)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('deadstock-table',7)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('deadstock-table',8)">Sales/Inv Ratio</th>
              <th data-field="weeksToSell" onclick="sortTable('deadstock-table',9)">WTS</th>
              <th data-field="daysCover" onclick="sortTable('deadstock-table',10)">Days Cover</th>
              <th data-field="dateLastSold" onclick="sortTable('deadstock-table',11)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('deadstock-table',12)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('deadstock-table',13)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('deadstock-table',14)">Transfer Out</th>
              <th>Action</th>
            </tr></thead>
            <tbody id="deadstock-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="deadstock-pagination"></div>
      </div>
    </div>

    <!-- OUT OF STOCK TAB -->
    <div id="tab-outofstock" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🚫 Out of Stock — Lost Sales <span class="badge badge-red" id="outofstock-count">0</span></div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('outofstock-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('outofstock')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="outofstock-table">
            <thead><tr>
              <th data-field="storeNumber" onclick="sortTable('outofstock-table',0)">Store #</th>
              <th data-field="storeName" onclick="sortTable('outofstock-table',1)">Store Name</th>
              <th data-field="area" onclick="sortTable('outofstock-table',2)">Area</th>
              <th data-field="skuCode" onclick="sortTable('outofstock-table',3)">SKU Code</th>
              <th data-field="skuDesc" onclick="sortTable('outofstock-table',4)">Description</th>
              <th data-field="supplier" onclick="sortTable('outofstock-table',5)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('outofstock-table',6)">On Hand</th>
              <th data-field="stdPack" onclick="sortTable('outofstock-table',7)">Std Pack</th>
              <th data-field="qtyCases" onclick="sortTable('outofstock-table',8)">Qty Cases</th>
              <th data-field="invValue" onclick="sortTable('outofstock-table',9)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('outofstock-table',10)">Sales/Inv Ratio</th>
              <th data-field="p8ave" onclick="sortTable('outofstock-table',11)">P8 Ave/Week</th>
              <th data-field="weeksToSell" onclick="sortTable('outofstock-table',12)">WTS</th>
              <th data-field="daysCover" onclick="sortTable('outofstock-table',13)">Days Cover</th>
              <th data-field="status" onclick="sortTable('outofstock-table',14)">Status</th>
              <th data-field="lostSalesPerWeek" onclick="sortTable('outofstock-table',15)">Lost Sales/Wk</th>
              <th data-field="ico" onclick="sortTable('outofstock-table',16)">ICO</th>
              <th data-field="poOrderGR" onclick="sortTable('outofstock-table',17)">PO On Order</th>
              <th data-field="trfOrderGR" onclick="sortTable('outofstock-table',18)">Trf On Order</th>
              <th data-field="dateLastSold" onclick="sortTable('outofstock-table',19)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('outofstock-table',20)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('outofstock-table',21)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('outofstock-table',22)">Transfer Out</th>
            </tr></thead>
            <tbody id="outofstock-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="outofstock-pagination"></div>
      </div>
    </div>

    <!-- STORES TAB -->
    <div id="tab-stores" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🏪 Store Analysis</div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search store..." oninput="searchTable('stores-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('stores')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="stores-table">
            <thead><tr>
              <th data-field="storeNumber" onclick="sortTable('stores-table',0)">Store #</th>
              <th data-field="storeName" onclick="sortTable('stores-table',1)">Store Name</th>
              <th data-field="area" onclick="sortTable('stores-table',2)">Area</th>
              <th data-field="totalValue" onclick="sortTable('stores-table',3)">Inv Value</th>
              <th data-field="totalOnHand" onclick="sortTable('stores-table',4)">On Hand</th>
              <th data-field="totalSKUs" onclick="sortTable('stores-table',5)">SKUs</th>
              <th data-field="weeksToSell" onclick="sortTable('stores-table',6)">WTS</th>
              <th data-field="daysCover" onclick="sortTable('stores-table',7)">Days Cover</th>
              <th data-field="totalPoOrder" onclick="sortTable('stores-table',8)" title="Total P.O. On Order value (Σ source column BD — poValue) across all SKUs. Matches Overview PO Value card.">Total P.O. On Order</th>
              <th data-field="totalTrfOrder" onclick="sortTable('stores-table',9)" title="Total TRF On Order value (Σ source column BE — trfValue) across all SKUs. Matches Overview TRF Value card.">Total TRF On Order</th>
              <th data-field="totalOnOrder" onclick="sortTable('stores-table',10)" title="Total On Order value = PO Value + TRF Value">Total On Order</th>
              <th data-field="oosCount" onclick="sortTable('stores-table',11)">Out of Stock</th>
              <th data-field="totalLostSales" onclick="sortTable('stores-table',12)">Lost Sales/Wk</th>
              <th data-field="criticalCount" onclick="sortTable('stores-table',13)">Critical</th>
              <th data-field="overstockCount" onclick="sortTable('stores-table',14)">Overstock</th>
              <th data-field="deadCount" onclick="sortTable('stores-table',15)">Dead Stock</th>
            </tr></thead>
            <tbody id="stores-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="stores-pagination"></div>
      </div>
    </div>

    <!-- SUPPLIERS TAB -->
    <div id="tab-suppliers" style="display:none;">
      <!-- SUPPLIER RISK MATRIX -->
      <div class="section">
        <div class="section-header">
          <div class="section-title">📊 <span id="supplier-risk-title">Supplier Risk Matrix</span>
            <span style="font-size:10px;color:var(--text2);margin-left:8px;">
              <span style="color:#3fb950;">🟢 Low</span> &nbsp;
              <span style="color:#e3b341;">🟡 Medium</span> &nbsp;
              <span style="color:#f85149;">🔴 High</span>
            </span>
          </div>
          <div class="section-actions">
            <label style="display:inline-flex;align-items:center;gap:6px;font-size:11px;color:var(--text2);user-select:none;cursor:pointer;">
              <input type="checkbox" id="supplier-risk-all-cats" onchange="toggleSupplierRiskCats()"/>
              Include other categories
            </label>
            <button type="button" class="btn btn-sm" id="supplier-risk-expand-btn" onclick="supplierRiskCollapseAll()">Collapse all</button>
            <input type="text" class="table-search" placeholder="Search supplier..." oninput="searchTable('supplier-risk-table',this.value)"/>
            <button type="button" class="btn btn-sm" onclick="exportSupplierRiskExcel('summary')">⬇ Export Supplier only</button>
            <button type="button" class="btn btn-sm" onclick="exportSupplierRiskExcel('detail')">⬇ Export Supplier with SKU</button>
            <button type="button" class="btn btn-sm" id="supplier-risk-png-btn" onclick="exportSupplierRiskPNG()">📷 Export PNG</button>
          </div>
        </div>
        <div class="table-wrap" style="max-height:480px;">
          <table id="supplier-risk-table">
            <thead><tr>
              <th onclick="sortSupplierRisk(0)">Supplier</th>
              <th onclick="sortSupplierRisk(1)">SKUs</th>
              <th onclick="sortSupplierRisk(2)">Inv Value</th>
              <th onclick="sortSupplierRisk(3)">P8 Ave/Week</th>
              <th onclick="sortSupplierRisk(4)">Days Cover</th>
              <th onclick="sortSupplierRisk(5)">Critical %</th>
              <th onclick="sortSupplierRisk(6)">OOS %</th>
              <th onclick="sortSupplierRisk(7)">Overstock %</th>
              <th onclick="sortSupplierRisk(8)">Dead %</th>
              <th onclick="sortSupplierRisk(9)">Lost Sales/Wk</th>
            </tr></thead>
            <tbody id="supplier-risk-body"></tbody>
          </table>
        </div>
      </div>

      <!-- SUPPLIER ANALYSIS TABLE -->
      <div class="section">
        <div class="section-header">
          <div class="section-title">🏭 Supplier Analysis</div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search supplier..." oninput="searchTable('suppliers-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportData('suppliers')">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap">
          <table id="suppliers-table">
            <thead><tr>
              <th data-field="supplierCode" onclick="sortTable('suppliers-table',0)">Supplier Code</th>
              <th data-field="supplierName" onclick="sortTable('suppliers-table',1)">Supplier Name</th>
              <th data-field="totalValue" onclick="sortTable('suppliers-table',2)">Inv Value</th>
              <th data-field="totalP8Ave" onclick="sortTable('suppliers-table',3)">P8 Ave/Week</th>
              <th data-field="totalOnHand" onclick="sortTable('suppliers-table',4)">On Hand</th>
              <th data-field="totalSKUs" onclick="sortTable('suppliers-table',5)">SKUs</th>
              <th data-field="weeksToSell" onclick="sortTable('suppliers-table',6)">WTS</th>
              <th data-field="daysCover" onclick="sortTable('suppliers-table',7)">Days Cover</th>
              <th data-field="oosCount" onclick="sortTable('suppliers-table',8)">Out of Stock</th>
              <th data-field="criticalCount" onclick="sortTable('suppliers-table',9)">Critical</th>
              <th data-field="overstockCount" onclick="sortTable('suppliers-table',10)">Overstock</th>
              <th data-field="deadCount" onclick="sortTable('suppliers-table',11)">Dead Stock</th>
            </tr></thead>
            <tbody id="suppliers-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="suppliers-pagination"></div>
      </div>
    </div>

    <!-- SKU ANALYSIS TAB -->
    <div id="tab-skus" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🔍 SKU Analysis
            <span class="badge badge-blue" id="skus-total-count" style="margin-left:8px;">0</span>
          </div>
          <div class="section-actions">
            <select class="filter-select" id="sku-abc-filter" onchange="loadSKUs(1)" style="width:130px;" title="ABC per store — A: top 80% ADS, B: 80-95%, C: rest">
              <option value="">All ABC</option>
              <option value="A">🅰 A (top 80%)</option>
              <option value="B">🅱 B (80-95%)</option>
              <option value="C">🅲 C (bottom 5%)</option>
            </select>
            <select class="filter-select" id="sku-status-filter" onchange="loadSKUs(1)" style="width:170px;">
              <option value="">All Status</option>
              <option value="Negative">⚠ Negative Stock</option>
              <option value="OOS">🚫 Out of Stock</option>
              <option value="Idle">💤 Idle</option>
              <option value="Black">⬛ Black Inventory</option>
              <option value="P8NoSales">📆 P8 Weeks No Sales</option>
              <option value="Aging">📅 Aging</option>
              <option value="Overstock">📦 Overstock</option>
              <option value="Critical">⚠ Critical</option>
              <option value="Healthy">✅ Healthy</option>
              <option value="WellStocked">🟢 Well Stocked</option>
              <option value="Excluded">⚫ Promo Items</option>
              <option value="Undetermined">❓ Undetermined</option>
            </select>
            <input type="text" class="table-search" id="sku-search-input" placeholder="Search SKU / Store / Supplier..." oninput="debouncedSKUSearch()"/>
            <input type="text" class="table-search" id="sku-upc-input" placeholder="📷 Scan/enter UPC" onkeydown="if(event.key==='Enter')lookupUPC()" style="width:180px;"/>
            <button class="btn btn-sm" onclick="lookupUPC()">Find</button>
            <button class="btn btn-sm btn-green" onclick="openCameraScan()">📷 Camera</button>
            <button class="btn btn-sm" onclick="exportSKUsExcel()" id="sku-export-btn">⬇ Export Excel</button>
            <span id="sku-upc-msg" style="font-size:11px;font-family:'IBM Plex Mono',monospace;"></span>
          </div>
        </div>
        <!-- ABC Analysis KPI Cards — SKU count + valuation + % per class (respects area/store filters) -->
        <div class="kpi-grid" id="sku-abc-cards" style="margin-bottom:12px;"></div>
        <!-- SUB-TABS -->
        <style>
          .sku-subtabs { display:flex; gap:4px; border-bottom:1px solid var(--border); margin-bottom:10px; }
          .sku-subtab { padding:8px 14px; font-size:12px; font-weight:600; cursor:pointer; color:var(--text2); border-bottom:2px solid transparent; margin-bottom:-1px; user-select:none; }
          .sku-subtab.active { color:var(--blue); border-bottom-color:var(--blue); }
          .abc-mix { display:flex; height:10px; width:120px; border-radius:5px; overflow:hidden; background:var(--bg2); }
          .abc-mix span { display:block; height:100%; }
          #abcstore-table td.num, #abcstore-table th.num { text-align:right; }
          #abcstore-table tr.abc-total td { font-weight:700; border-top:2px solid var(--border); }
          /* Per-classification color bands: thick left border starts each group, tint fills it */
          #abcstore-table .g-t { background:rgba(31,111,235,0.07); }
          #abcstore-table .g-a { background:rgba(46,160,67,0.09); }
          #abcstore-table .g-b { background:rgba(210,153,34,0.10); }
          #abcstore-table .g-c { background:rgba(218,54,51,0.08); }
          #abcstore-table .g-t.g-start { border-left:3px solid var(--blue); }
          #abcstore-table .g-a.g-start { border-left:3px solid var(--green); }
          #abcstore-table .g-b.g-start { border-left:3px solid var(--yellow); }
          #abcstore-table .g-c.g-start { border-left:3px solid var(--red); }
          #abcstore-table .g-mix { border-left:3px solid var(--border); }
          /* Headers: solid group color + white text (tints are for body rows only — on the
             dark header they washed out the white header text) */
          #abcstore-table thead th.g-t { background:var(--blue) !important; color:#fff !important; }
          #abcstore-table thead th.g-a { background:var(--green) !important; color:#fff !important; }
          #abcstore-table thead th.g-b { background:var(--yellow) !important; color:#fff !important; }
          #abcstore-table thead th.g-c { background:var(--red) !important; color:#fff !important; }
          #abcstore-table thead tr:first-child th.g-t,
          #abcstore-table thead tr:first-child th.g-a,
          #abcstore-table thead tr:first-child th.g-b,
          #abcstore-table thead tr:first-child th.g-c { font-size:12px; letter-spacing:0.5px; }
          /* Sub-header row: same hue, darkened, so the two rows read as a group + its columns */
          #abcstore-table thead tr:nth-child(2) th.g-t,
          #abcstore-table thead tr:nth-child(2) th.g-a,
          #abcstore-table thead tr:nth-child(2) th.g-b,
          #abcstore-table thead tr:nth-child(2) th.g-c { box-shadow: inset 0 0 0 999px rgba(0,0,0,0.22); }
          #abcstore-table thead th.g-start { border-left:3px solid rgba(0,0,0,0.35); }
          #abcstore-table tr.abc-total td.g-t { background:rgba(31,111,235,0.16); }
          #abcstore-table tr.abc-total td.g-a { background:rgba(46,160,67,0.18); }
          #abcstore-table tr.abc-total td.g-b { background:rgba(210,153,34,0.20); }
          #abcstore-table tr.abc-total td.g-c { background:rgba(218,54,51,0.16); }
        </style>
        <div class="sku-subtabs">
          <div class="sku-subtab active" id="sku-subtab-btn-list" onclick="showSkuSubtab('list')">📋 SKU List</div>
          <div class="sku-subtab" id="sku-subtab-btn-abcstore" onclick="showSkuSubtab('abcstore')">🏪 ABC per Store</div>
        </div>
        <div id="sku-subtab-abcstore" style="display:none;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:8px;">
            <div style="font-size:11px;color:var(--text2);">ABC is ranked <b>per store</b> by ADS. % = share of <b>that store's</b> total valuation. Respects Area/Store filters.</div>
            <div style="display:flex;gap:6px;">
              <input type="text" class="table-search" placeholder="Search store..." oninput="searchTable('abcstore-table',this.value)"/>
              <button class="btn btn-sm" onclick="exportAbcStoreExcel()">⬇ Export Excel</button>
            </div>
          </div>
          <div class="table-wrap" style="max-height:600px;">
            <table id="abcstore-table">
              <thead>
                <tr>
                  <th rowspan="2" onclick="sortAbcStore('area')">Area</th>
                  <th rowspan="2" onclick="sortAbcStore('storeName')">Store</th>
                  <th colspan="2" class="g-t g-start" style="text-align:center;">Total</th>
                  <th colspan="3" class="g-a g-start" style="text-align:center;">🅰 Class A</th>
                  <th colspan="3" class="g-b g-start" style="text-align:center;">🅱 Class B</th>
                  <th colspan="3" class="g-c g-start" style="text-align:center;">🅲 Class C</th>
                  <th rowspan="2" class="g-mix">Mix</th>
                </tr>
                <tr>
                  <th class="num g-t g-start" onclick="sortAbcStore('count')">SKUs</th>
                  <th class="num g-t" onclick="sortAbcStore('value')">Valuation</th>
                  <th class="num g-a g-start" onclick="sortAbcStore('A.count')">SKUs</th>
                  <th class="num g-a" onclick="sortAbcStore('A.value')">Valuation</th>
                  <th class="num g-a" onclick="sortAbcStore('A.pct')">% Val</th>
                  <th class="num g-b g-start" onclick="sortAbcStore('B.count')">SKUs</th>
                  <th class="num g-b" onclick="sortAbcStore('B.value')">Valuation</th>
                  <th class="num g-b" onclick="sortAbcStore('B.pct')">% Val</th>
                  <th class="num g-c g-start" onclick="sortAbcStore('C.count')">SKUs</th>
                  <th class="num g-c" onclick="sortAbcStore('C.value')">Valuation</th>
                  <th class="num g-c" onclick="sortAbcStore('C.pct')">% Val</th>
                </tr>
              </thead>
              <tbody id="abcstore-body"><tr><td colspan="14" class="empty">Loading...</td></tr></tbody>
            </table>
          </div>
        </div>
        <div id="sku-subtab-list">
        <div class="table-wrap" style="max-height:600px;">
          <table id="skus-table">
            <thead><tr>
              <th onclick="sortSKUs('storeName')">Store Name <span class="sort-ind" data-key="storeName"></span></th>
              <th onclick="sortSKUs('abc')" title="ABC classification per store based on ADS">ABC <span class="sort-ind" data-key="abc"></span></th>
              <th onclick="sortSKUs('skuCode')">SKU <span class="sort-ind" data-key="skuCode"></span></th>
              <th onclick="sortSKUs('skuDesc')">Description <span class="sort-ind" data-key="skuDesc"></span></th>
              <th onclick="sortSKUs('supplierName')">Supplier <span class="sort-ind" data-key="supplierName"></span></th>
              <th onclick="sortSKUs('onHand')">On Hand <span class="sort-ind" data-key="onHand"></span></th>
              <th onclick="sortSKUs('qtyCasesNum')">Qty in Cases <span class="sort-ind" data-key="qtyCasesNum"></span></th>
              <th onclick="sortSKUs('invValue')">Inv Value <span class="sort-ind" data-key="invValue"></span></th>
              <th onclick="sortSKUs('salesInvRatio')">Sales/Inv Ratio <span class="sort-ind" data-key="salesInvRatio"></span></th>
              <th onclick="sortSKUs('skuWTS')">WTS <span class="sort-ind" data-key="skuWTS"></span></th>
              <th onclick="sortSKUs('skuDaysCover')">Days Cover <span class="sort-ind" data-key="skuDaysCover"></span></th>
              <th onclick="sortSKUs('p8ave')">P8 Ave/Week <span class="sort-ind" data-key="p8ave"></span></th>
              <th onclick="sortSKUs('aveWklySales')" title="Weekly sales value (ADS × 7) — wkAveNet × avgCost">P8 Ave Sales/Week <span class="sort-ind" data-key="aveWklySales"></span></th>
              <th onclick="sortSKUs('status')">Status <span class="sort-ind" data-key="status"></span></th>
              <th onclick="sortSKUs('lostSalesPerWeek')">Lost Sales/Wk <span class="sort-ind" data-key="lostSalesPerWeek"></span></th>
              <th onclick="sortSKUs('ico')">ICO <span class="sort-ind" data-key="ico"></span></th>
              <th onclick="sortSKUs('poOrderGR')">PO On Order <span class="sort-ind" data-key="poOrderGR"></span></th>
              <th onclick="sortSKUs('trfOrderGR')">Trf On Order <span class="sort-ind" data-key="trfOrderGR"></span></th>
              <th onclick="sortSKUs('xdockGR')" title="XDock Alloc GR (units) — raw column X">XDock Alloc <span class="sort-ind" data-key="xdockGR"></span></th>
              <th onclick="sortSKUs('dateLastOrdered')">Date Last Ordered <span class="sort-ind" data-key="dateLastOrdered"></span></th>
              <th onclick="sortSKUs('dateLastSold')">Last Sold <span class="sort-ind" data-key="dateLastSold"></span></th>
              <th onclick="sortSKUs('dateLastReceived')">Last Received <span class="sort-ind" data-key="dateLastReceived"></span></th>
              <th onclick="sortSKUs('lastTransferIn')">Transfer In <span class="sort-ind" data-key="lastTransferIn"></span></th>
              <th onclick="sortSKUs('lastTransferOut')">Transfer Out <span class="sort-ind" data-key="lastTransferOut"></span></th>
            </tr></thead>
            <tbody id="skus-body"></tbody>
          </table>
        </div>
        <div class="pagination" id="skus-pagination"></div>
        </div><!-- /sku-subtab-list -->
      </div>
    </div>

    <!-- FOCUS BRAND TAB -->
    <div id="tab-focusbrand" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🏷 Focus Brand
            <span class="badge badge-blue" id="fb-total-count" style="margin-left:8px;">0</span>
          </div>
          <div class="section-actions">
            <select class="filter-select" id="fb-status-filter" onchange="loadFocusBrand(1)" style="width:170px;">
              <option value="">All Status</option>
              <option value="Negative">⚠ Negative Stock</option>
              <option value="OOS">🚫 Out of Stock</option>
              <option value="Idle">💤 Idle</option>
              <option value="Black">⬛ Black Inventory</option>
              <option value="P8NoSales">📆 P8 Weeks No Sales</option>
              <option value="Aging">📅 Aging</option>
              <option value="Overstock">📦 Overstock</option>
              <option value="Critical">⚠ Critical</option>
              <option value="Healthy">✅ Healthy</option>
              <option value="WellStocked">🟢 Well Stocked</option>
            </select>
            <input type="text" class="table-search" id="fb-search-input" placeholder="Search SKU / Store / Supplier..." oninput="debouncedFocusSearch()"/>
            <button class="btn btn-sm" onclick="exportFocusBrandExcel()" id="fb-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <div style="display:flex;gap:4px;border-bottom:1px solid var(--border);margin-bottom:10px;">
          <div class="fb-subtab active" id="fb-sub-btn-purebasics" onclick="showFocusBrandSub('purebasics')">📦 Pure Basics</div>
          <div class="fb-subtab" id="fb-sub-btn-montesierra" onclick="showFocusBrandSub('montesierra')">🏔 Monte Sierra</div>
        </div>
        <style>
          .fb-subtab { padding:8px 14px; font-size:12px; font-weight:600; cursor:pointer; color:var(--text2); border-bottom:2px solid transparent; margin-bottom:-1px; user-select:none; }
          .fb-subtab.active { color:var(--blue); border-bottom-color:var(--blue); }
        </style>
        <div class="table-wrap" style="max-height:620px;">
          <table id="fb-table">
            <thead><tr>
              <th onclick="sortFocusBrand('storeName')">Store Name</th>
              <th onclick="sortFocusBrand('abc')">ABC</th>
              <th onclick="sortFocusBrand('skuCode')">SKU</th>
              <th onclick="sortFocusBrand('skuDesc')">Description</th>
              <th onclick="sortFocusBrand('supplierName')">Supplier</th>
              <th onclick="sortFocusBrand('onHand')">On Hand</th>
              <th onclick="sortFocusBrand('qtyCasesNum')">Qty in Cases</th>
              <th onclick="sortFocusBrand('invValue')">Inv Value</th>
              <th onclick="sortFocusBrand('salesInvRatio')">Sales/Inv Ratio</th>
              <th onclick="sortFocusBrand('skuWTS')">WTS</th>
              <th onclick="sortFocusBrand('skuDaysCover')">Days Cover</th>
              <th onclick="sortFocusBrand('p8ave')">P8 Ave/Week</th>
              <th onclick="sortFocusBrand('aveWklySales')">P8 Ave Sales/Week</th>
              <th onclick="sortFocusBrand('status')">Status</th>
              <th onclick="sortFocusBrand('lostSalesPerWeek')">Lost Sales/Wk</th>
              <th onclick="sortFocusBrand('ico')">ICO</th>
              <th onclick="sortFocusBrand('poOrderGR')">PO On Order</th>
              <th onclick="sortFocusBrand('trfOrderGR')">Trf On Order</th>
              <th onclick="sortFocusBrand('xdockGR')">XDock Alloc</th>
              <th onclick="sortFocusBrand('dateLastOrdered')">Date Last Ordered</th>
              <th onclick="sortFocusBrand('dateLastSold')">Last Sold</th>
              <th onclick="sortFocusBrand('dateLastReceived')">Last Received</th>
              <th onclick="sortFocusBrand('lastTransferIn')">Transfer In</th>
              <th onclick="sortFocusBrand('lastTransferOut')">Transfer Out</th>
            </tr></thead>
            <tbody id="fb-body"><tr><td colspan="24" class="empty">Loading...</td></tr></tbody>
          </table>
        </div>
        <div class="pagination" id="fb-pagination"></div>
      </div>
    </div>

    <!-- SOND SEASONAL TAB -->
    <div id="tab-sond" style="display:none;">
      <style>
        .sond-strip { display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:10px; margin-bottom:14px; }
        .sond-mcard { background:var(--bg2); border:1px solid var(--border); border-radius:8px; padding:10px 12px; }
        .sond-mcard.cur { border:2px solid var(--blue); background:rgba(31,111,235,0.10); }
        .sond-mcard .lab { font-size:10px; color:var(--text2); text-transform:uppercase; letter-spacing:0.5px; }
        .sond-mcard .val { font-size:22px; font-weight:700; margin:2px 0; }
        .sond-mcard .sub { font-size:11px; color:var(--text2); font-family:'IBM Plex Mono',monospace; }
        .b-met { color:var(--green-bright); } .b-close { color:var(--yellow-light); }
        .b-short { color:var(--red-light); } .b-over { color:var(--blue); }
        .b-upcoming, .b-none { color:var(--text2); }
        .b-unplanned { color:#a371f7; font-weight:700; }
        .sond-matrix td.cell-unplanned { background:rgba(163,113,247,0.16); }
        #sond-store-table td.cell-met { background:rgba(46,160,67,0.12); }
        #sond-store-table td.cell-close { background:rgba(210,153,34,0.14); }
        #sond-store-table td.cell-short { background:rgba(218,54,51,0.14); }
        #sond-store-table td.cell-over { background:rgba(31,111,235,0.14); }
        #sond-store-table td.cell-upcoming { color:var(--text2); }
        #sond-store-table th.mcur, #sond-store-table td.mcur { border-left:2px solid var(--blue); border-right:2px solid var(--blue); }
        .sond-skew { display:flex; height:9px; width:110px; border-radius:5px; overflow:hidden; background:var(--bg2); }
        .sond-skew span { display:block; height:100%; }
        .sond-subtabs { display:flex; gap:4px; border-bottom:1px solid var(--border); margin:14px 0 10px; }
        .sond-subtab { padding:8px 14px; font-size:12px; font-weight:600; cursor:pointer; color:var(--text2); border-bottom:2px solid transparent; margin-bottom:-1px; user-select:none; }
        .sond-subtab.active { color:var(--blue); border-bottom-color:var(--blue); }
        .sond-matrix th { cursor:pointer; white-space:nowrap; }
        .sond-matrix th.grp { text-align:center; font-size:12px; letter-spacing:0.4px; cursor:default; }
        .sond-matrix td.num, .sond-matrix th.num { text-align:right; }
        .sond-matrix .m-aug { background:rgba(218,54,51,0.09); }
        .sond-matrix .m-sep { background:rgba(46,160,67,0.10); }
        .sond-matrix .m-oct { background:rgba(126,180,60,0.10); }
        .sond-matrix .m-nov { background:rgba(210,153,34,0.12); }
        .sond-matrix .m-dec { background:rgba(31,111,235,0.10); }
        .sond-matrix .m-tot { background:rgba(45,164,157,0.13); }
        .sond-matrix .m-soh { background:rgba(163,113,247,0.12); }
        .sond-matrix thead tr.grprow th.m-soh { border-top:3px solid #a371f7; }
        .sond-matrix thead th.m-soh { background:#6a3fb5 !important; color:#fff !important; }
        /* Headers get solid month colours with white text. The pale body tints sit on
           thead's dark background in light mode, leaving white header text unreadable. */
        .sond-matrix thead th.m-aug { background:#c62828 !important; color:#fff !important; }
        .sond-matrix thead th.m-sep { background:#2e7d32 !important; color:#fff !important; }
        .sond-matrix thead th.m-oct { background:#6a9e2f !important; color:#fff !important; }
        .sond-matrix thead th.m-nov { background:#b8860b !important; color:#fff !important; }
        .sond-matrix thead th.m-dec { background:#1565c0 !important; color:#fff !important; }
        .sond-matrix thead th.m-tot { background:#1b7f78 !important; color:#fff !important; }
        .sond-matrix thead th.m-bkl { background:#a01c1c !important; color:#fff !important; }
        /* Sub-header row darkened so the group and its columns read as one block */
        .sond-matrix thead tr:nth-child(2) th[class*="m-"] { box-shadow: inset 0 0 0 999px rgba(0,0,0,0.22); }
        .sond-matrix thead th { border-bottom:1px solid rgba(0,0,0,0.25); }
        .sond-matrix .gstart { border-left:2px solid var(--border); }
        .sond-matrix .nofc { color:var(--text2); font-style:italic; font-size:10px; }
        .sond-sortind { font-size:9px; color:var(--blue); margin-left:2px; }
        .sond-mode { padding:6px 12px; font-size:11px; font-weight:600; cursor:pointer; color:var(--text2); user-select:none; }
        .sond-mode.active { background:var(--blue); color:#fff; }
        .sond-matrix .m-bkl { background:rgba(218,54,51,0.10); }
        .sond-matrix thead tr.grprow th.m-bkl { border-top:3px solid var(--red-light); }
        .sond-matrix td.bkl-has { color:var(--red-light); font-weight:700; }
        .sond-matrix td.bkl-none { color:var(--text2); }
      </style>
      <div class="section">
        <div class="section-header">
          <div class="section-title">🎄 SOND Seasonal Delivery
            <span class="badge badge-blue" id="sond-count" style="margin-left:8px;">0</span>
            <span id="sond-meta" style="font-size:10px;color:var(--text2);font-weight:400;margin-left:6px;"></span>
          </div>
          <div class="section-actions">
            <select class="filter-select" id="sond-area" onchange="loadSOND()" style="width:150px;"><option value="">All Areas</option></select>
            <div class="sond-ms" id="sond-store-ms" style="position:relative;display:inline-block;width:220px;">
              <button type="button" class="filter-select" id="sond-store-btn" onclick="toggleSondStorePop(event)"
                style="width:100%;text-align:left;cursor:pointer;height:34px;">All Stores</button>
              <div id="sond-store-pop" style="display:none;position:absolute;top:100%;left:0;z-index:9999;background:#111418;
                   border:1px solid #30363d;border-radius:6px;box-shadow:0 8px 24px rgba(0,0,0,0.6);
                   min-width:280px;max-width:360px;max-height:380px;overflow:hidden;margin-top:2px;">
                <div style="padding:8px;border-bottom:1px solid #30363d;display:flex;gap:4px;background:#161b22;">
                  <input type="text" id="sond-store-pop-search" placeholder="Search..." oninput="filterSondStorePop(this.value)"
                         style="flex:1;padding:6px 8px;font-size:12px;background:#0d1117;border:1px solid #30363d;border-radius:4px;color:#e6edf3;"/>
                  <button type="button" onclick="sondClearStores()" style="padding:4px 10px;font-size:11px;background:#21262d;border:1px solid #30363d;color:#e6edf3;border-radius:4px;cursor:pointer;">Clear</button>
                </div>
                <div id="sond-store-pop-list" style="max-height:300px;overflow-y:auto;padding:4px 0;background:#111418;"></div>
              </div>
              <!-- Hidden native select mirrors the checked items, so existing code reading storeEl keeps working -->
              <select id="sond-store" multiple style="display:none;"></select>
            </div>
            <input type="text" class="table-search" placeholder="Search store..." oninput="searchTable('sond-store-table',this.value)"/>
            <button class="btn btn-sm" onclick="reloadSOND()" id="sond-reload-btn">↻ Reload Sheet</button>
          </div>
        </div>
        <div style="font-size:11px;color:var(--text2);margin-bottom:10px;">
          Target 100%. Percentages are recomputed from Forecast and Received — the sheet's % columns are ignored.
          Months that have not started are shown grey, never as a shortfall. Quantities are in <b>cases</b>.
        </div>
        <div class="sond-strip" id="sond-months"></div>

        <div class="sond-subtabs">
          <div class="sond-subtab active" id="sond-sub-btn-item" onclick="showSondSub('item')">📦 Per Item</div>
          <div class="sond-subtab" id="sond-sub-btn-store" onclick="showSondSub('store')">🏪 Per Store</div>
          <div class="sond-subtab" id="sond-sub-btn-vendor" onclick="showSondSub('vendor')">🏭 Per Vendor</div>
          <div class="sond-subtab" id="sond-sub-btn-category" onclick="showSondSub('category')">🗂 Per Category</div>
          <div class="sond-subtab" id="sond-sub-btn-analysis" onclick="showSondSub('analysis')">🔬 SOND Analysis</div>
        </div>

        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:8px;">
          <div style="font-size:11px;color:var(--text2);" id="sond-mode-note">Forecast and received cases by delivery month. Scroll sideways for all months. Click any header to sort.</div>
          <div style="display:flex;gap:6px;align-items:center;">
            <div style="display:flex;border:1px solid var(--border);border-radius:6px;overflow:hidden;">
              <div class="sond-mode active" id="sond-mode-monthly" onclick="setSondMode('monthly')">Monthly</div>
              <div class="sond-mode" id="sond-mode-cumulative" onclick="setSondMode('cumulative')">Cumulative</div>
            </div>
            <input type="text" class="table-search" id="sond-matrix-search" placeholder="Search SKU, description, vendor..." oninput="renderSondActive()" style="width:260px;"/>
            <button class="btn btn-sm" onclick="exportSondExcel()">⬇ Export Excel</button>
          </div>
        </div>

        <div id="sond-sub-item">
          <div class="table-wrap" style="max-height:560px;">
            <table id="sond-item-table" class="sond-matrix">
              <thead id="sond-item-head"></thead>
              <tbody id="sond-item-body"><tr><td colspan="14" class="empty">Loading...</td></tr></tbody>
            </table>
          </div>
        </div>

        <div id="sond-sub-store" style="display:none;">
          <div class="table-wrap" style="max-height:560px;">
            <table id="sond-store-table" class="sond-matrix">
              <thead id="sond-store-head"></thead>
              <tbody id="sond-store-body"><tr><td colspan="14" class="empty">Loading...</td></tr></tbody>
            </table>
          </div>
        </div>

        <div id="sond-sub-vendor" style="display:none;">
          <div class="table-wrap" style="max-height:560px;">
            <table id="sond-vendor-table" class="sond-matrix">
              <thead id="sond-vendor-head"></thead>
              <tbody id="sond-vendor-body"><tr><td colspan="14" class="empty">Loading...</td></tr></tbody>
            </table>
          </div>
        </div>

        <div id="sond-sub-analysis" style="display:none;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;margin-bottom:8px;">
            <div style="font-size:11px;color:var(--text2);">Grouped by store. Click a row to expand its SOND SKUs. Click any header to sort.</div>
            <div style="display:flex;gap:6px;">
              <input type="text" class="table-search" id="sond-an-search" placeholder="Search store..." oninput="renderSondAnalysis()" style="width:200px;"/>
              <button type="button" class="btn btn-sm" onclick="sondExpandAll(true)">Expand all</button>
              <button type="button" class="btn btn-sm" onclick="sondExpandAll(false)">Collapse all</button>
              <button type="button" class="btn btn-sm" id="sond-an-png-btn" onclick="exportSondAnalysisPNG()">📷 Export PNG</button>
              <button type="button" class="btn btn-sm" onclick="exportSondAnalysisExcel()">⬇ Export Excel</button>
            </div>
          </div>
          <div class="sond-strip" id="sond-an-cards"></div>
          <div class="table-wrap" style="max-height:620px;">
            <table id="sond-an-table" class="sond-matrix">
              <thead id="sond-an-head"></thead>
              <tbody id="sond-an-body"><tr><td colspan="14" class="empty">Loading...</td></tr></tbody>
            </table>
          </div>
        </div>

        <div id="sond-sub-category" style="display:none;">
          <div class="table-wrap" style="max-height:560px;">
            <table id="sond-category-table" class="sond-matrix">
              <thead id="sond-category-head"></thead>
              <tbody id="sond-category-body"><tr><td colspan="14" class="empty">Loading...</td></tr></tbody>
            </table>
          </div>
        </div>
      </div>
    </div>

    <!-- TOP 300 SKU TAB -->
    <div id="tab-top300" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">⭐ Top 300 SKU Blitz <span class="badge badge-green" id="top300-count">0</span>
            <span class="totals-pill" id="top300-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('top300-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportTop300AnalyticsJPG()" id="top300-jpg-btn">📷 Export Analytics JPG</button>
            <button class="btn btn-sm" onclick="exportTop300Excel()" id="top300-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <!-- ANALYTICS CAPTURE ZONE (this is what the JPG export renders) -->
        <div id="top300-analytics-capture" style="background:var(--bg1);padding:12px;border-radius:8px;">
        <!-- Mini header — mirrors the section title/totals so the JPG is self-contained -->
        <div id="top300-capture-header" style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:12px;margin-bottom:12px;padding-bottom:10px;border-bottom:1px solid var(--border);">
          <div style="display:flex;align-items:center;gap:10px;font-size:16px;font-weight:700;color:var(--text1);">
            ⭐ Top 300 SKU Blitz
            <span class="badge badge-green" id="top300-capture-count">0</span>
          </div>
          <div id="top300-capture-totals" style="font-size:12px;color:var(--text2);"></div>
        </div>
        <!-- KPI STRIP -->
        <div class="kpi-grid" id="top300-kpi-grid" style="margin-bottom:8px;"></div>
        <!-- Sales/Inv Zone legend (target: 45-day cover ≈ 15.6% weekly ratio) -->
        <div style="font-size:11px;color:var(--text2);margin-bottom:12px;padding:6px 12px;background:var(--bg2);border:1px solid var(--border);border-radius:6px;display:flex;flex-wrap:wrap;gap:14px;align-items:center;">
          <span style="font-weight:600;color:var(--text1);">Sales/Inv Zone — target 45-day cover (≈ 15.6%):</span>
          <span><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(63,185,80,0.25);color:#3fb950;font-weight:700;font-size:10px;">Excellent</span> &nbsp;≥ 15.6%</span>
          <span><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(63,185,80,0.15);color:#7ce38b;font-weight:700;font-size:10px;">Healthy</span> &nbsp;10 – 15.6%</span>
          <span><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(227,179,65,0.18);color:#e3b341;font-weight:700;font-size:10px;">Watch</span> &nbsp;6 – 10%</span>
          <span><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(248,81,73,0.18);color:#f85149;font-weight:700;font-size:10px;">Overstocked</span> &nbsp;&lt; 6%</span>
          <span><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(248,81,73,0.18);color:#f85149;font-weight:700;font-size:10px;">Dead</span> &nbsp;0% (no sales)</span>
        </div>
        <!-- STATUS PER STORE CHART -->
        <div class="summary-card" style="margin-bottom:12px;">
          <div class="summary-card-title">📊 Status by Store — OOS & Critical highlighted (Top 300 SKU Blitz)
            <span style="font-size:10px;color:var(--text2);margin-left:8px;font-weight:normal;">
              <span style="color:#f85149;">🟥 OOS</span> &nbsp;
              <span style="color:#e3b341;">🟨 Critical</span> &nbsp;
              <span style="color:#d29922;">🟧 Overstock</span> &nbsp;
              <span style="color:#8b949e;">⬜ Dead</span> &nbsp;
              <span style="color:#3fb950;">🟩 Healthy</span> &nbsp;
              <span style="color:#6e7681;">◻ Not Found</span>
            </span>
          </div>
          <div class="summary-card-body" id="top300-store-chart" style="max-height:none;overflow:visible;padding:8px 12px;"></div>
        </div>
        <!-- ZONE REFERENCE LEGEND — full breakdown before the Store summary -->
        <div style="margin-top:12px;padding:10px 14px;background:var(--bg2);border:1px solid var(--border);border-radius:6px;">
          <div style="font-size:12px;font-weight:700;color:var(--text1);margin-bottom:8px;">📖 Sales/Inv Ratio Zone Reference — target 45-day cover (≈ 15.6%)</div>
          <table style="width:100%;font-size:11px;border-collapse:collapse;">
            <thead>
              <tr style="color:var(--text2);text-transform:uppercase;letter-spacing:0.5px;font-size:10px;">
                <th style="text-align:left;padding:4px 8px;border-bottom:1px solid var(--border);">Zone</th>
                <th style="text-align:left;padding:4px 8px;border-bottom:1px solid var(--border);">Range</th>
                <th style="text-align:left;padding:4px 8px;border-bottom:1px solid var(--border);">Meaning</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td style="padding:5px 8px;"><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(63,185,80,0.25);color:#3fb950;font-weight:700;font-size:10px;">Excellent</span></td>
                <td style="padding:5px 8px;color:var(--text1);">≥ 15.6% (≤ 45 days cover)</td>
                <td style="padding:5px 8px;color:var(--text1);"><span style="color:#3fb950;">●</span> Fast turn</td>
              </tr>
              <tr>
                <td style="padding:5px 8px;"><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(63,185,80,0.15);color:#7ce38b;font-weight:700;font-size:10px;">Healthy</span></td>
                <td style="padding:5px 8px;color:var(--text1);">10 – 15.6% (45 – 70 days)</td>
                <td style="padding:5px 8px;color:var(--text1);"><span style="color:#7ce38b;">●</span> Comfortable</td>
              </tr>
              <tr>
                <td style="padding:5px 8px;"><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(227,179,65,0.18);color:#e3b341;font-weight:700;font-size:10px;">Watch</span></td>
                <td style="padding:5px 8px;color:var(--text1);">6 – 10% (70 – 120 days)</td>
                <td style="padding:5px 8px;color:var(--text1);"><span style="color:#e3b341;">●</span> Slowing</td>
              </tr>
              <tr>
                <td style="padding:5px 8px;"><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(248,81,73,0.18);color:#f85149;font-weight:700;font-size:10px;">Overstocked</span></td>
                <td style="padding:5px 8px;color:var(--text1);">&lt; 6% (&gt; 120 days)</td>
                <td style="padding:5px 8px;color:var(--text1);"><span style="color:#f85149;">●</span> Sitting</td>
              </tr>
              <tr>
                <td style="padding:5px 8px;"><span style="display:inline-block;padding:1px 8px;border-radius:10px;background:rgba(248,81,73,0.18);color:#f85149;font-weight:700;font-size:10px;">Dead</span></td>
                <td style="padding:5px 8px;color:var(--text1);">0% (no sales)</td>
                <td style="padding:5px 8px;color:var(--text1);"><span style="color:#f85149;">●</span> Not moving</td>
              </tr>
              <tr>
                <td style="padding:5px 8px;color:var(--text2);">—</td>
                <td style="padding:5px 8px;color:var(--text1);">No inventory</td>
                <td style="padding:5px 8px;color:var(--text2);"><span style="color:var(--text2);">●</span> Gray</td>
              </tr>
            </tbody>
          </table>
        </div>
        <!-- SUMMARY PER STORE — Sales/Inv Ratio rollup for Top 300 SKUs only -->
        <div class="section-header" style="margin-top:8px;">
          <div class="section-title" style="font-size:14px;">📊 Sales/Inv Ratio Summary per Store
            <span class="badge badge-blue" id="top300-sir-count" style="margin-left:8px;">0</span>
            <span style="font-size:11px;color:var(--text2);margin-left:8px;font-weight:normal;">Aggregated across each store's Top 300 SKUs only</span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Filter store..." oninput="searchTable('top300-sir-table',this.value)"/>
          </div>
        </div>
        <div class="table-wrap" style="max-height:520px;overflow:auto;">
          <table id="top300-sir-table">
            <thead><tr>
              <th data-field="area" onclick="sortTable('top300-sir-table',0)">Area</th>
              <th data-field="storeName" onclick="sortTable('top300-sir-table',1)">Store Name</th>
              <th data-field="onHand" onclick="sortTable('top300-sir-table',2)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('top300-sir-table',3)">Qty in Cases</th>
              <th data-field="aveWklySales" onclick="sortTable('top300-sir-table',4)">Ave Weekly Sales</th>
              <th data-field="invValue" onclick="sortTable('top300-sir-table',5)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('top300-sir-table',6)">Sales/Inv Ratio</th>
              <th data-field="zone" onclick="sortTable('top300-sir-table',7)">Zone</th>
              <th data-field="p8ave" onclick="sortTable('top300-sir-table',8)">P8 Ave/Week</th>
              <th data-field="daysCover" onclick="sortTable('top300-sir-table',9)">Days Cover</th>
              <th data-field="onOrderTotal" onclick="sortTable('top300-sir-table',10)">On Order + TRF</th>
            </tr></thead>
            <tbody id="top300-sir-body"></tbody>
          </table>
        </div>
        </div><!-- /top300-analytics-capture -->
        <div class="section-header" style="margin-top:12px;">
          <div class="section-title" style="font-size:14px;">🔎 Sales/Inv Ratio Summary per SKU
            <span class="badge badge-green" id="top300-per-sku-count" style="margin-left:8px;">0</span>
            <span style="font-size:11px;color:var(--text2);margin-left:8px;font-weight:normal;">Line-item detail for every Top 300 SKU × store row</span>
          </div>
        </div>
        <div class="table-wrap" style="max-height:600px;overflow:auto;">
          <table id="top300-table">
            <thead><tr>
              <th data-field="area" onclick="sortTable('top300-table',0)">Area</th>
              <th data-field="storeName" onclick="sortTable('top300-table',1)">Store Name</th>
              <th data-field="abc" onclick="sortTable('top300-table',2)" title="ABC classification per store based on ADS">ABC</th>
              <th data-field="rank" onclick="sortTable('top300-table',3)">Rank</th>
              <th data-field="sku" onclick="sortTable('top300-table',3)">SKU</th>
              <th data-field="itemDescription" onclick="sortTable('top300-table',4)">Item Description</th>
              <th data-field="supplier" onclick="sortTable('top300-table',5)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('top300-table',6)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('top300-table',7)">Qty in Cases</th>
              <th data-field="aveWklySales" onclick="sortTable('top300-table',8)">Ave Weekly Sales</th>
              <th data-field="invValue" onclick="sortTable('top300-table',9)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('top300-table',10)">Sales/Inv Ratio</th>
              <th data-field="salesInvZone" onclick="sortTable('top300-table',11)">Zone</th>
              <th data-field="p8ave" onclick="sortTable('top300-table',12)">P8 Ave/Week</th>
              <th data-field="daysCover" onclick="sortTable('top300-table',13)">Days Cover</th>
              <th data-field="status" onclick="sortTable('top300-table',14)">Status</th>
              <th data-field="incomingPO" onclick="sortTable('top300-table',15)">Incoming PO</th>
              <th data-field="lostSalesPerWeek" onclick="sortTable('top300-table',16)">Lost Sales/Wk</th>
              <th data-field="ico" onclick="sortTable('top300-table',17)">ICO</th>
              <th data-field="dateLastSold" onclick="sortTable('top300-table',18)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('top300-table',19)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('top300-table',20)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('top300-table',21)">Transfer Out</th>
            </tr></thead>
            <tbody id="top300-body"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- RICE STOCK REVIEW TAB -->
    <div id="tab-ricereview" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🌾 Rice Stock Review
            <span style="font-size:11px;color:var(--text2);margin-left:8px;font-weight:normal;">Sub-Department = Rice</span>
          </div>
          <div class="section-actions">
            <select id="rice-status-filter" class="table-search" style="max-width:180px;" onchange="loadRiceReview()">
              <option value="">All Statuses</option>
              <option value="affected">Affected (OOS + Critical)</option>
              <option value="oos">Out of Stock only</option>
              <option value="critical">Critical only</option>
              <option value="overstock">Overstock only</option>
              <option value="normal">Normal only</option>
            </select>
            <input type="text" class="table-search" id="rice-search-input" placeholder="Search SKU/UPC/Description..." oninput="searchTable('rice-table',this.value)"/>
            <button class="btn btn-sm" onclick="resetRiceFilters()">↺ Reset</button>
            <button class="btn btn-sm" onclick="exportRiceReview()" id="rice-export-btn">⬇ Export Rice Stock Review</button>
          </div>
        </div>
        <!-- KPI Cards -->
        <div class="kpi-grid" id="rice-kpi-grid" style="margin-bottom:12px;"></div>
        <!-- Management Alert -->
        <div id="rice-alert" style="margin-bottom:12px;"></div>
        <!-- Data-availability note -->
        <div id="rice-data-note" style="margin-bottom:12px;"></div>
        <!-- Two charts side by side (equal height, no scroll) -->
        <div class="summary-grid" style="margin-bottom:12px;">
          <div class="summary-card">
            <div class="summary-card-title">Rice Stock Status</div>
            <div class="summary-card-body" id="rice-status-chart" style="height:360px;max-height:none;overflow:visible;display:flex;align-items:center;justify-content:center;"></div>
          </div>
          <div class="summary-card">
            <div class="summary-card-title">Out-of-Stock and Critical Rice Items by Store (Top 10)</div>
            <div class="summary-card-body" id="rice-stores-chart" style="height:360px;max-height:none;overflow:visible;"></div>
          </div>
        </div>
        <!-- Detail table -->
        <div class="section-header">
          <div class="section-title" style="font-size:14px;">Rice Stock Details
            <span class="badge badge-red" id="rice-count" style="margin-left:8px;">0</span>
          </div>
          <div class="section-actions">
            <select id="rice-details-priority-filter" class="table-search" style="max-width:170px;" onchange="renderRiceBody()">
              <option value="">All Priorities</option>
              <option value="1">P1 · Immediate Action</option>
              <option value="2">P2 · Urgent Follow-Up</option>
              <option value="3">P3 · Monitor Delivery</option>
            </select>
            <select id="rice-details-incoming-filter" class="table-search" style="max-width:170px;" onchange="renderRiceBody()">
              <option value="">Any Incoming</option>
              <option value="confirmed">Confirmed only</option>
              <option value="none">No Incoming only</option>
            </select>
            <select id="rice-details-store-filter" class="table-search" style="max-width:240px;" onchange="renderRiceBody()">
              <option value="">All Stores</option>
            </select>
            <button class="btn btn-sm" onclick="exportRiceReview()" id="rice-details-export-btn">⬇ Export to Excel</button>
          </div>
        </div>
        <div class="table-wrap" style="max-height:520px;overflow:auto;">
          <table id="rice-table">
            <thead><tr>
              <th data-field="priority" onclick="sortTable('rice-table',0)">Priority</th>
              <th data-field="area" onclick="sortTable('rice-table',1)">Area</th>
              <th data-field="store" onclick="sortTable('rice-table',2)">Store</th>
              <th data-field="skuCode" onclick="sortTable('rice-table',3)">SKU</th>
              <th data-field="upc" onclick="sortTable('rice-table',4)">UPC</th>
              <th data-field="skuDesc" onclick="sortTable('rice-table',5)">Description</th>
              <th data-field="supplier" onclick="sortTable('rice-table',6)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('rice-table',7)">On Hand</th>
              <th data-field="avgDailySales" onclick="sortTable('rice-table',8)">Avg Daily Sales</th>
              <th data-field="daysCover" onclick="sortTable('rice-table',9)">Days Cover</th>
              <th data-field="stockStatus" onclick="sortTable('rice-table',10)">Stock Status</th>
              <th data-field="incomingStatus" onclick="sortTable('rice-table',11)">Incoming</th>
              <th data-field="incomingQty" onclick="sortTable('rice-table',12)">Incoming Qty</th>
              <th data-field="dateLastOrdered" onclick="sortTable('rice-table',13)">Date Last Ordered</th>
              <th data-field="action" onclick="sortTable('rice-table',14)">Recommended Action</th>
            </tr></thead>
            <tbody id="rice-body"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- AGING & BLACK INVENTORY SUMMARY REPORT TAB -->
    <div id="tab-agingblack" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">📉 Aging &amp; Black Inventory Summary Report
            <span style="font-size:11px;color:var(--text2);margin-left:8px;font-weight:normal;">Top-10 per area (calculated within each area, not globally)</span>
          </div>
          <div class="section-actions">
            <select id="agingblack-area-filter" class="table-search" style="max-width:220px;" onchange="onAgingBlackAreaChange(this.value)">
              <option value="">All Areas (Total Region)</option>
            </select>
            <button class="btn btn-sm" onclick="exportAgingBlackExcel()" id="agingblack-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <!-- KPI STRIP -->
        <div class="kpi-grid" id="agingblack-kpi-grid" style="margin-bottom:12px;"></div>
        <!-- CHART: per-area Aging + Black amounts -->
        <div class="summary-card" style="margin-bottom:12px;">
          <div class="summary-card-title">Per-Area Breakdown — Aging &amp; Black Inventory Value
            <span style="font-size:10px;color:var(--text2);margin-left:8px;font-weight:normal;">
              <span style="color:#e3b341;">🟨 Aging</span> &nbsp;
              <span style="color:#f85149;">🟥 Black</span>
            </span>
          </div>
          <div class="summary-card-body" id="agingblack-area-chart" style="max-height:none;overflow:visible;padding:8px 12px;"></div>
        </div>
        <!-- AGING TABLE -->
        <div class="section-header" style="margin-top:8px;">
          <div class="section-title" style="font-size:14px;color:#e3b341;">📅 Aging Items — Top 10 per Area
            <span class="badge badge-yellow" id="agingblack-aging-count" style="margin-left:8px;">0</span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Filter aging..." oninput="filterAgingBlackTable('aging',this.value)"/>
          </div>
        </div>
        <div class="table-wrap" style="max-height:420px;overflow:auto;">
          <table id="agingblack-aging-table">
            <thead><tr>
              <th data-field="area" onclick="sortTable('agingblack-aging-table',0)">Area</th>
              <th data-field="store" onclick="sortTable('agingblack-aging-table',1)">Store</th>
              <th data-field="skuCode" onclick="sortTable('agingblack-aging-table',2)">SKU</th>
              <th data-field="skuDesc" onclick="sortTable('agingblack-aging-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('agingblack-aging-table',4)">Supplier</th>
              <th data-field="qtyCases" onclick="sortTable('agingblack-aging-table',5)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('agingblack-aging-table',6)">Inv Value</th>
              <th data-field="weeksToSell" onclick="sortTable('agingblack-aging-table',7)">Weeks to Sell</th>
              <th data-field="p8ave" onclick="sortTable('agingblack-aging-table',8)">P8 Ave/Week</th>
              <th data-field="dateLastReceived" onclick="sortTable('agingblack-aging-table',9)">Last Received</th>
              <th data-field="dateLastSold" onclick="sortTable('agingblack-aging-table',10)">Last Sold</th>
              <th data-field="actionPlan" onclick="sortTable('agingblack-aging-table',11)">Action Plan</th>
            </tr></thead>
            <tbody id="agingblack-aging-body"></tbody>
          </table>
        </div>
        <!-- BLACK INVENTORY TABLE -->
        <div class="section-header" style="margin-top:16px;">
          <div class="section-title" style="font-size:14px;color:#f85149;">⬛ Black Inventory Items — Top 10 per Area
            <span class="badge badge-red" id="agingblack-black-count" style="margin-left:8px;">0</span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Filter black inv..." oninput="filterAgingBlackTable('black',this.value)"/>
          </div>
        </div>
        <div class="table-wrap" style="max-height:420px;overflow:auto;">
          <table id="agingblack-black-table">
            <thead><tr>
              <th data-field="area" onclick="sortTable('agingblack-black-table',0)">Area</th>
              <th data-field="store" onclick="sortTable('agingblack-black-table',1)">Store</th>
              <th data-field="skuCode" onclick="sortTable('agingblack-black-table',2)">SKU</th>
              <th data-field="skuDesc" onclick="sortTable('agingblack-black-table',3)">Description</th>
              <th data-field="supplier" onclick="sortTable('agingblack-black-table',4)">Supplier</th>
              <th data-field="qtyCases" onclick="sortTable('agingblack-black-table',5)">Qty in Cases</th>
              <th data-field="onHandValue" onclick="sortTable('agingblack-black-table',6)">Inv Value</th>
              <th data-field="weeksToSell" onclick="sortTable('agingblack-black-table',7)">Weeks to Sell</th>
              <th data-field="p8ave" onclick="sortTable('agingblack-black-table',8)">P8 Ave/Week</th>
              <th data-field="dateLastReceived" onclick="sortTable('agingblack-black-table',9)">Last Received</th>
              <th data-field="dateLastSold" onclick="sortTable('agingblack-black-table',10)">Last Sold</th>
              <th data-field="actionPlan" onclick="sortTable('agingblack-black-table',11)">Action Plan</th>
            </tr></thead>
            <tbody id="agingblack-black-body"></tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- SOND HAM INVENTORY TAB — same column set as SKU Analysis / Top 300 Blitz,
         filtered to the (Store ID, SKU) pairs in CMNV_HAM_Inventory.xlsx -->
    <div id="tab-ham" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🍖 SOND HAM Inventory <span class="badge badge-green" id="ham-count">0</span>
            <span class="totals-pill" id="ham-totals"></span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search..." oninput="searchTable('ham-table',this.value)"/>
            <button class="btn btn-sm" onclick="exportHamExcel()" id="ham-export-btn">⬇ Export Excel</button>
          </div>
        </div>
        <div class="table-wrap" style="max-height:70vh;overflow:auto;">
        <table id="ham-table">
          <thead>
            <tr>
              <th data-field="area" onclick="sortTable('ham-table',0)">Area</th>
              <th data-field="storeName" onclick="sortTable('ham-table',1)">Store Name</th>
              <th data-field="abc" onclick="sortTable('ham-table',2)" title="ABC classification per store based on ADS">ABC</th>
              <th data-field="sku" onclick="sortTable('ham-table',3)">SKU</th>
              <th data-field="itemDescription" onclick="sortTable('ham-table',4)">Item Description</th>
              <th data-field="supplier" onclick="sortTable('ham-table',5)">Supplier</th>
              <th data-field="onHand" onclick="sortTable('ham-table',6)">On Hand</th>
              <th data-field="qtyCases" onclick="sortTable('ham-table',7)">Qty in Cases</th>
              <th data-field="aveWklySales" onclick="sortTable('ham-table',8)">Ave Weekly Sales</th>
              <th data-field="invValue" onclick="sortTable('ham-table',9)">Inv Value</th>
              <th data-field="salesInvRatio" onclick="sortTable('ham-table',10)">Sales/Inv Ratio</th>
              <th data-field="salesInvZone" onclick="sortTable('ham-table',11)">Zone</th>
              <th data-field="p8ave" onclick="sortTable('ham-table',12)">P8 Ave/Week</th>
              <th data-field="daysCover" onclick="sortTable('ham-table',13)">Days Cover</th>
              <th data-field="status" onclick="sortTable('ham-table',14)">Status</th>
              <th data-field="incomingPO" onclick="sortTable('ham-table',15)">Incoming PO</th>
              <th data-field="lostSalesPerWeek" onclick="sortTable('ham-table',16)">Lost Sales/Wk</th>
              <th data-field="ico" onclick="sortTable('ham-table',17)">ICO</th>
              <th data-field="dateLastSold" onclick="sortTable('ham-table',18)">Last Sold</th>
              <th data-field="dateLastReceived" onclick="sortTable('ham-table',19)">Last Received</th>
              <th data-field="lastTransferIn" onclick="sortTable('ham-table',20)">Transfer In</th>
              <th data-field="lastTransferOut" onclick="sortTable('ham-table',21)">Transfer Out</th>
            </tr>
          </thead>
          <tbody id="ham-body"><tr><td colspan="22" class="empty">Loading...</td></tr></tbody>
        </table>
        </div>
      </div>
    </div>

    <!-- ACTIVITY LOG TAB (admin only) -->
    <div id="tab-logs" style="display:none;">
      <div class="section">
        <div class="section-header">
          <div class="section-title">🔐 Activity Log
            <span class="badge badge-blue" id="logs-count" style="margin-left:8px;">0</span>
          </div>
          <div class="section-actions">
            <input type="text" class="table-search" placeholder="Search user..." oninput="searchTable('logs-table',this.value)"/>
            <button class="btn btn-sm" onclick="loadLogs()">↺ Refresh</button>
            <button class="btn btn-sm" onclick="exportLogs()">⬇ Export Excel</button>
            <button class="btn btn-sm" style="border-color:var(--red);color:var(--red-light);" onclick="confirmClearLogs()">🗑 Delete All Logs</button>
          </div>
        </div>
        <div class="table-wrap" style="max-height:600px;">
          <table id="logs-table">
            <thead><tr>
              <th>User</th>
              <th>Login Time</th>
              <th>Logout Time</th>
              <th>Duration</th>
              <th>Area</th>
            </tr></thead>
            <tbody id="logs-body"></tbody>
          </table>
        </div>
      </div>
    </div>

  </main>
</div><!-- end main -->
</div><!-- /app-main -->
</div><!-- end app -->

<!-- ACTION PLAN MODAL (Aging & Black) -->
<div id="action-plan-modal" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,0.7);z-index:9999;align-items:center;justify-content:center;">
  <div style="background:var(--bg1);border:1px solid var(--border);border-radius:10px;width:min(520px,92vw);padding:20px;box-shadow:0 12px 40px rgba(0,0,0,0.5);">
    <div id="ap-modal-title" style="font-size:16px;font-weight:700;color:var(--text1);margin-bottom:12px;">Action Plan</div>
    <div id="ap-modal-context"></div>
    <textarea id="ap-modal-textarea" rows="6" style="width:100%;padding:10px;background:var(--bg2);color:var(--text1);border:1px solid var(--border);border-radius:6px;font-family:inherit;font-size:13px;resize:vertical;" placeholder="Describe the action plan..."></textarea>
    <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:14px;">
      <button class="btn btn-sm" onclick="closeActionPlanModal()">Cancel</button>
      <button class="btn btn-sm btn-green" id="ap-modal-save" onclick="saveActionPlan()">💾 Save</button>
    </div>
  </div>
</div>

<script>
// ─── STATE ────────────────────────────────────────────────────────────────────
let activeFilters = {};
let activeTab = 'overview';
let charts = {};
let tablePages = { critical:1, overstock:1, aging:1, blackinv:1, negsku:1, negpromo:1, deadstock:1, outofstock:1, stores:1, suppliers:1, top300:1, top300Sir:1, rice:1, problemInv:1, agingblackAging:1, agingblackBlack:1 };
const PAGE_SIZE = 50;

// ─── AUTH STATE ───────────────────────────────────────────────────────────────
let authToken = '';
let currentUser = null;

function tokenParam(prefix) {
  if (!authToken) return '';
  return (prefix || '?') + 'token=' + encodeURIComponent(authToken);
}

async function doLogin() {
  const btn = document.getElementById('login-btn');
  const errEl = document.getElementById('login-error');
  const username = document.getElementById('login-username').value.trim();
  const password = document.getElementById('login-password').value;
  if (!username || !password) { errEl.textContent = 'Enter username and password'; return; }
  btn.disabled = true; btn.textContent = 'Signing in...'; errEl.textContent = '';
  // Auto-retry transient failures (server waking up / busy refreshing / network blip)
  // so the user doesn't have to keep tapping Sign In. Wrong password is NOT retried.
  const MAX_TRIES = 8;
  for (let attempt = 1; attempt <= MAX_TRIES; attempt++) {
    const ac = new AbortController();
    const to = setTimeout(() => ac.abort(), 20000);
    try {
      const r = await fetch('/api/login', {
        method: 'POST',
        signal: ac.signal,
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username, password })
      });
      clearTimeout(to);
      let d = {};
      try { d = await r.json(); } catch (je) { d = {}; }
      if (r.ok && d.token) {
        authToken = d.token;
        currentUser = d;
        try { sessionStorage.setItem('camanava_token', authToken); sessionStorage.setItem('camanava_user', JSON.stringify(d)); } catch(e) {}
        errEl.textContent = '';
        document.getElementById('login-screen').style.display = 'none';
        startApp();
        return;
      }
      const transient = r.status === 503 || r.status === 502 || r.status === 504 || r.status === 429 || d.retry;
      if (!transient) {
        errEl.textContent = d.error || 'Login failed';
        btn.disabled = false; btn.textContent = 'Sign In';
        return;
      }
    } catch (e) {
      clearTimeout(to);
      // network error or timeout — treat as transient
    }
    if (attempt < MAX_TRIES) {
      const wait = Math.min(1500 * attempt, 5000);
      btn.textContent = 'Connecting... (' + attempt + '/' + MAX_TRIES + ')';
      errEl.style.color = 'var(--text2)';
      errEl.textContent = 'Server is waking up — retrying automatically';
      await new Promise(res => setTimeout(res, wait));
      errEl.style.color = '';
    }
  }
  errEl.textContent = 'Server is not responding. Please try again in a minute.';
  btn.disabled = false; btn.textContent = 'Sign In';
}

async function doLogout() {
  stopActivityTracking();
  try { await fetch('/api/logout', { method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({ token: authToken, reason: 'manual' }) }); } catch(e) {}
  authToken = ''; currentUser = null;
  try { sessionStorage.removeItem('camanava_token'); sessionStorage.removeItem('camanava_user'); } catch(e) {}
  location.reload();
}

// ─── INACTIVITY DETECTION & HEARTBEAT ──────────────────────────────────────────
const INACTIVITY_LIMIT_MS = 10 * 60 * 1000;   // 10 minutes total
const WARNING_BEFORE_MS = 60 * 1000;          // Show warning 60s before
const HEARTBEAT_INTERVAL_MS = 60 * 1000;      // Ping server every 60s

let lastActivityAt = Date.now();
let inactivityTimer = null;
let warningTimer = null;
let countdownTimer = null;
let heartbeatTimer = null;

function recordActivity() {
  lastActivityAt = Date.now();
  // If warning is showing, hide it (user came back)
  const modal = document.getElementById('inactivity-modal');
  if (modal && modal.style.display !== 'none') {
    modal.style.display = 'none';
    if (countdownTimer) { clearInterval(countdownTimer); countdownTimer = null; }
  }
}

function startActivityTracking() {
  if (!authToken) return;
  ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'].forEach(ev => {
    document.addEventListener(ev, recordActivity, { passive: true });
  });
  // Main inactivity check every 10 seconds
  if (inactivityTimer) clearInterval(inactivityTimer);
  inactivityTimer = setInterval(checkInactivity, 10 * 1000);
  // Heartbeat every 60 seconds (keeps server session alive)
  if (heartbeatTimer) clearInterval(heartbeatTimer);
  heartbeatTimer = setInterval(sendHeartbeat, HEARTBEAT_INTERVAL_MS);
}

function stopActivityTracking() {
  ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart', 'click'].forEach(ev => {
    document.removeEventListener(ev, recordActivity);
  });
  if (inactivityTimer) { clearInterval(inactivityTimer); inactivityTimer = null; }
  if (warningTimer) { clearTimeout(warningTimer); warningTimer = null; }
  if (countdownTimer) { clearInterval(countdownTimer); countdownTimer = null; }
  if (heartbeatTimer) { clearInterval(heartbeatTimer); heartbeatTimer = null; }
}

function checkInactivity() {
  const elapsed = Date.now() - lastActivityAt;
  const modal = document.getElementById('inactivity-modal');
  if (elapsed >= INACTIVITY_LIMIT_MS) {
    // Time's up - auto logout
    autoLogout();
  } else if (elapsed >= (INACTIVITY_LIMIT_MS - WARNING_BEFORE_MS)) {
    // Show warning if not already shown
    if (modal && modal.style.display === 'none') {
      showInactivityWarning();
    }
  }
}

function showInactivityWarning() {
  const modal = document.getElementById('inactivity-modal');
  if (!modal) return;
  modal.style.display = 'flex';
  let remaining = Math.ceil((INACTIVITY_LIMIT_MS - (Date.now() - lastActivityAt)) / 1000);
  const cd = document.getElementById('inactivity-countdown');
  if (cd) cd.textContent = remaining;
  if (countdownTimer) clearInterval(countdownTimer);
  countdownTimer = setInterval(() => {
    remaining = Math.ceil((INACTIVITY_LIMIT_MS - (Date.now() - lastActivityAt)) / 1000);
    if (remaining <= 0) {
      clearInterval(countdownTimer);
      autoLogout();
    } else if (cd) {
      cd.textContent = remaining;
    }
  }, 1000);
}

function stayLoggedIn() {
  recordActivity();
  sendHeartbeat();
}

async function autoLogout() {
  stopActivityTracking();
  try {
    await fetch('/api/logout', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token: authToken, reason: 'auto-timeout' })
    });
  } catch(e) {}
  authToken = ''; currentUser = null;
  try { sessionStorage.removeItem('camanava_token'); sessionStorage.removeItem('camanava_user'); } catch(e) {}
  alert('You have been logged out due to inactivity.');
  location.reload();
}

async function sendHeartbeat() {
  if (!authToken) return;
  try {
    await fetch('/api/heartbeat', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token: authToken })
    });
  } catch(e) {}
}

// ─── ACTIVITY LOG ─────────────────────────────────────────────────────────────
let logsData = [];
async function loadLogs() {
  const r = await fetch('/api/logs?token=' + encodeURIComponent(authToken));
  if (!r.ok) { document.getElementById('logs-body').innerHTML = '<tr><td colspan="5" class="empty">Access denied or no logs sheet configured</td></tr>'; return; }
  const data = await r.json();
  if (!Array.isArray(data)) return;
  logsData = data;
  document.getElementById('logs-count').textContent = fmt(data.length);
  renderLogs(data);
}

function fmtLogTime(iso) {
  if (!iso) return '<span style="color:var(--text2);">—</span>';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return esc(iso);
  return d.toLocaleString('en-PH', { year:'numeric', month:'short', day:'numeric', hour:'2-digit', minute:'2-digit' });
}

function renderLogs(data) {
  const tbody = document.getElementById('logs-body');
  if (data.length === 0) { tbody.innerHTML = '<tr><td colspan="5" class="empty">No activity logs yet</td></tr>'; return; }
  tbody.innerHTML = data.map(r => {
    const logout = r.logoutTime ? fmtLogTime(r.logoutTime) : '<span style="color:var(--yellow-light);">Active / No logout</span>';
    const dur = r.duration ? r.duration : '<span style="color:var(--text2);">—</span>';
    return '<tr>' +
      '<td style="font-weight:600;">' + esc(r.user) + '</td>' +
      '<td class="mono">' + fmtLogTime(r.loginTime) + '</td>' +
      '<td class="mono">' + logout + '</td>' +
      '<td class="mono">' + dur + '</td>' +
      '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
      '</tr>';
  }).join('');
}

function exportLogs() {
  if (logsData.length === 0) { alert('No logs to export'); return; }
  const params = new URLSearchParams();
  if (authToken) params.set('token', authToken);
  const a = document.createElement('a');
  a.href = '/api/export-logs-xlsx?' + params.toString();
  a.download = '';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

async function confirmClearLogs() {
  if (!confirm('Delete ALL activity logs? This cannot be undone.')) return;
  const r = await fetch('/api/logs/clear', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ token: authToken })
  });
  const d = await r.json();
  if (d.ok) { alert('Logs cleared.'); loadLogs(); }
  else alert('Failed to clear logs.');
}

// ─── INIT ─────────────────────────────────────────────────────────────────────
async function init() {
  console.log('[Init] Starting...');
  // Hide loading overlay immediately
  const loading = document.getElementById('loading-overlay');
  const loginEl = document.getElementById('login-screen');
  if (loading) loading.style.display = 'none';

  // Try restoring session, but never block on it
  let restored = false;
  try {
    let savedToken = null, savedUser = null;
    try { savedToken = sessionStorage.getItem('camanava_token'); } catch(e) {}
    try { savedUser = sessionStorage.getItem('camanava_user'); } catch(e) {}
    if (savedToken && savedUser) {
      console.log('[Init] Found saved session, verifying...');
      const r = await Promise.race([
        fetch('/api/me?token=' + encodeURIComponent(savedToken)),
        new Promise((_, reject) => setTimeout(() => reject(new Error('timeout')), 5000))
      ]);
      if (r && r.ok) {
        authToken = savedToken;
        try { currentUser = JSON.parse(savedUser); } catch(e) { currentUser = null; }
        if (currentUser) { restored = true; startApp(); return; }
      }
    }
  } catch(e) { console.warn('[Init] Session restore failed:', e && e.message); }

  // Show login
  console.log('[Init] Showing login screen');
  if (loginEl) loginEl.style.display = 'flex';
  try {
    const pwInput = document.getElementById('login-password');
    const userInput = document.getElementById('login-username');
    if (pwInput) pwInput.addEventListener('keydown', e => { if (e.key === 'Enter') doLogin(); });
    if (userInput) userInput.addEventListener('keydown', e => { if (e.key === 'Enter') doLogin(); });
  } catch(e) {}
}

async function startApp() {
  document.getElementById('loading-overlay').style.display = 'flex';
  setLoadingMsg('Checking server status...');
  let ready = false;
  for (let i = 0; i < 3; i++) {
    try {
      const r = await fetch('/api/status?t=' + Date.now());
      const text = await r.text();
      const d = JSON.parse(text);
      if (d && d.ready === true) { ready = true; break; }
    } catch(e) {}
    await sleep(1000);
  }
  document.getElementById('loading-overlay').style.display = 'none';
  // #app is a horizontal flex row: [sidebar | content]. Don't set flexDirection:column
  // here — that would stack them vertically and collapse the sidebar beneath the content.
  document.getElementById('app').style.display = 'flex';
  document.getElementById('app').style.flexDirection = '';
  // Show user info + lock area filter if needed
  applyUserRestrictions();
  // Start inactivity detection & heartbeat
  lastActivityAt = Date.now();
  startActivityTracking();
  await loadFilters();
  await loadAll();
  if (!ready) { pollAndRefresh(); }
}

function applyUserRestrictions() {
  if (!currentUser) return;
  const areaLabel = currentUser.isAdmin ? 'All Areas' : (currentUser.area || 'All Areas');
  const info = document.getElementById('user-info');
  if (info) info.textContent = '👤 ' + currentUser.username + ' (' + (currentUser.level || 'user') + ' · ' + areaLabel + ')';
  // Mirror into the sidebar's user chip
  const sbName = document.getElementById('sidebar-username');
  if (sbName) sbName.textContent = currentUser.username || '';
  const sbRole = document.getElementById('sidebar-role');
  if (sbRole) sbRole.textContent = (currentUser.isAdmin ? 'Administrator' : (currentUser.level || 'User')) + ' · ' + areaLabel;
  const sbAv = document.getElementById('sidebar-avatar');
  if (sbAv) sbAv.textContent = (currentUser.username || '?').slice(0, 2).toUpperCase();
  // If user is locked to an area, set it in filters and disable the area dropdown
  if (!currentUser.isAdmin && currentUser.area) {
    activeFilters.area = currentUser.area;
  }
  // Show Activity Log only for admins — in both the old tab button and the new sidebar
  const logsTabBtn = document.getElementById('tab-btn-logs');
  if (logsTabBtn) logsTabBtn.style.display = currentUser.isAdmin ? '' : 'none';
  const logsNav = document.getElementById('nav-logs');
  if (logsNav) logsNav.style.display = currentUser.isAdmin ? '' : 'none';
  const navSystem = document.getElementById('nav-section-system');
  if (navSystem) navSystem.style.display = currentUser.isAdmin ? '' : 'none';
  // Show AI Assistant (Morning Brief card + Ask FAB) only for whitelisted owner accounts
  const aiFab = document.getElementById('ai-ask-fab');
  const aiBrief = document.getElementById('ai-brief-card');
  if (aiFab) aiFab.style.display = currentUser.aiAllowed ? '' : 'none';
  if (aiBrief) aiBrief.style.display = currentUser.aiAllowed ? '' : 'none';
}

async function pollAndRefresh() {
  while (true) {
    await sleep(3000);
    try {
      const r = await fetch('/api/status?t=' + Date.now());
      const text = await r.text();
      const d = JSON.parse(text);
      if (d && d.ready === true) { await loadFilters(); await loadAll(); return; }
    } catch(e) {}
  }
}

function setLoadingMsg(msg) {
  document.getElementById('loading-msg').textContent = msg;
}

async function pollUntilReady(maxWait = 300000) {
  const start = Date.now();
  while (Date.now() - start < maxWait) {
    try {
      const r = await fetch('/api/status?t=' + Date.now());
      if (!r.ok) { await sleep(2000); continue; }
      const text = await r.text();
      const d = JSON.parse(text);
      if (d && d.ready === true) return true;
      if (d && d.error && !d.refreshing) {
        setLoadingMsg('Error: ' + d.error);
        await sleep(5000);
      } else {
        setLoadingMsg(d && d.refreshing ? 'Processing inventory data... (120MB file, please wait)' : 'Waiting for data...');
        await sleep(3000);
      }
    } catch(e) {
      setLoadingMsg('Connecting... (' + e.message + ')');
      await sleep(2000);
    }
  }
  return false;
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

async function loadAll() {
  await Promise.all([loadKPIs(), loadTabData()]);
  updateStatus();
}

// Formats the Google Drive file's modifiedTime as a freshness chip. The colour
// mirrors how "current" the raw data is, so a user can tell at a glance whether
// the CSV in Drive has been updated recently.
function renderDataFreshness(iso) {
  const chip = document.getElementById('refresh-info');
  const txt = document.getElementById('freshness-text');
  if (!chip || !txt) return;
  chip.classList.remove('fresh', 'stale', 'old');
  if (!iso) { txt.textContent = 'Data updated –'; return; }
  const when = new Date(iso);
  const hours = (Date.now() - when.getTime()) / 36e5;
  let rel;
  if (hours < 1) rel = Math.max(1, Math.round(hours * 60)) + ' min ago';
  else if (hours < 24) rel = Math.round(hours) + ' hr ago';
  else if (hours < 48) rel = 'yesterday';
  else rel = Math.round(hours / 24) + ' days ago';
  const absStr = when.toLocaleString(undefined, { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
  txt.textContent = 'Data updated ' + rel + ' (' + absStr + ')';
  if (hours < 24) chip.classList.add('fresh');
  else if (hours < 72) chip.classList.add('stale');
  else chip.classList.add('old');
  chip.title = 'Raw CSV in Google Drive · last modified ' + when.toLocaleString();
}

async function updateStatus() {
  const r = await fetch('/api/status');
  const d = await r.json();
  renderDataFreshness(d.lastDataModified);
  document.getElementById('header-sub').textContent = d.totalRows ? fmt(d.totalRows) + ' SKU rows loaded' : 'CAMANAVA';
  document.getElementById('status-rows').textContent = d.totalRows ? fmt(d.totalRows) + ' rows in cache' : '';
  const dot = document.getElementById('status-dot');
  const txt = document.getElementById('status-text');
  if (d.ready) { dot.className = 'status-dot green'; txt.textContent = 'Cache ready — Dashboard live'; }
  else if (d.error) { dot.className = 'status-dot red'; txt.textContent = 'Error: ' + d.error; }
  else { dot.className = 'status-dot yellow'; txt.textContent = 'Refreshing data...'; }
}

// ─── FILTERS ──────────────────────────────────────────────────────────────────
async function loadFilters() {
  // Include current area scope so stores list is filtered
  const params = new URLSearchParams();
  if (authToken) params.set('token', authToken);
  if (activeFilters.area) params.set('area', activeFilters.area);
  const r = await fetch('/api/filters?' + params.toString());
  const d = await r.json();
  if (d.error) return;

  populateCategoryMS(d.categories);
  populateSelect('f-area', d.areas, 'All Areas');
  populateSelect('f-dept', d.depts, 'All Departments');
  populateSelect('f-subdept', d.subDepts, 'All Sub-Depts');
  populateSelect('f-cls', d.classes, 'All Classes');
  populateSelect('f-potype', d.poTypes || [], 'All PO Types');
  populateSelect('f-supplier', d.suppliers, 'All Suppliers');

  populateStores(d.stores);

  // Lock area filter for non-admin users
  if (currentUser && !currentUser.isAdmin && currentUser.area) {
    const areaSel = document.getElementById('f-area');
    if (areaSel) {
      areaSel.value = currentUser.area;
      areaSel.disabled = true;
      areaSel.style.opacity = '0.6';
      areaSel.style.cursor = 'not-allowed';
      areaSel.title = 'Locked to your assigned area';
    }
  }
}

function populateStores(stores) {
  const storeSelect = document.getElementById('f-store');
  if (!storeSelect) return;
  storeSelect.innerHTML = '<option value="">All Stores</option>';
  (stores || []).forEach(s => {
    const o = document.createElement('option');
    o.value = s.id; o.textContent = s.id + ' - ' + s.name;
    storeSelect.appendChild(o);
  });
}

// Reload only the store dropdown based on current area
async function reloadStoresForArea() {
  const params = new URLSearchParams();
  if (authToken) params.set('token', authToken);
  if (activeFilters.area) params.set('area', activeFilters.area);
  const r = await fetch('/api/filters?' + params.toString());
  const d = await r.json();
  if (d.error) return;
  populateStores(d.stores);
}

function populateSelect(id, items, defaultText) {
  const sel = document.getElementById(id);
  sel.innerHTML = '<option value="">' + defaultText + '</option>';
  (items || []).forEach(v => {
    const o = document.createElement('option');
    o.value = v; o.textContent = v;
    sel.appendChild(o);
  });
}

function applyFilter(key, value) {
  if (value) activeFilters[key] = value;
  else delete activeFilters[key];
  // When area changes, reset store selection and reload store list scoped to area
  if (key === 'area') {
    delete activeFilters.store;
    const storeSel = document.getElementById('f-store');
    if (storeSel) storeSel.value = '';
    reloadStoresForArea();
  }
  renderActiveTags();
  loadAll();
}

function removeFilterTag(btn) {
  const key = btn.getAttribute('data-key');
  if (!key) return;
  // Prevent non-admin from removing their locked area
  if (key === 'area' && currentUser && !currentUser.isAdmin && currentUser.area) return;
  const idMap = { category: 'f-category', area: 'f-area', store: 'f-store', dept: 'f-dept', subDept: 'f-subdept', cls: 'f-cls', supplier: 'f-supplier', poType: 'f-potype' };
  const sel = document.getElementById(idMap[key]);
  if (sel && 'value' in sel) sel.value = '';
  if (key === 'category') resetCategoryMS();
  applyFilter(key, '');
}

function clearFilters() {
  activeFilters = {};
  ['f-store','f-dept','f-subdept','f-cls','f-supplier','f-potype']
    .forEach(id => { const el = document.getElementById(id); if (el) el.value = ''; });
  resetCategoryMS();
  // Non-admin: keep area locked
  if (currentUser && !currentUser.isAdmin && currentUser.area) {
    activeFilters.area = currentUser.area;
  } else {
    const areaEl = document.getElementById('f-area');
    if (areaEl) areaEl.value = '';
  }
  reloadStoresForArea();
  renderActiveTags();
  loadAll();
}

function renderActiveTags() {
  const cont = document.getElementById('active-filters');
  const entries = Object.entries(activeFilters);
  if (entries.length === 0) { cont.innerHTML = '<span style="font-size:11px;color:var(--text2);">None</span>'; return; }
  let html = '';
  entries.forEach(function(entry) {
    const k = entry[0]; const v = entry[1];
    html += '<span class="filter-tag">' + k + ': ' + v.substring(0,15) + '<button onclick="removeFilterTag(this)" data-key="' + k + '">x</button></span>';
  });
  cont.innerHTML = html;
}

function filterQuery() {
  const params = new URLSearchParams(activeFilters);
  if (authToken) params.set('token', authToken);
  return params.toString() ? '?' + params.toString() : '';
}

// ─── Category multi-select ──────────────────────────────────────────────────
function populateCategoryMS(cats) {
  const list = document.getElementById('f-category-list');
  if (!list) return;
  list.innerHTML = '';
  (cats || []).forEach(function (v) {
    const row = document.createElement('label');
    row.className = 'cat-ms-row';
    row.style.cssText = 'display:flex;align-items:center;gap:8px;padding:6px 12px;cursor:pointer;font-size:12px;color:#e6edf3;';
    const safe = String(v).replace(/"/g, '&quot;');
    row.innerHTML = '<input type="checkbox" class="catchk" value="' + safe + '" onchange="onCategoryChange()"><span>' + String(v) + '</span>';
    list.appendChild(row);
  });
  resetCategoryMS();
}
function selectedCategories() {
  return Array.prototype.slice.call(document.querySelectorAll('#f-category-list input.catchk:checked')).map(function (c) { return c.value; });
}
function updateCategoryLabel(sel) {
  const btn = document.getElementById('f-category-btn');
  if (!btn) return;
  if (!sel || sel.length === 0) btn.textContent = 'All Categories';
  else if (sel.length <= 2) btn.textContent = sel.join(', ');
  else btn.textContent = sel.length + ' categories';
}
function onCategoryChange() {
  const sel = selectedCategories();
  updateCategoryLabel(sel);
  applyFilter('category', sel.join(','));
}
function resetCategoryMS() {
  Array.prototype.slice.call(document.querySelectorAll('#f-category-list input.catchk')).forEach(function (c) { c.checked = false; });
  updateCategoryLabel([]);
}
function toggleCategoryPop(e) {
  if (e) e.stopPropagation();
  const pop = document.getElementById('f-category-pop');
  if (!pop) return;
  pop.style.display = (pop.style.display === 'block') ? 'none' : 'block';
}
function filterCategoryPop(q) {
  q = (q || '').toLowerCase();
  Array.prototype.slice.call(document.querySelectorAll('#f-category-list .cat-ms-row')).forEach(function (row) {
    row.style.display = row.textContent.toLowerCase().indexOf(q) >= 0 ? 'flex' : 'none';
  });
}
document.addEventListener('click', function (e) {
  const ms = document.getElementById('f-category-ms');
  if (ms && !ms.contains(e.target)) {
    const pop = document.getElementById('f-category-pop');
    if (pop) pop.style.display = 'none';
  }
});

// ─── KPIs ─────────────────────────────────────────────────────────────────────
async function loadKPIs() {
  const r = await fetch('/api/kpis' + filterQuery());
  const d = await r.json();
  if (d.error) return;
  const grid = document.getElementById('kpi-grid');
  const wtsColor = d.avgWts < 4 ? 'red' : d.avgWts > 12 ? 'yellow' : 'green';
  const daysCover = (d.daysCover != null ? d.daysCover : (d.avgWts || 0) * 7);
  grid.innerHTML = [
    // GREEN
    kpiCard('Total Inv Value', '₱' + fmtM(d.totalOnHandValue), 'w/ VAT', 'green'),
    kpiCard('Active Stores', fmt(d.activeStores), 'stores', 'green'),
    kpiCard('Avg WTS Net', (d.avgWts || 0).toFixed(1) + ' wks', 'weeks to sell', wtsColor),
    kpiCard('Days Cover', daysCover.toFixed(0) + ' days', 'avg coverage', wtsColor),
    // BLUE
    kpiCard('On Hand Qty', fmt(d.totalOnHand), 'units', 'blue'),
    kpiCard('Suppliers', fmt(d.activeSuppliers), 'active', 'blue'),
    kpiCard('PO Value', '₱' + fmtM(d.totalPOValue), 'incoming', 'blue'),
    kpiCard('Total SKUs', fmt(d.totalSKUs), 'in scope', 'blue'),
    // YELLOW
    kpiCard('Overstock SKUs', fmt(d.overstockCount), 'WTS > 12 weeks', 'yellow'),
    kpiCard('Overstock Value', '₱' + fmtM(d.overstockValue || 0), fmt(d.overstockCount || 0) + ' SKUs', 'yellow'),
    kpiCard('Aging Value', '₱' + fmtM(d.agingValue || 0), fmt(d.agingCount || 0) + ' SKUs, 180+ days', 'yellow'),
    kpiCard('Transfer Value', '₱' + fmtM(d.totalTRFValue), 'incoming', 'yellow'),
    // RED
    kpiCard('Out of Stock', fmt(d.outOfStockCount || 0), 'SKUs losing sales', 'red'),
    kpiCard('Lost Sales/Wk', '₱' + fmtM(d.totalLostSalesPerWeek || 0), 'estimated/week', 'red'),
    kpiCard('Critical SKUs', fmt(d.criticalCount), 'WTS < 2 weeks', 'red'),
    kpiCard('Dead Stock SKUs', fmt(d.deadStockCount), 'No sales 8 wks', 'red'),
    kpiCard('Black Inv Value', '₱' + fmtM(d.blackInventoryValue || 0), fmt(d.blackInventoryCount || 0) + ' SKUs, stagnant', 'red'),
    kpiCard('P8 Wks No Sales Val', '₱' + fmtM(d.deadStockValue || 0), fmt(d.deadStockCount || 0) + ' SKUs', 'red'),
    negativeSkuCombinedCard(d),
  ].join('');
}
// Combined KPI card — Negative SKU + Negative Promo SKU, qty & amount for both in a single card
function negativeSkuCombinedCard(d) {
  const nCount = Number(d.negativeSkuCount || 0);
  const nQty = Number(d.negativeSkuQty || 0);
  const nVal = Number(d.negativeSkuValue || 0);
  const pCount = Number(d.negativePromoCount || 0);
  const pQty = Number(d.negativePromoQty || 0);
  const pVal = Number(d.negativePromoValue || 0);
  return '<div class="kpi-card red" style="grid-column:span 2;">' +
    '<div class="kpi-label">Negative SKU (Data Errors)</div>' +
    '<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:4px;">' +
      '<div>' +
        '<div style="font-size:11px;color:var(--text2);text-transform:uppercase;letter-spacing:0.5px;">Regular</div>' +
        '<div style="font-size:20px;font-weight:700;color:var(--red-light);">' + fmt(nCount) + '</div>' +
        '<div style="font-size:11px;color:var(--text2);">Qty: <span style="color:var(--text1);">' + fmt(nQty) + '</span></div>' +
        '<div style="font-size:11px;color:var(--text2);">Amt: <span style="color:var(--text1);">₱' + fmtM(nVal) + '</span></div>' +
      '</div>' +
      '<div>' +
        '<div style="font-size:11px;color:var(--text2);text-transform:uppercase;letter-spacing:0.5px;">Promo</div>' +
        '<div style="font-size:20px;font-weight:700;color:var(--yellow-light);">' + fmt(pCount) + '</div>' +
        '<div style="font-size:11px;color:var(--text2);">Qty: <span style="color:var(--text1);">' + fmt(pQty) + '</span></div>' +
        '<div style="font-size:11px;color:var(--text2);">Amt: <span style="color:var(--text1);">₱' + fmtM(pVal) + '</span></div>' +
      '</div>' +
    '</div>' +
  '</div>';
}

function kpiCard(label, value, sub, type) {
  return '<div class="kpi-card ' + type + '"><div class="kpi-label">' + label + '</div><div class="kpi-value">' + value + '</div><div class="kpi-sub">' + sub + '</div></div>';
}

// ─── CHARTS ───────────────────────────────────────────────────────────────────
async function loadCharts() {
  const [storesRes, suppliersRes, categoriesRes] = await Promise.all([
    fetch('/api/stores' + filterQuery()),
    fetch('/api/suppliers' + filterQuery()),
    fetch('/api/categories' + filterQuery())
  ]);
  const stores = await storesRes.json();
  const suppliers = await suppliersRes.json();
  const categories = await categoriesRes.json();
  if (!Array.isArray(stores) || !Array.isArray(suppliers)) return;

  // Register datalabels plugin globally (once)
  if (window.ChartDataLabels && !Chart._dlRegistered) {
    Chart.register(window.ChartDataLabels);
    Chart._dlRegistered = true;
  }

  // Destroy existing charts
  Object.values(charts).forEach(c => { try { c.destroy(); } catch(e){} });
  charts = {};

  // Top 10 Stores by Value
  const top10stores = stores.slice(0,10);
  charts.stores = new Chart(document.getElementById('chart-stores'), {
    type: 'bar',
    data: {
      labels: top10stores.map(s => s.storeNumber + '-' + s.storeName.substring(0,12)),
      datasets: [{ label: 'Inv Value', data: top10stores.map(s => s.totalValue), backgroundColor: '#2ea043', borderRadius: 4 }]
    },
    options: {
      responsive:true,
      plugins:{
        legend:{display:false},
        datalabels:{ anchor:'end', align:'top', color:'#e6edf3', font:{size:10,weight:'600'}, formatter: v => '₱'+fmtM(v) }
      },
      layout:{ padding:{top:20} },
      scales:{ y:{ ticks:{ color:'#8b949e', callback: v => '₱'+fmtM(v) }, grid:{color:'#30363d'} }, x:{ ticks:{color:'#8b949e',font:{size:9}}, grid:{display:false} } }
    }
  });

  // Top 10 Suppliers
  const top10sup = suppliers.slice(0,10);
  charts.suppliers = new Chart(document.getElementById('chart-suppliers'), {
    type: 'bar',
    data: {
      labels: top10sup.map(s => s.supplierName.substring(0,15)),
      datasets: [{ label: 'Inv Value', data: top10sup.map(s => s.totalValue), backgroundColor: '#1f6feb', borderRadius: 4 }]
    },
    options: {
      indexAxis:'y', responsive:true,
      plugins:{
        legend:{display:false},
        datalabels:{ anchor:'end', align:'right', color:'#e6edf3', font:{size:10,weight:'600'}, formatter: v => '₱'+fmtM(v) }
      },
      layout:{ padding:{right:50} },
      scales:{ x:{ ticks:{ color:'#8b949e', callback: v => '₱'+fmtM(v) }, grid:{color:'#30363d'} }, y:{ ticks:{color:'#8b949e',font:{size:9}}, grid:{display:false} } }
    }
  });

  // Inventory Value by Category
  const cats = Array.isArray(categories) ? categories : [];
  const catNames = cats.map(c => c.catName);
  const catColors = ['#2ea043','#1f6feb','#e3b341','#f85149','#8b949e','#c084fc','#38bdf8','#fb923c','#a3e635'];
  charts.categories = new Chart(document.getElementById('chart-categories'), {
    type: 'bar',
    data: {
      labels: catNames,
      datasets: [{ label: 'Inv Value', data: cats.map(c => c.totalValue), backgroundColor: catColors.slice(0, catNames.length), borderRadius: 4 }]
    },
    options: {
      responsive: true,
      plugins: {
        legend: { display: false },
        datalabels: { anchor:'end', align:'top', color:'#e6edf3', font:{size:10,weight:'600'}, formatter: v => '₱'+fmtM(v) }
      },
      layout: { padding: { top: 20 } },
      scales: { y: { ticks: { color:'#8b949e', callback: v => '₱'+fmtM(v) }, grid: { color:'#30363d' } }, x: { ticks: { color:'#8b949e', font:{size:9} }, grid: { display: false } } }
    }
  });

  // Risk Distribution
  const critTotal = stores.reduce((s,r) => s + r.criticalCount, 0);
  const ovTotal = stores.reduce((s,r) => s + r.overstockCount, 0);
  const deadTotal = stores.reduce((s,r) => s + r.deadCount, 0);
  const totalSKUs = stores.reduce((s,r) => s + r.totalSKUs, 0);
  const normal = Math.max(0, totalSKUs - critTotal - ovTotal - deadTotal);
  const grandTotal = normal + ovTotal + critTotal + deadTotal;
  charts.risk = new Chart(document.getElementById('chart-risk'), {
    type: 'doughnut',
    data: {
      labels: ['Normal', 'Overstock', 'Critical', 'Dead Stock'],
      datasets: [{ data: [normal, ovTotal, critTotal, deadTotal], backgroundColor: ['#2ea043','#e3b341','#f85149','#8b949e'], borderWidth: 0 }]
    },
    options: {
      responsive:true,
      plugins:{
        legend:{ position:'bottom', labels:{ color:'#8b949e', font:{size:10} } },
        datalabels:{
          color:'#fff', font:{size:11,weight:'700'},
          formatter: (v) => {
            if (!grandTotal) return '';
            const pct = (v / grandTotal) * 100;
            return pct < 3 ? '' : pct.toFixed(1) + '%';
          }
        }
      }
    }
  });
}

// ─── RISK MATRIX ──────────────────────────────────────────────────────────────
// Thresholds:
// Critical:  Low <5%, Med 5-10%, High >10%
// OOS:       Low <3%, Med 3-7%, High >7%
// Overstock: Low <10%, Med 10-20%, High >20%
// Dead:      Low <3%, Med 3-7%, High >7%
function riskPill(pct, type) {
  if (pct == null || isNaN(pct)) return '<span class="risk-pill risk-none">—</span>';
  let level = 'low';
  if (type === 'critical') {
    if (pct > 10) level = 'high';
    else if (pct >= 5) level = 'med';
  } else if (type === 'oos') {
    if (pct > 7) level = 'high';
    else if (pct >= 3) level = 'med';
  } else if (type === 'overstock') {
    if (pct > 20) level = 'high';
    else if (pct >= 10) level = 'med';
  } else if (type === 'dead') {
    if (pct > 7) level = 'high';
    else if (pct >= 3) level = 'med';
  }
  const icon = level === 'high' ? '🔴' : level === 'med' ? '🟡' : '🟢';
  return '<span class="risk-pill risk-' + level + '">' + icon + ' ' + pct.toFixed(1) + '%</span>';
}

// Days Cover pill: 🔴<7, 🟡7-14, 🟢15-60, 🟡61-90, 🔴>90
function daysCoverPill(days) {
  if (days == null || isNaN(days)) return '<span class="risk-pill risk-none">No Sales</span>';
  let level = 'low';
  if (days < 7) level = 'high';
  else if (days < 15) level = 'med';
  else if (days <= 60) level = 'low';
  else if (days <= 90) level = 'med';
  else level = 'high';
  const icon = level === 'high' ? '🔴' : level === 'med' ? '🟡' : '🟢';
  const display = days > 999 ? '999+' : days.toFixed(0);
  return '<span class="risk-pill risk-' + level + '">' + icon + ' ' + display + 'd</span>';
}

// Store Risk Matrix is scoped to the 3 core selling categories (Food 1 / Food 2 /
// Non Food). Natural "Non Food" spelling with a space is preserved — the backend
// matcher is case- and whitespace-tolerant, so "Non Food", "NON FOOD", "NONFOOD"
// and "Non-Food" all line up.
const RISK_MATRIX_CATEGORIES = 'Food 1,Food 2,Non Food';
let riskMatrixData = [];
async function loadRiskMatrix() {
  const sep = filterQuery().indexOf('?') === 0 ? '&' : '?';
  const r = await fetch('/api/stores' + filterQuery() + sep + 'categories=' + encodeURIComponent(RISK_MATRIX_CATEGORIES));
  const data = await r.json();
  if (!Array.isArray(data)) return;
  riskMatrixData = data;
  renderRiskMatrix(data);
}

function renderRiskMatrix(data) {
  const tbody = document.getElementById('risk-matrix-body');
  if (!tbody) return;
  if (data.length === 0) { tbody.innerHTML = '<tr><td colspan="10" class="empty">No data</td></tr>'; return; }
  tbody.innerHTML = data.map(s => {
    return '<tr>' +
      '<td class="mono" style="font-weight:600;">' + esc(s.storeNumber) + '</td>' +
      '<td>' + esc(s.storeName) + '</td>' +
      '<td><span class="badge badge-blue">' + esc(s.area) + '</span></td>' +
      '<td class="mono">' + fmt(s.totalSKUs) + '</td>' +
      '<td>' + daysCoverPill(s.daysCover) + '</td>' +
      '<td>' + riskPill(s.criticalPct, 'critical') + '</td>' +
      '<td>' + riskPill(s.oosPct, 'oos') + '</td>' +
      '<td>' + riskPill(s.overstockPct, 'overstock') + '</td>' +
      '<td>' + riskPill(s.deadPct, 'dead') + '</td>' +
      '<td class="mono" style="color:var(--red-light);font-weight:600;">₱' + fmtN(s.totalLostSales || 0) + '</td>' +
      '</tr>';
  }).join('');
}

let riskSortState = {};
function sortRiskTable(colIndex) {
  const keys = ['storeNumber','storeName','area','totalSKUs','daysCover','criticalPct','oosPct','overstockPct','deadPct','totalLostSales'];
  const key = keys[colIndex];
  const asc = riskSortState[colIndex] !== true;
  riskSortState[colIndex] = asc;
  // Mutate master array so exports pick up the on-screen order
  riskMatrixData.sort((a, b) => {
    const av = a[key], bv = b[key];
    if (av == null && bv == null) return 0;
    if (av == null) return asc ? 1 : -1;
    if (bv == null) return asc ? -1 : 1;
    if (typeof av === 'number' && typeof bv === 'number') return asc ? av - bv : bv - av;
    return asc ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
  });
  renderRiskMatrix(riskMatrixData);
}

function exportStoreRiskExcel() {
  let url = '/api/stores/export-risk-xlsx' + filterQuery();
  const hasQ = url.indexOf('?') >= 0;
  url += (hasQ ? '&' : '?') + 'categories=' + encodeURIComponent(RISK_MATRIX_CATEGORIES);
  const order = (riskMatrixData || []).map(s => s.storeNumber).filter(x => x != null).join(',');
  if (order) url += '&order=' + encodeURIComponent(order);
  const a = document.createElement('a');
  a.href = url; a.download = '';
  document.body.appendChild(a); a.click(); a.remove();
}

// ─── TOP 300 SKU STORE PERFORMANCE (Overview) ─────────────────────────────────
let top300PerfData = [];
async function loadTop300Performance() {
  const r = await fetch('/api/top300-store-metrics' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  top300PerfData = data;
  renderTop300Perf(data);
}

function renderTop300Perf(data) {
  const tbody = document.getElementById('top300-perf-body');
  if (!tbody) return;
  if (data.length === 0) { tbody.innerHTML = '<tr><td colspan="9" class="empty">No data</td></tr>'; return; }
  const totalStores = data.length;
  const topThird = Math.ceil(totalStores / 3);
  const bottomThird = totalStores - topThird;
  tbody.innerHTML = data.map((s, i) => {
    // Color the rank based on position: top third green, mid yellow, bottom third red
    let rankColor = '#3fb950';      // green (best)
    if (i >= topThird && i < bottomThird) rankColor = '#e3b341'; // yellow (middle)
    if (i >= bottomThird) rankColor = '#f85149';                  // red (worst)
    // Score pill color follows the same scheme
    const scoreColor = s.score < 5 ? '#3fb950' : s.score < 15 ? '#e3b341' : '#f85149';
    return '<tr>' +
      '<td class="mono" style="font-weight:700;color:' + rankColor + ';font-size:14px;">#' + s.rank + '</td>' +
      '<td class="mono" style="font-weight:600;">' + esc(s.storeNumber) + '</td>' +
      '<td>' + esc(s.storeName) + '</td>' +
      '<td><span class="badge badge-blue">' + esc(s.area) + '</span></td>' +
      '<td class="mono">' + fmt(s.total) + '</td>' +
      '<td class="mono"><span style="color:#f85149;font-weight:600;">' + s.oosPct.toFixed(1) + '%</span> <span style="color:var(--text2);font-size:10px;">(' + fmt(s.oos) + ')</span></td>' +
      '<td class="mono"><span style="color:#e3b341;font-weight:600;">' + s.criticalPct.toFixed(1) + '%</span> <span style="color:var(--text2);font-size:10px;">(' + fmt(s.critical) + ')</span></td>' +
      '<td class="mono"><span style="color:#3fb950;font-weight:600;">' + s.healthyPct.toFixed(1) + '%</span> <span style="color:var(--text2);font-size:10px;">(' + fmt(s.healthy) + ')</span></td>' +
      '<td class="mono"><span style="background:rgba(' + (scoreColor === '#3fb950' ? '63,185,80' : scoreColor === '#e3b341' ? '227,179,65' : '248,81,73') + ',0.15);color:' + scoreColor + ';padding:3px 10px;border-radius:4px;font-weight:700;">' + s.score.toFixed(2) + '</span></td>' +
      '</tr>';
  }).join('');
}

let top300PerfSortState = {};
function sortTop300Perf(colIndex) {
  const keys = ['rank','storeNumber','storeName','area','total','oosPct','criticalPct','healthyPct','score'];
  const key = keys[colIndex];
  const asc = top300PerfSortState[colIndex] !== true;
  top300PerfSortState[colIndex] = asc;
  const sorted = [...top300PerfData].sort((a, b) => {
    const av = a[key], bv = b[key];
    if (av == null && bv == null) return 0;
    if (av == null) return asc ? 1 : -1;
    if (bv == null) return asc ? -1 : 1;
    if (typeof av === 'number' && typeof bv === 'number') return asc ? av - bv : bv - av;
    return asc ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
  });
  renderTop300Perf(sorted);
}

// ─── TABLE LOADING ────────────────────────────────────────────────────────────
async function loadTabData() {
  if (activeTab === 'overview') { await loadCharts(); await loadRiskMatrix(); await loadTop300Performance(); await loadProblemInventory(); return; }
  if (activeTab === 'critical') await loadCritical();
  if (activeTab === 'overstock') await loadOverstock();
  if (activeTab === 'aging') await loadAging();
  if (activeTab === 'blackinv') await loadBlackInventory();
  if (activeTab === 'negsku') await loadNegativeSKUs();
  if (activeTab === 'deadstock') await loadDeadstock();
  if (activeTab === 'outofstock') await loadOutOfStock();
  if (activeTab === 'stores') await loadStores();
  if (activeTab === 'suppliers') await loadSuppliers();
  if (activeTab === 'skus') await loadSKUs(1);
  if (activeTab === 'top300') await loadTop300();
  if (activeTab === 'ricereview') await loadRiceReview();
  if (activeTab === 'focusbrand') await loadFocusBrand(1);
  if (activeTab === 'agingblack') await loadAgingBlack();
  if (activeTab === 'sond') await loadSOND();
  if (activeTab === 'ham') await loadHam();
  if (activeTab === 'logs') await loadLogs();
}

// ─── SOND SEASONAL TAB ────────────────────────────────────────────────────────
const sondState = {
  months: [], areaSig: null, storeSig: null, d: null, sub: 'item', mode: 'monthly',
  sort: {
    item: { key: 'totalF', dir: 'desc' }, store: { key: 'totalF', dir: 'desc' },
    vendor: { key: 'totalF', dir: 'desc' }, category: { key: 'totalF', dir: 'desc' }
  }
};
const SOND_SKEW_COLORS = ['#3fb950', '#1f6feb', '#8b949e', '#6e7681', '#484f58'];

async function reloadSOND() {
  const btn = document.getElementById('sond-reload-btn');
  btn.disabled = true; btn.textContent = 'Reloading...';
  try { await fetch('/api/sond/reload' + tokenParam('?'), { method: 'POST' }); } catch (e) {}
  btn.disabled = false; btn.textContent = '↻ Reload Sheet';
  await loadSOND();
}

// While the SOND tab is open, pull fresh data every 45s so sheet edits appear on their
// own. Paused when the tab is hidden or the browser window is in the background.
let sondAutoTimer = null;
let sondLastInteract = Date.now();
['click', 'keydown', 'touchstart'].forEach(ev =>
  document.addEventListener(ev, () => { sondLastInteract = Date.now(); }, { passive: true }));
function startSondAutoRefresh() {
  if (sondAutoTimer) return;
  sondAutoTimer = setInterval(() => {
    // Stop polling once the tab is hidden or nobody has touched the page for 15 minutes.
    // A forgotten open tab would otherwise keep the Railway container awake all night.
    if (Date.now() - sondLastInteract > 15 * 60 * 1000) return;
    if (activeTab === 'sond' && !document.hidden) loadSOND();
  }, 45000);
}

async function loadSOND() {
  startSondAutoRefresh();
  const areaEl = document.getElementById('sond-area');
  const storeEl = document.getElementById('sond-store');   // still used below to rebuild its options
  const params = new URLSearchParams();
  if (areaEl && areaEl.value) params.set('area', areaEl.value);
  const sv = sondStoreValues();
  if (sv.length) params.set('store', sv.join(','));
  if (authToken) params.set('token', authToken);
  let d;
  try {
    const r = await fetch('/api/sond/summary?' + params.toString());
    d = await r.json();
  } catch (e) {
    document.getElementById('sond-store-body').innerHTML = '<tr><td colspan="9" class="empty">Could not reach server</td></tr>';
    return;
  }
  if (!d || !d.ready) {
    const msg = (d && d.error) ? d.error : 'SOND data not loaded';
    document.getElementById('sond-months').innerHTML = '';
    document.getElementById('sond-store-body').innerHTML = '<tr><td colspan="9" class="empty">' + esc(msg) + '</td></tr>';
    return;
  }
  sondState.months = d.months;
  document.getElementById('sond-count').textContent = fmt(d.rowCount) + ' rows';
  const when = d.lastRefresh ? new Date(d.lastRefresh).toLocaleTimeString() : '';
  const dg = d.diag || {};
  const gap = (dg.summedTotalForecast != null && dg.sheetTotalForecast != null)
    ? +(dg.summedTotalForecast - dg.sheetTotalForecast).toFixed(2) : null;
  let meta = 'tab: ' + d.tab + (dg.tabs ? ' (of ' + dg.tabs.length + ')' : '') +
    (when ? ' · sheet read ' + when : '') + ' · auto-refresh on';
  meta += ' · total forecast ' + fmtN(dg.sheetTotalForecast || 0) + ' (sheet col Z)';
  if (gap) meta += ' · months sum to ' + fmtN(dg.summedTotalForecast || 0) + ', differs on ' + fmt(dg.divergentRows || 0) + ' rows';
  if (dg.skippedRowsWithForecast) meta += ' · ' + fmt(dg.skippedRowsWithForecast) + ' rows skipped with forecast';
  if (dg.duplicateRows) meta += ' · ' + fmt(dg.duplicateRows) + ' duplicate rows (' + fmtN(dg.duplicateForecast) + ' cases)';
  const el = document.getElementById('sond-meta');
  el.textContent = meta;
  el.title = 'Tabs in sheet: ' + ((dg.tabs || []).join(', ')) +
    (dg.skippedSample && dg.skippedSample.length ? '\\nSkipped sample: ' + dg.skippedSample.map(s => 'line ' + s.line + ' (' + s.forecast + ')').join('; ') : '');
  if (dg.skippedRowsWithForecast) el.style.color = 'var(--red-light)';
  // Rebuild the filters whenever the sheet's areas/stores change (e.g. a new area was
  // added to the sheet), preserving the current selection. Populating only once meant
  // new areas never appeared until a full page reload.
  const areaSig = (d.areas || []).join('|');
  const storeSig = (d.storeList || []).map(s => s.code).join('|');
  if (areaEl && sondState.areaSig !== areaSig) {
    const keep = areaEl.value;
    areaEl.innerHTML = '<option value="">All Areas</option>' +
      d.areas.map(a => '<option value="' + esc(a) + '">' + esc(a) + '</option>').join('');
    if (keep && d.areas.indexOf(keep) >= 0) areaEl.value = keep;
    sondState.areaSig = areaSig;
  }
  if (storeEl && sondState.storeSig !== storeSig) {
    // Preserve every currently-selected store across list rebuilds (new stores on sheet,
    // area filter change, etc). The hidden <select> is still the source of truth.
    const keep = new Set(sondStoreValues());
    storeEl.innerHTML = d.storeList.map(s =>
      '<option value="' + esc(s.code) + '"' + (keep.has(s.code) ? ' selected' : '') + '>' + esc(s.name) + '</option>').join('');
    sondState.storeSig = storeSig;
    sondUpdateStoreBtn();
    // If the popover is open, refresh its visible rows so checkboxes match the new list
    const pop = document.getElementById('sond-store-pop');
    if (pop && pop.style.display === 'block') renderSondStorePop(document.getElementById('sond-store-pop-search').value || '');
  }
  sondState.d = d;
  renderSondMonths(d);
  renderSondActive();
}

function sondPctText(pct, band) {
  if (band === 'unplanned') return 'Unplanned';
  if (band === 'upcoming') return '—';
  if (pct == null) return '—';
  return fmtN(pct) + '%';
}
// Cases are fractional — show decimals only when they exist
function sondQty(v) {
  const n = +v || 0;
  return Math.abs(n - Math.round(n)) < 0.005 ? fmt(Math.round(n)) : fmtN(n);
}

function renderSondMonths(d) {
  const strip = document.getElementById('sond-months');
  const cards = d.months.map(m => {
    const stateLabel = m.state === 'closed' ? 'closed' : (m.state === 'current' ? 'in progress' : 'upcoming');
    return '<div class="sond-mcard' + (m.state === 'current' ? ' cur' : '') + '">' +
      '<div class="lab">' + m.short + ' · ' + stateLabel + '</div>' +
      '<div class="val b-' + m.band + '">' + sondPctText(m.pct, m.band) + '</div>' +
      '<div class="sub">' + sondQty(m.received) + ' / ' + sondQty(m.forecast) + '</div>' +
      (m.cumPct != null
        ? '<div class="sub" style="margin-top:2px;">cumulative <span class="b-' + m.cumBand + '" style="font-weight:700;">' + fmtN(m.cumPct) + '%</span></div>'
        : '') +
    '</div>';
  });
  cards.push('<div class="sond-mcard" style="border-color:var(--red-light);">' +
    '<div class="lab">Backlog owed</div>' +
    '<div class="val b-short">' + sondQty(d.backlogTotal || 0) + '</div>' +
    '<div class="sub">cases due but not received</div>' +
  '</div>');
  const t = d.total;
  cards.push('<div class="sond-mcard" style="border-color:var(--text2);">' +
    '<div class="lab">Season total</div>' +
    '<div class="val">' + (t.pct == null ? '—' : fmtN(t.pct) + '%') + '</div>' +
    '<div class="sub">' + sondQty(t.received) + ' / ' + sondQty(t.forecast) + '</div>' +
  '</div>');
  cards.push('<div class="sond-mcard" style="border-color:var(--red-light);">' +
    '<div class="lab">SKUs with nothing received</div>' +
    '<div class="val b-short">' + fmt(d.missedSkus) + '</div>' +
    '<div class="sub">forecast set, zero delivered</div>' +
  '</div>');
  cards.push('<div class="sond-mcard" style="border-color:#a371f7;">' +
    '<div class="lab">Unplanned deliveries</div>' +
    '<div class="val b-unplanned">' + fmt(d.unplannedSkus) + '</div>' +
    '<div class="sub">' + sondQty(d.unplannedCases) + ' cases, no forecast</div>' +
  '</div>');
  strip.innerHTML = cards.join('');
}

// Leading identity columns differ per view; the month matrix is identical for both.
const SOND_VIEWS = {
  item: {
    data: () => sondState.d.items,
    cols: [
      { k: 'sku', h: 'SKU' }, { k: 'desc', h: 'Description' }, { k: 'vendor', h: 'Vendor' },
      { k: 'category', h: 'Category' }, { k: 'skuStatus', h: 'SKU Status', badge: true },
      { k: 'sts', h: 'STS Tagging', badge: true }, { k: 'stores', h: 'Stores', num: true },
      { k: 'soh', h: 'System On Hand (CS)', num: true, soh: true }, { k: 'poCs', h: 'PO On Order (CS)', num: true, soh: true }, { k: 'trfCs', h: 'TRF On Order (CS)', num: true, soh: true }
    ],
    searchOn: ['sku', 'desc', 'vendor', 'category']
  },
  store: {
    data: () => sondState.d.stores,
    cols: [
      { k: 'area', h: 'Area', badge: true }, { k: 'storeCode', h: 'Store Code' },
      { k: 'storeName', h: 'Store' }, { k: 'skus', h: 'SKUs', num: true },
      { k: 'soh', h: 'System On Hand (CS)', num: true, soh: true }, { k: 'poCs', h: 'PO On Order (CS)', num: true, soh: true }, { k: 'trfCs', h: 'TRF On Order (CS)', num: true, soh: true }
    ],
    searchOn: ['area', 'storeCode', 'storeName']
  },
  vendor: {
    data: () => sondState.d.vendors,
    cols: [
      { k: 'vendor', h: 'Vendor' }, { k: 'skus', h: 'SKUs', num: true }, { k: 'stores', h: 'Stores', num: true },
      { k: 'soh', h: 'System On Hand (CS)', num: true, soh: true }, { k: 'poCs', h: 'PO On Order (CS)', num: true, soh: true }, { k: 'trfCs', h: 'TRF On Order (CS)', num: true, soh: true }
    ],
    searchOn: ['vendor']
  },
  category: {
    data: () => sondState.d.categories,
    cols: [
      { k: 'category', h: 'Category' }, { k: 'skus', h: 'SKUs', num: true }, { k: 'stores', h: 'Stores', num: true }
    ],
    searchOn: ['category']
  }
};

function showSondSub(which) {
  sondState.sub = which;
  ['item', 'store', 'vendor', 'category', 'analysis'].forEach(k => {
    const pane = document.getElementById('sond-sub-' + k);
    const btn = document.getElementById('sond-sub-btn-' + k);
    if (pane) pane.style.display = (k === which) ? '' : 'none';
    if (btn) btn.classList.toggle('active', k === which);
  });
  renderSondActive();
}

function sondGet(o, path) { return path.split('.').reduce((x, p) => (x == null ? x : x[p]), o); }

function setSondMode(mode) {
  sondState.mode = mode;
  const mEl = document.getElementById('sond-mode-monthly');
  const cEl = document.getElementById('sond-mode-cumulative');
  if (mEl) mEl.classList.toggle('active', mode === 'monthly');
  if (cEl) cEl.classList.toggle('active', mode === 'cumulative');
  const note = document.getElementById('sond-mode-note');
  if (note) note.innerHTML = mode === 'cumulative'
    ? 'Running totals: each month shows forecast and received <b>added up from August</b>, so a delivery that slipped into the next month still counts. Months not yet due are excluded.'
    : 'Forecast and received cases by delivery month. Scroll sideways for all months. Click any header to sort.';
  // A sort key from the other mode no longer exists — fall back to the season total
  const st = sondState.sort[sondState.sub];
  if (st && st.key.indexOf('m.') === 0) { st.key = 'totalF'; st.dir = 'desc'; }
  renderSondActive();
}

function sondSort(view, key) {
  const st = sondState.sort[view];
  if (st.key === key) st.dir = st.dir === 'asc' ? 'desc' : 'asc';
  else { st.key = key; st.dir = (key.indexOf('.') < 0 && typeof sondGet(SOND_VIEWS[view].data()[0] || {}, key) === 'string') ? 'asc' : 'desc'; }
  renderSondActive();
}

function renderSondActive() {
  if (sondState.sub === 'analysis') { loadSondAnalysis(); return; }
  if (!sondState.d) return;
  renderSondMatrix(sondState.sub);
}

// ─── SOND Analysis: store groups, expandable to SKU detail ───────────────────
const sondAn = { data: null, sig: null, sort: { key: 'valuation', dir: 'desc' }, open: {}, skus: {}, loading: {}, detSort: {} };

// A key that changes whenever the top-bar filters change, so the analysis cache can
// invalidate itself instead of silently showing stale rows for the old filter.
// Multi-select store picker — custom checklist popover with a hidden native <select>
// kept in sync, so the existing sondStoreValues / cache signature / query-string path
// does not need to know about the UI change.
function sondStoreValues() {
  const s = document.getElementById('sond-store');
  if (!s) return [];
  return Array.from(s.selectedOptions || []).map(o => o.value).filter(Boolean);
}
function sondStoreList() {
  // Prefer the summary's storeList; fall back to the hidden <select>'s options so the
  // popover still works when it opens before loadSOND has finished (e.g. clicking the
  // button right after switching to SOND, or when only the Analysis sub-tab has loaded).
  const fromSummary = (sondState.d && sondState.d.storeList) || [];
  if (fromSummary.length) return fromSummary;
  const sel = document.getElementById('sond-store');
  if (!sel) return [];
  const opts = Array.from(sel.options).filter(o => o.value);
  if (opts.length) return opts.map(o => ({ code: o.value, name: o.textContent || o.value }));
  // Last resort: pull it from the Analysis summary (served by /api/sond/analysis)
  if (sondAn && sondAn.data && sondAn.data.stores) {
    return sondAn.data.stores.map(s => ({ code: s.storeCode, name: s.storeName || s.storeCode }));
  }
  return [];
}
function sondUpdateStoreBtn() {
  const btn = document.getElementById('sond-store-btn');
  if (!btn) return;
  const sel = sondStoreValues();
  if (!sel.length) { btn.textContent = 'All Stores'; return; }
  if (sel.length === 1) {
    const hit = sondStoreList().find(x => x.code === sel[0]);
    btn.textContent = hit ? hit.name : sel[0];
    return;
  }
  btn.textContent = sel.length + ' stores selected';
}
function renderSondStorePop(q) {
  const list = document.getElementById('sond-store-pop-list');
  if (!list) return;
  const sel = new Set(sondStoreValues());
  const needle = (q || '').trim().toLowerCase();
  const rows = sondStoreList().filter(s => !needle ||
    (s.name + ' ' + s.code).toLowerCase().includes(needle));
  list.innerHTML = rows.map(s =>
    '<label style="display:flex;align-items:center;gap:8px;padding:6px 12px;cursor:pointer;font-size:12px;color:#e6edf3;background:' +
      (sel.has(s.code) ? '#1f2a44' : 'transparent') + ';" ' +
      'onmouseover="this.style.background=\\'#1c232d\\'" ' +
      'onmouseout="this.style.background=this.querySelector(\\'input\\').checked?\\'#1f2a44\\':\\'transparent\\'">' +
      '<input type="checkbox" value="' + esc(s.code) + '" ' + (sel.has(s.code) ? 'checked' : '') +
        ' onchange="onSondStoreCheck(this)"/>' +
      '<span style="color:#8b949e;width:42px;font-family:monospace;">' + esc(s.code) + '</span>' +
      '<span>' + esc(s.name) + '</span>' +
    '</label>').join('') || '<div style="padding:12px;color:#8b949e;font-size:11px;background:#111418;">No matches</div>';
}
async function toggleSondStorePop(ev) {
  if (ev) ev.stopPropagation();
  const pop = document.getElementById('sond-store-pop');
  if (!pop) return;
  if (pop.style.display === 'none') {
    // If the summary hasn't loaded yet, open the popover and kick off the fetch so the
    // list appears as soon as it's ready — rather than greeting the user with "No matches".
    if (!sondStoreList().length) {
      pop.style.display = 'block';
      renderSondStorePop('');   // shows "Loading..." via the empty-state override below
      const list = document.getElementById('sond-store-pop-list');
      if (list) list.innerHTML = '<div style="padding:10px;color:var(--text2);font-size:11px;">Loading stores...</div>';
      try { await loadSOND(); } catch (e) {}
      renderSondStorePop('');
      document.addEventListener('click', closeSondStorePopOnOutside, true);
      return;
    }
    renderSondStorePop('');
    pop.style.display = 'block';
    setTimeout(() => {
      const s = document.getElementById('sond-store-pop-search');
      if (s) s.focus();
      // Click-away listener, registered once per opening so we don't leak
      document.addEventListener('click', closeSondStorePopOnOutside, true);
    }, 0);
  } else {
    closeSondStorePop();
  }
}
function closeSondStorePop() {
  const pop = document.getElementById('sond-store-pop');
  if (pop) pop.style.display = 'none';
  document.removeEventListener('click', closeSondStorePopOnOutside, true);
}
function closeSondStorePopOnOutside(ev) {
  const ms = document.getElementById('sond-store-ms');
  if (ms && !ms.contains(ev.target)) closeSondStorePop();
}
function filterSondStorePop(q) { renderSondStorePop(q); }
function onSondStoreCheck(cb) {
  const sel = document.getElementById('sond-store');
  if (!sel) return;
  const opt = Array.from(sel.options).find(o => o.value === cb.value);
  if (opt) opt.selected = cb.checked;
  sondUpdateStoreBtn();
  loadSOND();
}
function sondClearStores() {
  const sel = document.getElementById('sond-store');
  if (!sel) return;
  Array.from(sel.options).forEach(o => { o.selected = false; });
  sondUpdateStoreBtn();
  closeSondStorePop();
  loadSOND();
}
function sondAnCurrentSig() {
  const a = document.getElementById('sond-area');
  return (a && a.value || '') + '|' + sondStoreValues().sort().join(',');
}

// Each expanded store keeps its own SKU sort, so sorting one does not disturb another.
function sortSondAnDet(code, key) {
  const cur = sondAn.detSort[code] || { key: 'invValue', dir: 'desc' };
  if (cur.key === key) cur.dir = cur.dir === 'asc' ? 'desc' : 'asc';
  else { cur.key = key; cur.dir = (key === 'sku' || key === 'desc' || key === 'vendor' || key === 'status' || key === 'abc') ? 'asc' : 'desc'; }
  sondAn.detSort[code] = cur;
  renderSondAnalysis();
}

function sondAnQS(includeSort) {
  const p = new URLSearchParams();
  const a = document.getElementById('sond-area');
  if (a && a.value) p.set('area', a.value);
  const sv = sondStoreValues();
  if (sv.length) p.set('store', sv.join(','));
  if (authToken) p.set('token', authToken);
  // Export endpoints opt in to this so the downloaded file matches what is on screen
  if (includeSort && sondAn && sondAn.sort) {
    p.set('sortKey', sondAn.sort.key || 'valuation');
    p.set('sortDir', sondAn.sort.dir || 'desc');
  }
  return p;
}

async function loadSondAnalysis(force) {
  const sig = sondAnCurrentSig();
  // Invalidate every cached slice when the filter changes — store rollups, per-SKU
  // details, and expanded rows were all built against the previous Area/Store.
  if (sondAn.sig !== sig) {
    sondAn.data = null; sondAn.skus = {}; sondAn.loading = {}; sondAn.open = {};
    sondAn.sig = sig;
  }
  if (sondAn.data && !force) { renderSondAnalysis(); return; }
  try {
    const r = await fetch('/api/sond/analysis?' + sondAnQS().toString());
    const d = await r.json();
    if (!d || !d.ready) {
      document.getElementById('sond-an-body').innerHTML =
        '<tr><td colspan="14" class="empty">' + esc((d && d.error) || 'Not ready') + '</td></tr>';
      return;
    }
    sondAn.data = d;
  } catch (e) {
    document.getElementById('sond-an-body').innerHTML = '<tr><td colspan="14" class="empty">Could not reach server</td></tr>';
    return;
  }
  renderSondAnalysis();
}

function exportSondAnalysisExcel() {
  const a = document.createElement('a');
  a.href = '/api/sond/analysis/export-xlsx?' + sondAnQS(true).toString();
  a.download = '';
  document.body.appendChild(a); a.click(); a.remove();
}

// PNG export — summary table only, in the same column shape as the Excel sheet.
// Uses the data already loaded in sondAn, so no server round-trip is needed.
async function exportSondAnalysisPNG() {
  const btn = document.getElementById('sond-an-png-btn');
  const orig = btn ? btn.textContent : null;
  if (btn) { btn.textContent = '⏳ Capturing...'; btn.disabled = true; }
  try {
    await loadHtml2Canvas();
    const d = sondAn.data;
    if (!d) throw new Error('Open the SOND Analysis tab first');
    // Apply the current search and sort so the PNG matches what's on screen
    const qEl = document.getElementById('sond-an-search');
    const q = (qEl && qEl.value || '').trim().toLowerCase();
    let rows = (d.stores || []).slice();
    if (q) rows = rows.filter(r => (r.storeName + ' ' + r.storeCode + ' ' + r.area).toLowerCase().includes(q));
    const st = sondAn.sort;
    const dir = st.dir === 'asc' ? 1 : -1;
    rows.sort((a, b) => {
      const av = a[st.key], bv = b[st.key];
      if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
      return String(av || '').localeCompare(String(bv || '')) * dir;
    });
    // Build a self-contained capture node off-screen, so the export looks identical
    // every time regardless of the surrounding layout, dark mode or open popovers.
    const DG = '#1b5e20', G = '#107a3f', T = '#1b7f78';
    const fmt = (n) => n == null ? '—' : Number(n).toLocaleString('en-US');
    const fmtQ = (n) => n == null ? '—' : (Math.abs(n - Math.round(n)) < 0.005 ? Math.round(n).toLocaleString('en-US') : Number(n).toFixed(2));
    const fmtP = (p) => p == null ? '—' : (Number(p).toFixed(1) + '%');
    const bandCss = (p) => p == null ? '' : (p > 120 ? 'background:#BBDEFB;color:#0D47A1' : p >= 100 ? 'background:#C8E6C9;color:#1B5E20' : p >= 90 ? 'background:#FFF3C4;color:#8D6E00' : 'background:#FFCDD2;color:#B71C1C');
    const sohCss = (p) => p == null ? 'color:#666' : (p >= 100 ? 'color:#1B5E20;font-weight:600' : 'color:#B71C1C;font-weight:600');
    const trh = 'color:#fff;background:' + DG + ';padding:8px 10px;font-weight:600;border:1px solid rgba(0,0,0,0.25);font-size:12px;';
    const th = 'color:#fff;background:' + G + ';padding:6px 10px;font-weight:600;border:1px solid rgba(0,0,0,0.2);font-size:11px;text-align:center;';
    const td = 'padding:6px 10px;border:1px solid #d0d7de;font-size:11px;color:#1f2328;background:#fff;';
    const tdN = td + 'text-align:right;font-family:ui-monospace,Consolas,monospace;';
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const areaEl = document.getElementById('sond-area');
    const scope = areaEl && areaEl.value ? 'Area: ' + areaEl.value : 'All areas';
    const t = d.totals || {};
    const totSohPct = t.seasonF > 0 ? (t.soh / t.seasonF * 100) : null;
    const headers = ['Area','Store Code','Store Name','No. of SKUs','System On Hand (CS)','Valuation','Season Forecast','Season Received','%','% On Hand vs Fcst','Incoming Order (CS)','Incoming Order Value','% of Total Val.'];
    const bodyRows = rows.map(r => '<tr>' +
      '<td style="' + td + '">' + esc(r.area || '') + '</td>' +
      '<td style="' + td + 'font-family:ui-monospace,Consolas,monospace;">' + esc(r.storeCode) + '</td>' +
      '<td style="' + td + '">' + esc(r.storeName || '') + '</td>' +
      '<td style="' + tdN + '">' + fmt(r.skus) + '</td>' +
      '<td style="' + tdN + '">' + fmtQ(r.soh) + '</td>' +
      '<td style="' + tdN + 'color:#1B5E20;font-weight:600;">₱' + fmt(r.valuation) + '</td>' +
      '<td style="' + tdN + '">' + fmt(r.seasonF) + '</td>' +
      '<td style="' + tdN + '">' + fmt(r.seasonR) + '</td>' +
      '<td style="' + tdN + bandCss(r.seasonPct) + ';font-weight:600;">' + fmtP(r.seasonPct) + '</td>' +
      '<td style="' + tdN + sohCss(r.sohPct) + ';">' + fmtP(r.sohPct) + '</td>' +
      '<td style="' + tdN + '">' + fmtQ(r.incomingCs) + '</td>' +
      '<td style="' + tdN + 'color:#1B5E20;font-weight:600;">₱' + fmt(r.incomingVal) + '</td>' +
      '<td style="' + tdN + 'font-weight:600;">' + (r.pctOfTotal == null ? '—' : Number(r.pctOfTotal).toFixed(2) + '%') + '</td>' +
    '</tr>').join('');
    const totRow = '<tr>' +
      '<td style="' + td + 'background:' + DG + ';color:#fff;font-weight:700;" colspan="3">TOTAL (' + rows.length + ' stores)</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmt(t.skus) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmtQ(t.soh) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">₱' + fmt(t.valuation) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmt(t.seasonF) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmt(t.seasonR) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmtP(t.seasonPct) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmtP(totSohPct) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + fmtQ(t.incomingCs) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">₱' + fmt(t.incomingVal) + '</td>' +
      '<td style="' + tdN + 'background:' + T + ';color:#fff;font-weight:700;">' + (t.pctOfTotal == null ? '—' : Number(t.pctOfTotal).toFixed(2) + '%') + '</td>' +
    '</tr>';
    const wrap = document.createElement('div');
    wrap.style.cssText = 'position:fixed;left:-20000px;top:0;background:#fff;padding:20px;font-family:system-ui,-apple-system,Segoe UI,sans-serif;';
    wrap.innerHTML =
      '<div style="' + trh + 'text-align:center;font-size:16px;margin-bottom:0;">CAMANAVA SOND Forecast Status (SOND Analysis)</div>' +
      '<div style="padding:8px 10px;background:#fff;color:#444;font-style:italic;font-size:11px;text-align:center;border:1px solid #d0d7de;border-top:none;">' +
        'As of ' + today + '  |  ' + esc(scope) + '  |  ' + fmt(t.stores) + ' stores  |  ' + fmt(t.skus) + ' SKUs  |  Valuation ₱' + fmt(t.valuation) +
      '</div>' +
      '<table style="border-collapse:collapse;margin-top:0;">' +
        '<thead><tr>' + headers.map(h => '<th style="' + th + '">' + esc(h) + '</th>').join('') + '</tr></thead>' +
        '<tbody>' + bodyRows + totRow + '</tbody>' +
      '</table>';
    document.body.appendChild(wrap);
    try {
      const canvas = await window.html2canvas(wrap, { backgroundColor: '#ffffff', scale: 2, useCORS: true, logging: false });
      canvas.toBlob(blob => {
        if (!blob) { alert('Could not build image'); return; }
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        const today2 = new Date().toISOString().split('T')[0];
        a.href = url;
        a.download = 'CAMANAVA_SOND_Analysis_' + today2 + '.png';
        document.body.appendChild(a); a.click(); a.remove();
        URL.revokeObjectURL(url);
      }, 'image/png');
    } finally {
      document.body.removeChild(wrap);
    }
  } catch (e) {
    alert('PNG export failed: ' + e.message);
  } finally {
    if (btn) { btn.textContent = orig || '📷 Export PNG'; btn.disabled = false; }
  }
}

function sortSondAn(key) {
  const st = sondAn.sort;
  if (st.key === key) st.dir = st.dir === 'asc' ? 'desc' : 'asc';
  else { st.key = key; st.dir = (key === 'area' || key === 'storeName' || key === 'storeCode') ? 'asc' : 'desc'; }
  renderSondAnalysis();
}

function sondExpandAll(open) {
  if (!open) {
    // Rebuild the map rather than mutating it, and clear any in-flight loads so a
    // late-arriving fetch cannot re-render an expanded row after the collapse.
    sondAn.open = {};
    sondAn.loading = {};
    const body = document.getElementById('sond-an-body');
    if (body) body.innerHTML = '';
    renderSondAnalysis();
    return;
  }
  if (!sondAn.data) return;
  (sondAn.data.stores || []).forEach(s => { sondAn.open[s.storeCode] = true; });
  renderSondAnalysis();
  // Fetch any store whose SKUs are not cached yet
  (sondAn.data.stores || []).forEach(s => {
    if (!sondAn.skus[s.storeCode] && !sondAn.loading[s.storeCode]) loadSondStoreSkus(s.storeCode);
  });
}

async function loadSondStoreSkus(code) {
  if (sondAn.skus[code] || sondAn.loading[code]) return;
  sondAn.loading[code] = true;
  try {
    const p = sondAnQS(); p.set('store', code);
    const r = await fetch('/api/sond/analysis/skus?' + p.toString());
    const d = await r.json();
    sondAn.skus[code] = (d && d.rows) || [];
  } catch (e) { sondAn.skus[code] = []; }
  sondAn.loading[code] = false;
  if (sondAn.open[code]) renderSondAnalysis();
}

function toggleSondStore(code) {
  if (sondAn.open[code]) { delete sondAn.open[code]; renderSondAnalysis(); return; }
  sondAn.open[code] = true;
  renderSondAnalysis();
  loadSondStoreSkus(code);
}

function renderSondAnalysis() {
  const head = document.getElementById('sond-an-head');
  const body = document.getElementById('sond-an-body');
  if (!head || !body || !sondAn.data) return;
  const st = sondAn.sort;
  const ind = (k) => st.key === k ? '<span class="sond-sortind">' + (st.dir === 'asc' ? '\\u25B2' : '\\u25BC') + '</span>' : '';
  const cols = [
    ['', '', false], ['area', 'Area', false], ['storeCode', 'Store Code', false], ['storeName', 'Store Name', false],
    ['skus', 'No. of SKUs', true], ['soh', 'System On Hand (CS)', true], ['valuation', 'Valuation', true],
    ['seasonF', 'Season Forecast', true], ['seasonR', 'Season Received', true], ['seasonPct', '%', true],
    ['sohPct', '% On Hand vs Fcst', true],
    ['incomingCs', 'Incoming Order (CS)', true],
    ['incomingVal', 'Incoming Order Value', true],
    ['pctOfTotal', '% of Total Val.', true]
  ];
  head.innerHTML = '<tr>' + cols.map(([k, h, num]) =>
    '<th' + (num ? ' class="num"' : '') + (k ? ' data-k="' + k + '"' : '') + ' style="' + (k ? 'cursor:pointer;' : 'width:28px;') + '">' +
    h + (k ? ind(k) : '') + '</th>').join('') + '</tr>';
  head.onclick = (ev) => { const th = ev.target.closest('th[data-k]'); if (th) sortSondAn(th.getAttribute('data-k')); };

  const q = (document.getElementById('sond-an-search').value || '').trim().toLowerCase();
  let rows = sondAn.data.stores.slice();
  if (q) rows = rows.filter(r => (r.storeName + ' ' + r.storeCode + ' ' + r.area).toLowerCase().includes(q));
  const dir = st.dir === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    const av = a[st.key], bv = b[st.key];
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
    return String(av || '').localeCompare(String(bv || '')) * dir;
  });
  renderSondAnCards(rows);
  if (!rows.length) { body.innerHTML = '<tr><td colspan="14" class="empty">No data found</td></tr>'; return; }

  let html = '';
  rows.forEach(r => {
    const isOpen = !!sondAn.open[r.storeCode];
    html += '<tr class="sond-an-grp" data-store="' + esc(r.storeCode) + '" style="cursor:pointer;background:var(--bg2);">' +
      '<td style="text-align:center;color:var(--blue);font-weight:700;">' + (isOpen ? '&#9660;' : '&#9654;') + '</td>' +
      '<td><span class="badge badge-blue">' + esc(r.area || '') + '</span></td>' +
      '<td class="mono">' + esc(r.storeCode) + '</td>' +
      '<td style="font-weight:600;">' + esc(r.storeName || r.storeCode) + '</td>' +
      '<td class="num mono">' + fmt(r.skus) + '</td>' +
      '<td class="num mono">' + sondQty(r.soh) + '</td>' +
      '<td class="num mono" style="color:var(--green-bright);font-weight:600;">\\u20b1' + fmtN(r.valuation) + '</td>' +
      '<td class="num mono">' + sondQty(r.seasonF) + '</td>' +
      '<td class="num mono">' + sondQty(r.seasonR) + '</td>' +
      '<td class="num mono b-' + (r.seasonBand || 'none') + '" style="font-weight:600;" title="Season received against forecast, in cases">' +
        (r.seasonPct == null ? '<span class="nofc">\\u2014</span>' : fmtN(r.seasonPct) + '%') + '</td>' +
      '<td class="num mono" style="font-weight:600;color:' + (r.sohPct == null ? 'var(--text2)' : (r.sohPct >= 100 ? 'var(--green-bright)' : 'var(--red-light)')) +
        ';" title="System on hand (cases) as a share of the whole season forecast">' +
        (r.sohPct == null ? '<span class="nofc">\\u2014</span>' : fmtN(r.sohPct) + '%') + '</td>' +
      '<td class="num mono" title="PO on order + TRF on order, in cases">' +
        (r.incomingCs > 0 ? sondQty(r.incomingCs) : '<span class="nofc">\\u2014</span>') + '</td>' +
      '<td class="num mono" style="color:var(--green-bright);font-weight:600;" title="Peso value of PO + TRF on order">' +
        (r.incomingVal > 0 ? '\\u20b1' + fmtN(r.incomingVal) : '<span class="nofc">\\u2014</span>') + '</td>' +
      '<td class="num mono" style="font-weight:600;" title="SOND valuation as a share of this store\\'s entire inventory value (\\u20b1' +
        fmtN(r.storeTotalVal || 0) + ')">' +
        (r.pctOfTotal == null ? '<span class="nofc">\\u2014</span>' : fmtN(r.pctOfTotal) + '%') + '</td>' +
    '</tr>';
    if (isOpen) {
      html += '<tr><td colspan="14" style="padding:0;background:var(--bg1);">' + sondAnDetail(r.storeCode) + '</td></tr>';
    }
  });
  body.innerHTML = html;
  body.querySelectorAll('tr.sond-an-grp').forEach(tr => {
    tr.onclick = () => toggleSondStore(tr.getAttribute('data-store'));
  });
  // Detail header clicks sort that store's SKUs; stop them reaching the group row
  body.querySelectorAll('th[data-det-k]').forEach(th => {
    th.onclick = (ev) => {
      ev.stopPropagation();
      sortSondAnDet(th.getAttribute('data-det-store'), th.getAttribute('data-det-k'));
    };
  });
}

// Region cards reflect whatever is currently in view (area/store filter + search),
// so the totals always match the rows underneath them.
function renderSondAnCards(rows) {
  const el = document.getElementById('sond-an-cards');
  if (!el) return;
  const skus = rows.reduce((a, r) => a + (r.skus || 0), 0);
  const val = rows.reduce((a, r) => a + (r.valuation || 0), 0);
  const storeTot = rows.reduce((a, r) => a + (r.storeTotalVal || 0), 0);
  const pct = storeTot > 0 ? (val / storeTot) * 100 : null;
  const soh = rows.reduce((a, r) => a + (r.soh || 0), 0);
  el.innerHTML =
    '<div class="sond-mcard"><div class="lab">Region total SKUs</div>' +
      '<div class="val">' + fmt(skus) + '</div>' +
      '<div class="sub">' + fmt(rows.length) + ' stores &middot; ' + sondQty(soh) + ' cases on hand</div></div>' +
    '<div class="sond-mcard" style="border-color:var(--green-bright);"><div class="lab">SOND valuation</div>' +
      '<div class="val" style="color:var(--green-bright);">\\u20b1' + fmtM(val) + '</div>' +
      '<div class="sub">\\u20b1' + fmtN(val) + '</div></div>' +
    '<div class="sond-mcard" style="border-color:var(--blue);"><div class="lab">% of Total Val.</div>' +
      '<div class="val" style="color:var(--blue);">' + (pct == null ? '\\u2014' : fmtN(pct) + '%') + '</div>' +
      '<div class="sub">of \\u20b1' + fmtM(storeTot) + ' total inventory</div></div>';
}

function sondAnDetail(code) {
  if (sondAn.loading[code] || !sondAn.skus[code]) return '<div style="padding:10px;color:var(--text2);font-size:11px;">Loading SKUs...</div>';
  const all = sondAn.skus[code];
  if (!all.length) return '<div style="padding:10px;color:var(--text2);font-size:11px;">No SKUs</div>';
  const h = [
    ['sku', 'SKU'], ['desc', 'Description'], ['vendor', 'Vendor'], ['abc', 'ABC'],
    ['onHand', 'On Hand'], ['qtyCases', 'Qty in Cases'], ['invValue', 'Inv Value'], ['daysCover', 'Days Cover'],
    ['p8ave', 'P8 Ave/Week'], ['status', 'Status'], ['poOrderGR', 'PO On Order'], ['trfOrderGR', 'Trf On Order'],
    ['seasonF', 'Season Fcst'], ['seasonR', 'Season Recd'], ['pct', '%'],
    ['sohPct', '% On Hand vs Fcst'], ['backlog', 'Backlog']
  ];
  const ds = sondAn.detSort[code] || { key: 'invValue', dir: 'desc' };
  const dir = ds.dir === 'asc' ? 1 : -1;
  const rows = all.slice().sort((x, y) => {
    const av = x[ds.key], bv = y[ds.key];
    const an = (av == null || av === ''), bn = (bv == null || bv === '');
    if (an && bn) return 0;
    if (an) return 1;            // unmatched SKUs sink, both directions
    if (bn) return -1;
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
    return String(av).localeCompare(String(bv)) * dir;
  });
  const dind = (k) => ds.key === k ? '<span class="sond-sortind">' + (ds.dir === 'asc' ? '\\u25B2' : '\\u25BC') + '</span>' : '';
  const dash = '<span style="color:var(--text2);">\\u2014</span>';
  return '<div class="table-wrap" style="max-height:340px;margin:0;">' +
    '<table style="font-size:11px;"><thead><tr>' +
    h.map(([k, label], i) => '<th class="' + (i >= 4 ? 'num' : '') + '" data-det-k="' + k +
      '" data-det-store="' + esc(code) + '" style="cursor:pointer;">' + label + dind(k) + '</th>').join('') +
    '</tr></thead><tbody>' +
    rows.map(r => '<tr>' +
      '<td class="mono">' + esc(r.sku) + '</td>' +
      '<td>' + esc(r.desc || '') + '</td>' +
      '<td style="color:var(--text2);">' + esc(r.vendor || '') + '</td>' +
      (r.abc ? abcCell(r.abc) : '<td>' + dash + '</td>') +
      '<td class="num mono">' + (r.onHand == null ? dash : fmt(r.onHand)) + '</td>' +
      '<td class="num mono">' + (r.qtyCases == null ? dash : fmtN(r.qtyCases)) + '</td>' +
      '<td class="num mono">' + (r.invValue == null ? dash : '\\u20b1' + fmtN(r.invValue)) + '</td>' +
      '<td class="num mono">' + (r.daysCover == null ? dash : fmt(r.daysCover)) + '</td>' +
      '<td class="num mono">' + (r.p8ave == null ? dash : fmtN(r.p8ave)) + '</td>' +
      '<td>' + (r.status ? esc(r.status) : dash) + '</td>' +
      '<td class="num mono">' + (r.poOrderGR == null ? dash : fmt(r.poOrderGR)) + '</td>' +
      '<td class="num mono">' + (r.trfOrderGR == null ? dash : fmt(r.trfOrderGR)) + '</td>' +
      '<td class="num mono">' + sondQty(r.seasonF) + '</td>' +
      '<td class="num mono">' + sondQty(r.seasonR) + '</td>' +
      '<td class="num mono">' + (r.pct == null ? dash : fmtN(r.pct) + '%') + '</td>' +
      '<td class="num mono" style="font-weight:600;color:' + (r.sohPct == null ? 'var(--text2)' : (r.sohPct >= 100 ? 'var(--green-bright)' : 'var(--red-light)')) + ';">' +
        (r.sohPct == null ? dash : fmtN(r.sohPct) + '%') + '</td>' +
      '<td class="num mono' + (r.backlog > 0 ? ' bkl-has' : '') + '">' + (r.backlog > 0 ? sondQty(r.backlog) : dash) + '</td>' +
    '</tr>').join('') +
    '</tbody></table></div>';
}

function renderSondMatrix(view) {
  const d = sondState.d;
  const cfg = SOND_VIEWS[view];
  const head = document.getElementById('sond-' + view + '-head');
  const body = document.getElementById('sond-' + view + '-body');
  if (!head || !body) return;
  const ms = d.months;
  const totalCols = cfg.cols.length + ms.length * 3 + 3 + 2;   // +2 = forecast vs on hand

  // ── header: group row, then three columns under each month.
  // Monthly mode shows that month alone; Cumulative shows the running total to date.
  const cum = sondState.mode === 'cumulative';
  const kF = cum ? 'cumF' : 'f', kR = cum ? 'cumR' : 'r', kP = cum ? 'cumPct' : 'pct';
  const hF = cum ? 'Cum Forecast' : 'Forecast', hR = cum ? 'Cum Received' : 'Received', hP = cum ? 'Cum %' : 'Received %';
  const st = sondState.sort[view];
  const ind = (k) => st.key === k ? '<span class="sond-sortind">' + (st.dir === 'asc' ? '\\u25B2' : '\\u25BC') + '</span>' : '';
  let g = '<tr class="grprow">';
  cfg.cols.forEach(c => { g += '<th rowspan="2" data-k="' + c.k + '">' + c.h + ind(c.k) + '</th>'; });
  ms.forEach(m => { g += '<th colspan="3" class="grp m-' + m.key + ' gstart">' + m.label + '</th>'; });
  g += '<th rowspan="2" class="num m-bkl gstart" data-k="backlog" title="Cases still owed across every month due so far (cumulative forecast minus cumulative received)">Backlog' + ind('backlog') + '</th>';
  g += '<th colspan="3" class="grp m-tot gstart">Grand Total</th>';
  g += '<th colspan="2" class="grp m-soh gstart">Forecast vs On Hand</th></tr>';
  let s2 = '<tr>';
  ms.forEach(m => {
    s2 += '<th class="num m-' + m.key + ' gstart" data-k="m.' + m.key + '.' + kF + '">' + hF + ind('m.' + m.key + '.' + kF) + '</th>';
    s2 += '<th class="num m-' + m.key + '" data-k="m.' + m.key + '.' + kR + '">' + hR + ind('m.' + m.key + '.' + kR) + '</th>';
    s2 += '<th class="num m-' + m.key + '" data-k="m.' + m.key + '.' + kP + '">' + hP + ind('m.' + m.key + '.' + kP) + '</th>';
  });
  s2 += '<th class="num m-tot gstart" data-k="totalF">Total Forecast' + ind('totalF') + '</th>';
  s2 += '<th class="num m-tot" data-k="totalR">Total Received' + ind('totalR') + '</th>';
  s2 += '<th class="num m-tot" data-k="pct">Received %' + ind('pct') + '</th>';
  s2 += '<th class="num m-soh gstart" data-k="sohVar" title="System on hand minus season forecast, in cases. Positive = more on hand than the season needs.">Variance (CS)' + ind('sohVar') + '</th>';
  s2 += '<th class="num m-soh" data-k="sohCover" title="System on hand as a percentage of the season forecast">On Hand %' + ind('sohCover') + '</th></tr>';
  head.innerHTML = g + s2;
  // Delegated sorting — avoids escaping quotes inside generated onclick attributes
  head.onclick = (ev) => {
    const th = ev.target.closest('th[data-k]');
    if (th) sondSort(view, th.getAttribute('data-k'));
  };

  // ── rows
  const q = (document.getElementById('sond-matrix-search').value || '').trim().toLowerCase();
  let rows = cfg.data().slice();
  if (q) rows = rows.filter(r => cfg.searchOn.some(f => String(r[f] || '').toLowerCase().includes(q)));
  const dir = st.dir === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    const av = sondGet(a, st.key), bv = sondGet(b, st.key);
    const an = (av == null), bn = (bv == null);
    if (an && bn) return 0;
    if (an) return 1;
    if (bn) return -1;
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
    return String(av).localeCompare(String(bv)) * dir;
  });
  if (!rows.length) { body.innerHTML = '<tr><td colspan="' + totalCols + '" class="empty">No data found</td></tr>'; return; }

  const pctCell = (c, m, extra) => {
    if (c.band === 'unplanned')
      return '<td class="num mono ' + extra + ' cell-unplanned b-unplanned" title="No forecast committed, but ' + sondQty(c.r) + ' cases were delivered">Unplanned</td>';
    if (c.f === 0) return '<td class="num ' + extra + '"><span class="nofc">No forecast</span></td>';
    return '<td class="num mono ' + extra + ' b-' + c.band + '" style="font-weight:600;">' + sondPctText(c.pct, c.band) + '</td>';
  };
  body.innerHTML = rows.map(r => {
    let h = '<tr>';
    cfg.cols.forEach(c => {
      const v = r[c.k];
      if (c.badge) h += '<td><span class="badge badge-blue">' + esc(String(v == null ? '' : v)) + '</span></td>';
      else if (c.soh) h += '<td class="num mono" title="On hand converted to cases (units divided by standard pack), joined on store and SKU">' +
        (sondState.d.sohReady ? sondQty(v || 0) : '<span class="nofc">—</span>') + '</td>';
      else if (c.num) h += '<td class="num mono">' + fmt(v || 0) + '</td>';
      else h += '<td>' + esc(String(v == null ? '' : v)) + '</td>';
    });
    ms.forEach(m => {
      const c = r.m[m.key];
      if (cum) {
        if (c.cumF == null) {
          h += '<td class="num m-' + m.key + ' gstart"><span class="nofc">—</span></td>' +
               '<td class="num m-' + m.key + '"><span class="nofc">—</span></td>' +
               '<td class="num m-' + m.key + '"><span class="nofc">not due yet</span></td>';
        } else {
          h += '<td class="num mono m-' + m.key + ' gstart">' + sondQty(c.cumF) + '</td>';
          h += '<td class="num mono m-' + m.key + '">' + sondQty(c.cumR) + '</td>';
          h += '<td class="num mono m-' + m.key + ' b-' + c.cumBand + '" style="font-weight:600;" title="Running total through ' + m.label + '">' +
               (c.cumPct == null ? '—' : fmtN(c.cumPct) + '%') + '</td>';
        }
      } else {
        h += '<td class="num mono m-' + m.key + ' gstart">' + sondQty(c.f) + '</td>';
        h += '<td class="num mono m-' + m.key + (c.band === 'unplanned' ? ' cell-unplanned b-unplanned' : '') + '">' + sondQty(c.r) + '</td>';
        h += pctCell(c, m, 'm-' + m.key);
      }
    });
    h += '<td class="num mono m-bkl gstart ' + (r.backlog > 0 ? 'bkl-has' : 'bkl-none') + '" title="' +
         (r.backlog > 0 ? sondQty(r.backlog) + ' cases still owed' : 'Nothing outstanding') + '">' +
         (r.backlog > 0 ? sondQty(r.backlog) : '—') + '</td>';
    h += '<td class="num mono m-tot gstart">' + sondQty(r.totalF) + '</td>';
    h += '<td class="num mono m-tot">' + sondQty(r.totalR) + '</td>';
    h += '<td class="num mono m-tot b-' + r.band + '" style="font-weight:600;">' + (r.totalF === 0 ? '<span class="nofc">No forecast</span>' : (r.pct == null ? '—' : fmtN(r.pct) + '%')) + '</td>';
    // Forecast vs on hand: short of the season = red, comfortably covered = green
    const vclr = r.sohVar < 0 ? 'var(--red-light)' : 'var(--green-bright)';
    h += '<td class="num mono m-soh gstart" style="color:' + vclr + ';">' +
         (r.sohVar > 0 ? '+' : '') + sondQty(r.sohVar) + '</td>';
    h += '<td class="num mono m-soh" style="font-weight:600;">' +
         (r.sohCover == null ? '<span class="nofc">—</span>' : fmtN(r.sohCover) + '%') + '</td>';
    return h + '</tr>';
  }).join('');
}

function exportSondExcel() {
  if (!sondState.d) return;
  const params = new URLSearchParams();
  params.set('view', sondState.sub);
  const areaEl = document.getElementById('sond-area');
  if (areaEl && areaEl.value) params.set('area', areaEl.value);
  const sv = sondStoreValues();
  if (sv.length) params.set('store', sv.join(','));
  if (authToken) params.set('token', authToken);
  const a = document.createElement('a');
  a.href = '/api/sond/export-xlsx?' + params.toString();
  a.download = '';
  document.body.appendChild(a); a.click(); a.remove();
}

// Stores the full unpaginated dataset for each table — used by sortTable to sort across all pages
const tableData = {};

async function loadCritical() {
  const r = await fetch('/api/critical' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.critical = data;
  document.getElementById('critical-count').textContent = fmt(data.length);
  renderTable('critical-body', data, renderCriticalRow, 'critical-pagination', 'critical', tablePages.critical);
}
async function loadOverstock() {
  const r = await fetch('/api/overstock' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.overstock = data;
  document.getElementById('overstock-count').textContent = fmt(data.length);
  setTotalsPill('overstock-totals', data);
  renderTable('overstock-body', data, renderOverstockRow, 'overstock-pagination', 'overstock', tablePages.overstock);
}
async function loadAging() {
  const r = await fetch('/api/aging' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.aging = data;
  document.getElementById('aging-count').textContent = fmt(data.length);
  setTotalsPill('aging-totals', data);
  renderTable('aging-body', data, renderAgingRow, 'aging-pagination', 'aging', tablePages.aging);
}
async function loadBlackInventory() {
  const r = await fetch('/api/blackinventory' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.blackinv = data;
  document.getElementById('blackinv-count').textContent = fmt(data.length);
  setTotalsPill('blackinv-totals', data);
  renderTable('blackinv-body', data, renderBlackInventoryRow, 'blackinv-pagination', 'blackinv', tablePages.blackinv);
}
async function loadNegativeSKUs() {
  // Fetch both regular and promo negatives in parallel
  const q = filterQuery();
  const [regRes, promoRes] = await Promise.all([
    fetch('/api/negativeskus' + q),
    fetch('/api/negativepromoskus' + q)
  ]);
  const data = await regRes.json();
  const promoData = await promoRes.json();
  if (!Array.isArray(data)) return;
  tableData.negsku = data;
  document.getElementById('negsku-count').textContent = fmt(data.length);
  setTotalsPill('negsku-totals', data);
  renderTable('negsku-body', data, renderNegativeSKURow, 'negsku-pagination', 'negsku', tablePages.negsku);
  buildNegSkuSummaries(data);
  // Now the Promo section
  if (Array.isArray(promoData)) {
    tableData.negpromo = promoData;
    document.getElementById('negpromo-count').textContent = fmt(promoData.length);
    setTotalsPill('negpromo-totals', promoData);
    renderTable('negpromo-body', promoData, renderNegativeSKURow, 'negpromo-pagination', 'negpromo', tablePages.negpromo);
    buildNegPromoSummaries(promoData);
  }
}
// Aggregates Negative Promo SKU data by store & category (mirrors buildNegSkuSummaries)
function buildNegPromoSummaries(data) {
  const byStore = {}, byCat = {};
  for (const r of data) {
    if (!byStore[r.storeName]) byStore[r.storeName] = { key: r.storeName, onHand: 0, value: 0, count: 0 };
    byStore[r.storeName].onHand += Number(r.onHand) || 0;
    byStore[r.storeName].value += Number(r.onHandValue) || 0;
    byStore[r.storeName].count++;
    const cat = r.catName || 'Uncategorized';
    if (!byCat[cat]) byCat[cat] = { key: cat, onHand: 0, value: 0, count: 0 };
    byCat[cat].onHand += Number(r.onHand) || 0;
    byCat[cat].value += Number(r.onHandValue) || 0;
    byCat[cat].count++;
  }
  const renderMini = (tbodyId, rows) => {
    const tbody = document.getElementById(tbodyId);
    if (!tbody) return;
    const sorted = [...rows].sort((a, b) => b.value - a.value);
    tbody.innerHTML = sorted.map(r =>
      '<tr>' +
        '<td>' + esc(r.key) + '</td>' +
        '<td class="num neg">' + fmt(r.onHand) + '</td>' +
        '<td class="num">₱' + fmtN(r.value) + '</td>' +
        '<td class="num">' + fmt(r.count) + '</td>' +
      '</tr>'
    ).join('');
  };
  renderMini('negpromo-summary-store', Object.values(byStore));
  renderMini('negpromo-summary-cat', Object.values(byCat));
}
async function exportNegativePromoSKUsExcel() {
  const btn = document.getElementById('negpromo-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    const params = new URLSearchParams(activeFilters);
    if (authToken) params.set('token', authToken);
    const url = '/api/export-negativepromoskus-xlsx?' + params.toString();
    const a = document.createElement('a');
    a.href = url; a.download = '';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  } catch (e) { alert('Export failed: ' + e.message); }
  finally { setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800); }
}

// Aggregates the Negative SKU data by store & category, renders both summary tables
let negSkuSummary = { store: [], category: [], sort: { store: { col:2, dir:'asc' }, category: { col:2, dir:'asc' } } };
function buildNegSkuSummaries(data) {
  const byStore = {}, byCat = {};
  for (const r of data) {
    if (!byStore[r.storeName]) byStore[r.storeName] = { key: r.storeName, onHand: 0, value: 0, count: 0 };
    byStore[r.storeName].onHand += Number(r.onHand) || 0;
    byStore[r.storeName].value += Number(r.onHandValue) || 0;
    byStore[r.storeName].count++;
    const cat = r.catName || 'Uncategorized';
    if (!byCat[cat]) byCat[cat] = { key: cat, onHand: 0, value: 0, count: 0 };
    byCat[cat].onHand += Number(r.onHand) || 0;
    byCat[cat].value += Number(r.onHandValue) || 0;
    byCat[cat].count++;
  }
  negSkuSummary.store = Object.values(byStore);
  negSkuSummary.category = Object.values(byCat);
  renderNegSkuSummary('store');
  renderNegSkuSummary('category');
}

function renderNegSkuSummary(which) {
  const tbodyId = which === 'store' ? 'negsku-summary-store' : 'negsku-summary-cat';
  const tbody = document.getElementById(tbodyId);
  if (!tbody) return;
  const rows = negSkuSummary[which] || [];
  // Apply current sort
  const sort = negSkuSummary.sort[which];
  const fields = ['key', 'onHand', 'value', 'count'];
  const f = fields[sort.col];
  const sorted = [...rows].sort((a, b) => {
    let av = a[f], bv = b[f];
    if (typeof av === 'number' && typeof bv === 'number') return sort.dir === 'asc' ? av - bv : bv - av;
    return sort.dir === 'asc' ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
  });
  let html = sorted.map(r =>
    '<tr>' +
      '<td>' + esc(r.key) + '</td>' +
      '<td class="num neg">' + fmt(r.onHand) + '</td>' +
      '<td class="num">₱' + fmtN(r.value) + '</td>' +
      '<td class="num">' + fmt(r.count) + '</td>' +
    '</tr>'
  ).join('');
  // Footer totals
  if (sorted.length > 0) {
    const tOnHand = sorted.reduce((s,r) => s + r.onHand, 0);
    const tValue = sorted.reduce((s,r) => s + r.value, 0);
    const tCount = sorted.reduce((s,r) => s + r.count, 0);
    html += '<tr style="font-weight:700;background:var(--bg3);border-top:2px solid var(--green-bright);">' +
      '<td>TOTAL</td>' +
      '<td class="num neg">' + fmt(tOnHand) + '</td>' +
      '<td class="num">₱' + fmtN(tValue) + '</td>' +
      '<td class="num">' + fmt(tCount) + '</td>' +
      '</tr>';
  } else {
    html = '<tr><td colspan="4" style="text-align:center;color:var(--text2);padding:12px;">No data</td></tr>';
  }
  tbody.innerHTML = html;
}

function sortSummary(which, colIdx) {
  const sort = negSkuSummary.sort[which];
  if (sort.col === colIdx) sort.dir = sort.dir === 'asc' ? 'desc' : 'asc';
  else { sort.col = colIdx; sort.dir = colIdx === 0 ? 'asc' : 'desc'; }
  renderNegSkuSummary(which);
}

async function loadTop300() {
  // Fetch items + per-store metrics in parallel — analytics endpoint already
  // exists and is cheap. Table renders all rows once (no pagination).
  const q = filterQuery();
  const [itemsRes, metricsRes] = await Promise.all([
    fetch('/api/top300skus' + q),
    fetch('/api/top300-store-metrics' + q)
  ]);
  const data = await itemsRes.json();
  const metrics = await metricsRes.json();
  if (!Array.isArray(data)) return;
  tableData.top300 = data;
  document.getElementById('top300-count').textContent = fmt(data.length);
  const tOnHand = data.reduce((s, x) => s + (Number(x.onHand) || 0), 0);
  const tIncomingPO = data.reduce((s, x) => s + (Number(x.incomingPO) || 0), 0);
  const totals = document.getElementById('top300-totals');
  if (totals) {
    totals.innerHTML = '<span class="tp-label">Total On Hand:</span> <span class="tp-value">' + fmt(tOnHand) +
                       '</span> &nbsp;|&nbsp; <span class="tp-label">Total Incoming PO:</span> <span class="tp-value">' + fmt(tIncomingPO) + '</span>';
  }
  // Populate the JPG-capture mini header (mirrors the on-screen header info so
  // the exported image is self-contained).
  const capCount = document.getElementById('top300-capture-count');
  if (capCount) capCount.textContent = fmt(data.length);
  const capTotals = document.getElementById('top300-capture-totals');
  if (capTotals) {
    capTotals.innerHTML =
      '<span style="color:var(--text2);">Total On Hand:</span> <span style="color:var(--text1);font-weight:600;">' + fmt(tOnHand) + '</span>' +
      ' &nbsp;|&nbsp; ' +
      '<span style="color:var(--text2);">Total Incoming PO:</span> <span style="color:var(--text1);font-weight:600;">' + fmt(tIncomingPO) + '</span>' +
      ' &nbsp;|&nbsp; ' +
      '<span style="color:var(--text2);">As of:</span> <span style="color:var(--text1);font-weight:600;">' + new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' }) + '</span>';
  }
  renderTop300Analytics(Array.isArray(metrics) ? metrics : [], data);
  renderTop300Body();
  buildTop300SirSummary(data);
}
// ── SOND HAM Inventory — mirrors Top 300 render, no rank column ─────────────
async function loadHam() {
  const q = filterQuery();
  const res = await fetch('/api/ham-skus' + q);
  const data = await res.json();
  if (!Array.isArray(data)) return;
  tableData.ham = data;
  document.getElementById('ham-count').textContent = fmt(data.length);
  const tOnHand = data.reduce((s, x) => s + (Number(x.onHand) || 0), 0);
  const tInvValue = data.reduce((s, x) => s + (Number(x.invValue) || 0), 0);
  const tIncomingPO = data.reduce((s, x) => s + (Number(x.incomingPO) || 0), 0);
  const totals = document.getElementById('ham-totals');
  if (totals) {
    totals.innerHTML = '<span class="tp-label">Total On Hand:</span> <span class="tp-value">' + fmt(tOnHand) +
      '</span> &nbsp;|&nbsp; <span class="tp-label">Total Inv Value:</span> <span class="tp-value">₱' + fmtN(tInvValue) +
      '</span> &nbsp;|&nbsp; <span class="tp-label">Total Incoming PO:</span> <span class="tp-value">' + fmt(tIncomingPO) + '</span>';
  }
  renderHamBody();
}
function renderHamBody() {
  const tbody = document.getElementById('ham-body');
  if (!tbody) return;
  const q = (tableSearch.ham || '').toLowerCase().trim();
  const cols = ['area','storeName','abc','sku','itemDescription','supplier','onHand','qtyCases','aveWklySales','invValue','salesInvRatio','salesInvZone','p8ave','daysCover','status','incomingPO','lostSalesPerWeek','ico','dateLastSold','dateLastReceived','lastTransferIn','lastTransferOut'];
  const data = tableData.ham || [];
  const view = q
    ? data.filter(r => cols.some(f => { const v = r[f]; return v != null && String(v).toLowerCase().includes(q); }))
    : data;
  document.getElementById('ham-count').textContent = fmt(view.length);
  tbody.innerHTML = view.length === 0
    ? '<tr><td colspan="22" class="empty">No data found</td></tr>'
    : view.map(renderHamRow).join('');
}
function renderHamRow(r) {
  const dc = r.daysCover != null ? r.daysCover.toFixed(0) + 'd' : '—';
  const p8 = r.p8ave != null ? fmtN(r.p8ave) : '—';
  const onHand = r.onHand != null ? fmt(r.onHand) : '—';
  const incPO = r.incomingPO != null ? fmt(r.incomingPO) : '—';
  const lostSales = r.lostSalesPerWeek != null ? '₱' + fmtN(r.lostSalesPerWeek) : '—';
  const statusClass = statusClassFor(r.status);
  const onHandStyle = (r.onHand !== null && r.onHand < 0) ? ' style="color:var(--red-light);font-weight:600;"' : '';
  const dcColor = r.daysCover != null && r.daysCover < 7 ? 'color:var(--red-light);' :
                  r.daysCover != null && r.daysCover > 90 ? 'color:var(--yellow-light);' : '';
  const qtyCases = r.qtyCases == null ? '—' : (r.qtyCases === 'Per Piece' ? '<span style="color:var(--text2);font-style:italic;">Per Piece</span>' : fmtN(r.qtyCases));
  return '<tr>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    '<td>' + esc(r.storeName) + '</td>' +
    abcCell(r.abc) +
    '<td class="mono">' + esc(r.sku) + '</td>' +
    '<td>' + esc(r.itemDescription) + '</td>' +
    '<td>' + esc(r.supplier) + '</td>' +
    '<td class="mono"' + onHandStyle + '>' + onHand + '</td>' +
    '<td class="mono">' + qtyCases + '</td>' +
    '<td class="mono">' + (r.aveWklySales != null ? '₱' + fmtN(r.aveWklySales) : '—') + '</td>' +
    '<td class="mono">' + (r.invValue != null ? '₱' + fmtN(r.invValue) : '—') + '</td>' +
    salesInvRatioCell(r) +
    zoneCell(r) +
    '<td class="mono">' + p8 + '</td>' +
    '<td class="mono" style="' + dcColor + '">' + dc + '</td>' +
    '<td><span class="' + statusClass + '">' + esc(r.status) + '</span></td>' +
    '<td class="mono">' + incPO + '</td>' +
    '<td class="mono">' + lostSales + '</td>' +
    '<td class="mono">' + esc(r.ico || '—') + '</td>' +
    '<td class="mono">' + esc(r.dateLastSold) + '</td>' +
    '<td class="mono">' + esc(r.dateLastReceived) + '</td>' +
    '<td class="mono">' + esc(r.lastTransferIn) + '</td>' +
    '<td class="mono">' + esc(r.lastTransferOut) + '</td>' +
    '</tr>';
}
function exportHamExcel() {
  // Backend endpoint streams a styled XLSX with three sheets: Items, Summary per Store,
  // Summary per Item. Pass the visible SKU order so the Items sheet mirrors the on-screen sort.
  const data = tableData.ham || [];
  const order = data.map(r => (r.storeName || '').split(' - ')[0].trim() + '|' + r.sku).join(',');
  const q = filterQuery();
  const sep = q.indexOf('?') === 0 ? '&' : '?';
  const url = '/api/ham/export-xlsx' + q + sep + 'order=' + encodeURIComponent(order);
  window.location.href = url;
}
// ── Sales/Inv Ratio summary per store (Top 300 SKUs only) ───────────────────
function buildTop300SirSummary(items) {
  const byStore = {};
  for (const r of items || []) {
    const key = r.storeName || '(Unknown)';
    if (!byStore[key]) byStore[key] = {
      area: r.area || '', storeName: key,
      onHand: 0, qtyCasesSum: 0, invValue: 0, aveWklySales: 0, p8ave: 0,
      poOnOrder: 0, trfOnOrder: 0, hasAnyStock: false
    };
    const g = byStore[key];
    g.onHand += Number(r.onHand) || 0;
    // Sum numeric qtyCases only (skip 'Per Piece' strings)
    if (typeof r.qtyCases === 'number') g.qtyCasesSum += r.qtyCases;
    g.invValue += Number(r.invValue) || 0;
    g.aveWklySales += Number(r.aveWklySales) || 0;
    g.p8ave += Number(r.p8ave) || 0;
    g.poOnOrder += Number(r.incomingPO) || 0;
    g.trfOnOrder += Number(r.trfOnOrder) || 0;
    if ((r.onHand || 0) > 0) g.hasAnyStock = true;
  }
  const zoneCode = (r) => {
    if (r == null) return '—';
    if (r <= 0) return 'Dead';
    if (r < 6) return 'Overstocked';
    if (r < 10) return 'Watch';
    if (r < 15.6) return 'Healthy';
    return 'Excellent';
  };
  const rows = Object.values(byStore).map(g => {
    const sir = g.invValue > 0 ? +((g.aveWklySales / g.invValue) * 100).toFixed(2) : null;
    const dc = g.aveWklySales > 0 ? Math.round((g.invValue * 7) / g.aveWklySales) : null;
    return {
      area: g.area,
      storeName: g.storeName,
      onHand: g.onHand,
      qtyCases: +g.qtyCasesSum.toFixed(2),
      invValue: g.invValue,
      aveWklySales: g.aveWklySales,
      salesInvRatio: sir,
      zone: zoneCode(sir),
      p8ave: g.p8ave,
      daysCover: dc,
      onOrderTotal: g.poOnOrder + g.trfOnOrder
    };
  }).sort((a, b) => (a.salesInvRatio == null ? -1 : (b.salesInvRatio == null ? 1 : a.salesInvRatio - b.salesInvRatio)));
  tableData.top300Sir = rows;
  const countEl = document.getElementById('top300-sir-count');
  if (countEl) countEl.textContent = fmt(rows.length);
  renderTop300SirBody();
}
function renderTop300SirRow(r) {
  const zi = zoneInfo(r.salesInvRatio, r.zone);
  const ratioCell = r.salesInvRatio == null ? '—'
    : '<span style="color:' + zi.color + ';font-weight:600;">' + fmtN(r.salesInvRatio) + '%</span>';
  const zoneBadge = '<span style="display:inline-block;padding:2px 8px;border-radius:10px;background:' + zi.bg + ';color:' + zi.color + ';font-size:11px;font-weight:700;white-space:nowrap;">' + esc(zi.label) + '</span>';
  const dc = r.daysCover != null ? r.daysCover + 'd' : '—';
  return '<tr>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    '<td>' + esc(r.storeName) + '</td>' +
    '<td class="mono">' + fmt(r.onHand) + '</td>' +
    '<td class="mono">' + fmtN(r.qtyCases) + '</td>' +
    '<td class="mono">₱' + fmtN(r.aveWklySales) + '</td>' +
    '<td class="mono" style="color:var(--green-bright);">₱' + fmtN(r.invValue) + '</td>' +
    '<td class="mono">' + ratioCell + '</td>' +
    '<td>' + zoneBadge + '</td>' +
    '<td class="mono">' + fmtN(r.p8ave) + '</td>' +
    '<td class="mono">' + dc + '</td>' +
    '<td class="mono">' + fmt(r.onOrderTotal) + '</td>' +
  '</tr>';
}
function renderTop300SirBody() {
  const tbody = document.getElementById('top300-sir-body');
  if (!tbody) return;
  const q = (tableSearch.top300Sir || '').toLowerCase().trim();
  const data = tableData.top300Sir || [];
  const view = q ? data.filter(r => (r.storeName || '').toLowerCase().includes(q) || (r.area || '').toLowerCase().includes(q)) : data;
  const countEl = document.getElementById('top300-sir-count');
  if (countEl) countEl.textContent = fmt(view.length);
  tbody.innerHTML = view.length === 0
    ? '<tr><td colspan="14" class="empty">No data</td></tr>'
    : view.map(renderTop300SirRow).join('');
}
// Render all rows at once (no pagination — internal scroll cap on table-wrap keeps it usable).
function renderTop300Body() {
  const tbody = document.getElementById('top300-body');
  if (!tbody) return;
  const q = (tableSearch.top300 || '').toLowerCase().trim();
  const cols = ['area','storeName','abc','rank','sku','itemDescription','supplier','onHand','qtyCases','aveWklySales','invValue','salesInvRatio','salesInvZone','p8ave','daysCover','status','incomingPO','lostSalesPerWeek','ico','dateLastSold','dateLastReceived','lastTransferIn','lastTransferOut'];
  const data = tableData.top300 || [];
  const view = q
    ? data.filter(r => cols.some(f => { const v = r[f]; return v != null && String(v).toLowerCase().includes(q); }))
    : data;
  document.getElementById('top300-count').textContent = fmt(view.length);
  const perSku = document.getElementById('top300-per-sku-count');
  if (perSku) perSku.textContent = fmt(view.length);
  tbody.innerHTML = view.length === 0
    ? '<tr><td colspan="23" class="empty">No data found</td></tr>'
    : view.map(renderTop300Row).join('');
}
function renderTop300Analytics(metrics, items) {
  // ── KPI STRIP: totals + OOS% + Critical% (global across all stores in scope)
  const total = metrics.reduce((s, m) => s + (m.total || 0), 0);
  const oos = metrics.reduce((s, m) => s + (m.oos || 0), 0);
  const critical = metrics.reduce((s, m) => s + (m.critical || 0), 0);
  const healthy = metrics.reduce((s, m) => s + (m.healthy || 0), 0);
  const overstock = metrics.reduce((s, m) => s + (m.overstock || 0), 0);
  const oosPct = total > 0 ? (oos / total * 100) : 0;
  const critPct = total > 0 ? (critical / total * 100) : 0;
  const healthyPct = total > 0 ? (healthy / total * 100) : 0;
  // Aggregate Sales/Inv Ratio across the whole Top 300 scope:
  //   (Σ Ave Weekly Sales) / (Σ Inv Value) × 100
  const rowsArr = Array.isArray(items) ? items : [];
  const totInvValue = rowsArr.reduce((s, x) => s + (Number(x.invValue) || 0), 0);
  const totWklySales = rowsArr.reduce((s, x) => s + (Number(x.aveWklySales) || 0), 0);
  const totSalesInvRatio = totInvValue > 0 ? (totWklySales / totInvValue * 100) : null;
  const grid = document.getElementById('top300-kpi-grid');
  if (grid) {
    grid.innerHTML = [
      kpiCard('Total Top 300 SKUs', fmt(total), 'store × SKU rows', 'blue'),
      kpiCard('Out of Stock', fmt(oos), oosPct.toFixed(1) + '% of Top 300', 'red'),
      kpiCard('Critical', fmt(critical), critPct.toFixed(1) + '% of Top 300', 'red'),
      kpiCard('Healthy', fmt(healthy), healthyPct.toFixed(1) + '% of Top 300', 'green'),
      kpiCard('Overstock', fmt(overstock), (total > 0 ? (overstock / total * 100).toFixed(1) : '0') + '% of Top 300', 'yellow'),
      kpiCard('Affected Stores', fmt(metrics.filter(m => (m.oos + m.critical) > 0).length), 'w/ OOS or Critical', 'yellow'),
      (function() {
        const zi = zoneInfo(totSalesInvRatio);
        const color = totSalesInvRatio == null ? 'blue'
          : totSalesInvRatio < 6 ? 'red'
          : totSalesInvRatio < 10 ? 'yellow'
          : 'green';
        return kpiCard('Total Sales/Inv Ratio',
          totSalesInvRatio != null ? totSalesInvRatio.toFixed(2) + '%' : '—',
          zi.label + ' • ₱' + fmtM(totWklySales) + ' / ₱' + fmtM(totInvValue) + ' /wk',
          color);
      })()
    ].join('');
  }
  // ── STACKED BAR PER STORE (sorted by OOS+Critical desc; show all stores in scope)
  const el = document.getElementById('top300-store-chart');
  if (!el) return;
  const sorted = [...metrics].sort((a, b) => ((b.oos + b.critical) - (a.oos + a.critical)) || (b.total - a.total));
  if (sorted.length === 0) { el.innerHTML = '<div class="empty" style="padding:24px;text-align:center;color:var(--text2);">No data</div>'; return; }
  const rows = sorted.map(m => {
    const t = m.total || 1;
    const oosW = (m.oos / t) * 100;
    const critW = (m.critical / t) * 100;
    const overW = (m.overstock / t) * 100;
    const deadW = (m.deadStock / t) * 100;
    const hlW = (m.healthy / t) * 100;
    const nfW = (m.notFound / t) * 100;
    // Data label helper — shows count when segment is wide enough to fit ~2 characters.
    // Uses text color that contrasts with each background.
    const lbl = (count, w, darkText) => {
      if (count <= 0 || w < 3) return '';
      const color = darkText ? '#1c1917' : '#fff';
      const shadow = darkText ? '' : 'text-shadow:0 0 2px rgba(0,0,0,0.6);';
      return '<span style="color:' + color + ';font-size:10px;font-weight:700;' + shadow + 'white-space:nowrap;">' + fmt(count) + '</span>';
    };
    // For OOS and Overstock we ALWAYS show the label even in very narrow segments
    // — the label is allowed to spill onto the neighboring bar so it's readable.
    // (Rendered above the neighboring segment via z-index.)
    const spillLbl = (count, darkText) => {
      if (count <= 0) return '';
      const color = darkText ? '#1c1917' : '#fff';
      const shadow = darkText ? '' : 'text-shadow:0 0 3px rgba(0,0,0,0.85), 0 0 2px rgba(0,0,0,0.85);';
      return '<span style="color:' + color + ';font-size:10px;font-weight:700;' + shadow + 'white-space:nowrap;position:relative;z-index:2;padding:0 2px;">' + fmt(count) + '</span>';
    };
    const oosLbl = spillLbl(m.oos, false);
    const critLbl = lbl(m.critical, critW, true);
    const overLbl = spillLbl(m.overstock, true);
    const deadLbl = lbl(m.deadStock, deadW, false);
    const hlLbl = lbl(m.healthy, hlW, false);
    const nfLbl = lbl(m.notFound, nfW, false);
    const seg = 'display:flex;align-items:center;justify-content:center;overflow:hidden;';
    // OOS + Overstock segments allow their label to spill onto adjacent segments.
    const segSpill = 'display:flex;align-items:center;justify-content:center;overflow:visible;position:relative;';
    const oosPctStr = ((m.oos / t) * 100).toFixed(1);
    const critPctStr = ((m.critical / t) * 100).toFixed(1);
    const storeLbl = m.storeNumber + ' - ' + (m.storeName || '');
    return '<div class="blitz-row">' +
      '<div class="blitz-store" title="' + esc(storeLbl) + '">' + esc(storeLbl) + '</div>' +
      '<div class="blitz-bar" style="overflow:visible;">' +
        '<div style="width:' + oosW.toFixed(2) + '%;background:#f85149;' + segSpill + '" title="OOS: ' + fmt(m.oos) + ' (' + oosPctStr + '%)">' + oosLbl + '</div>' +
        '<div style="width:' + critW.toFixed(2) + '%;background:#e3b341;' + seg + '" title="Critical: ' + fmt(m.critical) + ' (' + critPctStr + '%)">' + critLbl + '</div>' +
        '<div style="width:' + overW.toFixed(2) + '%;background:#d29922;' + segSpill + '" title="Overstock: ' + fmt(m.overstock) + '">' + overLbl + '</div>' +
        '<div style="width:' + deadW.toFixed(2) + '%;background:#8b949e;' + seg + '" title="Dead: ' + fmt(m.deadStock) + '">' + deadLbl + '</div>' +
        '<div style="width:' + hlW.toFixed(2) + '%;background:#3fb950;' + seg + '" title="Healthy: ' + fmt(m.healthy) + '">' + hlLbl + '</div>' +
        '<div style="width:' + nfW.toFixed(2) + '%;background:#6e7681;' + seg + '" title="Not Found: ' + fmt(m.notFound) + '">' + nfLbl + '</div>' +
      '</div>' +
      '<div class="blitz-stats">' +
        '<span class="oos">' + oosPctStr + '%</span> <span class="lbl">OOS</span>' +
        ' &nbsp; ' +
        '<span class="crit">' + critPctStr + '%</span> <span class="lbl">Crit</span>' +
      '</div>' +
    '</div>';
  }).join('');
  // Full-width in desktop, responsive stack on mobile (see .blitz-row CSS).
  el.innerHTML = '<div class="blitz-chart">' + rows + '</div>';
}

// ─── RICE STOCK REVIEW ────────────────────────────────────────────────────────
let riceData = null;
async function loadRiceReview() {
  const statusEl = document.getElementById('rice-status-filter');
  const status = statusEl ? statusEl.value : '';
  const q = filterQuery();
  const url = '/api/rice-review' + q + (q.includes('?') ? '&' : '?') + 'status=' + encodeURIComponent(status);
  const r = await fetch(url);
  const data = await r.json();
  if (data.error) { alert('Rice Review: ' + data.error); return; }
  riceData = data;
  renderRiceKPIs(data.kpis);
  renderRiceAlert(data.alert);
  renderRiceDataNote(data.dataAvailability);
  renderRiceStatusChart(data.statusBreakdown);
  renderRiceStoresChart(data.storesTop10);
  tableData.rice = data.items || [];
  document.getElementById('rice-count').textContent = fmt(tableData.rice.length);
  populateRiceStoreFilter(tableData.rice);
  renderRiceBody();
}
function populateRiceStoreFilter(rows) {
  const sel = document.getElementById('rice-details-store-filter');
  if (!sel) return;
  const current = sel.value;
  const stores = [...new Set((rows || []).map(r => r.store).filter(Boolean))].sort();
  sel.innerHTML = '<option value="">All Stores</option>' +
    stores.map(s => '<option value="' + esc(s) + '"' + (s === current ? ' selected' : '') + '>' + esc(s) + '</option>').join('');
}
// ─── PROBLEM INVENTORY BY STORE (Overview tab) ────────────────────────────────
let problemInvData = null;
async function loadProblemInventory() {
  const r = await fetch('/api/overview-store-issues' + filterQuery());
  const data = await r.json();
  if (data.error) return;
  problemInvData = data;
  renderProblemInvKPIs(data.totals);
  renderProblemChart('problem-blackinv-chart', data.stores, 'blackValue', '#f85149');
  renderProblemChart('problem-aging-chart', data.stores, 'agingValue', '#e3b341');
  renderProblemChart('problem-overstock-chart', data.stores, 'overstockValue', '#d29922');
  tableData.problemInv = data.stores || [];
  renderProblemInvBody();
}
function renderProblemInvKPIs(t) {
  const grid = document.getElementById('problem-inv-kpis');
  if (!grid || !t) return;
  grid.innerHTML = [
    kpiCard('Affected Stores', fmt(t.affectedStores), 'w/ any problem inv', 'blue'),
    kpiCard('Black Inv Value', '₱' + fmtM(t.blackValue), fmt(t.blackCount) + ' SKUs • ' + fmt(t.blackOnHand) + ' units', 'red'),
    kpiCard('Aging Value', '₱' + fmtM(t.agingValue), fmt(t.agingCount) + ' SKUs • ' + fmt(t.agingOnHand) + ' units', 'yellow'),
    kpiCard('Overstock Value', '₱' + fmtM(t.overstockValue), fmt(t.overstockCount) + ' SKUs • ' + fmt(t.overstockOnHand) + ' units', 'yellow'),
    kpiCard('Total Problem Value', '₱' + fmtM((t.blackValue || 0) + (t.agingValue || 0) + (t.overstockValue || 0)), 'inv at risk', 'red'),
    kpiCard('Total Problem On Hand', fmt((t.blackOnHand || 0) + (t.agingOnHand || 0) + (t.overstockOnHand || 0)), 'units', 'yellow')
  ].join('');
}
function renderProblemChart(elId, stores, field, color) {
  const el = document.getElementById(elId);
  if (!el) return;
  const filtered = (stores || []).filter(s => (s[field] || 0) > 0)
                                 .sort((a, b) => (b[field] || 0) - (a[field] || 0))
                                 .slice(0, 10);
  if (filtered.length === 0) { el.innerHTML = '<div class="empty" style="padding:40px;text-align:center;color:var(--text2);">No data</div>'; return; }
  const max = Math.max(...filtered.map(s => s[field] || 0));
  const rows = filtered.map(s => {
    const val = s[field] || 0;
    const w = max > 0 ? (val / max) * 100 : 0;
    const label = s.storeNumber + ' - ' + s.storeName;
    return '<div style="display:grid;grid-template-columns:160px 1fr 80px;gap:8px;align-items:center;padding:3px 0;font-size:11px;">' +
      '<div style="color:var(--text1);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="' + esc(label) + '">' + esc(label) + '</div>' +
      '<div style="height:16px;background:var(--hover-tint);border-radius:3px;overflow:hidden;">' +
        '<div style="width:' + w.toFixed(2) + '%;background:' + color + ';height:100%;"></div>' +
      '</div>' +
      '<div style="text-align:right;color:var(--text1);font-weight:600;">₱' + fmtM(val) + '</div>' +
    '</div>';
  }).join('');
  el.innerHTML = '<div style="padding:8px;">' + rows + '</div>';
}
function renderProblemInvRow(r) {
  const cell = (n) => '<td class="mono">' + fmt(n || 0) + '</td>';
  const money = (n, col) => '<td class="mono"' + (col ? ' style="color:' + col + ';font-weight:600;"' : '') + '>₱' + fmtN(n || 0) + '</td>';
  return '<tr>' +
    '<td class="mono" style="font-weight:600;">' + esc(r.storeNumber) + '</td>' +
    '<td>' + esc(r.storeName) + '</td>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    cell(r.blackCount) +
    cell(r.blackOnHand) +
    money(r.blackValue, '#f85149') +
    cell(r.agingCount) +
    cell(r.agingOnHand) +
    money(r.agingValue, '#e3b341') +
    cell(r.overstockCount) +
    cell(r.overstockOnHand) +
    money(r.overstockValue, '#d29922') +
    money(r.totalProblemValue, 'var(--red-light)') +
    '</tr>';
}
function renderProblemInvBody() {
  const tbody = document.getElementById('problem-inv-body');
  if (!tbody) return;
  const data = tableData.problemInv || [];
  tbody.innerHTML = data.length === 0
    ? '<tr><td colspan="13" class="empty">No problem inventory in this scope</td></tr>'
    : data.map(renderProblemInvRow).join('');
}
async function exportProblemInventory() {
  const btn = document.getElementById('problem-inv-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    const params = new URLSearchParams(activeFilters);
    if (authToken) params.set('token', authToken);
    const url = '/api/export/problem-inv?' + params.toString();
    const a = document.createElement('a');
    a.href = url; a.download = '';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  } catch (e) { alert('Export failed: ' + e.message); }
  finally { setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800); }
}

// ─── AGING & BLACK INVENTORY SUMMARY ─────────────────────────────────────────
let agingBlackAreaOverride = ''; // Tab-specific area override (empty = use top-level or all)
async function loadAgingBlack() {
  // Build request URL with area override honored (falls back to global filters)
  const baseParams = new URLSearchParams(activeFilters);
  if (agingBlackAreaOverride) baseParams.set('area', agingBlackAreaOverride);
  if (authToken) baseParams.set('token', authToken);
  const r = await fetch('/api/aging-black-summary?' + baseParams.toString());
  const data = await r.json();
  if (data.error) return;
  populateAgingBlackAreaFilter(data.byArea);
  renderAgingBlackKPIs(data.kpis);
  renderAgingBlackAreaChart(data.byArea);
  tableData.agingblackAging = data.agingItems || [];
  tableData.agingblackBlack = data.blackItems || [];
  document.getElementById('agingblack-aging-count').textContent = fmt(tableData.agingblackAging.length);
  document.getElementById('agingblack-black-count').textContent = fmt(tableData.agingblackBlack.length);
  renderAgingBlackBody('aging');
  renderAgingBlackBody('black');
}
function populateAgingBlackAreaFilter(byArea) {
  const sel = document.getElementById('agingblack-area-filter');
  if (!sel) return;
  const current = agingBlackAreaOverride;
  const areas = (byArea || []).map(a => a.area).filter(Boolean).sort();
  sel.innerHTML = '<option value="">All Areas (Total Region)</option>' +
    areas.map(a => '<option value="' + esc(a) + '"' + (a === current ? ' selected' : '') + '>' + esc(a) + '</option>').join('');
}
function onAgingBlackAreaChange(v) {
  agingBlackAreaOverride = v || '';
  loadAgingBlack();
}
function renderAgingBlackKPIs(k) {
  const grid = document.getElementById('agingblack-kpi-grid');
  if (!grid || !k) return;
  const problemColor = k.problemPct >= 15 ? 'red' : k.problemPct >= 8 ? 'yellow' : 'green';
  grid.innerHTML = [
    kpiCard('Total Valuation', '₱' + fmtM(k.totalValuation), fmt(k.totalOnHand) + ' units on hand', 'blue'),
    kpiCard('Total Aging Value', '₱' + fmtM(k.agingValue), fmt(k.agingCount) + ' SKUs', 'yellow'),
    kpiCard('Total Black Value', '₱' + fmtM(k.blackValue), fmt(k.blackCount) + ' SKUs', 'red'),
    kpiCard('Aging % of Valuation', k.agingPct.toFixed(2) + '%', 'of total inv value', k.agingPct >= 10 ? 'red' : k.agingPct >= 5 ? 'yellow' : 'green'),
    kpiCard('Black % of Valuation', k.blackPct.toFixed(2) + '%', 'of total inv value', k.blackPct >= 5 ? 'red' : k.blackPct >= 2 ? 'yellow' : 'green'),
    kpiCard('Aging + Black %', k.problemPct.toFixed(2) + '%', '₱' + fmtM(k.problemValue) + ' at risk', problemColor),
    kpiCard('Areas in Scope', fmt(k.areasScope), agingBlackAreaOverride ? 'filtered' : 'all areas', 'blue')
  ].join('');
}
function renderAgingBlackAreaChart(byArea) {
  const el = document.getElementById('agingblack-area-chart');
  if (!el) return;
  if (!byArea || byArea.length === 0) { el.innerHTML = '<div class="empty" style="padding:24px;text-align:center;color:var(--text2);">No data</div>'; return; }
  const maxTotal = Math.max(...byArea.map(a => (a.agingValue + a.blackValue)), 1);
  const rows = byArea.map(a => {
    const total = a.agingValue + a.blackValue;
    const w = (total / maxTotal) * 100;
    const agingW = total > 0 ? (a.agingValue / total) * w : 0;
    const blackW = total > 0 ? (a.blackValue / total) * w : 0;
    return '<div style="display:grid;grid-template-columns:160px 1fr 200px;gap:8px;align-items:center;padding:3px 0;font-size:11px;line-height:1.1;">' +
      '<div style="color:var(--text1);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="' + esc(a.area) + '">' + esc(a.area) + '</div>' +
      '<div style="height:16px;background:var(--hover-tint);border-radius:2px;display:flex;overflow:hidden;">' +
        '<div style="width:' + agingW.toFixed(2) + '%;background:#e3b341;" title="Aging: ₱' + fmtN(a.agingValue) + ' (' + a.agingPct.toFixed(1) + '%)"></div>' +
        '<div style="width:' + blackW.toFixed(2) + '%;background:#f85149;" title="Black: ₱' + fmtN(a.blackValue) + ' (' + a.blackPct.toFixed(1) + '%)"></div>' +
      '</div>' +
      '<div style="text-align:right;font-family:monospace;font-size:11px;">' +
        '<span style="color:#e3b341;font-weight:700;">₱' + fmtM(a.agingValue) + '</span> &nbsp; ' +
        '<span style="color:#f85149;font-weight:700;">₱' + fmtM(a.blackValue) + '</span>' +
      '</div>' +
    '</div>';
  }).join('');
  el.innerHTML = rows;
}
// Which table a row belongs to — needed so Action Plan buttons know which API to call.
// We stash the type on the row via _type when rendering.
function renderAgingBlackRow(r) {
  const qtyCases = r.qtyCases === 'Per Piece'
    ? '<span style="color:var(--text2);font-style:italic;">Per Piece</span>'
    : fmtN(r.qtyCases);
  const wts = r.weeksToSell != null ? r.weeksToSell.toFixed(1) : '—';
  const type = r._type || 'aging';
  const sn = esc(String(r.storeNumber || ''));
  const sku = esc(String(r.skuCode || ''));
  let planCell;
  if (r.actionPlan && r.actionPlan.trim()) {
    const preview = r.actionPlan.length > 80 ? r.actionPlan.substring(0, 80) + '…' : r.actionPlan;
    const meta = r.actionPlanUser ? ' — ' + esc(r.actionPlanUser) : '';
    planCell =
      '<div style="font-size:11px;color:var(--text1);line-height:1.3;">' + esc(preview) + '</div>' +
      '<div style="font-size:10px;color:var(--text2);margin-top:2px;">' +
        '<a href="#" onclick="openActionPlanModal(\\'' + type + '\\',\\'' + sn + '\\',\\'' + sku + '\\');return false;" style="color:var(--blue);">Edit</a> · ' +
        '<a href="#" onclick="deleteActionPlan(\\'' + type + '\\',\\'' + sn + '\\',\\'' + sku + '\\');return false;" style="color:var(--red-light);">Delete</a>' + meta +
      '</div>';
  } else {
    planCell = '<a href="#" onclick="openActionPlanModal(\\'' + type + '\\',\\'' + sn + '\\',\\'' + sku + '\\');return false;" style="color:var(--blue);font-size:11px;">+ Add Plan</a>';
  }
  return '<tr>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    '<td>' + esc(r.store) + '</td>' +
    '<td class="mono">' + esc(r.skuCode) + '</td>' +
    '<td>' + esc(r.skuDesc) + '</td>' +
    '<td>' + esc(r.supplier) + '</td>' +
    '<td class="mono">' + qtyCases + '</td>' +
    '<td class="mono" style="color:var(--green-bright);">₱' + fmtN(r.onHandValue) + '</td>' +
    '<td class="mono">' + wts + '</td>' +
    '<td class="mono">' + fmtN(r.p8ave) + '</td>' +
    '<td class="mono">' + (r.dateLastReceived ? esc(r.dateLastReceived) : '—') + '</td>' +
    '<td class="mono">' + (r.dateLastSold ? esc(r.dateLastSold) : '<span style="color:var(--text2);font-style:italic;">Never</span>') + '</td>' +
    '<td style="max-width:280px;">' + planCell + '</td>' +
    '</tr>';
}
function renderAgingBlackBody(which) {
  const tableKey = which === 'aging' ? 'agingblackAging' : 'agingblackBlack';
  const bodyId = which === 'aging' ? 'agingblack-aging-body' : 'agingblack-black-body';
  const tbody = document.getElementById(bodyId);
  if (!tbody) return;
  const q = (tableSearch[tableKey] || '').toLowerCase().trim();
  const cols = ['area','store','skuCode','skuDesc','supplier','qtyCases','onHandValue','weeksToSell','p8ave','dateLastReceived','dateLastSold','actionPlan'];
  const data = (tableData[tableKey] || []).map(r => ({ ...r, _type: which }));
  const view = q
    ? data.filter(r => cols.some(f => { const v = r[f]; return v != null && String(v).toLowerCase().includes(q); }))
    : data;
  const countEl = document.getElementById(which === 'aging' ? 'agingblack-aging-count' : 'agingblack-black-count');
  if (countEl) countEl.textContent = fmt(view.length);
  tbody.innerHTML = view.length === 0
    ? '<tr><td colspan="14" class="empty">No ' + (which === 'aging' ? 'aging' : 'black inventory') + ' items in this scope</td></tr>'
    : view.map(renderAgingBlackRow).join('');
}
// ── Action Plan modal + CRUD helpers ─────────────────────────────────────────
function openActionPlanModal(type, storeNumber, skuCode) {
  const tableKey = type === 'aging' ? 'agingblackAging' : 'agingblackBlack';
  const row = (tableData[tableKey] || []).find(r =>
    String(r.storeNumber) === String(storeNumber) && String(r.skuCode) === String(skuCode));
  if (!row) { alert('Row not found in current view'); return; }
  const overlay = document.getElementById('action-plan-modal');
  document.getElementById('ap-modal-title').textContent = (row.actionPlan ? 'Edit' : 'Add') + ' Action Plan — ' + (type === 'aging' ? 'Aging' : 'Black Inventory');
  document.getElementById('ap-modal-context').innerHTML =
    '<div style="font-size:12px;color:var(--text2);margin-bottom:8px;">' +
      '<div><strong style="color:var(--text1);">' + esc(row.store) + '</strong></div>' +
      '<div>SKU: <span class="mono">' + esc(row.skuCode) + '</span> — ' + esc(row.skuDesc) + '</div>' +
      '<div>Supplier: ' + esc(row.supplier) + '</div>' +
    '</div>';
  const ta = document.getElementById('ap-modal-textarea');
  ta.value = row.actionPlan || '';
  overlay.dataset.type = type;
  overlay.dataset.storeNumber = String(row.storeNumber);
  overlay.dataset.storeName = row.storeName || '';
  overlay.dataset.skuCode = String(row.skuCode);
  overlay.dataset.skuDesc = row.skuDesc || '';
  overlay.dataset.area = row.area || '';
  overlay.style.display = 'flex';
  setTimeout(() => ta.focus(), 50);
}
function closeActionPlanModal() {
  const el = document.getElementById('action-plan-modal');
  if (el) el.style.display = 'none';
}
async function saveActionPlan() {
  const overlay = document.getElementById('action-plan-modal');
  const plan = document.getElementById('ap-modal-textarea').value.trim();
  if (!plan) { alert('Action plan cannot be empty'); return; }
  const btn = document.getElementById('ap-modal-save');
  const orig = btn.innerHTML;
  btn.innerHTML = '⏳ Saving...'; btn.disabled = true;
  try {
    const type = overlay.dataset.type;
    const body = {
      token: authToken,
      storeNumber: overlay.dataset.storeNumber,
      storeName: overlay.dataset.storeName,
      skuCode: overlay.dataset.skuCode,
      skuDesc: overlay.dataset.skuDesc,
      area: overlay.dataset.area,
      actionPlan: plan
    };
    const r = await fetch('/api/action-plans/' + type, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(body)
    });
    const data = await r.json();
    if (!r.ok) throw new Error(data.error || ('HTTP ' + r.status));
    // Update the local cached row so the change reflects immediately
    const tableKey = type === 'aging' ? 'agingblackAging' : 'agingblackBlack';
    const arr = tableData[tableKey] || [];
    const idx = arr.findIndex(x =>
      String(x.storeNumber) === body.storeNumber && String(x.skuCode) === body.skuCode);
    if (idx >= 0) {
      arr[idx].actionPlan = plan;
      arr[idx].actionPlanUser = data.entry && data.entry.user || '';
      arr[idx].actionPlanUpdatedAt = data.entry && data.entry.updatedAt || '';
    }
    closeActionPlanModal();
    renderAgingBlackBody(type);
  } catch (e) {
    alert('Save failed: ' + e.message);
  } finally {
    btn.innerHTML = orig; btn.disabled = false;
  }
}
async function deleteActionPlan(type, storeNumber, skuCode) {
  if (!confirm('Delete this action plan?')) return;
  try {
    const r = await fetch('/api/action-plans/' + type, {
      method: 'DELETE',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token: authToken, storeNumber, skuCode })
    });
    const data = await r.json();
    if (!r.ok) throw new Error(data.error || ('HTTP ' + r.status));
    const tableKey = type === 'aging' ? 'agingblackAging' : 'agingblackBlack';
    const arr = tableData[tableKey] || [];
    const idx = arr.findIndex(x =>
      String(x.storeNumber) === String(storeNumber) && String(x.skuCode) === String(skuCode));
    if (idx >= 0) { arr[idx].actionPlan = ''; arr[idx].actionPlanUser = ''; arr[idx].actionPlanUpdatedAt = ''; }
    renderAgingBlackBody(type);
  } catch (e) {
    alert('Delete failed: ' + e.message);
  }
}
function filterAgingBlackTable(which, q) {
  const key = which === 'aging' ? 'agingblackAging' : 'agingblackBlack';
  tableSearch[key] = q || '';
  renderAgingBlackBody(which);
}
async function exportAgingBlackExcel() {
  const btn = document.getElementById('agingblack-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    const params = new URLSearchParams(activeFilters);
    if (authToken) params.set('token', authToken);
    if (agingBlackAreaOverride) params.set('area', agingBlackAreaOverride);
    const url = '/api/export/agingblack?' + params.toString();
    const a = document.createElement('a');
    a.href = url; a.download = '';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  } catch (e) { alert('Export failed: ' + e.message); }
  finally { setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800); }
}

// Render the entire rice table body (no pagination — internal scroll handles overflow).
// Applies: top-level search (tableSearch.rice), details search, priority dropdown,
// and incoming-delivery dropdown — combined as AND filters.
function renderRiceBody() {
  const tbody = document.getElementById('rice-body');
  if (!tbody) return;
  const topQ = (tableSearch.rice || '').toLowerCase().trim();
  const storeEl = document.getElementById('rice-details-store-filter');
  const storeFilter = storeEl ? storeEl.value : '';
  const priorityEl = document.getElementById('rice-details-priority-filter');
  const priority = priorityEl ? priorityEl.value : '';
  const incomingEl = document.getElementById('rice-details-incoming-filter');
  const incoming = incomingEl ? incomingEl.value : '';
  const cols = ['priority','area','store','skuCode','upc','skuDesc','supplier','onHand','avgDailySales','daysCover','stockStatus','incomingStatus','incomingQty','dateLastOrdered','action'];
  const matches = (r, q) => cols.some(f => { const v = r[f]; return v != null && String(v).toLowerCase().includes(q); });
  const view = (tableData.rice || []).filter(r => {
    if (topQ && !matches(r, topQ)) return false;
    if (storeFilter && r.store !== storeFilter) return false;
    if (priority && String(r.priority) !== String(priority)) return false;
    if (incoming === 'confirmed' && r.incomingStatus !== 'Confirmed') return false;
    if (incoming === 'none' && r.incomingStatus === 'Confirmed') return false;
    return true;
  });
  document.getElementById('rice-count').textContent = fmt(view.length);
  tbody.innerHTML = view.length === 0
    ? '<tr><td colspan="15" class="empty">No data found</td></tr>'
    : view.map(renderRiceRow).join('');
}
function resetRiceFilters() {
  const s = document.getElementById('rice-status-filter');
  if (s) s.value = '';
  const inp = document.getElementById('rice-search-input');
  if (inp) inp.value = '';
  tableSearch.rice = '';
  // Also clear details-level filters
  const dp = document.getElementById('rice-details-priority-filter');
  if (dp) dp.value = '';
  const di = document.getElementById('rice-details-incoming-filter');
  if (di) di.value = '';
  const dstore = document.getElementById('rice-details-store-filter');
  if (dstore) dstore.value = '';
  loadRiceReview();
}
function renderRiceKPIs(k) {
  const grid = document.getElementById('rice-kpi-grid');
  if (!grid || !k) return;
  grid.innerHTML = [
    kpiCard('Total Rice Items', fmt(k.totalItems), 'unique SKU × store', 'blue'),
    kpiCard('Out of Stock', fmt(k.oosCount), 'Rice SKUs', 'red'),
    kpiCard('Critical Stock', fmt(k.criticalCount), 'WTS < 2 wks', 'red'),
    kpiCard('Affected Stores', fmt(k.affectedStores), 'stores w/ OOS or Critical', 'yellow'),
    kpiCard('With Incoming Delivery', fmt(k.withIncoming), 'affected items', 'green'),
    kpiCard('No Incoming Delivery', fmt(k.noIncoming), 'affected items', 'red')
  ].join('');
}
function renderRiceAlert(msg) {
  const el = document.getElementById('rice-alert');
  if (!el) return;
  if (!msg) { el.innerHTML = ''; return; }
  const urgent = /Immediate Action/i.test(msg);
  const color = urgent ? 'var(--red)' : (msg.startsWith('No Rice') ? 'var(--green)' : 'var(--yellow)');
  const bg = urgent ? 'rgba(248,81,73,0.08)' : (msg.startsWith('No Rice') ? 'rgba(63,185,80,0.08)' : 'rgba(227,179,65,0.08)');
  el.innerHTML =
    '<div style="padding:12px 16px;border-left:4px solid ' + color + ';background:' + bg + ';border-radius:6px;font-weight:600;color:var(--text1);">' +
      (urgent ? '⚠ ' : (msg.startsWith('No Rice') ? '✅ ' : 'ℹ ')) + esc(msg) +
    '</div>';
}
function renderRiceDataNote(d) {
  const el = document.getElementById('rice-data-note');
  if (!el) return;
  if (!d) { el.innerHTML = ''; return; }
  if (!d.hasIncomingData && !d.hasExpectedDate && !d.hasPONumber) {
    el.innerHTML = '<div style="padding:8px 12px;background:rgba(88,166,255,0.08);border-left:3px solid var(--blue);border-radius:4px;font-size:12px;color:var(--text2);">Incoming delivery information is not available in the current data source.</div>';
  } else if (!d.hasExpectedDate || !d.hasPONumber) {
    el.innerHTML = '<div style="padding:6px 12px;background:rgba(88,166,255,0.05);border-left:2px solid var(--blue);border-radius:3px;font-size:11px;color:var(--text2);">Note: ' + esc(d.note) + '</div>';
  } else {
    el.innerHTML = '';
  }
}
function renderRiceStatusChart(data) {
  const el = document.getElementById('rice-status-chart');
  if (!el) return;
  const total = data.reduce((s, x) => s + x.count, 0);
  if (total === 0) { el.innerHTML = '<div class="empty" style="padding:40px;text-align:center;color:var(--text2);">No data</div>'; return; }
  const colors = { 'Out of Stock': '#f85149', 'Critical': '#e3b341', 'Overstock': '#d29922', 'Normal': '#3fb950' };
  // Simple donut: use conic-gradient
  let deg = 0;
  const segments = data.filter(x => x.count > 0).map(x => {
    const pct = (x.count / total) * 100;
    const start = deg;
    deg += (pct * 3.6);
    return { label: x.label, count: x.count, pct, color: colors[x.label] || '#8b949e', start, end: deg };
  });
  const gradientStops = segments.map(s => (s.color + ' ' + s.start.toFixed(2) + 'deg ' + s.end.toFixed(2) + 'deg')).join(', ');
  const legend = segments.map(s =>
    '<div style="display:flex;align-items:center;gap:6px;font-size:12px;padding:2px 0;">' +
      '<span style="width:12px;height:12px;background:' + s.color + ';border-radius:2px;display:inline-block;"></span>' +
      '<span style="color:var(--text1);font-weight:500;">' + esc(s.label) + '</span>' +
      '<span style="color:var(--text2);margin-left:auto;">' + fmt(s.count) + ' (' + s.pct.toFixed(1) + '%)</span>' +
    '</div>').join('');
  el.innerHTML =
    '<div style="display:flex;align-items:center;gap:24px;padding:12px;width:100%;">' +
      '<div style="width:230px;height:230px;border-radius:50%;background:conic-gradient(' + gradientStops + ');flex-shrink:0;position:relative;">' +
        '<div style="position:absolute;inset:48px;background:var(--bg1);border-radius:50%;display:flex;flex-direction:column;align-items:center;justify-content:center;">' +
          '<div style="font-size:28px;font-weight:700;color:var(--text1);">' + fmt(total) + '</div>' +
          '<div style="font-size:11px;color:var(--text2);text-transform:uppercase;letter-spacing:0.5px;">Rice Items</div>' +
        '</div>' +
      '</div>' +
      '<div style="flex:1;min-width:0;">' + legend + '</div>' +
    '</div>';
}
function renderRiceStoresChart(data) {
  const el = document.getElementById('rice-stores-chart');
  if (!el) return;
  if (!data || data.length === 0) { el.innerHTML = '<div class="empty" style="padding:40px;text-align:center;color:var(--text2);">No affected stores</div>'; return; }
  const maxTotal = Math.max(...data.map(d => d.oos + d.critical));
  // Compact rows so all 10 fit inside the 360px card height without scrolling.
  const rows = data.map(d => {
    const total = d.oos + d.critical;
    const w = maxTotal > 0 ? (total / maxTotal) * 100 : 0;
    const oosW = total > 0 ? (d.oos / total) * w : 0;
    const critW = total > 0 ? (d.critical / total) * w : 0;
    // Show the numeric label inside the segment only when the segment is wide
    // enough to hold ~2 characters (>=4% of the row); otherwise omit to keep it readable.
    const oosLabel = d.oos > 0 && oosW >= 4
      ? '<span style="color:#fff;font-size:10px;font-weight:700;text-shadow:0 0 2px rgba(0,0,0,0.6);">' + fmt(d.oos) + '</span>'
      : '';
    const critLabel = d.critical > 0 && critW >= 4
      ? '<span style="color:#1c1917;font-size:10px;font-weight:700;">' + fmt(d.critical) + '</span>'
      : '';
    return '<div style="display:grid;grid-template-columns:170px 1fr 50px;gap:8px;align-items:center;padding:2px 0;font-size:11px;line-height:1.1;">' +
      '<div style="color:var(--text1);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="' + esc(d.store) + '">' + esc(d.store) + '</div>' +
      '<div style="height:14px;background:var(--hover-tint);border-radius:2px;display:flex;overflow:hidden;">' +
        '<div style="width:' + oosW.toFixed(2) + '%;background:#f85149;display:flex;align-items:center;justify-content:center;" title="OOS: ' + fmt(d.oos) + '">' + oosLabel + '</div>' +
        '<div style="width:' + critW.toFixed(2) + '%;background:#e3b341;display:flex;align-items:center;justify-content:center;" title="Critical: ' + fmt(d.critical) + '">' + critLabel + '</div>' +
      '</div>' +
      '<div style="text-align:right;color:var(--text1);font-weight:600;">' + fmt(total) + '</div>' +
    '</div>';
  }).join('');
  const legend =
    '<div style="display:flex;gap:14px;justify-content:flex-end;font-size:10px;padding:2px 0 6px 0;">' +
      '<span style="color:var(--text2);"><span style="display:inline-block;width:9px;height:9px;background:#f85149;border-radius:2px;margin-right:4px;vertical-align:middle;"></span>Out of Stock</span>' +
      '<span style="color:var(--text2);"><span style="display:inline-block;width:9px;height:9px;background:#e3b341;border-radius:2px;margin-right:4px;vertical-align:middle;"></span>Critical</span>' +
    '</div>';
  el.innerHTML = '<div style="padding:8px 12px;">' + legend + rows + '</div>';
}
function renderRiceRow(r) {
  const pMap = {
    1: { label: 'P1 · Immediate', color: '#f85149', bg: 'rgba(248,81,73,0.15)' },
    2: { label: 'P2 · Urgent', color: '#e3b341', bg: 'rgba(227,179,65,0.15)' },
    3: { label: 'P3 · Monitor', color: '#58a6ff', bg: 'rgba(88,166,255,0.15)' },
    0: { label: '—', color: 'var(--text2)', bg: 'transparent' }
  };
  const p = pMap[r.priority] || pMap[0];
  let statusClass = 'status-normal';
  if (r.stockStatus === 'OOS') statusClass = 'status-oos';
  else if (r.stockStatus === 'Critical') statusClass = 'status-critical';
  else if (r.stockStatus === 'Overstock') statusClass = 'status-overstock';
  const incomingBadge = r.incomingStatus === 'Confirmed'
    ? '<span style="color:var(--green-bright);font-weight:600;">Confirmed</span>'
    : '<span style="color:var(--red-light);font-weight:600;">None</span>';
  const dc = r.daysCover != null ? r.daysCover + 'd' : '—';
  return '<tr>' +
    '<td><span style="display:inline-block;padding:2px 8px;border-radius:10px;background:' + p.bg + ';color:' + p.color + ';font-size:11px;font-weight:700;">' + p.label + '</span></td>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    '<td>' + esc(r.store) + '</td>' +
    '<td class="mono">' + esc(r.skuCode) + '</td>' +
    '<td class="mono" style="color:var(--text2);font-size:11px;">' + esc(r.upc || '—') + '</td>' +
    '<td>' + esc(r.skuDesc) + '</td>' +
    '<td>' + esc(r.supplier) + '</td>' +
    '<td class="mono">' + fmt(r.onHand) + '</td>' +
    '<td class="mono">' + fmtN(r.avgDailySales) + '</td>' +
    '<td class="mono">' + dc + '</td>' +
    '<td><span class="' + statusClass + '">' + esc(r.stockStatus) + '</span></td>' +
    '<td>' + incomingBadge + '</td>' +
    '<td class="mono">' + fmt(r.incomingQty) + '</td>' +
    '<td class="mono">' + esc(r.dateLastOrdered || '—') + '</td>' +
    '<td style="font-size:12px;">' + esc(r.action) + '</td>' +
    '</tr>';
}
async function exportRiceReview() {
  const btn = document.getElementById('rice-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    const params = new URLSearchParams(activeFilters);
    if (authToken) params.set('token', authToken);
    const statusEl = document.getElementById('rice-status-filter');
    const status = statusEl ? statusEl.value : '';
    if (status) params.set('status', status);
    const search = tableSearch && tableSearch.rice ? tableSearch.rice : '';
    if (search) params.set('search', search);
    const url = '/api/export/rice?' + params.toString();
    const a = document.createElement('a');
    a.href = url;
    a.download = '';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } catch (e) {
    alert('Export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800);
  }
}

// Sums onHand & onHandValue and shows them in the section header
function setTotalsPill(elId, data) {
  const el = document.getElementById(elId);
  if (!el || !Array.isArray(data)) return;
  let totalOnHand = 0, totalValue = 0;
  for (const r of data) {
    totalOnHand += Number(r.onHand) || 0;
    totalValue += Number(r.onHandValue) || 0;
  }
  el.innerHTML = '<span class="tp-label">Total On Hand:</span> <span class="tp-value">' + fmt(totalOnHand) +
                 '</span> &nbsp;|&nbsp; <span class="tp-label">Total Value:</span> <span class="tp-value green">₱' + fmtN(totalValue) + '</span>';
}
async function loadDeadstock() {
  const r = await fetch('/api/deadstock' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.deadstock = data;
  document.getElementById('deadstock-count').textContent = fmt(data.length);
  setTotalsPill('deadstock-totals', data);
  renderTable('deadstock-body', data, renderDeadstockRow, 'deadstock-pagination', 'deadstock', tablePages.deadstock);
}
async function loadOutOfStock() {
  const r = await fetch('/api/outofstock' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.outofstock = data;
  document.getElementById('outofstock-count').textContent = fmt(data.length);
  renderTable('outofstock-body', data, renderOutOfStockRow, 'outofstock-pagination', 'outofstock', tablePages.outofstock);
}
async function loadStores() {
  const r = await fetch('/api/stores' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.stores = data;
  renderTable('stores-body', data, renderStoreRow, 'stores-pagination', 'stores', tablePages.stores);
}
async function loadSuppliers() {
  // Full list (powers the Suppliers detail table at the bottom of the tab)
  const r = await fetch('/api/suppliers' + filterQuery());
  const data = await r.json();
  if (!Array.isArray(data)) return;
  tableData.suppliers = data;
  renderTable('suppliers-body', data, renderSupplierRow, 'suppliers-pagination', 'suppliers', tablePages.suppliers);
  // Risk Matrix at the top — category scope toggles with the "Include other categories" checkbox
  const sep = filterQuery().indexOf('?') === 0 ? '&' : '?';
  const url = supplierRiskAllCats
    ? '/api/suppliers' + filterQuery()
    : '/api/suppliers' + filterQuery() + sep + 'categories=' + encodeURIComponent(RISK_MATRIX_CATEGORIES);
  const rr = await fetch(url);
  const risk = await rr.json();
  if (Array.isArray(risk)) { supplierRiskData = risk; supplierRiskOpen = {}; supplierRiskSkus = {}; renderSupplierRisk(risk); }
  updateSupplierRiskTitle();
}

let supplierRiskData = [];
let supplierRiskAllCats = false;
let supplierRiskOpen = {};
let supplierRiskSkus = {};
let supplierRiskLoading = {};
let supplierRiskSort = {}; // code -> { key, dir }

function sortSupplierRiskSkus(code, key) {
  const cur = supplierRiskSort[code] || { key: '', dir: 'asc' };
  const dir = cur.key === key ? (cur.dir === 'asc' ? 'desc' : 'asc') : 'asc';
  supplierRiskSort[code] = { key, dir };
  const rows = supplierRiskSkus[code] || [];
  const sign = dir === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    const av = a[key], bv = b[key];
    if (av == null && bv == null) return 0;
    if (av == null) return 1;
    if (bv == null) return -1;
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * sign;
    return String(av).localeCompare(String(bv)) * sign;
  });
  renderSupplierRisk(supplierRiskData);
}

function toggleSupplierRiskCats() {
  const cb = document.getElementById('supplier-risk-all-cats');
  supplierRiskAllCats = !!(cb && cb.checked);
  loadSuppliers();
}

function updateSupplierRiskTitle() {
  // "233 - Malinta Supplier Risk Matrix" when store filter is set; "CAMANAVA Supplier Risk Matrix" otherwise
  const el = document.getElementById('supplier-risk-title');
  if (!el) return;
  const storeCode = (activeFilters && activeFilters.store || '').toString().trim();
  let scope = 'CAMANAVA';
  if (storeCode) {
    // First non-empty supplier has a storeName reachable via the full stores list; fall back to the code
    const match = (tableData && tableData.stores || []).find(s => String(s.storeNumber) === storeCode);
    scope = match ? storeCode + ' - ' + match.storeName : storeCode;
  }
  el.textContent = scope + ' Supplier Risk Matrix';
}

function supplierRiskCollapseAll() {
  supplierRiskOpen = {};
  renderSupplierRisk(supplierRiskData);
}

async function toggleSupplierRiskRow(code) {
  if (supplierRiskOpen[code]) { delete supplierRiskOpen[code]; renderSupplierRisk(supplierRiskData); return; }
  supplierRiskOpen[code] = true;
  renderSupplierRisk(supplierRiskData);
  if (supplierRiskSkus[code] || supplierRiskLoading[code]) return;
  supplierRiskLoading[code] = true;
  try {
    const sep = filterQuery().indexOf('?') === 0 ? '&' : '?';
    const url = '/api/suppliers/' + encodeURIComponent(code) + '/skus' + filterQuery() +
      (supplierRiskAllCats ? '' : (sep + 'categories=' + encodeURIComponent(RISK_MATRIX_CATEGORIES)));
    const r = await fetch(url);
    const d = await r.json();
    supplierRiskSkus[code] = (d && d.rows) || [];
  } catch (e) { supplierRiskSkus[code] = []; }
  supplierRiskLoading[code] = false;
  if (supplierRiskOpen[code]) renderSupplierRisk(supplierRiskData);
}

function renderSupplierRisk(data) {
  const tbody = document.getElementById('supplier-risk-body');
  if (!tbody) return;
  if (!data || !data.length) { tbody.innerHTML = '<tr><td colspan="10" class="empty">No data</td></tr>'; return; }
  const q = (document.querySelector('#tab-suppliers input.table-search') || {}).value || '';
  const needle = q.trim().toLowerCase();
  const rows = needle ? data.filter(s => (s.supplierName || '').toLowerCase().includes(needle)) : data;
  let html = '';
  for (const s of rows) {
    const isOpen = !!supplierRiskOpen[s.supplierCode];
    const caret = isOpen ? '▼' : '▶';
    html +=
      '<tr class="sup-risk-grp" data-code="' + esc(s.supplierCode || '') + '" style="cursor:pointer;background:var(--bg2);">' +
        '<td><span style="color:var(--blue);font-weight:700;margin-right:6px;">' + caret + '</span>' + esc(s.supplierName) + '</td>' +
        '<td class="mono">' + fmt(s.totalSKUs) + '</td>' +
        '<td class="mono" style="color:var(--green-bright);">₱' + fmtN(s.totalValue) + '</td>' +
        '<td class="mono">' + fmtN(s.totalP8Ave || 0) + '</td>' +
        '<td>' + daysCoverPill(s.daysCover) + '</td>' +
        '<td>' + riskPill(s.criticalPct, 'critical') + '</td>' +
        '<td>' + riskPill(s.oosPct, 'oos') + '</td>' +
        '<td>' + riskPill(s.overstockPct, 'overstock') + '</td>' +
        '<td>' + riskPill(s.deadPct, 'dead') + '</td>' +
        '<td class="mono" style="color:var(--red-light);font-weight:600;">₱' + fmtN(s.totalLostSales || 0) + '</td>' +
      '</tr>';
    if (isOpen) {
      html += '<tr><td colspan="10" style="padding:0;background:var(--bg1);">' + renderSupplierRiskDetail(s.supplierCode) + '</td></tr>';
    }
  }
  tbody.innerHTML = html;
  tbody.querySelectorAll('tr.sup-risk-grp').forEach(tr => {
    tr.onclick = () => toggleSupplierRiskRow(tr.getAttribute('data-code'));
  });
}

function renderSupplierRiskDetail(code) {
  if (supplierRiskLoading[code] || !supplierRiskSkus[code]) {
    return '<div style="padding:12px;color:var(--text2);font-size:12px;">Loading SKUs…</div>';
  }
  const rows = supplierRiskSkus[code];
  if (!rows.length) return '<div style="padding:12px;color:var(--text2);font-size:12px;">No SKUs for this supplier</div>';
  const dash = '<span style="color:var(--text2);">—</span>';
  const cols = [
    ['SKU','skuCode',''],['Description','skuDesc',''],['Store','storeName',''],
    ['Area','area',''],['Category','catName',''],['ABC','abc','num'],
    ['On Hand','onHand','num'],['Qty in Cases','qtyCases','num'],['Inv Value','invValue','num'],
    ['Sales/Inv Ratio','salesInvRatio','num'],['WTS','skuWTS','num'],['Days Cover','daysCover','num'],
    ['P8 Ave/Week','p8ave','num'],['Status','status','num'],
    ['Lost Sales/Wk','lostSalesPerWeek','num'],['PO On Order','poOrderGR','num'],
    ['Trf On Order','trfOrderGR','num'],['Last Sold','dateLastSold','num'],
    ['Last Received','dateLastReceived','num']
  ];
  const cur = supplierRiskSort[code] || { key: '', dir: 'asc' };
  const headHtml = cols.map(([label, key, cls]) => {
    const active = cur.key === key;
    const arrow = active ? (cur.dir === 'asc' ? ' ▲' : ' ▼') : '';
    return '<th class="' + cls + '" style="cursor:pointer;user-select:none;' +
      (active ? 'color:var(--yellow);' : '') + '" ' +
      'onclick="sortSupplierRiskSkus(\\'' + code + '\\',\\'' + key + '\\')">' +
      label + arrow + '</th>';
  }).join('');
  return '<div class="table-wrap" style="max-height:360px;margin:0;">' +
    '<table style="font-size:11px;"><thead><tr>' + headHtml + '</tr></thead><tbody>' +
    rows.map(r => '<tr>' +
      '<td class="mono">' + esc(r.skuCode) + '</td>' +
      '<td>' + esc(r.skuDesc || '') + '</td>' +
      '<td>' + esc(r.storeName || '') + '</td>' +
      '<td><span class="badge badge-blue">' + esc(r.area || '') + '</span></td>' +
      '<td>' + esc(r.catName || '') + '</td>' +
      (r.abc ? abcCell(r.abc) : '<td>' + dash + '</td>') +
      '<td class="num mono">' + (r.onHand == null ? dash : fmt(r.onHand)) + '</td>' +
      '<td class="num mono">' + (r.qtyCases == null ? dash : fmtN(r.qtyCases)) + '</td>' +
      '<td class="num mono" style="color:var(--green-bright);">₱' + fmtN(r.invValue || 0) + '</td>' +
      '<td class="num mono">' + (r.salesInvRatio == null ? dash : (r.salesInvRatio * 100).toFixed(2) + '%') + '</td>' +
      '<td class="num mono">' + (r.skuWTS == null ? dash : fmtN(r.skuWTS)) + '</td>' +
      '<td class="num mono">' + (r.daysCover == null ? dash : fmt(r.daysCover) + 'd') + '</td>' +
      '<td class="num mono">' + fmtN(r.p8ave || 0) + '</td>' +
      '<td>' + esc(r.status || '') + '</td>' +
      '<td class="num mono" style="color:var(--red-light);font-weight:600;">₱' + fmt(r.lostSalesPerWeek || 0) + '</td>' +
      '<td class="num mono">' + fmt(r.poOrderGR || 0) + '</td>' +
      '<td class="num mono">' + fmt(r.trfOrderGR || 0) + '</td>' +
      '<td class="mono">' + esc(r.dateLastSold || '') + '</td>' +
      '<td class="mono">' + esc(r.dateLastReceived || '') + '</td>' +
    '</tr>').join('') +
    '</tbody></table></div>';
}

function exportSupplierRiskExcel(mode) {
  const m = mode === 'summary' ? 'summary' : 'detail';
  let url = '/api/suppliers/export-risk-xlsx' + filterQuery();
  const hasQ = url.indexOf('?') >= 0;
  url += (hasQ ? '&' : '?') + 'mode=' + m;
  if (!supplierRiskAllCats) url += '&categories=' + encodeURIComponent(RISK_MATRIX_CATEGORIES);
  // Pass the visible supplier order so Excel rows match the on-screen order
  const order = (supplierRiskData || []).map(s => s.supplierCode).filter(Boolean).join(',');
  if (order) url += '&order=' + encodeURIComponent(order);
  const a = document.createElement('a');
  a.href = url; a.download = '';
  document.body.appendChild(a); a.click(); a.remove();
}

let supplierRiskSortState = {};
function sortSupplierRisk(colIndex) {
  const keys = ['supplierName','totalSKUs','totalValue','totalP8Ave','daysCover','criticalPct','oosPct','overstockPct','deadPct','totalLostSales'];
  const key = keys[colIndex];
  const asc = supplierRiskSortState[colIndex] !== true;
  supplierRiskSortState[colIndex] = asc;
  // Re-sort the master array so exports use the on-screen order.
  supplierRiskData.sort((a, b) => {
    const av = a[key], bv = b[key];
    if (av == null && bv == null) return 0;
    if (av == null) return asc ? 1 : -1;
    if (bv == null) return asc ? -1 : 1;
    if (typeof av === 'number' && typeof bv === 'number') return asc ? av - bv : bv - av;
    return asc ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
  });
  renderSupplierRisk(supplierRiskData);
}

// ─── SKU ANALYSIS ─────────────────────────────────────────────────────────────
let skuState = { page: 1, pageSize: 100, sortBy: '', sortDir: 'asc', search: '', total: 0, totalPages: 1 };
let skuSearchTimer = null;
function debouncedSKUSearch() {
  clearTimeout(skuSearchTimer);
  skuSearchTimer = setTimeout(() => loadSKUs(1), 350);
}

async function lookupUPC() {
  const input = document.getElementById('sku-upc-input');
  const msgEl = document.getElementById('sku-upc-msg');
  const upc = (input.value || '').trim();
  if (!upc) { msgEl.innerHTML = ''; return; }
  msgEl.innerHTML = '<span style="color:var(--text2);">Looking up...</span>';
  try {
    const r = await fetch('/api/upc-lookup?upc=' + encodeURIComponent(upc));
    if (!r.ok) {
      if (r.status === 404) {
        msgEl.innerHTML = '<span style="color:var(--red-light);">UPC ' + upc + ' not found</span>';
      } else if (r.status === 503) {
        msgEl.innerHTML = '<span style="color:var(--yellow-light);">UPC database not ready</span>';
      } else {
        msgEl.innerHTML = '<span style="color:var(--red-light);">Lookup error</span>';
      }
      return;
    }
    const d = await r.json();
    // Found - put SKU into the regular search box and trigger search
    const searchBox = document.getElementById('sku-search-input');
    searchBox.value = d.sku;
    msgEl.innerHTML = '<span style="color:var(--green-bright);">✓ ' + esc(d.sku) + (d.desc ? ' — ' + esc(d.desc) : '') + '</span>';
    input.value = '';
    // Clear status filter to ensure SKU shows regardless of status
    const statusEl = document.getElementById('sku-status-filter');
    if (statusEl) statusEl.value = '';
    loadSKUs(1);
    input.focus();
  } catch (e) {
    msgEl.innerHTML = '<span style="color:var(--red-light);">Connection error</span>';
  }
}

// ─── CAMERA BARCODE SCAN ──────────────────────────────────────────────────────
let camScanner = null;
let camScanning = false;

async function openCameraScan() {
  if (typeof Html5Qrcode === 'undefined') {
    alert('Camera scanner library not loaded. Check your internet connection.');
    return;
  }
  const modal = document.getElementById('camera-modal');
  const status = document.getElementById('camera-status');
  modal.style.display = 'flex';
  status.textContent = 'Initializing camera...';
  try {
    if (!camScanner) camScanner = new Html5Qrcode('camera-reader');
    camScanning = true;
    await camScanner.start(
      { facingMode: 'environment' }, // rear camera
      {
        fps: 10,
        qrbox: function(w, h) {
          // Wide rectangle for barcodes; sized for both landscape and portrait
          const minEdge = Math.min(w, h);
          const boxW = Math.floor(Math.min(w * 0.9, 320));
          const boxH = Math.floor(Math.min(boxW * 0.5, 160));
          return { width: boxW, height: boxH };
        }
      },
      onCameraScanSuccess,
      // onScanFailure - called every frame when nothing found; ignore quietly
      function() {}
    );
    status.textContent = '📷 Ready — point at barcode';
  } catch (e) {
    console.error('Camera start error:', e);
    let msg = 'Cannot open camera.';
    if (e && (e.toString().toLowerCase().includes('permission') || e.toString().toLowerCase().includes('notallowed'))) {
      msg = 'Camera permission denied. Allow camera access in browser settings.';
    } else if (e && e.toString().toLowerCase().includes('notfound')) {
      msg = 'No camera found on this device.';
    } else if (location.protocol !== 'https:') {
      msg = 'Camera requires HTTPS. Use the https:// URL.';
    }
    status.innerHTML = '<span style="color:var(--red-light);">' + msg + '</span>';
  }
}

function onCameraScanSuccess(decodedText, decodedResult) {
  if (!camScanning) return;
  camScanning = false; // prevent re-fire while we process
  playBeep();
  const status = document.getElementById('camera-status');
  status.innerHTML = '<span style="color:var(--green-bright);">✓ Detected: ' + esc(decodedText) + '</span>';
  // Put scanned code into UPC field and run lookup
  const upcInput = document.getElementById('sku-upc-input');
  if (upcInput) upcInput.value = decodedText;
  // Brief delay so user sees the "Detected" feedback
  setTimeout(() => {
    closeCameraScan();
    lookupUPC();
  }, 400);
}

// Short scanner-style beep using Web Audio API (no external audio file needed)
let beepCtx = null;
function playBeep() {
  try {
    if (!beepCtx) beepCtx = new (window.AudioContext || window.webkitAudioContext)();
    // Resume context if it was suspended (browser autoplay policy)
    if (beepCtx.state === 'suspended') beepCtx.resume();
    const osc = beepCtx.createOscillator();
    const gain = beepCtx.createGain();
    osc.type = 'sine';
    osc.frequency.value = 1000; // 1kHz — classic scanner beep
    gain.gain.setValueAtTime(0.0001, beepCtx.currentTime);
    gain.gain.exponentialRampToValueAtTime(0.3, beepCtx.currentTime + 0.01);
    gain.gain.exponentialRampToValueAtTime(0.0001, beepCtx.currentTime + 0.15);
    osc.connect(gain);
    gain.connect(beepCtx.destination);
    osc.start();
    osc.stop(beepCtx.currentTime + 0.15);
  } catch (e) {
    // Silently fail if audio not supported
  }
}

async function closeCameraScan() {
  const modal = document.getElementById('camera-modal');
  camScanning = false;
  if (camScanner) {
    try { await camScanner.stop(); } catch(e) {}
    try { await camScanner.clear(); } catch(e) {}
  }
  modal.style.display = 'none';
}

async function loadSKUs(page) {
  if (page) skuState.page = page;
  const search = document.getElementById('sku-search-input').value;
  const status = document.getElementById('sku-status-filter').value;
  const abcEl = document.getElementById('sku-abc-filter');
  const abc = abcEl ? abcEl.value : '';
  skuState.search = search;
  const params = new URLSearchParams({
    ...activeFilters,
    page: skuState.page,
    pageSize: skuState.pageSize,
    sortBy: skuState.sortBy,
    sortDir: skuState.sortDir,
    search,
    status,
    abc
  });
  if (authToken) params.set('token', authToken);
  // ABC summary respects area/store filters only (not status/abc) — separate URL
  const summaryParams = new URLSearchParams(activeFilters);
  if (authToken) summaryParams.set('token', authToken);
  const [r, summaryRes] = await Promise.all([
    fetch('/api/skus?' + params.toString()),
    fetch('/api/skus-abc-summary?' + summaryParams.toString())
  ]);
  const d = await r.json();
  if (!d || d.error) return;
  skuState.total = d.total;
  skuState.totalPages = d.totalPages;
  document.getElementById('skus-total-count').textContent = fmt(d.total);
  renderSKUTable(d.rows);
  renderSKUPagination();
  updateSortIndicators();
  // Render ABC KPI cards from summary
  try {
    const summary = await summaryRes.json();
    if (summary && !summary.error) {
      renderSkuAbcCards(summary);
      abcStoreState.rows = summary.byStore || [];
      abcStoreState.total = summary;
      renderAbcStoreTable();
    }
  } catch(e) { /* ignore — cards are optional */ }
}

// ─── ABC per Store sub-tab ───
const abcStoreState = { rows: [], total: null, sortBy: 'value', sortDir: 'desc' };
function showSkuSubtab(which) {
  ['list', 'abcstore'].forEach(k => {
    const pane = document.getElementById('sku-subtab-' + k);
    const btn = document.getElementById('sku-subtab-btn-' + k);
    if (pane) pane.style.display = (k === which) ? '' : 'none';
    if (btn) btn.classList.toggle('active', k === which);
  });
}
function abcGet(r, key) {
  return key.split('.').reduce((o, p) => (o == null ? o : o[p]), r);
}
function sortAbcStore(key) {
  if (abcStoreState.sortBy === key) abcStoreState.sortDir = abcStoreState.sortDir === 'asc' ? 'desc' : 'asc';
  else { abcStoreState.sortBy = key; abcStoreState.sortDir = (key === 'area' || key === 'storeName') ? 'asc' : 'desc'; }
  renderAbcStoreTable();
}
function renderAbcStoreTable() {
  const tbody = document.getElementById('abcstore-body');
  if (!tbody) return;
  const rows = abcStoreState.rows.slice();
  if (!rows.length) { tbody.innerHTML = '<tr><td colspan="14" class="empty">No data found</td></tr>'; return; }
  const key = abcStoreState.sortBy, dir = abcStoreState.sortDir === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    const av = abcGet(a, key), bv = abcGet(b, key);
    if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
    return String(av || '').localeCompare(String(bv || '')) * dir;
  });
  const cell = (c, g) =>
    '<td class="num mono ' + g + ' g-start">' + fmt(c.count) + '</td>' +
    '<td class="num mono ' + g + '">₱' + fmtM(c.value) + '</td>' +
    '<td class="num mono ' + g + '" style="font-weight:600;">' + fmtN(c.pct) + '%</td>';
  const mix = (r) => '<td class="g-mix"><div class="abc-mix" title="A ' + fmtN(r.A.pct) + '% · B ' + fmtN(r.B.pct) + '% · C ' + fmtN(r.C.pct) + '%">' +
    '<span style="width:' + r.A.pct + '%;background:var(--green);"></span>' +
    '<span style="width:' + r.B.pct + '%;background:var(--yellow);"></span>' +
    '<span style="width:' + r.C.pct + '%;background:var(--red);"></span></div></td>';
  let html = rows.map(r =>
    '<tr>' +
      '<td><span class="badge badge-blue">' + esc(r.area || '') + '</span></td>' +
      '<td>' + esc(r.storeName || r.storeNumber) + '</td>' +
      '<td class="num mono g-t g-start">' + fmt(r.count) + '</td>' +
      '<td class="num mono g-t" style="color:var(--green-bright);">₱' + fmtM(r.value) + '</td>' +
      cell(r.A, 'g-a') + cell(r.B, 'g-b') + cell(r.C, 'g-c') + mix(r) +
    '</tr>'
  ).join('');
  const t = abcStoreState.total;
  if (t && t.total) {
    html += '<tr class="abc-total">' +
      '<td colspan="2">TOTAL (' + rows.length + ' stores)</td>' +
      '<td class="num mono g-t g-start">' + fmt(t.total.count) + '</td>' +
      '<td class="num mono g-t">₱' + fmtM(t.total.value) + '</td>' +
      cell(t.A, 'g-a') + cell(t.B, 'g-b') + cell(t.C, 'g-c') + mix(t) +
    '</tr>';
  }
  tbody.innerHTML = html;
}
function exportAbcStoreExcel() {
  const rows = abcStoreState.rows;
  if (!rows.length) return;
  const head = ['Area','Store #','Store','Total SKUs','Total Valuation','A SKUs','A Valuation','A % Val','B SKUs','B Valuation','B % Val','C SKUs','C Valuation','C % Val'];
  const q = (v) => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
  const line = (r) => [r.area, r.storeNumber, r.storeName, r.count, r.value.toFixed(2),
    r.A.count, r.A.value.toFixed(2), r.A.pct, r.B.count, r.B.value.toFixed(2), r.B.pct,
    r.C.count, r.C.value.toFixed(2), r.C.pct].map(q).join(',');
  const csv = [head.map(q).join(',')].concat(rows.map(line)).join('\\r\\n');
  const blob = new Blob(['\\ufeff' + csv], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'ABC_per_Store_' + new Date().toISOString().slice(0, 10) + '.csv';
  document.body.appendChild(a); a.click(); a.remove();
}
function renderSkuAbcCards(s) {
  const grid = document.getElementById('sku-abc-cards');
  if (!grid) return;
  const totalCount = Number(s.total && s.total.count) || 0;
  const totalValue = Number(s.total && s.total.value) || 0;
  const card = (cls, color) => {
    const c = s[cls] || { count: 0, value: 0, pct: 0 };
    return '<div class="kpi-card ' + color + '">' +
      '<div class="kpi-label">Class ' + cls + '</div>' +
      '<div style="display:flex;flex-direction:column;gap:4px;margin-top:4px;">' +
        '<div style="font-size:22px;font-weight:700;color:var(--text1);">' + fmt(c.count) + ' <span style="font-size:11px;color:var(--text2);font-weight:400;">SKUs</span></div>' +
        '<div style="font-size:13px;color:var(--text1);font-weight:600;">₱' + fmtM(c.value) + '</div>' +
        '<div style="font-size:11px;color:var(--text2);"><span style="color:var(--text1);font-weight:600;">' + fmtN(c.pct) + '%</span> of total valuation</div>' +
      '</div>' +
    '</div>';
  };
  grid.innerHTML = [
    '<div class="kpi-card blue">' +
      '<div class="kpi-label">Total (in scope)</div>' +
      '<div style="display:flex;flex-direction:column;gap:4px;margin-top:4px;">' +
        '<div style="font-size:22px;font-weight:700;color:var(--text1);">' + fmt(totalCount) + ' <span style="font-size:11px;color:var(--text2);font-weight:400;">SKUs</span></div>' +
        '<div style="font-size:13px;color:var(--green-bright);font-weight:600;">₱' + fmtM(totalValue) + '</div>' +
        '<div style="font-size:11px;color:var(--text2);">Full inventory value</div>' +
      '</div>' +
    '</div>',
    card('A', 'green'),
    card('B', 'yellow'),
    card('C', 'red')
  ].join('');
}

// ─── FOCUS BRAND TAB ─────────────────────────────────────────────────────────
// Two sub-tabs that reuse /api/skus (and its sort, pagination and export) with
// an added filter on the server. One shared state since only one is visible.
const fbState = {
  brand: 'purebasics', page: 1, pageSize: 100, total: 0, totalPages: 0,
  sortBy: 'invValue', sortDir: 'desc', search: ''
};
let fbSearchTimer = null;
function debouncedFocusSearch() {
  clearTimeout(fbSearchTimer);
  fbSearchTimer = setTimeout(() => loadFocusBrand(1), 350);
}
function showFocusBrandSub(brand) {
  if (fbState.brand === brand) return;
  fbState.brand = brand;
  fbState.page = 1;
  ['purebasics', 'montesierra'].forEach(b => {
    const btn = document.getElementById('fb-sub-btn-' + b);
    if (btn) btn.classList.toggle('active', b === brand);
  });
  loadFocusBrand(1);
}
function sortFocusBrand(key) {
  if (fbState.sortBy === key) fbState.sortDir = fbState.sortDir === 'asc' ? 'desc' : 'asc';
  else { fbState.sortBy = key; fbState.sortDir = 'desc'; }
  loadFocusBrand(1);
}
function goFocusBrandPage(p) {
  if (p < 1 || p > fbState.totalPages) return;
  loadFocusBrand(p);
}
async function loadFocusBrand(page) {
  if (page) fbState.page = page;
  const searchEl = document.getElementById('fb-search-input');
  const statusEl = document.getElementById('fb-status-filter');
  const search = searchEl ? searchEl.value : '';
  const status = statusEl ? statusEl.value : '';
  fbState.search = search;
  const params = new URLSearchParams({
    ...activeFilters,
    page: fbState.page, pageSize: fbState.pageSize,
    sortBy: fbState.sortBy, sortDir: fbState.sortDir,
    search: search, status: status, house: fbState.brand
  });
  if (authToken) params.set('token', authToken);
  const r = await fetch('/api/skus?' + params.toString());
  const d = await r.json();
  if (!d || d.error) return;
  fbState.total = d.total;
  fbState.totalPages = d.totalPages;
  document.getElementById('fb-total-count').textContent = fmt(d.total);
  renderSKUTable(d.rows, 'fb-body');
  renderFocusBrandPagination();
}
function renderFocusBrandPagination() {
  const cont = document.getElementById('fb-pagination');
  if (!cont) return;
  const total = fbState.totalPages, current = fbState.page;
  if (total <= 1) { cont.innerHTML = '<span class="page-info">' + fmt(fbState.total) + ' SKUs</span>'; return; }
  let html = '<span class="page-info">' + fmt(fbState.total) + ' SKUs | Page ' + current + ' of ' + total + '</span>';
  html += '<button class="page-btn" onclick="goFocusBrandPage(1)">&laquo;</button>';
  html += '<button class="page-btn" onclick="goFocusBrandPage(' + Math.max(1, current - 1) + ')">&lsaquo;</button>';
  const startP = Math.max(1, current - 2), endP = Math.min(total, current + 2);
  for (let i = startP; i <= endP; i++) {
    html += '<button class="page-btn' + (i === current ? ' active' : '') + '" onclick="goFocusBrandPage(' + i + ')">' + i + '</button>';
  }
  html += '<button class="page-btn" onclick="goFocusBrandPage(' + Math.min(total, current + 1) + ')">&rsaquo;</button>';
  html += '<button class="page-btn" onclick="goFocusBrandPage(' + total + ')">&raquo;</button>';
  cont.innerHTML = html;
}
function exportFocusBrandExcel() {
  const statusEl = document.getElementById('fb-status-filter');
  const searchEl = document.getElementById('fb-search-input');
  const params = new URLSearchParams({
    ...activeFilters,
    sortBy: fbState.sortBy, sortDir: fbState.sortDir,
    search: searchEl ? searchEl.value : '',
    status: statusEl ? statusEl.value : '',
    house: fbState.brand
  });
  if (authToken) params.set('token', authToken);
  const a = document.createElement('a');
  a.href = '/api/export-skus-xlsx?' + params.toString();
  a.download = '';
  document.body.appendChild(a); a.click(); a.remove();
}

function renderSKUTable(rows, tbodyId) {
  const tbody = document.getElementById(tbodyId || 'skus-body');
  if (!tbody) return;
  if (rows.length === 0) { tbody.innerHTML = '<tr><td colspan="24" class="empty">No data found</td></tr>'; return; }
  tbody.innerHTML = rows.map(r => {
    const wts = r.weeksToSell != null ? r.weeksToSell.toFixed(1) : '—';
    const dc = r.daysCover != null ? r.daysCover.toFixed(0) + 'd' : '—';
    const statusClass = statusClassFor(r.status);
    const qtyCasesDisplay = r.qtyCases === 'Per Piece'
      ? '<span style="color:var(--text2);font-style:italic;">Per Piece</span>'
      : r.qtyCases;
    const lostSales = r.lostSalesPerWeek > 0
      ? '<span style="color:var(--red-light);font-weight:600;">₱' + fmtN(r.lostSalesPerWeek) + '</span>'
      : '—';
    return '<tr>' +
      '<td>' + esc(r.storeName) + '</td>' +
      abcCell(r.abc) +
      '<td class="mono">' + esc(r.skuCode) + '</td>' +
      '<td>' + esc(r.skuDesc) + '</td>' +
      '<td>' + esc(r.supplierName) + '</td>' +
      '<td class="mono">' + fmt(r.onHand) + '</td>' +
      '<td class="mono">' + qtyCasesDisplay + '</td>' +
      '<td class="mono" style="color:var(--green-bright);">₱' + fmtN(r.invValue) + '</td>' +
      salesInvRatioCell(r) +
      '<td class="mono">' + wts + '</td>' +
      '<td class="mono">' + dc + '</td>' +
      '<td class="mono">' + fmtN(r.p8ave) + '</td>' +
      '<td class="mono">' + (r.aveWklySales != null ? '₱' + fmtN(r.aveWklySales) : '—') + '</td>' +
      '<td><span class="' + statusClass + '">' + esc(r.status) + '</span></td>' +
      '<td class="mono">' + lostSales + '</td>' +
      '<td class="mono">' + esc(r.ico || '—') + '</td>' +
      '<td class="mono">' + fmt(r.poOrderGR) + '</td>' +
      '<td class="mono">' + fmt(r.trfOrderGR) + '</td>' +
      '<td class="mono">' + fmt(r.xdockGR) + '</td>' +
      '<td class="mono">' + esc(r.dateLastOrdered || '—') + '</td>' +
      '<td class="mono">' + esc(r.dateLastSold) + '</td>' +
      '<td class="mono">' + esc(r.dateLastReceived) + '</td>' +
      '<td class="mono">' + esc(r.lastTransferIn) + '</td>' +
      '<td class="mono">' + esc(r.lastTransferOut) + '</td>' +
      '</tr>';
  }).join('');
}

function renderSKUPagination() {
  const cont = document.getElementById('skus-pagination');
  const total = skuState.totalPages;
  const current = skuState.page;
  if (total <= 1) { cont.innerHTML = '<span class="page-info">' + fmt(skuState.total) + ' SKUs</span>'; return; }
  let html = '<span class="page-info">' + fmt(skuState.total) + ' SKUs | Page ' + current + ' of ' + total + '</span>';
  html += '<button class="page-btn" onclick="goSKUPage(1)">&laquo;</button>';
  html += '<button class="page-btn" onclick="goSKUPage(' + Math.max(1, current - 1) + ')">&lsaquo;</button>';
  const startP = Math.max(1, current - 2), endP = Math.min(total, current + 2);
  for (let i = startP; i <= endP; i++) {
    html += '<button class="page-btn' + (i === current ? ' active' : '') + '" onclick="goSKUPage(' + i + ')">' + i + '</button>';
  }
  html += '<button class="page-btn" onclick="goSKUPage(' + Math.min(total, current + 1) + ')">&rsaquo;</button>';
  html += '<button class="page-btn" onclick="goSKUPage(' + total + ')">&raquo;</button>';
  cont.innerHTML = html;
}

function goSKUPage(p) {
  loadSKUs(p);
}

function sortSKUs(key) {
  if (skuState.sortBy === key) {
    skuState.sortDir = skuState.sortDir === 'asc' ? 'desc' : 'asc';
  } else {
    skuState.sortBy = key;
    skuState.sortDir = 'asc';
  }
  loadSKUs(1);
}

function updateSortIndicators() {
  document.querySelectorAll('#skus-table .sort-ind').forEach(el => {
    el.classList.remove('asc', 'desc');
    if (el.getAttribute('data-key') === skuState.sortBy) {
      el.classList.add(skuState.sortDir);
    }
  });
}

function renderTable(bodyId, data, rowFn, paginationId, key, page) {
  const tbody = document.getElementById(bodyId);
  const total = data.length;
  const totalPages = Math.ceil(total / PAGE_SIZE);
  const currentPage = Math.min(page, Math.max(1, totalPages));
  tablePages[key] = currentPage;
  const start = (currentPage - 1) * PAGE_SIZE;
  const pageData = data.slice(start, start + PAGE_SIZE);
  if (pageData.length === 0) { tbody.innerHTML = '<tr><td colspan="25" class="empty">No data found</td></tr>'; }
  else { tbody.innerHTML = pageData.map(rowFn).join(''); }
  renderPagination(paginationId, currentPage, totalPages, key, data);
}

function renderPagination(id, current, total, key, data) {
  const cont = document.getElementById(id);
  if (!cont) return; // pagination container is optional (e.g. Rice tab scrolls internally)
  if (total <= 1) { cont.innerHTML = '<span class="page-info">' + fmt(data.length) + ' rows</span>'; return; }
  let html = '<span class="page-info">' + fmt(data.length) + ' rows | Page ' + current + ' of ' + total + '</span>';
  html += '<button class="page-btn" data-key="' + key + '" data-page="1" onclick="pageBtnClick(this)">&laquo;</button>';
  html += '<button class="page-btn" data-key="' + key + '" data-page="' + Math.max(1,current-1) + '" onclick="pageBtnClick(this)">&lsaquo;</button>';
  const startP = Math.max(1, current - 2), endP = Math.min(total, current + 2);
  for (let i = startP; i <= endP; i++) {
    html += '<button class="page-btn' + (i===current?' active':'') + '" data-key="' + key + '" data-page="' + i + '" onclick="pageBtnClick(this)">' + i + '</button>';
  }
  html += '<button class="page-btn" data-key="' + key + '" data-page="' + Math.min(total,current+1) + '" onclick="pageBtnClick(this)">&rsaquo;</button>';
  html += '<button class="page-btn" data-key="' + key + '" data-page="' + total + '" onclick="pageBtnClick(this)">&raquo;</button>';
  cont.innerHTML = html;
}

function pageBtnClick(btn) {
  const key = btn.getAttribute('data-key');
  const page = parseInt(btn.getAttribute('data-page'));
  goPage(key, page);
}

function goPage(key, page) {
  tablePages[key] = page;
  // If we have cached data for this table, just re-render (preserves search/sort)
  if (Array.isArray(tableData[key]) && renderFromCache(key)) return;
  // Fallback for tables without cache
  loadTabData();
}

// ─── ROW RENDERERS ─────────────────────────────────────────────────────────────
// ─── Sales/Inv Zone helpers (used across all tabs that show Sales/Inv Ratio) ──
// Target: 45-day cover ≈ 15.6% weekly ratio. Colors reflect distance from that target.
function zoneInfo(ratio, zone) {
  if (ratio == null) return { label: zone || '—', color: 'var(--text2)', bg: 'transparent' };
  if (ratio <= 0) return { label: 'Dead', color: '#f85149', bg: 'rgba(248,81,73,0.18)' };
  if (ratio < 6) return { label: 'Overstocked', color: '#f85149', bg: 'rgba(248,81,73,0.18)' };
  if (ratio < 10) return { label: 'Watch', color: '#e3b341', bg: 'rgba(227,179,65,0.18)' };
  if (ratio < 15.6) return { label: 'Healthy', color: '#7ce38b', bg: 'rgba(63,185,80,0.15)' };
  return { label: 'Excellent', color: '#3fb950', bg: 'rgba(63,185,80,0.25)' };
}
function salesInvRatioCell(r) {
  if (r.salesInvRatio == null) return '<td class="mono">—</td>';
  const zi = zoneInfo(r.salesInvRatio);
  return '<td class="mono" style="color:' + zi.color + ';font-weight:600;">' + fmtN(r.salesInvRatio) + '%</td>';
}
function zoneCell(r) {
  const zi = zoneInfo(r.salesInvRatio, r.salesInvZone);
  return '<td><span style="display:inline-block;padding:2px 8px;border-radius:10px;background:' + zi.bg + ';color:' + zi.color + ';font-size:11px;font-weight:700;white-space:nowrap;">' + esc(zi.label) + '</span></td>';
}

// ─── STANDARD ITEM TABLE (Critical / OOS / Overstock / Aging / Black / Neg / Deadstock) ──
// One column order everywhere, matches SKU Analysis. Optionally appends an Action cell.
// Column order: Area | Store | SKU | Description | Supplier | On Hand | Qty in Cases |
// Inv Value | Sales/Inv Ratio | WTS | Days Cover | P8 Ave/Week | Lost Sales/Wk | ICO |
// PO On Order | Trf On Order | Date Last Ordered | Last Sold | Last Received | Transfer In | Transfer Out | Action?
const STANDARD_ITEM_COLS = ['area','store','skuCode','skuDesc','supplier','onHand','qtyCases','onHandValue','salesInvRatio','weeksToSell','daysCover','p8ave','lostSalesPerWeek','ico','poOrderGR','trfOrderGR','dateLastOrdered','dateLastSold','dateLastReceived','lastTransferIn','lastTransferOut'];
// Generates the <thead><tr>...</tr></thead> markup for any tab using this layout.
function standardItemHeaderHtml(tableId, hasAction) {
  const cols = [
    ['area', 'Area'], ['store', 'Store'], ['skuCode', 'SKU'], ['skuDesc', 'Description'],
    ['supplier', 'Supplier'], ['onHand', 'On Hand'], ['qtyCases', 'Qty in Cases'],
    ['onHandValue', 'Inv Value'], ['salesInvRatio', 'Sales/Inv Ratio'],
    ['weeksToSell', 'WTS'], ['daysCover', 'Days Cover'], ['p8ave', 'P8 Ave/Week'],
    ['lostSalesPerWeek', 'Lost Sales/Wk'], ['ico', 'ICO'],
    ['poOrderGR', 'PO On Order'], ['trfOrderGR', 'Trf On Order'],
    ['dateLastOrdered', 'Date Last Ordered'], ['dateLastSold', 'Last Sold'],
    ['dateLastReceived', 'Last Received'], ['lastTransferIn', 'Transfer In'],
    ['lastTransferOut', 'Transfer Out']
  ];
  let html = cols.map((c, i) =>
    '<th data-field="' + c[0] + '" onclick="sortTable(\\'' + tableId + '\\',' + i + ')">' + c[1] + '</th>'
  ).join('');
  if (hasAction) html += '<th>Action</th>';
  return html;
}
// Renders one <tr> in the standard shape. tabHints lets a tab customize display
// (e.g. Overstock WTS as pre-formatted string, Black shows "Never" for missing Last Sold).
function renderStandardItemRow(r, opts) {
  opts = opts || {};
  const qtyCases = r.qtyCases === 'Per Piece'
    ? '<span style="color:var(--text2);font-style:italic;">Per Piece</span>'
    : (r.qtyCases == null || r.qtyCases === '' ? '—' : fmtN(r.qtyCases));
  // WTS display: some tabs pass a pre-formatted wtsNet override (e.g. Overstock's 'Dead Stock' sentinel)
  let wtsDisplay;
  if (opts.wtsOverride != null) {
    wtsDisplay = opts.wtsOverride;
  } else if (r.weeksToSell == null) {
    wtsDisplay = '—';
  } else if (typeof r.weeksToSell === 'number') {
    wtsDisplay = r.weeksToSell.toFixed(1);
  } else {
    wtsDisplay = String(r.weeksToSell);
  }
  const dc = r.daysCover == null ? '—' : (Math.round(r.daysCover) + 'd');
  const lastSold = r.dateLastSold ? esc(r.dateLastSold) : (opts.neverLabel ? '<span style="color:var(--text2);font-style:italic;">Never</span>' : '—');
  const lastReceived = r.dateLastReceived ? esc(r.dateLastReceived) : '—';
  const onHandCls = (r.onHand != null && r.onHand < 0) ? ' style="color:var(--red-light);font-weight:600;"' : '';
  const lostSalesCell = (r.lostSalesPerWeek != null && r.lostSalesPerWeek > 0)
    ? '<span style="color:var(--red-light);font-weight:600;">₱' + fmtN(r.lostSalesPerWeek) + '</span>'
    : '—';
  const ratioZi = zoneInfo(r.salesInvRatio);
  const ratioCell = r.salesInvRatio == null ? '—'
    : '<span style="color:' + ratioZi.color + ';font-weight:600;">' + fmtN(r.salesInvRatio) + '%</span>';
  let actionCell = '';
  if (opts.hasAction) {
    const cls = opts.actionClass || 'action-review';
    actionCell = '<td><span class="action-badge ' + cls + '">' + esc(r.action || '') + '</span></td>';
  }
  return '<tr>' +
    '<td><span class="badge badge-blue">' + esc(r.area || '') + '</span></td>' +
    '<td>' + esc(r.store || (r.storeNumber + ' - ' + (r.storeName || ''))) + '</td>' +
    '<td class="mono">' + esc(r.skuCode) + '</td>' +
    '<td>' + esc(r.skuDesc) + '</td>' +
    '<td>' + esc(r.supplier) + '</td>' +
    '<td class="mono"' + onHandCls + '>' + fmt(r.onHand) + '</td>' +
    '<td class="mono">' + qtyCases + '</td>' +
    '<td class="mono" style="color:var(--green-bright);">' + (r.onHandValue != null ? '₱' + fmtN(r.onHandValue) : '—') + '</td>' +
    '<td class="mono">' + ratioCell + '</td>' +
    '<td class="mono">' + wtsDisplay + '</td>' +
    '<td class="mono">' + dc + '</td>' +
    '<td class="mono">' + (r.p8ave != null ? fmtN(r.p8ave) : '—') + '</td>' +
    '<td class="mono">' + lostSalesCell + '</td>' +
    '<td class="mono">' + esc(r.ico || '—') + '</td>' +
    '<td class="mono">' + fmt(r.poOrderGR || 0) + '</td>' +
    '<td class="mono">' + fmt(r.trfOrderGR || 0) + '</td>' +
    '<td class="mono">' + (r.dateLastOrdered ? esc(r.dateLastOrdered) : '—') + '</td>' +
    '<td class="mono">' + lastSold + '</td>' +
    '<td class="mono">' + lastReceived + '</td>' +
    '<td class="mono">' + (r.lastTransferIn ? esc(r.lastTransferIn) : '—') + '</td>' +
    '<td class="mono">' + (r.lastTransferOut ? esc(r.lastTransferOut) : '—') + '</td>' +
    actionCell +
  '</tr>';
}


// Tab-specific action-class helpers (used by the standard renderer)
function _criticalActionCls(a) { return a === 'URGENT: Place PO' ? 'action-urgent' : a === 'PO Incoming' ? 'action-po' : 'action-review'; }
function renderCriticalRow(r)        { return renderStandardItemRow(r, { hasAction: true, actionClass: _criticalActionCls(r.action) }); }
function renderOverstockRow(r)       { return renderStandardItemRow(r, { hasAction: true, actionClass: r.action === 'Consider Markdown' ? 'action-markdown' : 'action-monitor', wtsOverride: r.wtsNet }); }
function renderAgingRow(r)           { return renderStandardItemRow(r, { hasAction: true, actionClass: 'action-markdown' }); }
function renderBlackInventoryRow(r)  { return renderStandardItemRow(r, { hasAction: true, actionClass: 'action-urgent', neverLabel: true }); }
function renderNegativeSKURow(r)     { return renderStandardItemRow(r, { hasAction: false }); }
function renderTop300Row(r) {
  const dc = r.daysCover != null ? r.daysCover.toFixed(0) + 'd' : '—';
  const p8 = r.p8ave != null ? fmtN(r.p8ave) : '—';
  const onHand = r.onHand != null ? fmt(r.onHand) : '—';
  const incPO = r.incomingPO != null ? fmt(r.incomingPO) : '—';
  const lostSales = r.lostSalesPerWeek != null ? '₱' + fmtN(r.lostSalesPerWeek) : '—';
  const statusClass = statusClassFor(r.status);
  const onHandStyle = (r.onHand !== null && r.onHand < 0) ? ' style="color:var(--red-light);font-weight:600;"' : '';
  const dcColor = r.daysCover != null && r.daysCover < 7 ? 'color:var(--red-light);' :
                  r.daysCover != null && r.daysCover > 90 ? 'color:var(--yellow-light);' : '';
  const qtyCases = r.qtyCases == null ? '—' : (r.qtyCases === 'Per Piece' ? '<span style="color:var(--text2);font-style:italic;">Per Piece</span>' : fmtN(r.qtyCases));
  return '<tr>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    '<td>' + esc(r.storeName) + '</td>' +
    abcCell(r.abc) +
    '<td class="mono" style="font-weight:700;color:var(--green-bright);">' + (r.rank != null ? '#' + r.rank : '—') + '</td>' +
    '<td class="mono">' + esc(r.sku) + '</td>' +
    '<td>' + esc(r.itemDescription) + '</td>' +
    '<td>' + esc(r.supplier) + '</td>' +
    '<td class="mono"' + onHandStyle + '>' + onHand + '</td>' +
    '<td class="mono">' + qtyCases + '</td>' +
    '<td class="mono">' + (r.aveWklySales != null ? '₱' + fmtN(r.aveWklySales) : '—') + '</td>' +
    '<td class="mono">' + (r.invValue != null ? '₱' + fmtN(r.invValue) : '—') + '</td>' +
    salesInvRatioCell(r) +
    zoneCell(r) +
    '<td class="mono">' + p8 + '</td>' +
    '<td class="mono" style="' + dcColor + '">' + dc + '</td>' +
    '<td><span class="' + statusClass + '">' + esc(r.status) + '</span></td>' +
    '<td class="mono">' + incPO + '</td>' +
    '<td class="mono">' + lostSales + '</td>' +
    '<td class="mono">' + esc(r.ico || '—') + '</td>' +
    '<td class="mono">' + esc(r.dateLastSold) + '</td>' +
    '<td class="mono">' + esc(r.dateLastReceived) + '</td>' +
    '<td class="mono">' + esc(r.lastTransferIn) + '</td>' +
    '<td class="mono">' + esc(r.lastTransferOut) + '</td>' +
    '</tr>';
}
function renderDeadstockRow(r)       { return renderStandardItemRow(r, { hasAction: true, actionClass: 'action-markdown' }); }
function renderOutOfStockRow(r)      { return renderStandardItemRow(r, { hasAction: false }); }

// One-time header standardization — swaps the <thead> of the 7 problem-status tables
// to the SKU-Analysis-aligned column order. Runs at DOMContentLoaded so hard-coded
// HTML thead blocks are replaced before any data renders.
function initStandardHeaders() {
  const spec = [
    { id: 'critical-table',    hasAction: true },
    { id: 'overstock-table',   hasAction: true },
    { id: 'aging-table',       hasAction: true },
    { id: 'blackinv-table',    hasAction: true },
    { id: 'negsku-table',      hasAction: false },
    { id: 'negpromo-table',    hasAction: false },
    { id: 'deadstock-table',   hasAction: true },
    { id: 'outofstock-table',  hasAction: false }
  ];
  for (const s of spec) {
    const tbl = document.getElementById(s.id);
    if (!tbl) continue;
    const thead = tbl.querySelector('thead');
    if (!thead) continue;
    thead.innerHTML = '<tr>' + standardItemHeaderHtml(s.id, s.hasAction) + '</tr>';
  }
}
function renderStoreRow(r) {
  const oo = r.oosCount > 0 ? '<span style="color:var(--red-light);font-weight:600;">' + fmt(r.oosCount) + '</span>' : '0';
  const ci = r.criticalCount > 0 ? '<span style="color:var(--red-light);font-weight:600;">' + fmt(r.criticalCount) + '</span>' : '0';
  const ov = r.overstockCount > 0 ? '<span style="color:var(--yellow-light);">' + fmt(r.overstockCount) + '</span>' : '0';
  const dd = r.deadCount > 0 ? '<span style="color:var(--text2);">' + fmt(r.deadCount) + '</span>' : '0';
  const wts = r.weeksToSell != null ? r.weeksToSell.toFixed(1) : '—';
  const totalOnOrder = (r.totalPoOrder || 0) + (r.totalTrfOrder || 0);
  return '<tr>' +
    '<td class="mono" style="font-weight:600;">' + esc(r.storeNumber) + '</td>' +
    '<td>' + esc(r.storeName) + '</td>' +
    '<td><span class="badge badge-blue">' + esc(r.area) + '</span></td>' +
    '<td class="mono" style="color:var(--green-bright);">₱' + fmtN(r.totalValue) + '</td>' +
    '<td class="mono">' + fmt(r.totalOnHand) + '</td>' +
    '<td class="mono">' + fmt(r.totalSKUs) + '</td>' +
    '<td class="mono">' + wts + '</td>' +
    '<td>' + daysCoverPill(r.daysCover) + '</td>' +
    '<td class="mono">₱' + fmtN(r.totalPoOrder || 0) + '</td>' +
    '<td class="mono">₱' + fmtN(r.totalTrfOrder || 0) + '</td>' +
    '<td class="mono" style="font-weight:600;color:var(--green-bright);">₱' + fmtN(totalOnOrder) + '</td>' +
    '<td>' + oo + '</td>' +
    '<td class="mono" style="color:var(--red-light);font-weight:600;">₱' + fmtN(r.totalLostSales || 0) + '</td>' +
    '<td>' + ci + '</td>' +
    '<td>' + ov + '</td>' +
    '<td>' + dd + '</td>' +
    '</tr>';
}
function renderSupplierRow(r) {
  const oo = r.oosCount > 0 ? '<span style="color:var(--red-light);font-weight:600;">' + fmt(r.oosCount) + '</span>' : '0';
  const ci = r.criticalCount > 0 ? '<span style="color:var(--red-light);font-weight:600;">' + fmt(r.criticalCount) + '</span>' : '0';
  const ov = r.overstockCount > 0 ? '<span style="color:var(--yellow-light);">' + fmt(r.overstockCount) + '</span>' : '0';
  const dd = r.deadCount > 0 ? '<span style="color:var(--text2);">' + fmt(r.deadCount) + '</span>' : '0';
  const wts = r.weeksToSell != null ? r.weeksToSell.toFixed(1) : '—';
  return '<tr>' +
    '<td class="mono">' + esc(r.supplierCode) + '</td>' +
    '<td>' + esc(r.supplierName) + '</td>' +
    '<td class="mono" style="color:var(--green-bright);">₱' + fmtN(r.totalValue) + '</td>' +
    '<td class="mono">' + fmtN(r.totalP8Ave || 0) + '</td>' +
    '<td class="mono">' + fmt(r.totalOnHand) + '</td>' +
    '<td class="mono">' + fmt(r.totalSKUs) + '</td>' +
    '<td class="mono">' + wts + '</td>' +
    '<td>' + daysCoverPill(r.daysCover) + '</td>' +
    '<td>' + oo + '</td>' +
    '<td>' + ci + '</td>' +
    '<td>' + ov + '</td>' +
    '<td>' + dd + '</td>' +
    '</tr>';
}

// ─── TABS ─────────────────────────────────────────────────────────────────────
function showTab(name) {
  ['overview','outofstock','critical','overstock','aging','blackinv','negsku','deadstock','stores','suppliers','skus','top300','ricereview','agingblack','sond','ham','focusbrand','logs'].forEach(t => {
    const el = document.getElementById('tab-' + t);
    if (el) el.style.display = t === name ? '' : 'none';
  });
  // Clear active state on the old horizontal tabs and the new sidebar nav
  document.querySelectorAll('.tab, .nav-item').forEach((el) => { el.classList.remove('active'); });
  document.querySelectorAll('.tab').forEach((el) => {
    if (el.getAttribute('onclick') && el.getAttribute('onclick').includes("'" + name + "'")) el.classList.add('active');
  });
  // Light up the matching sidebar item
  const navItem = document.querySelector('.nav-item[data-tab="' + name + '"]');
  if (navItem) navItem.classList.add('active');
  // On phones, close the slide-over sidebar once the user picks a page
  if (window.matchMedia('(max-width: 860px)').matches) toggleSidebar(false);
  activeTab = name;
  loadTabData();
}

// Sidebar hide/show. On desktop it docks and the icon rail stays visible; on mobile
// it slides over the content with a backdrop so narrow phone screens get the full
// width for tables.
function toggleSidebar(force) {
  const app = document.getElementById('app');
  if (!app) return;
  const mobile = window.matchMedia('(max-width: 860px)').matches;
  const cls = mobile ? 'sidebar-open' : 'sidebar-collapsed';
  const willBe = (typeof force === 'boolean') ? force :
    mobile ? !app.classList.contains('sidebar-open')
           :  !app.classList.contains('sidebar-collapsed');
  app.classList.toggle(cls, willBe);
  try { sessionStorage.setItem('cmnv-sidebar-collapsed', app.classList.contains('sidebar-collapsed') ? '1' : '0'); } catch (e) {}
}
// Remember collapsed state across navigations within a session
(function restoreSidebar(){
  try {
    const app = document.getElementById('app'); if (!app) return;
    if (!window.matchMedia('(max-width: 860px)').matches &&
        sessionStorage.getItem('cmnv-sidebar-collapsed') === '1') app.classList.add('sidebar-collapsed');
  } catch (e) {}
})();

// ─── TABLE SEARCH ─────────────────────────────────────────────────────────────
// Stores current search query per table key (preserved across sort/pagination)
const tableSearch = {};
const tableKeyToId = {
  critical: 'critical-table',
  overstock: 'overstock-table',
  aging: 'aging-table',
  blackinv: 'blackinv-table',
  negsku: 'negsku-table',
  negpromo: 'negpromo-table',
  deadstock: 'deadstock-table',
  outofstock: 'outofstock-table',
  stores: 'stores-table',
  suppliers: 'suppliers-table',
  top300: 'top300-table',
  top300Sir: 'top300-sir-table',
  rice: 'rice-table',
  problemInv: 'problem-inv-table',
  agingblackAging: 'agingblack-aging-table',
  agingblackBlack: 'agingblack-black-table'
};

// Re-render a table from cached data, applying current search filter
function renderFromCache(key) {
  // Tabs that render all rows at once (no pagination — internal scroll)
  if (key === 'rice') { renderRiceBody(); return true; }
  if (key === 'problemInv') { renderProblemInvBody(); return true; }
  if (key === 'top300') { renderTop300Body(); return true; }
  if (key === 'ham') { renderHamBody(); return true; }
  if (key === 'top300Sir') { renderTop300SirBody(); return true; }
  if (key === 'agingblackAging') { renderAgingBlackBody('aging'); return true; }
  if (key === 'agingblackBlack') { renderAgingBlackBody('black'); return true; }
  const tableId = tableKeyToId[key];
  if (!tableId) return false;
  const cfg = getTableConfig(tableId);
  if (!cfg) return false;
  const fullData = tableData[key];
  if (!Array.isArray(fullData)) return false;
  const q = (tableSearch[key] || '').toLowerCase().trim();
  let view = fullData;
  if (q) {
    // Prefer fields declared via data-field on the <th>s (resilient to column add/reorder)
    const ths = document.querySelectorAll('#' + tableId + ' thead th');
    let fields = Array.from(ths).map(th => th.dataset && th.dataset.field).filter(Boolean);
    if (fields.length === 0) fields = cfg.cols;
    view = fullData.filter(r => fields.some(field => {
      if (!field) return false;
      const v = r[field];
      if (v == null) return false;
      return String(v).toLowerCase().includes(q);
    }));
  }
  const bodyId = cfg.pagination.replace('-pagination', '-body');
  renderTable(bodyId, view, cfg.render, cfg.pagination, key, tablePages[key] || 1);
  // Update count badge if exists
  const countEl = document.getElementById(key + '-count');
  if (countEl) countEl.textContent = fmt(view.length);
  return true;
}

function searchTable(tableId, query) {
  const cfg = getTableConfig(tableId);
  if (cfg && Array.isArray(tableData[cfg.key])) {
    tableSearch[cfg.key] = query || '';
    tablePages[cfg.key] = 1;
    renderFromCache(cfg.key);
    return;
  }
  // Fallback for tables without config (Risk Matrix, Supplier Risk, Activity Log)
  const q = (query || '').toLowerCase();
  document.querySelectorAll('#' + tableId + ' tbody tr').forEach(row => {
    row.style.display = row.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
}

// ─── TABLE SORT ───────────────────────────────────────────────────────────────
let sortState = {};
// Maps tableId -> { key (matches tableData / pagination key), columns: [field,...], renderFn, paginationId }
// Field == '' means that column is not sortable. Column order MUST match the <th> order in the table.
function getTableConfig(tableId) {
  const configs = {
    // All 7 problem-status tables use the STANDARD_ITEM_COLS order — matches SKU Analysis.
    'critical-table':   { key: 'critical',   render: renderCriticalRow,       pagination: 'critical-pagination',   cols: STANDARD_ITEM_COLS },
    'overstock-table':  { key: 'overstock',  render: renderOverstockRow,      pagination: 'overstock-pagination',  cols: STANDARD_ITEM_COLS },
    'aging-table':      { key: 'aging',      render: renderAgingRow,          pagination: 'aging-pagination',      cols: STANDARD_ITEM_COLS },
    'blackinv-table':   { key: 'blackinv',   render: renderBlackInventoryRow, pagination: 'blackinv-pagination',   cols: STANDARD_ITEM_COLS },
    'negsku-table':     { key: 'negsku',     render: renderNegativeSKURow,    pagination: 'negsku-pagination',     cols: STANDARD_ITEM_COLS },
    'negpromo-table':   { key: 'negpromo',   render: renderNegativeSKURow,    pagination: 'negpromo-pagination',   cols: STANDARD_ITEM_COLS },
    'deadstock-table':  { key: 'deadstock',  render: renderDeadstockRow,      pagination: 'deadstock-pagination',  cols: STANDARD_ITEM_COLS },
    'outofstock-table': { key: 'outofstock', render: renderOutOfStockRow,     pagination: 'outofstock-pagination', cols: STANDARD_ITEM_COLS },
    'stores-table':     { key: 'stores',     render: renderStoreRow,      pagination: 'stores-pagination',
      cols: ['storeNumber','storeName','area','totalValue','totalOnHand','totalSKUs','weeksToSell','daysCover','oosCount','totalLostSales','criticalCount','overstockCount','deadCount'] },
    'suppliers-table':  { key: 'suppliers',  render: renderSupplierRow,   pagination: 'suppliers-pagination',
      cols: ['supplierCode','supplierName','totalValue','totalP8Ave','totalOnHand','totalSKUs','weeksToSell','daysCover','oosCount','criticalCount','overstockCount','deadCount'] },
    'top300-sir-table': { key: 'top300Sir', render: renderTop300SirRow, pagination: 'top300-sir-pagination',
      cols: ['area','storeName','onHand','qtyCases','aveWklySales','invValue','salesInvRatio','zone','p8ave','daysCover','onOrderTotal'] },
    'top300-table':     { key: 'top300',     render: renderTop300Row,     pagination: 'top300-pagination',
      cols: ['area','storeName','abc','rank','sku','itemDescription','supplier','onHand','qtyCases','aveWklySales','invValue','salesInvRatio','salesInvZone','p8ave','daysCover','status','incomingPO','lostSalesPerWeek','ico','dateLastSold','dateLastReceived','lastTransferIn','lastTransferOut'] },
    'ham-table':        { key: 'ham',        render: renderHamRow,        pagination: 'ham-pagination',
      cols: ['area','storeName','abc','sku','itemDescription','supplier','onHand','qtyCases','aveWklySales','invValue','salesInvRatio','salesInvZone','p8ave','daysCover','status','incomingPO','lostSalesPerWeek','ico','dateLastSold','dateLastReceived','lastTransferIn','lastTransferOut'] },
    'rice-table':       { key: 'rice',       render: renderRiceRow,       pagination: 'rice-pagination',
      cols: ['priority','area','store','skuCode','upc','skuDesc','supplier','onHand','avgDailySales','daysCover','stockStatus','incomingStatus','incomingQty','dateLastOrdered','action'] },
    'problem-inv-table': { key: 'problemInv', render: renderProblemInvRow, pagination: 'problem-inv-pagination',
      cols: ['storeNumber','storeName','area','blackCount','blackOnHand','blackValue','agingCount','agingOnHand','agingValue','overstockCount','overstockOnHand','overstockValue','totalProblemValue'] },
    'agingblack-aging-table': { key: 'agingblackAging', render: renderAgingBlackRow, pagination: 'agingblack-aging-pagination',
      cols: ['area','store','skuCode','skuDesc','supplier','qtyCases','onHandValue','weeksToSell','p8ave','dateLastReceived','dateLastSold','actionPlan'] },
    'agingblack-black-table': { key: 'agingblackBlack', render: renderAgingBlackRow, pagination: 'agingblack-black-pagination',
      cols: ['area','store','skuCode','skuDesc','supplier','qtyCases','onHandValue','weeksToSell','p8ave','dateLastReceived','dateLastSold'] }
  };
  return configs[tableId];
}

function sortTable(tableId, colIndex) {
  const cfg = getTableConfig(tableId);
  if (!cfg) return;
  // Prefer data-field on the actual <th> (resilient to column add/reorder).
  // Falls back to cfg.cols[colIndex] for tables that haven't migrated yet.
  const ths = document.querySelectorAll('#' + tableId + ' thead th');
  const th = ths[colIndex];
  const field = (th && th.dataset && th.dataset.field) || cfg.cols[colIndex];
  if (!field) return;
  const data = tableData[cfg.key];
  if (!Array.isArray(data) || data.length === 0) return;
  const stateKey = tableId + '_' + colIndex;
  const asc = sortState[stateKey] !== true;
  sortState[stateKey] = asc;
  // Reset other column states for this table so only one column shows sorted
  Object.keys(sortState).forEach(k => { if (k.startsWith(tableId + '_') && k !== stateKey) delete sortState[k]; });
  // Sort full dataset
  data.sort((a, b) => {
    let av = a[field], bv = b[field];
    // Handle wtsNet "Dead Stock" string for overstock — treat as Infinity so it goes to extremes
    if (av === 'Dead Stock') av = Infinity;
    if (bv === 'Dead Stock') bv = Infinity;
    // Nulls always at bottom regardless of direction
    const aNull = (av == null || av === '');
    const bNull = (bv == null || bv === '');
    if (aNull && bNull) return 0;
    if (aNull) return 1;
    if (bNull) return -1;
    // Try numeric coercion
    const an = (typeof av === 'number') ? av : parseFloat(String(av).replace(/[₱,]/g, ''));
    const bn = (typeof bv === 'number') ? bv : parseFloat(String(bv).replace(/[₱,]/g, ''));
    const aNum = !isNaN(an);
    const bNum = !isNaN(bn);
    // If either side is numeric, sort numerically and push non-numeric values
    // (e.g. "Per Piece", "N/A", text labels) to the bottom regardless of direction.
    if (aNum && bNum) return asc ? an - bn : bn - an;
    if (aNum) return -1;
    if (bNum) return 1;
    return asc ? String(av).localeCompare(String(bv)) : String(bv).localeCompare(String(av));
  });
  // Reset to page 1 and re-render (renderFromCache will reapply current search)
  tablePages[cfg.key] = 1;
  renderFromCache(cfg.key);
}

// ─── EXPORT ───────────────────────────────────────────────────────────────────
function exportData(type) {
  // Maps type → tab key for tableData/tableSearch lookups
  const typeToKey = {
    critical: 'critical', overstock: 'overstock', aging: 'aging',
    blackinventory: 'blackinv', deadstock: 'deadstock', outofstock: 'outofstock',
    stores: 'stores', suppliers: 'suppliers'
  };
  const key = typeToKey[type] || type;
  // Build URL with filters + tab-specific search
  const params = new URLSearchParams(activeFilters);
  if (authToken) params.set('token', authToken);
  const search = tableSearch && tableSearch[key] ? tableSearch[key] : '';
  if (search) params.set('search', search);
  const url = '/api/export/' + type + '?' + params.toString();
  // Trigger download via hidden link (better than window.open which can be blocked)
  const a = document.createElement('a');
  a.href = url;
  a.download = '';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

async function exportSKUsExcel() {
  const btn = document.getElementById('sku-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    // Merge all params: top filter bar + search + status + sort + token
    const params = new URLSearchParams(activeFilters);
    if (authToken) params.set('token', authToken);
    const search = document.getElementById('sku-search-input').value || '';
    const status = document.getElementById('sku-status-filter').value || '';
    if (search) params.set('search', search);
    if (status) params.set('status', status);
    if (skuState && skuState.sortBy) params.set('sortBy', skuState.sortBy);
    if (skuState && skuState.sortDir) params.set('sortDir', skuState.sortDir);
    const url = '/api/export-skus-xlsx?' + params.toString();
    // Trigger download via hidden link (handles browser pop-up blockers better than window.open)
    const a = document.createElement('a');
    a.href = url;
    a.download = '';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } catch (e) {
    alert('Export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800);
  }
}

async function exportNegativeSKUsExcel() {
  const btn = document.getElementById('negsku-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    const url = '/api/export-negativeskus-xlsx' + filterQuery();
    const a = document.createElement('a');
    a.href = url;
    a.download = '';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } catch (e) {
    alert('Export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800);
  }
}

async function exportTop300Excel() {
  const btn = document.getElementById('top300-export-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Generating...'; btn.disabled = true; }
  try {
    const url = '/api/export-top300-xlsx' + filterQuery();
    const a = document.createElement('a');
    a.href = url;
    a.download = '';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } catch (e) {
    alert('Export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800);
  }
}

// Lazy-load html2canvas on first click (avoids loading ~150KB on every page load).
function loadHtml2Canvas() {
  if (window.html2canvas) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = 'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js';
    s.onload = resolve;
    s.onerror = () => reject(new Error('Failed to load image capture library'));
    document.head.appendChild(s);
  });
}
// Risk-matrix PNG colour bands — match the on-screen pill colours
// Returns [fill, text, dotEmoji] so the PNG mirrors the live table's look.
// Same thresholds the live app's riskPill() uses: >high red, >=med amber, else green.
function _riskPill(p, which) {
  if (p == null) return ['#eceff1', '#546e7a', ''];
  const thr = which === 'critical' ? [10, 5]
            : which === 'oos'     ? [7, 3]
            : which === 'over'    ? [20, 10]
            : /* dead */            [7, 3];
  if (p > thr[0]) return ['#f8c7cc', '#b71c1c', '#e53935']; // red
  if (p >= thr[1]) return ['#f9d692', '#8d6e00', '#f5b301']; // amber
  return ['#c8e6c9', '#1b5e20', '#2e7d32']; // green
}
function _riskPillDC(d) {
  if (d == null) return ['#eceff1', '#546e7a', ''];
  if (d < 7 || d > 90) return ['#f8c7cc', '#b71c1c', '#e53935'];
  if (d < 15 || d > 60) return ['#f9d692', '#8d6e00', '#f5b301'];
  return ['#c8e6c9', '#1b5e20', '#2e7d32'];
}
function _pillCell(text, pill, tdBase) {
  const [bg, fg, dotColor] = pill;
  const pillStyle = 'display:inline-block;background:' + bg + ';color:' + fg + ';border-radius:999px;padding:4px 14px;font-weight:700;font-size:12px;min-width:60px;text-align:center;';
  const dot = dotColor ? '<span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:' + dotColor + ';margin-right:6px;vertical-align:middle;"></span>' : '';
  return '<td style="' + tdBase + 'text-align:center;">' +
    '<span style="' + pillStyle + '">' + dot + '<span style="vertical-align:middle;">' + text + '</span></span>' +
  '</td>';
}

async function exportSupplierRiskPNG() {
  const btn = document.getElementById('supplier-risk-png-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Capturing...'; btn.disabled = true; }
  try {
    await loadHtml2Canvas();
    if (!supplierRiskData || !supplierRiskData.length) throw new Error('No data loaded');
    const HDR = '#0d3321';
    const BODY = '#f4f0e4';
    const fmt = (n) => n == null ? '—' : Number(n).toLocaleString('en-US');
    const fmtP = (p) => p == null ? '—' : (Number(p).toFixed(1) + '%');
    const th  = 'color:#fff;background:' + HDR + ';padding:12px 14px;font-weight:600;font-size:12px;letter-spacing:0.08em;text-transform:uppercase;text-align:left;border-bottom:1px solid rgba(255,255,255,0.1);';
    const thN = th + 'text-align:right;';
    const thC = th + 'text-align:center;';
    const td  = 'padding:10px 14px;font-size:13px;color:#1f2328;background:' + BODY + ';border-bottom:1px solid #e3ddc8;';
    const tdN = td + 'text-align:right;font-family:ui-monospace,Consolas,monospace;';
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const storeCode = (activeFilters && activeFilters.store || '').toString().trim();
    let scope = 'CAMANAVA';
    if (storeCode) {
      const match = (tableData && tableData.stores || []).find(s => String(s.storeNumber) === storeCode);
      scope = match ? storeCode + ' - ' + match.storeName : storeCode;
    }
    const catsLabel = supplierRiskAllCats ? 'All categories' : RISK_MATRIX_CATEGORIES;
    const headers = [
      ['Supplier', th],['SKUs', thN],['Inv Value', thN],['P8 Ave/Week', thN],
      ['Days Cover', thC],['Critical %', thC],['OOS %', thC],
      ['Overstock %', thC],['Dead %', thC],['Lost Sales/Wk', thN]
    ];
    const bodyRows = supplierRiskData.map(s => '<tr>' +
      '<td style="' + td + 'font-weight:500;letter-spacing:0.02em;">' + esc(s.supplierName || '') + '</td>' +
      '<td style="' + tdN + '">' + fmt(s.totalSKUs) + '</td>' +
      '<td style="' + tdN + 'color:#1B5E20;font-weight:700;">₱' + fmt(Math.round(s.totalValue || 0)) + '</td>' +
      '<td style="' + tdN + '">' + fmt(Math.round(s.totalP8Ave || 0)) + '</td>' +
      _pillCell(s.daysCover == null ? '—' : Math.round(s.daysCover) + 'd', _riskPillDC(s.daysCover), td) +
      _pillCell(fmtP(s.criticalPct), _riskPill(s.criticalPct, 'critical'), td) +
      _pillCell(fmtP(s.oosPct), _riskPill(s.oosPct, 'oos'), td) +
      _pillCell(fmtP(s.overstockPct), _riskPill(s.overstockPct, 'over'), td) +
      _pillCell(fmtP(s.deadPct), _riskPill(s.deadPct, 'dead'), td) +
      '<td style="' + tdN + 'color:#B71C1C;font-weight:700;">₱' + fmt(Math.round(s.totalLostSales || 0)) + '</td>' +
    '</tr>').join('');
    const wrap = document.createElement('div');
    wrap.style.cssText = 'position:fixed;left:-20000px;top:0;background:#fff;padding:0;font-family:system-ui,-apple-system,Segoe UI,sans-serif;';
    wrap.innerHTML =
      '<div style="background:#fff;padding:14px 18px 10px;border-bottom:1px solid #e3ddc8;">' +
        '<div style="font-size:16px;font-weight:700;color:#1f2328;letter-spacing:0.02em;">📊 ' + esc(scope) + ' Supplier Risk Matrix</div>' +
        '<div style="font-size:11px;color:#6b6b6b;margin-top:4px;">As of ' + today + '  &middot;  Categories: ' + esc(catsLabel) + '  &middot;  ' + supplierRiskData.length + ' suppliers</div>' +
      '</div>' +
      '<table style="border-collapse:collapse;width:100%;background:' + BODY + ';">' +
        '<thead><tr>' + headers.map(([h, s]) => '<th style="' + s + '">' + esc(h) + '</th>').join('') + '</tr></thead>' +
        '<tbody>' + bodyRows + '</tbody>' +
      '</table>';
    document.body.appendChild(wrap);
    try {
      const canvas = await window.html2canvas(wrap, { backgroundColor: '#ffffff', scale: 2, useCORS: true, logging: false });
      canvas.toBlob(blob => {
        if (!blob) { alert('Could not build image'); return; }
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        const today2 = new Date().toISOString().split('T')[0];
        const safeScope = scope.replace(/[^A-Za-z0-9 _-]/g, '').replace(/\\s+/g, '_');
        a.href = url;
        a.download = safeScope + '_Supplier_Risk_' + today2 + '.png';
        document.body.appendChild(a); a.click(); a.remove();
        URL.revokeObjectURL(url);
      }, 'image/png');
    } finally {
      document.body.removeChild(wrap);
    }
  } catch (e) {
    alert('PNG export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig || '📷 Export PNG'; btn.disabled = false; } }, 800);
  }
}

async function exportStoreRiskPNG() {
  const btn = document.getElementById('store-risk-png-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Capturing...'; btn.disabled = true; }
  try {
    await loadHtml2Canvas();
    if (!riskMatrixData || !riskMatrixData.length) throw new Error('No data loaded');
    const HDR = '#0d3321';
    const BODY = '#f4f0e4';
    const fmt = (n) => n == null ? '—' : Number(n).toLocaleString('en-US');
    const fmtP = (p) => p == null ? '—' : (Number(p).toFixed(1) + '%');
    const th  = 'color:#fff;background:' + HDR + ';padding:12px 14px;font-weight:600;font-size:12px;letter-spacing:0.08em;text-transform:uppercase;text-align:left;border-bottom:1px solid rgba(255,255,255,0.1);';
    const thN = th + 'text-align:right;';
    const thC = th + 'text-align:center;';
    const td  = 'padding:10px 14px;font-size:13px;color:#1f2328;background:' + BODY + ';border-bottom:1px solid #e3ddc8;';
    const tdN = td + 'text-align:right;font-family:ui-monospace,Consolas,monospace;';
    const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });
    const scope = 'CAMANAVA';
    const headers = [
      ['Store #', th],['Store Name', th],['Area', th],['SKUs', thN],
      ['Days Cover', thC],['Critical %', thC],['OOS %', thC],
      ['Overstock %', thC],['Dead %', thC],['Lost Sales/Wk', thN]
    ];
    const bodyRows = riskMatrixData.map(s => '<tr>' +
      '<td style="' + td + 'font-family:ui-monospace,Consolas,monospace;">' + esc(s.storeNumber) + '</td>' +
      '<td style="' + td + '">' + esc(s.storeName || '') + '</td>' +
      '<td style="' + td + 'font-weight:500;">' + esc(s.area || '') + '</td>' +
      '<td style="' + tdN + '">' + fmt(s.totalSKUs) + '</td>' +
      _pillCell(s.daysCover == null ? '—' : Math.round(s.daysCover) + 'd', _riskPillDC(s.daysCover), td) +
      _pillCell(fmtP(s.criticalPct), _riskPill(s.criticalPct, 'critical'), td) +
      _pillCell(fmtP(s.oosPct), _riskPill(s.oosPct, 'oos'), td) +
      _pillCell(fmtP(s.overstockPct), _riskPill(s.overstockPct, 'over'), td) +
      _pillCell(fmtP(s.deadPct), _riskPill(s.deadPct, 'dead'), td) +
      '<td style="' + tdN + 'color:#B71C1C;font-weight:700;">₱' + fmt(Math.round(s.totalLostSales || 0)) + '</td>' +
    '</tr>').join('');
    const wrap = document.createElement('div');
    wrap.style.cssText = 'position:fixed;left:-20000px;top:0;background:#fff;padding:0;font-family:system-ui,-apple-system,Segoe UI,sans-serif;';
    wrap.innerHTML =
      '<div style="background:#fff;padding:14px 18px 10px;border-bottom:1px solid #e3ddc8;">' +
        '<div style="font-size:16px;font-weight:700;color:#1f2328;letter-spacing:0.02em;">📊 ' + scope + ' Store Risk Matrix</div>' +
        '<div style="font-size:11px;color:#6b6b6b;margin-top:4px;">As of ' + today + '  &middot;  Categories: ' + RISK_MATRIX_CATEGORIES + '  &middot;  ' + riskMatrixData.length + ' stores</div>' +
      '</div>' +
      '<table style="border-collapse:collapse;width:100%;background:' + BODY + ';">' +
        '<thead><tr>' + headers.map(([h, s]) => '<th style="' + s + '">' + esc(h) + '</th>').join('') + '</tr></thead>' +
        '<tbody>' + bodyRows + '</tbody>' +
      '</table>';
    document.body.appendChild(wrap);
    try {
      const canvas = await window.html2canvas(wrap, { backgroundColor: '#ffffff', scale: 2, useCORS: true, logging: false });
      canvas.toBlob(blob => {
        if (!blob) { alert('Could not build image'); return; }
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        const today2 = new Date().toISOString().split('T')[0];
        a.href = url;
        a.download = 'CAMANAVA_Store_Risk_' + today2 + '.png';
        document.body.appendChild(a); a.click(); a.remove();
        URL.revokeObjectURL(url);
      }, 'image/png');
    } finally {
      document.body.removeChild(wrap);
    }
  } catch (e) {
    alert('PNG export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig || '📷 Export PNG'; btn.disabled = false; } }, 800);
  }
}

async function exportTop300AnalyticsJPG() {
  const btn = document.getElementById('top300-jpg-btn');
  const orig = btn ? btn.innerHTML : null;
  if (btn) { btn.innerHTML = '⏳ Capturing...'; btn.disabled = true; }
  try {
    await loadHtml2Canvas();
    const el = document.getElementById('top300-analytics-capture');
    if (!el) throw new Error('Analytics section not found');
    // Match the app's dark theme background so the JPG doesn't have a white halo.
    const bg = getComputedStyle(document.body).backgroundColor || '#0d1117';
    const canvas = await window.html2canvas(el, {
      backgroundColor: bg,
      scale: 2,          // sharper, especially for phones re-sharing to Messenger
      useCORS: true,
      logging: false
    });
    canvas.toBlob(blob => {
      if (!blob) { alert('Could not build image'); return; }
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const today = new Date().toISOString().split('T')[0];
      a.href = url;
      a.download = 'Top300_SKU_Blitz_Analytics_' + today + '.jpg';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }, 'image/jpeg', 0.92);
  } catch (e) {
    alert('JPG export failed: ' + e.message);
  } finally {
    setTimeout(() => { if (btn) { btn.innerHTML = orig; btn.disabled = false; } }, 800);
  }
}

// ─── REFRESH ──────────────────────────────────────────────────────────────────
async function triggerRefresh() {
  document.getElementById('status-text').textContent = 'Refresh triggered...';
  await fetch('/api/refresh', { method:'POST' });
  await sleep(2000);
  await updateStatus();
  await loadAll();
}

// ─── UTILS ────────────────────────────────────────────────────────────────────
function fmt(n) { return (n||0).toLocaleString(); }
// ABC badge cell — colored per class. A = green (top contributors), B = amber, C = gray/dim.
function abcCell(abc) {
  const c = (abc || 'C').toString().toUpperCase();
  const styles = {
    A: 'background:rgba(63,185,80,0.20);color:#3fb950;',
    B: 'background:rgba(227,179,65,0.18);color:#e3b341;',
    C: 'background:rgba(139,148,158,0.20);color:#8b949e;'
  };
  const style = styles[c] || styles.C;
  return '<td><span style="display:inline-block;padding:2px 8px;border-radius:10px;font-size:10px;font-weight:700;' + style + '">' + c + '</span></td>';
}
// Map a status label (from backend statusLabel()) to the CSS class used for the pill
function statusClassFor(label) {
  switch ((label || '').toString()) {
    case 'Critical':               return 'status-critical';
    case 'OOS':                    return 'status-oos';
    case 'Negative Stock':         return 'status-negative';
    case 'Overstock':              return 'status-overstock';
    case 'Aging':                  return 'status-aging';
    case 'Black Inventory':        return 'status-black';
    case 'P8 Weeks No Sales':      return 'status-p8';
    case 'Dead Stock':             return 'status-dead';
    case 'Idle':                   return 'status-idle';
    case 'Promo Items':            return 'status-excluded';
    case 'Well Stocked':           return 'status-wellstocked';
    case 'Healthy':                return 'status-healthy';
    case 'Not Found':              return 'status-idle';
    case 'Undetermined':           return 'status-normal';
    default:                       return 'status-normal';
  }
}
function fmtN(n) { return (Math.round(n*100)/100).toLocaleString(undefined,{minimumFractionDigits:0,maximumFractionDigits:2}); }
function fmtM(n) {
  if (n >= 1e9) return (n/1e9).toFixed(2) + 'B';
  if (n >= 1e6) return (n/1e6).toFixed(2) + 'M';
  if (n >= 1e3) return (n/1e3).toFixed(1) + 'K';
  return n.toFixed(0);
}
function esc(s) {
  return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// ─── THEME (Light / Dark) ────────────────────────────────────────────────────
// Applies at page load: reads saved preference from localStorage; falls back to
// the OS-level prefers-color-scheme media query. Toggle in header swaps + saves.
// Theme functions remain as no-ops so no stray reference from older code throws.
// The corporate palette is now the single theme; no light/dark swap.
function applyTheme() {}
function initTheme() {}
function toggleTheme() {
  const current = (document.documentElement.getAttribute('data-theme') || 'dark');
  const next = current === 'light' ? 'dark' : 'light';
  try { localStorage.setItem('camanava_theme', next); } catch (e) {}
  applyTheme(next);
}

// ─── START ────────────────────────────────────────────────────────────────────
function startInit() {
  // Apply saved / system-preferred theme BEFORE any render so there's no flash
  try { initTheme(); } catch (e) { console.warn('initTheme failed:', e); }
  // Standardize the 7 problem-status table headers to the SKU Analysis column order
  try { initStandardHeaders(); } catch (e) { console.warn('initStandardHeaders failed:', e); }
  init().catch(function(e) {
    console.error('Init error:', e);
    const loading = document.getElementById('loading-overlay');
    const login = document.getElementById('login-screen');
    if (loading) loading.style.display = 'none';
    if (login) login.style.display = 'flex';
  });
  // Fallback: if after 3s nothing is visible, force show login
  setTimeout(function() {
    const login = document.getElementById('login-screen');
    const app = document.getElementById('app');
    const loading = document.getElementById('loading-overlay');
    if (login && app && loading) {
      const anyVisible = (login.style.display && login.style.display !== 'none')
        || (app.style.display && app.style.display !== 'none');
      // If loading still showing OR nothing visible, force show login
      if (!anyVisible && loading.style.display !== 'none') {
        // still loading is OK
      } else if (!anyVisible) {
        login.style.display = 'flex';
      }
    }
  }, 3000);
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', startInit);
} else {
  startInit();
}

// ─── AI ASK ────────────────────────────────────────────────────────────────
let briefAbort = null;
let briefTimer = null;
function loadMorningBrief(force) {
  const body = document.getElementById('ai-brief-body');
  const timeEl = document.getElementById('ai-brief-time');
  const cacheKey = 'ai-brief-' + ((activeFilters && activeFilters.area) || 'ALL') + '-' + new Date().toISOString().slice(0,10);
  if (!force) {
    const cached = sessionStorage.getItem(cacheKey);
    if (cached) {
      const p = JSON.parse(cached);
      body.textContent = p.answer;
      timeEl.textContent = 'as of ' + new Date(p.generatedAt).toLocaleTimeString();
      return;
    }
  }
  // Cancel any in-flight brief request from a prior refresh
  if (briefAbort) { try { briefAbort.abort(); } catch(e){} }
  if (briefTimer) { clearInterval(briefTimer); briefTimer = null; }
  briefAbort = new AbortController();
  const t0 = Date.now();
  body.textContent = '⏳ Generating brief... (0s)';
  timeEl.textContent = '';
  const HARD_TIMEOUT = 60000;
  briefTimer = setInterval(() => {
    const s = Math.floor((Date.now() - t0) / 1000);
    body.textContent = '⏳ Generating brief... (' + s + 's)' + (s > 20 ? ' — taking longer than usual' : '');
  }, 1000);
  const timeoutId = setTimeout(() => {
    if (briefAbort) { try { briefAbort.abort(); } catch(e){} }
    clearInterval(briefTimer); briefTimer = null;
    body.textContent = '⚠️ Timed out after 60s. Tap Refresh to retry, or check ANTHROPIC_API_KEY on Railway.';
  }, HARD_TIMEOUT);
  const areaQS = (activeFilters && activeFilters.area) ? '&area=' + encodeURIComponent(activeFilters.area) : '';
  const url = '/api/morning-brief' + tokenParam('?') + areaQS;
  fetch(url, { signal: briefAbort.signal }).then(r => r.json()).then(d => {
    clearTimeout(timeoutId);
    clearInterval(briefTimer); briefTimer = null; briefAbort = null;
    if (d.error) { body.textContent = '⚠️ ' + d.error; return; }
    body.textContent = d.answer;
    timeEl.textContent = 'as of ' + new Date(d.generatedAt).toLocaleTimeString() + ' (' + Math.floor((Date.now()-t0)/1000) + 's)';
    sessionStorage.setItem(cacheKey, JSON.stringify(d));
  }).catch(e => {
    clearInterval(briefTimer); briefTimer = null;
    if (e.name === 'AbortError') return; // silent — user refreshed or timed out
    body.textContent = '⚠️ ' + e.message;
  });
}

function openAskDialog() {
  document.getElementById('ai-ask-dialog').style.display = 'flex';
  setTimeout(() => document.getElementById('ai-ask-input').focus(), 100);
}
function closeAskDialog() { document.getElementById('ai-ask-dialog').style.display = 'none'; }
let askAbort = null;
let askTimer = null;
function submitAskQuestion() {
  const input = document.getElementById('ai-ask-input');
  const answerEl = document.getElementById('ai-ask-answer');
  const q = input.value.trim();
  if (!q) return;
  // Cancel any previous in-flight question
  if (askAbort) { try { askAbort.abort(); } catch(e){} }
  if (askTimer) { clearInterval(askTimer); askTimer = null; }
  askAbort = new AbortController();
  const t0 = Date.now();
  answerEl.innerHTML = '<div style="color:var(--text2);">⏳ Thinking... (0s)</div>';
  askTimer = setInterval(() => {
    const s = Math.floor((Date.now() - t0) / 1000);
    answerEl.innerHTML = '<div style="color:var(--text2);">⏳ Thinking... (' + s + 's)</div>';
  }, 1000);
  const askTimeoutId = setTimeout(() => {
    if (askAbort) { try { askAbort.abort(); } catch(e){} }
    clearInterval(askTimer); askTimer = null;
    answerEl.innerHTML = '<div style="color:var(--red-light);">⚠️ Timed out after 60s. Check Railway logs for the [ask] error line.</div>';
  }, 60000);
  fetch('/api/ask' + tokenParam('?'), {
    method: 'POST',
    signal: askAbort.signal,
    headers: { 'content-type': 'application/json', 'x-auth-token': authToken || '' },
    body: JSON.stringify({ question: q, area: (activeFilters && activeFilters.area) || null, token: authToken || '' })
  }).then(r => r.json()).then(d => {
    clearTimeout(askTimeoutId); clearInterval(askTimer); askTimer = null; askAbort = null;
    if (d.error) { answerEl.innerHTML = '<div style="color:var(--red-light);">⚠️ ' + d.error + '</div>'; return; }
    const secs = Math.floor((Date.now() - t0) / 1000);
    const scope = '<div style="font-size:10px;color:var(--text2);margin-bottom:6px;">' + (d.area ? 'Scope: ' + d.area + ' &middot; ' : '') + secs + 's</div>';
    answerEl.innerHTML = scope + '<div style="white-space:pre-wrap;line-height:1.6;">' + esc(d.answer) + '</div>';
  }).catch(e => {
    clearTimeout(askTimeoutId); clearInterval(askTimer); askTimer = null;
    if (e.name === 'AbortError') return;
    answerEl.innerHTML = '<div style="color:var(--red-light);">⚠️ ' + e.message + '</div>';
  });
}
function askQuick(q) {
  document.getElementById('ai-ask-input').value = q;
  submitAskQuestion();
}
function clearAskInput() {
  const input = document.getElementById('ai-ask-input');
  input.value = '';
  input.focus();
  document.getElementById('ai-ask-answer').innerHTML = '<div style="color:var(--text2);font-size:12px;">Ask anything about your currently-filtered inventory. Answers scope to the current area filter.</div>';
}

// Register the service worker so the dashboard can be installed to a phone home screen.
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch(e => console.warn('[PWA] SW failed:', e.message));
  });
}

// Show which build Railway is actually serving, right on the brief card.
function showBuildStamp() {
  const el = document.getElementById('ai-brief-build');
  if (!el) return;
  fetch('/api/version').then(r => r.json()).then(v => {
    if (!v || !v.build) { el.textContent = 'build: OLD (no /api/version)'; el.style.color = 'var(--red-light)'; return; }
    el.textContent = 'build ' + v.build + ' · N=' + v.aiTopN + ' · key ' + (v.apiKeySet ? 'set' : 'MISSING');
    el.style.color = v.apiKeySet ? 'var(--text2)' : 'var(--red-light)';
  }).catch(() => { el.textContent = 'build: OLD (no /api/version)'; el.style.color = 'var(--red-light)'; });
}

// Auto-load brief on first Overview show — admin only, after login is settled
document.addEventListener('DOMContentLoaded', () => {
  setTimeout(showBuildStamp, 1200);
  setTimeout(() => {
    if (currentUser && currentUser.aiAllowed && document.getElementById('ai-brief-body')) {
      loadMorningBrief(false);
    }
  }, 1500);
});

</script>

<!-- AI FLOATING BUTTON + DIALOG -->
<style>
  #ai-ask-fab { position: fixed; bottom: 20px; right: 20px; width: 56px; height: 56px; border-radius: 50%; background: linear-gradient(135deg, #58a6ff, #2f6feb); color: white; border: none; box-shadow: 0 4px 16px rgba(88,166,255,0.4); font-size: 24px; cursor: pointer; z-index: 9998; display:flex; align-items:center; justify-content:center; }
  #ai-ask-fab:active { transform: scale(0.95); }
  #ai-ask-dialog { display:none; position: fixed; inset: 0; background: rgba(0,0,0,0.5); z-index: 9999; align-items: flex-end; justify-content: center; }
  #ai-ask-sheet { background: var(--bg1, #0d1117); width: 100%; max-width: 640px; max-height: 85vh; border-radius: 16px 16px 0 0; padding: 16px; display:flex; flex-direction:column; box-shadow: 0 -8px 32px rgba(0,0,0,0.4); border-top: 1px solid var(--border, #30363d); }
  #ai-ask-sheet h3 { margin: 0 0 12px; font-size: 16px; display:flex; justify-content:space-between; align-items:center; }
  #ai-ask-input { width: 100%; padding: 12px; border-radius: 8px; border: 1px solid var(--border,#30363d); background: var(--bg2,#161b22); color: var(--text1,#c9d1d9); font-size: 15px; box-sizing:border-box; }
  #ai-ask-answer { flex: 1; overflow-y: auto; margin-top: 12px; padding: 12px; background: var(--bg2,#161b22); border-radius: 8px; font-size: 13px; min-height: 100px; max-height: 45vh; }
  .ai-quick-chips { display:flex; flex-wrap:wrap; gap: 6px; margin-top: 8px; }
  .ai-quick-chips button { font-size: 11px; padding: 6px 10px; border-radius: 14px; border: 1px solid var(--border,#30363d); background: transparent; color: var(--text2,#8b949e); cursor: pointer; }
  .ai-quick-chips button:active { background: var(--bg2,#161b22); }
  @media (max-width: 640px) { #ai-ask-fab { bottom: 14px; right: 14px; } }
</style>

<button id="ai-ask-fab" onclick="openAskDialog()" title="Ask AI about your inventory" aria-label="Ask AI">💬</button>

<div id="ai-ask-dialog" onclick="if(event.target===this)closeAskDialog()">
  <div id="ai-ask-sheet">
    <h3>🤖 Ask AI <button class="btn btn-sm" onclick="closeAskDialog()">✕</button></h3>
    <div style="display:flex;gap:6px;">
      <input id="ai-ask-input" type="text" placeholder="e.g., which stores are worst today?" onkeydown="if(event.key==='Enter')submitAskQuestion()" style="flex:1;" />
      <button class="btn btn-sm" onclick="clearAskInput()" title="Clear message" style="padding:0 12px;background:var(--bg2,#161b22);color:var(--text2,#8b949e);border:1px solid var(--border,#30363d);font-size:16px;border-radius:8px;">✕</button>
      <button class="btn btn-sm" onclick="submitAskQuestion()" style="padding:0 18px;background:linear-gradient(135deg,#58a6ff,#2f6feb);color:white;border:none;font-weight:600;font-size:14px;border-radius:8px;">Send</button>
    </div>
    <div class="ai-quick-chips">
      <button onclick="askQuick('Which stores are worst today?')">Worst stores</button>
      <button onclick="askQuick('Anything urgent I should act on?')">Anything urgent?</button>
      <button onclick="askQuick('Summarize inventory status for my boss.')">Boss summary</button>
      <button onclick="askQuick('Which SKUs need emergency reorder?')">Emergency reorders</button>
    </div>
    <div id="ai-ask-answer"><div style="color:var(--text2);font-size:12px;">Ask anything about your currently-filtered inventory. Answers scope to the current area filter.</div></div>
  </div>
</div>

</body>
</html>`);
});


// ─── START SERVER ─────────────────────────────────────────────────────────────
app.listen(PORT, () => {
  console.log(`[Server] CAMANAVA Inventory Dashboard running on port ${PORT}`);
  if (!GOOGLE_CLIENT_EMAIL || !GOOGLE_PRIVATE_KEY || !GDRIVE_FOLDER_ID) {
    console.warn('[Server] WARNING: Missing Google Drive env vars. Set GOOGLE_CLIENT_EMAIL, GOOGLE_PRIVATE_KEY, GDRIVE_FOLDER_ID');
  } else {
    console.log('[Server] Starting initial data load...');
    loadUsersEarly();     // small file — makes sign-in available in seconds
    refreshData(true);    // big file — runs in parallel
    loadSondData();       // SOND sheet — independent of the inventory pipeline
  }
});
