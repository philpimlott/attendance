"use strict";
/* ============================ SETTINGS ============================
   Change these to match your OneDrive. Paths are from the top of your
   OneDrive ("My files"). */
const CONFIG = {
  clientId:       "60fd39b2-d806-4551-8ac3-582b2d2809b6",   // from the Azure app registration (see setup guide)
  studentsPath:   "phil&dave/mcr-class/students.txt", // .txt with [Prices] and [Class] sections, or .xlsx with one column per class
  // A new workbook is made in this folder the first time the app is opened each month.
  attendanceFolder: "phil&dave/mcr-class",
  // {YYYY} = year, {MM} = month number, {Month} = month name  →  "Attendance 2026-12 December.xlsx"
  monthlyFileName:  "Attendance {YYYY}-{MM} {Month}.xlsx",
  sheetName:      "Register",                    // sheet the rows go on (a "Summary" sheet totals the income)
  tableName:      "Attendance",                  // Excel table: Date | Day | Time | Class | Student | Attended | Payment | Amount
  currency:       "£",
  className:      "Ju-Jitsu Attendance",
  logAbsentees:   false,                         // true = also write a "No" row for class members not ticked
  // When each class runs. Used to open the right class automatically.
  // day: 1 = Monday … 4 = Thursday … 7 = Sunday.  start: "HH:MM" (24-hour); leave "" if unsure.
  // The names must match the headings in the student list file.
  schedule: [
    { name: "Monday Junior",   day: 1, start: "" },
    { name: "Monday Senior",   day: 1, start: "" },
    { name: "Thursday Junior", day: 4, start: "" },
    { name: "Thursday Senior", day: 4, start: "" }
  ]
};
/* ================================================================== */

const SCOPES = ["User.Read", "Files.ReadWrite"];
const GRAPH = "https://graph.microsoft.com/v1.0";
const DEMO = !CONFIG.clientId || CONFIG.clientId.startsWith("PASTE");
const DEMO_FILE = `[Prices]
Junior = 5
Senior = 7

[Monday Junior]
Alfie Brooks
Ava Patel
Freya Holt
Leo Marsh
Mia Okafor
Noah Kelly

[Monday Senior]
Alex Turner
Becky Lomax
Chris Hart
Dan Okafor
Grace Liu

[Thursday Junior]
Ava Patel
Leo Marsh
Oscar Reid
Ruby Shaw

[Thursday Senior]
Alex Turner
Chris Hart
Ella Byrne
Femi Adeyemi
Harry Pimlott`;

const $ = id => document.getElementById(id);
const dict = () => Object.create(null);   // plain lookup table: a name like "__proto__" can't change how it behaves
let pca = null, account = null;
let classes = dict();   // class name -> [student names]
let current = "";       // selected class
let students = [];      // names in the selected class
let state = dict();     // name -> { on: bool, online: bool } for the selected class
let prices = dict();    // lower-case key from the [Prices] section -> price per student

/* ---------- dates (taken from the device) ---------- */
function nowInfo() {
  const d = new Date(), p = n => String(n).padStart(2, "0");
  return {
    iso:  `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`,
    day:  d.toLocaleDateString("en-GB", { weekday: "long" }),
    long: d.toLocaleDateString("en-GB", { weekday: "long", day: "numeric", month: "long", year: "numeric" }),
    time: `${p(d.getHours())}:${p(d.getMinutes())}`
  };
}

/* ---------- local storage (safe) ---------- */
const store = {
  get(k, def) {
    try {
      const v = localStorage.getItem(k);
      if (!v) return def;
      const o = JSON.parse(v);
      return o && typeof o === "object" && !Array.isArray(o) ? Object.assign(dict(), o) : o;
    } catch { return def; }
  },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} },
  del(k) { try { localStorage.removeItem(k); } catch {} }
};
const draftKey = () => "draft-" + nowInfo().iso + "-" + current;
const savedKey = () => "saved-" + nowInfo().iso + "-" + current;

/* ---------- safe HTML ----------
   Everything put on screen goes through html`…`, which escapes every value it is given,
   so a name in the student list can never be run as code. */
const ESC = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ESC[c]);
class SafeHTML { constructor(s) { this.s = s; } }
const part = v => v instanceof SafeHTML ? v.s : Array.isArray(v) ? v.map(part).join("") : esc(v);
const html = (strs, ...vals) => new SafeHTML(strs.reduce((out, s, i) => out + s + (i < vals.length ? part(vals[i]) : ""), ""));
function setHTML(el, content) {
  if (!(content instanceof SafeHTML)) content = html`${content}`;
  el.innerHTML = content.s; // eslint-disable-line no-unsanitized/property -- built only by html`…`
}

/* ---------- UI helpers ---------- */
function showMsg(content, cls = "") { const m = $("msg"); m.className = "notice " + cls; setHTML(m, content); m.classList.remove("hidden"); }
function hideMsg() { $("msg").classList.add("hidden"); }
function retryMsg(text) {
  showMsg(html`${text}<br><button class="btn sec" id="retry">Try again</button>`, "err");
  $("retry").addEventListener("click", () => location.reload());
}

/* ---------- Microsoft sign-in & Graph ---------- */
async function initAuth() {
  pca = new msal.PublicClientApplication({
    auth: { clientId: CONFIG.clientId, authority: "https://login.microsoftonline.com/common",
            redirectUri: location.origin + location.pathname },
    cache: { cacheLocation: "localStorage" }
  });
  await pca.initialize();
  const res = await pca.handleRedirectPromise();
  account = res?.account || pca.getAllAccounts()[0] || null;
  if (account) { pca.setActiveAccount(account); store.set("lastUser", account.username); }
}
function signIn(auto = false) {
  const hint = store.get("lastUser", "");
  return pca.loginRedirect({ scopes: SCOPES, ...(auto && hint ? { loginHint: hint } : { prompt: "select_account" }) });
}
async function getToken() {
  try {
    return (await pca.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
  } catch (e) {
    if (!navigator.onLine) throw new Error("No internet connection.");
    await pca.acquireTokenRedirect({ scopes: SCOPES, account });
    throw new Error("Redirecting to sign in…");
  }
}
async function graph(path, opts = {}) {
  const t = await getToken();
  const headers = { Authorization: "Bearer " + t };
  if (opts.body) headers["Content-Type"] = opts.contentType || "application/json";
  const r = await fetch(GRAPH + path, { method: opts.method || "GET", body: opts.body, headers });
  if (!r.ok) {
    let m = r.statusText;
    try { m = (await r.json()).error.message; } catch {}
    if (r.status === 404) m = "File or table not found — check the paths in the settings. (" + m + ")";
    const err = new Error(m); err.status = r.status;
    throw err;
  }
  return r;
}
const itemPath = p => "/me/drive/root:/" + p.split("/").filter(Boolean).map(encodeURIComponent).join("/") + ":";
const odataStr = s => encodeURIComponent(String(s).replace(/'/g, "''"));

/* ---------- load students and prices ---------- */
const ALL = "All students";
const isHeaderWord = s => /^(name|names|student|students|student name)$/i.test(s);
const clean = s => String(s ?? "").replace(/^﻿/, "").replace(/^"|"$/g, "").trim();
function addName(map, cls, n) {
  n = clean(n).slice(0, 100);
  if (!n) return;
  map[cls] ||= [];
  if (!map[cls].some(x => x.toLowerCase() === n.toLowerCase())) map[cls].push(n);
}
/* Prices: a [Prices] section with lines like "Junior = 5" or "Senior: £7.50".
   The key can be a whole class name ("Monday Junior = 5") or a word in the class name
   ("Junior = 5" covers Monday Junior and Thursday Junior). "Adult" and "Senior" mean the same. */
const PRICE_HEAD = /^(prices?|costs?|fees?)$/i;
function addPrice(map, line) {
  const s = clean(line).slice(0, 100);
  const m = /(\d{1,5}(?:\.\d{1,2})?)\s*$/.exec(s);
  if (!m) return;
  const key = s.slice(0, m.index).replace(/[\s=:,£–-]+$/, "").trim().toLowerCase();
  if (key) map[key] = +m[1];
}
function priceFor(cls) {
  const c = cls.toLowerCase(), words = c.split(/\s+/);
  if (c in prices) return prices[c];
  const alias = { adult: "senior", adults: "senior", senior: "adult", seniors: "adult" };
  for (const [k, v] of Object.entries(prices))
    if (words.includes(k) || (k in alias && words.includes(alias[k]))) return v;
  return null;
}
const money = n => CONFIG.currency + Number(n).toFixed(2);

/* Text file: a line like [Monday Junior] starts a section; names follow, one per line.
   A student can appear under several sections. With no headings, everyone goes in one list. */
function parseText(text) {
  const map = dict(), pr = dict();
  let cls = ALL, inPrices = false;
  text.split(/\r?\n/).forEach(line => {
    const h = /^\s*\[([^\]]{1,60})\]\s*$/.exec(line);
    if (h) {
      inPrices = PRICE_HEAD.test(h[1].trim());
      if (!inPrices) { cls = h[1].trim(); map[cls] ||= []; }
      return;
    }
    if (inPrices) return addPrice(pr, line);
    const n = clean(line.split(",")[0]);
    if (n && !isHeaderWord(n)) addName(map, cls, n);
  });
  if (map[ALL] && !map[ALL].length) delete map[ALL];
  return { classes: map, prices: pr };
}
/* Excel file: row 1 holds the class names (one per column), names listed underneath.
   A column headed "Prices" holds lines like "Junior = 5". */
function parseGrid(rows) {
  const map = dict(), pr = dict(), head = (rows[0] || []).map(clean);
  head.forEach((h, c) => {
    if (!h) return;
    if (PRICE_HEAD.test(h)) return rows.slice(1).forEach(r => r[c] && addPrice(pr, String(r[c])));
    const cls = isHeaderWord(h) ? ALL : h.slice(0, 60);
    map[cls] ||= [];
    rows.slice(1).forEach(r => addName(map, cls, r[c]));
  });
  return { classes: map, prices: pr };
}
async function loadClasses() {
  if (DEMO) return parseText(DEMO_FILE);
  const p = CONFIG.studentsPath;
  if (/\.xlsx$/i.test(p)) {
    const ws = await (await graph(itemPath(p) + "/workbook/worksheets?$select=name")).json();
    const rng = await (await graph(itemPath(p) + `/workbook/worksheets('${odataStr(ws.value[0].name)}')/usedRange(valuesOnly=true)`)).json();
    return parseGrid(rng.values);
  }
  // Ask OneDrive for the file and its download link; fall back to the /content endpoint.
  const meta = await (await graph(itemPath(p))).json();
  if (meta.folder) throw new Error(`"${p}" is a folder, not a file — check studentsPath in the settings.`);
  const url = meta["@microsoft.graph.downloadUrl"];
  const text = url && url.startsWith("https://")
    ? await (await fetch(url, { cache: "no-store", credentials: "omit", referrerPolicy: "no-referrer" })).text()
    : await (await graph(itemPath(p) + "/content")).text();
  if (/^\s*(<!doctype|<html|<\?xml|\{\\rtf)/i.test(text))
    throw new Error(`"${p}" doesn't look like a plain-text list (it contains web-page or rich-text code). ` +
      "Open it in OneDrive and check it contains only the [Prices] and [Class] sections and names.");
  return parseText(text);
}

/* Pick the class to open: today's class from the schedule; if two today, use start times. */
function pickDefaultClass(names) {
  const d = new Date(), dow = d.getDay() || 7, mins = d.getHours() * 60 + d.getMinutes();
  const toMin = s => { const m = /^(\d{1,2}):(\d{2})$/.exec(s || ""); return m ? +m[1] * 60 + +m[2] : null; };
  const has = n => names.find(x => x.toLowerCase() === n.toLowerCase());
  const today = CONFIG.schedule.filter(s => s.day === dow && has(s.name));
  if (!today.length) return names[0];
  // latest class that starts within the next 20 minutes or has already started; otherwise the first
  let pick = today[0];
  today.forEach(s => { const t = toMin(s.start); if (t !== null && t - 20 <= mins) pick = s; });
  return has(pick.name);
}
function isToday(name) {
  const dow = new Date().getDay() || 7;
  return CONFIG.schedule.some(s => s.day === dow && s.name.toLowerCase() === name.toLowerCase());
}

/* ---------- small .xlsx writer (built in, so no third-party spreadsheet library is needed) ---------- */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
function crc32(b) { let c = 0xFFFFFFFF; for (const x of b) c = CRC_TABLE[(c ^ x) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function zip(files) {             // files: [[path, text]] → uncompressed .zip as a Blob
  const enc = new TextEncoder(), local = [], central = [];
  let offset = 0;
  for (const [name, text] of files) {
    const n = enc.encode(name), d = enc.encode(text), crc = crc32(d);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
    h.setUint16(12, 0x21, true); h.setUint32(14, crc, true);
    h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);
    local.push(new Uint8Array(h.buffer), n, d);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true);
    c.setUint16(14, 0x21, true); c.setUint32(16, crc, true);
    c.setUint32(20, d.length, true); c.setUint32(24, d.length, true); c.setUint16(28, n.length, true);
    c.setUint32(42, offset, true);
    central.push(new Uint8Array(c.buffer), n);
    offset += 30 + n.length + d.length;
  }
  const size = central.reduce((s, a) => s + a.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
  e.setUint32(12, size, true); e.setUint32(16, offset, true);
  return new Blob([...local, ...central, new Uint8Array(e.buffer)],
    { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
const xe = s => String(s).replace(/[&<>"]/g, c => ESC[c]);
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
/* rows: arrays of cells — a string, a number, or { v | f, s } where s is a style: 1 bold, 2 money, 3 bold money */
function sheetXml(rows, widths) {
  const cols = `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>`;
  const body = rows.map((r, ri) => `<row r="${ri + 1}">` + r.map((cell, ci) => {
    if (cell === null || cell === undefined || cell === "") return "";
    const o = typeof cell === "object" ? cell : { v: cell }, ref = String.fromCharCode(65 + ci) + (ri + 1);
    const s = o.s ? ` s="${o.s}"` : "";
    if (o.f) return `<c r="${ref}"${s}><f>${xe(o.f)}</f></c>`;
    if (typeof o.v === "number") return `<c r="${ref}"${s}><v>${o.v}</v></c>`;
    return `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xe(o.v)}</t></is></c>`;
  }).join("") + "</row>").join("");
  return `${XML}<worksheet ${NS}>${cols}<sheetData>${body}</sheetData></worksheet>`;
}
function buildMonthWorkbook(d, names) {
  const S = CONFIG.sheetName, ref = c => `'${S.replace(/'/g, "''")}'!${c}:${c}`;
  const title = "Class income — " + d.toLocaleDateString("en-GB", { month: "long", year: "numeric" });
  const sum = [[{ v: title, s: 1 }], [], ["Class", "Attendances", "Cash", "Online", "Total"].map(v => ({ v, s: 1 }))];
  names.forEach((n, i) => {
    const r = i + 4, A = `A${r}`;
    sum.push([n,
      { f: `COUNTIFS(${ref("D")},${A},${ref("F")},"Yes")` },
      { f: `SUMIFS(${ref("H")},${ref("D")},${A},${ref("G")},"Cash")`, s: 2 },
      { f: `SUMIFS(${ref("H")},${ref("D")},${A},${ref("G")},"Online")`, s: 2 },
      { f: `C${r}+D${r}`, s: 2 }]);
  });
  const last = names.length + 3;
  sum.push([{ v: "Total", s: 1 }, { f: `SUM(B4:B${last})`, s: 1 },
    ...["C", "D", "E"].map(c => ({ f: `SUM(${c}4:${c}${last})`, s: 3 }))]);
  const fmt = xe(`"${CONFIG.currency.replace(/"/g, "")}"#,##0.00`);
  const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  return zip([
    ["[Content_Types].xml", `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="${ct}.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`],
    ["_rels/.rels", `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ["xl/workbook.xml", `${XML}<workbook ${NS} xmlns:r="${rel}"><sheets>` +
      `<sheet name="Summary" sheetId="1" r:id="rId1"/><sheet name="${xe(S)}" sheetId="2" r:id="rId2"/></sheets>` +
      `<calcPr calcId="0" fullCalcOnLoad="1"/></workbook>`],
    ["xl/_rels/workbook.xml.rels", `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${rel}/worksheet" Target="worksheets/sheet2.xml"/>` +
      `<Relationship Id="rId3" Type="${rel}/styles" Target="styles.xml"/></Relationships>`],
    ["xl/styles.xml", `${XML}<styleSheet ${NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="${fmt}"/></numFmts>` +
      `<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>` +
      `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
      `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4">` +
      `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
      `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>` +
      `<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
      `<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/></cellXfs>` +
      `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
    ["xl/worksheets/sheet1.xml", sheetXml(sum, [22, 13, 12, 12, 12])],
    ["xl/worksheets/sheet2.xml", sheetXml([HEADERS.map(v => ({ v, s: 1 }))], [12, 11, 8, 18, 24, 10, 10, 10])]
  ]);
}

/* ---------- monthly workbook ---------- */
const HEADERS = ["Date", "Day", "Time", "Class", "Student", "Attended", "Payment", "Amount"];
function monthFilePath(d = new Date()) {
  const name = CONFIG.monthlyFileName
    .replace("{YYYY}", d.getFullYear())
    .replace("{MM}", String(d.getMonth() + 1).padStart(2, "0"))
    .replace("{Month}", d.toLocaleDateString("en-GB", { month: "long" }));
  return CONFIG.attendanceFolder.replace(/\/+$/, "") + "/" + name;
}
const fileName = p => p.split("/").pop();

/* Make sure this month's workbook exists; create it if not. Returns { path, created }. */
async function ensureMonthFile(d = new Date()) {
  const path = monthFilePath(d), key = "monthFile-" + path;
  if (DEMO || store.get(key, false)) return { path, created: false };
  let created = false;
  try { await graph(itemPath(path)); }
  catch (e) {
    if (e.status !== 404) throw e;
    created = await createMonthFile(path, d);
  }
  store.set(key, true);
  return { path, created };
}
async function createMonthFile(path, d) {
  const names = Object.keys(classes).filter(n => n !== ALL);
  if (!names.length) CONFIG.schedule.forEach(s => names.push(s.name));
  try {
    await graph(itemPath(path) + "/content?@microsoft.graph.conflictBehavior=fail",
      { method: "PUT", body: buildMonthWorkbook(d, names), contentType: "application/octet-stream" });
    return true;
  } catch (e) {
    if (e.status === 409) return false;   // another device made it a moment ago
    throw e;
  }
}

/* Excel treats text starting with = + - @ as a formula. Store names as plain text instead. */
const asText = s => /^[=+\-@\t\r]/.test(s) ? "'" + s : s;

/* Add rows to the month's table. The first save of the month writes the rows and turns them into the table. */
async function addRows(path, rows) {
  const book = itemPath(path) + "/workbook";
  try {
    await graph(book + `/tables('${odataStr(CONFIG.tableName)}')/rows`,
      { method: "POST", body: JSON.stringify({ values: rows }) });
  } catch (e) {
    if (e.status !== 404) throw e;
    const end = rows.length + 1, ws = book + `/worksheets('${odataStr(CONFIG.sheetName)}')`;
    await graph(ws + `/range(address='A2:H${end}')`, { method: "PATCH", body: JSON.stringify({ values: rows }) });
    await graph(ws + `/range(address='H2:H${end}')`, { method: "PATCH",
      body: JSON.stringify({ numberFormat: rows.map(() => [`"${CONFIG.currency}"#,##0.00`]) }) });
    const t = await (await graph(book + "/tables/add", { method: "POST",
      body: JSON.stringify({ address: `'${CONFIG.sheetName.replace(/'/g, "''")}'!A1:H${end}`, hasHeaders: true }) })).json();
    await graph(book + `/tables/${encodeURIComponent(t.id)}`, { method: "PATCH",
      body: JSON.stringify({ name: CONFIG.tableName }) });
  }
}

/* ---------- render ---------- */
const TICK = html`<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="3.2" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12.5l4.5 4.5L19 7.5"/></svg>`;
function renderTabs() {
  const names = Object.keys(classes);
  if (names.length < 2) { $("tabs").classList.add("hidden"); return; }
  setHTML($("tabs"), names.map(n => {
    const done = store.get("saved-" + nowInfo().iso + "-" + n, null);
    const sub = done ? `✓ saved ${done.time}` : `${classes[n].length} students`;
    return html`<button class="tab ${n === current ? "sel" : ""} ${isToday(n) ? "today" : ""}" role="tab"
      aria-selected="${n === current}" data-cls="${n}">${n}<small>${sub}</small></button>`;
  }));
  $("tabs").classList.remove("hidden");
}
function selectClass(name) {
  current = name;
  store.set("lastClass-" + nowInfo().iso, name);
  students = classes[name] || [];
  const draft = store.get(draftKey(), dict());
  const lastPay = store.get("lastPay", dict());
  state = dict();
  students.forEach(n => state[n] = { on: !!draft[n]?.on, online: !!(draft[n]?.online ?? lastPay[n] ?? false) });
  $("search").value = "";
  if (!DEMO) {
    const prev = store.get(savedKey(), null);
    prev ? showMsg(`${current} already saved today at ${prev.time} (${prev.count} students).`, "okmsg") : hideMsg();
  }
  renderTabs(); render();
}
$("tabs").addEventListener("click", e => {
  const b = e.target.closest("[data-cls]");
  if (b && b.dataset.cls !== current && b.dataset.cls in classes) selectClass(b.dataset.cls);
});

function render() {
  const q = $("search").value.trim().toLowerCase();
  const items = students.filter(n => !q || n.toLowerCase().includes(q)).map(n => {
    const s = state[n], i = students.indexOf(n);
    return html`<li class="${s.on ? "on" : ""}" data-i="${i}">
      <button class="chk" role="checkbox" aria-checked="${s.on}" aria-label="Attended: ${n}" data-act="att">${TICK}</button>
      <div class="name" data-act="att">${n}</div>
      <div class="pay" aria-disabled="${!s.on}">
        <span class="lc ${s.online ? "" : "sel"}">Cash</span>
        <button class="sw" role="switch" aria-checked="${s.online}" aria-label="Payment for ${n}: ${s.online ? "Online" : "Cash"}" data-act="pay"></button>
        <span class="lo ${s.online ? "sel" : ""}">Online</span>
      </div></li>`;
  });
  setHTML($("list"), items.length ? items : html`<li class="empty">No matching students</li>`);
  $("list").classList.remove("hidden");
  $("search").classList.remove("hidden");
  updateTotals();
}
function updateTotals() {
  const on = students.filter(n => state[n].on);
  const online = on.filter(n => state[n].online).length;
  const price = priceFor(current);
  const inc = price === null ? "no price set" : html`<b>${money(on.length * price)}</b>`;
  setHTML($("totals"), html`<b>${on.length}</b> of ${students.length} present · ${on.length - online} cash · ${online} online · ${inc}`);
  $("saveBtn").disabled = on.length === 0;
}
function persistDraft() {
  store.set(draftKey(), state);
  const lastPay = store.get("lastPay", dict());
  students.forEach(n => { if (state[n].on) lastPay[n] = state[n].online; });
  store.set("lastPay", lastPay);
}

$("list").addEventListener("click", e => {
  const act = e.target.closest("[data-act]")?.dataset.act;
  const li = e.target.closest("li[data-i]");
  if (!act || !li) return;
  const n = students[+li.dataset.i];
  if (n === undefined) return;
  if (act === "att") state[n].on = !state[n].on;
  if (act === "pay") state[n].online = !state[n].online;
  persistDraft(); render();
});
$("search").addEventListener("input", render);
$("clearBtn").addEventListener("click", () => {
  if (!students.some(n => state[n].on) || !confirm("Untick everyone?")) return;
  students.forEach(n => state[n].on = false);
  persistDraft(); render();
});

/* ---------- save to the spreadsheet ---------- */
$("saveBtn").addEventListener("click", async () => {
  const t = nowInfo();
  const prev = store.get(savedKey(), null);
  if (prev && !confirm(`You already saved ${current} today at ${prev.time} (${prev.count} students). Save again? (This adds new rows.)`)) return;
  if (!prev && !isToday(current) && Object.keys(classes).length > 1 &&
      !confirm(`${current} isn't normally on a ${t.day}. Save it anyway?`)) return;
  const price = priceFor(current);
  if (price === null && !confirm(`No price is set for ${current} in the student list, so no amounts will be recorded. Save anyway?`)) return;

  const cls = asText(current);
  const rows = students
    .filter(n => state[n].on || CONFIG.logAbsentees)
    .map(n => state[n].on
      ? [t.iso, t.day, t.time, cls, asText(n), "Yes", state[n].online ? "Online" : "Cash", price ?? ""]
      : [t.iso, t.day, t.time, cls, asText(n), "No", "", ""]);

  const btn = $("saveBtn"); btn.disabled = true; btn.textContent = "Saving…";
  let path = monthFilePath();
  try {
    if (DEMO) {
      alert(`Demo mode — these rows would be added to "${fileName(path)}":\n\n` + rows.map(r => r.join(" | ")).join("\n"));
    } else {
      ({ path } = await ensureMonthFile());   // in case the app was left open into a new month
      await addRows(path, rows);
    }
    const count = rows.filter(r => r[5] === "Yes").length;
    const total = price === null ? "" : ` · ${money(count * price)}`;
    store.set(savedKey(), { count, time: t.time });
    showMsg(`✓ Saved ${count} student${count === 1 ? "" : "s"}${total} for ${current}, ${t.long} at ${t.time} to ${fileName(path)}.`, "okmsg");
    renderTabs();
    window.scrollTo({ top: 0, behavior: "smooth" });
  } catch (e) {
    store.del("monthFile-" + path);   // check the file again on the next try
    showMsg(html`Couldn't save: ${e.message}<br>Your ticks are kept on this device — try again.`, "err");
    window.scrollTo({ top: 0, behavior: "smooth" });
  } finally {
    btn.textContent = "Save"; updateTotals();
  }
});

/* ---------- account button ---------- */
$("acctBtn").addEventListener("click", async () => {
  if (DEMO) return alert("Demo mode: add your Client ID in the settings at the top of app.js to connect OneDrive.");
  if (account) {
    if (confirm(`Signed in as ${account.username}. Sign out?`)) { store.del("lastUser"); await pca.logoutRedirect({ account }); }
  } else {
    await signIn();
  }
});

/* ---------- start ---------- */
async function start() {
  const t = nowInfo();
  $("title").textContent = CONFIG.className;
  $("today").textContent = t.long;
  try {
    if (!DEMO) {
      if (!window.msal) throw new Error("Couldn't load the Microsoft sign-in library — check your internet connection, and that msal-browser.min.js was uploaded next to index.html.");
      await initAuth();
      if (!account) {
        $("acctBtn").textContent = "Sign in";
        // Signed in on this device before: go straight to Microsoft (once per session) rather than showing a button.
        let tried = false;
        try { tried = sessionStorage.getItem("autoSignIn") === "1"; sessionStorage.setItem("autoSignIn", "1"); } catch {}
        if (!tried && store.get("lastUser", "")) { showMsg("Signing in…"); return signIn(true); }
        showMsg(html`Sign in with the Microsoft account that owns the OneDrive folder.<br><button class="btn" id="signin2">Sign in to OneDrive</button>`);
        $("signin2").addEventListener("click", () => signIn());
        return;
      }
      $("acctBtn").textContent = "Account";
    } else {
      $("acctBtn").textContent = "Demo";
    }
    showMsg("Loading student list…");
    ({ classes, prices } = await loadClasses());
    const names = Object.keys(classes);
    if (!names.some(n => classes[n].length)) throw new Error("The student list file is empty.");
    const remembered = store.get("lastClass-" + t.iso, null);
    selectClass(remembered && remembered in classes ? remembered : pickDefaultClass(names));
    if (DEMO) return showMsg("Demo mode with sample names — follow the setup guide to connect your OneDrive.");
  } catch (e) {
    return retryMsg("Problem: " + e.message);
  }
  // First time the app is opened this month: make the month's spreadsheet.
  try {
    const { path, created } = await ensureMonthFile();
    if (created) showMsg(html`✓ Started a new spreadsheet for ${new Date().toLocaleDateString("en-GB", { month: "long", year: "numeric" })}: <b>${fileName(path)}</b>`, "okmsg");
  } catch (e) {
    showMsg(html`Couldn't create this month's spreadsheet: ${e.message}<br>You can still tick students. The app will try again when you save.`, "err");
  }
}
start();
