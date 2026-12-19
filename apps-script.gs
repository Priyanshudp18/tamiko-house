/**
 * the tamiko house (tamiko.club/house) → Google Sheet with two tabs + card images in Drive.
 * Runs in the tamikotechnologies@gmail.com account; the sheet (owned by priyanshu@tamiko.club) is shared with it.
 *
 * Setup (one time, about 3 minutes):
 * 1. script.google.com → New project → name it "Tamiko house". Paste this whole file. Save.
 * 2. Run setup() once and allow the permissions. It links the sheet "Tamiko house — early access & waitlist"
 *    (tabs: Early access, Waitlist; already created in Drive) and makes a Drive folder "Tamiko house cards".
 * 3. Deploy → New deployment → type "Web app".  Execute as: Me.  Who has access: Anyone.
 *    Copy the Web app URL and paste it into house/index.html as  CFG.endpoint = "…".
 * 4. To get Excel: open the sheet → File → Download → Microsoft Excel (.xlsx).
 *
 * Tamikian IDs (as asked):
 *   Same rule for both lists. Early access starts at 1831, Waitlist at 4789. The first join adds 35, the next 36, then 37 and so on.
 *   If nobody has joined that list for 24 hours, the next join adds 150, then the steps carry on.
 */
const NOTIFY_EMAIL = "support@tamiko.club";
const SHEET = "1DhYH3RwKf_g19Nc52d6f09-dPDgUQYnrHoI6K2MT1_s"; // https://docs.google.com/spreadsheets/d/1DhYH3RwKf_g19Nc52d6f09-dPDgUQYnrHoI6K2MT1_s/edit
const START = { early: 1831, line: 4789 };
const FIRST_STEP = 35, QUIET_JUMP = 150, QUIET_MS = 24 * 60 * 60 * 1000;

const EARLY = "Early access", LINE = "Waitlist";
const HEAD = {
  early: ["Joined at", "Name", "Phone", "City", "Area", "Tamikian ID", "Tamiko code", "Joined using code", "People joined with this code", "Route", "Card image", "Card link"],
  line:  ["Joined at", "Name", "Phone", "City", "Area", "Tamikian ID", "Tamiko code", "Opted for early access", "Joined using code", "People joined with this code", "Card image", "Card link"]
};
const COL = { // 1-based column numbers
  early: { phone: 3, id: 6, code: 7, by: 8, count: 9, img: 11, link: 12 },
  line:  { phone: 3, id: 6, code: 7, opted: 8, by: 9, count: 10, img: 11, link: 12 }
};

function setup() {
  const p = PropertiesService.getScriptProperties();
  if (SHEET) p.setProperty("SHEET_ID", SHEET);
  if (!p.getProperty("SHEET_ID")) {
    const ss = SpreadsheetApp.create("Tamiko house — early access & waitlist");
    const first = ss.getSheets()[0]; first.setName(EARLY);
    ss.insertSheet(LINE);
    [[EARLY, "early"], [LINE, "line"]].forEach(([name, k]) => {
      const sh = ss.getSheetByName(name);
      sh.appendRow(HEAD[k]);
      sh.getRange(1, 1, 1, HEAD[k].length).setFontWeight("bold").setBackground("#F5D7E0");
      sh.setFrozenRows(1); sh.setColumnWidth(COL[k].img, 260);
    });
    DriveApp.getFileById(ss.getId()).addEditor(NOTIFY_EMAIL);
    p.setProperty("SHEET_ID", ss.getId());
  }
  if (!p.getProperty("FOLDER_ID")) p.setProperty("FOLDER_ID", DriveApp.createFolder("Tamiko house cards").getId());
  SpreadsheetApp.openById(p.getProperty("SHEET_ID")).setSpreadsheetTimeZone("Asia/Kolkata"); // India time
  Logger.log("Sheet: " + SpreadsheetApp.openById(p.getProperty("SHEET_ID")).getUrl());
}

const ss_ = () => SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty("SHEET_ID"));
const sheet_ = (k) => ss_().getSheetByName(k === "early" ? EARLY : LINE);
const out_ = (o) => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clean_ = (v, n) => String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, " ").trim().slice(0, n || 80);
const safe_ = (v) => (/^[=+\-@]/.test(v) ? "'" + v : v); // never let a typed value run as a formula

function rows_(k) { const sh = sheet_(k); const n = sh.getLastRow(); return n < 2 ? [] : sh.getRange(2, 1, n - 1, HEAD[k].length).getValues(); }
function find_(k, col, value) { const r = rows_(k); for (let i = r.length - 1; i >= 0; i--) if (String(r[i][col - 1]) === String(value)) return { row: i + 2, v: r[i] }; return null; }
function record_(k, hit) {
  const v = hit.v, c = COL[k];
  return { found: true, mode: k, name: v[1], phone: String(v[2]).replace(/^'/, ""), city: v[3], area: v[4], tid: v[c.id - 1], code: v[c.code - 1], vouch: v[c.by - 1], opted: k === "line" ? v[c.opted - 1] : "" };
}
function lookup_(phone) {
  const e = find_("early", COL.early.phone, phone); if (e) return record_("early", e);
  const l = find_("line", COL.line.phone, phone); if (l) return record_("line", l);
  return null;
}
function codeExists_(code) { return !!(find_("early", COL.early.code, code) || find_("line", COL.line.code, code)); }

function nextId_(k) {
  const p = PropertiesService.getScriptProperties(), key = "ID_" + k;
  const st = JSON.parse(p.getProperty(key) || "null") || { last: START[k], step: FIRST_STEP, at: 0 };
  const now = Date.now(); let inc;
  if (st.at && now - st.at > QUIET_MS) inc = QUIET_JUMP; else { inc = st.step; st.step += 1; }
  st.last += inc; st.at = now; p.setProperty(key, JSON.stringify(st));
  return "TMKN-" + st.last;
}
function newCode_(name) {
  const CH = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789", b = (String(name).replace(/[^a-z]/gi, "").toUpperCase() + "XXXX").slice(0, 4);
  for (let tries = 0; tries < 20; tries++) { let t = ""; for (let i = 0; i < 4; i++) t += CH[Math.floor(Math.random() * CH.length)]; if (!codeExists_("TMK-" + b + t)) return "TMK-" + b + t; }
  return "TMK-" + b + Date.now().toString(36).toUpperCase().slice(-4);
}
function bump_(code) { // one more person joined using this code
  if (!code) return;
  ["early", "line"].forEach((k) => { const h = find_(k, COL[k].code, code); if (h) { const cell = sheet_(k).getRange(h.row, COL[k].count); cell.setValue((Number(cell.getValue()) || 0) + 1); } });
}
function squad_(code) { const e = find_("early", COL.early.code, code), l = find_("line", COL.line.code, code); const h = e ? ["early", e] : l ? ["line", l] : null; return h ? Number(h[1].v[COL[h[0]].count - 1]) || 0 : 0; }

function doGet(e) {
  const q = e.parameter || {};
  if (q.a === "check") { const r = lookup_(clean_(q.phone, 10)); return out_(r ? Object.assign(r, { squad: squad_(r.code) }) : { found: false }); }
  if (q.a === "code") return out_({ ok: codeExists_(clean_(q.code, 20).toUpperCase()) });
  if (q.a === "squad") return out_({ n: squad_(clean_(q.code, 20).toUpperCase()) });
  return out_({ ok: true });
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    let d = {}; try { d = JSON.parse(e.postData.contents); } catch (_) {}
    if (d.a === "join") return out_(join_(d));
    if (d.a === "upgrade") return out_(upgrade_(d));
    if (d.a === "card") return out_(card_(d));
    return out_({ ok: false });
  } finally { lock.releaseLock(); }
}

function join_(d) {
  const phone = clean_(d.phone, 10).replace(/\D/g, "");
  if (!/^[6-9]\d{9}$/.test(phone)) return { ok: false, error: "phone" };
  const existing = lookup_(phone); if (existing) return Object.assign({ ok: true }, existing);
  const k = d.mode === "early" ? "early" : "line";
  const by = clean_(d.vouch, 20).toUpperCase(); const vouch = by && codeExists_(by) ? by : "";
  const rec = { name: clean_(d.name, 60), phone, city: clean_(d.city, 60), area: clean_(d.area, 80), mode: k, code: newCode_(d.name), tid: nextId_(k), vouch };
  const at = new Date();
  const row = k === "early"
    ? [at, safe_(rec.name), "'" + phone, safe_(rec.city), safe_(rec.area), rec.tid, rec.code, vouch, 0, vouch ? "Tamikian code" : "Game", "", ""]
    : [at, safe_(rec.name), "'" + phone, safe_(rec.city), safe_(rec.area), rec.tid, rec.code, "No", vouch, 0, "", ""];
  sheet_(k).appendRow(row);
  bump_(vouch);
  return Object.assign({ ok: true }, rec);
}

function upgrade_(d) {
  const phone = clean_(d.phone, 10).replace(/\D/g, "");
  const l = find_("line", COL.line.phone, phone); if (!l) return { ok: false, error: "not on waitlist" };
  if (find_("early", COL.early.phone, phone)) return Object.assign({ ok: true }, lookup_(phone));
  const r = record_("line", l);
  sheet_("line").getRange(l.row, COL.line.opted).setValue("Yes");
  const by = clean_(d.vouch, 20).toUpperCase(); const vouch = by && by !== r.code && codeExists_(by) ? by : "";
  const tid = nextId_("early");
  sheet_("early").appendRow([new Date(), safe_(r.name), "'" + phone, safe_(r.city), safe_(r.area), tid, r.code, vouch, Number(l.v[COL.line.count - 1]) || 0, "Upgraded from waitlist (" + (vouch ? "code" : "game") + ")", "", ""]);
  bump_(vouch);
  return { ok: true, found: true, mode: "early", name: r.name, phone, city: r.city, area: r.area, tid, code: r.code, vouch };
}

function card_(d) { // card image (PNG, base64) → Drive → shown in the row
  const phone = clean_(d.phone, 10).replace(/\D/g, ""), k = d.mode === "early" ? "early" : "line";
  const h = find_(k, COL[k].phone, phone); if (!h || !d.png) return { ok: false };
  const b64 = String(d.png).replace(/^data:image\/png;base64,/, ""); if (b64.length > 4000000) return { ok: false, error: "too big" };
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), "image/png", "tamiko-" + h.v[COL[k].code - 1] + "-" + k + ".png");
  const file = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty("FOLDER_ID")).createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const sh = sheet_(k);
  sh.getRange(h.row, COL[k].img).setFormula('=IMAGE("https://lh3.googleusercontent.com/d/' + file.getId() + '")');
  sh.getRange(h.row, COL[k].link).setValue(file.getUrl());
  sh.setRowHeight(h.row, 160);
  return { ok: true };
}


// Fresh start before launch: removes every entry from both tabs, trashes the saved card images, and restarts Tamikian IDs (early 1831, waitlist 4789).
function freshStart() {
  ["early", "line"].forEach((k) => { const sh = sheet_(k), n = sh.getLastRow(); if (n >= 2) sh.deleteRows(2, n - 1); });
  const p = PropertiesService.getScriptProperties(); p.deleteProperty("ID_early"); p.deleteProperty("ID_line");
  const files = DriveApp.getFolderById(p.getProperty("FOLDER_ID")).getFiles(); let t = 0; while (files.hasNext()) { files.next().setTrashed(true); t++; }
  Logger.log("Cleared both tabs, trashed " + t + " card images, IDs restarted.");
}
