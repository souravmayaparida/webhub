/* ================================================
   WORKFLOW HUB  —  Code.gs
   ================================================ */

function doGet(e) {
  const tpl = HtmlService.createTemplateFromFile("Index");
  tpl.resetToken = (e && e.parameter && e.parameter.token) ? String(e.parameter.token) : "";
  return tpl.evaluate()
    .setTitle("Workflow Hub")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

/* ---------- sheet helpers ---------- */
const SHEET_ID_PROP = "WORKFLOW_HUB_SHEET_ID";

let _ss; const _sh = {};
function ss() {
  if (_ss) return _ss;
  const id = PropertiesService.getScriptProperties().getProperty(SHEET_ID_PROP);
  if (id) { try { return (_ss = SpreadsheetApp.openById(id)); } catch (e) {} }
  return (_ss = SpreadsheetApp.getActive());
}
const sh = n => {
  if (_sh[n]) return _sh[n];
  const s = ss().getSheetByName(n);
  if (!s) throw new Error(`Sheet "${n}" not found. Please create it first.`);
  return (_sh[n] = s);
};

const USER_SHEET_URL_PROP = "USER_SHEET_URL";
function saveUserSheetUrl(url) {
  url = String(url || "").trim();
  PropertiesService.getScriptProperties().setProperty(USER_SHEET_URL_PROP, url);
  return url;
}
function getUserSheetUrl() {
  return PropertiesService.getScriptProperties().getProperty(USER_SHEET_URL_PROP) || "";
}
/* ================================================
   WORKBOOK SETUP
   ================================================ */
const USERS_HEADERS  = ["email","password","name","role","status","resetToken","resetExpiry"];
// const CONFIG_HEADERS = ["key","label","type","required","options","min","max","Default",
//                          "persistent","dependency","hide_condition","dynamic_values","Alignment"];
const CONFIG_HEADERS = ["key","label","type","required","options","min","max","Default",
                         "persistent","dependency","hide_condition","dynamic_values","Alignment","validation","dynamic_label"];
const DATA_HEADERS = [
  "unique_id","email","duration","duration_break","break_details",
  "updated_time","start_time","submission_time","submission_status",
  "project","workflow","role","unique_reference","total_point","task_area",
  "status","comment","task_id","frame_count",
  "labeler_annotation_count_type_1","labeler_annotation_count_type_2",
  "labeler_annotation_count_type_3","labeler_annotation_count_type_4",
  "labeler_annotation_count_type_5","batch_id","remark","error_type",
  "number_of_errors","class_in_error","error_severity",
  "reviewer_annotation_count_type_1","reviewer_annotation_count_type_2",
  "reviewer_annotation_count_type_3","reviewer_annotation_count_type_4",
  "reviewer_annotation_count_type_5","audit_for",
  "custom_column1","custom_column2","custom_column3","custom_column4",
  "custom_column5","custom_column6","custom_column7","custom_column8",
  "custom_column9","custom_column10"
];


/* Creates a brand-new spreadsheet, sets up Users/Config/Data tabs with headers,
   stores its ID so ss() uses it going forward, and returns its URL. */
const DEFAULT_USERS = [
  ["rai@imerit.net","Imerit@123","RAI Team","Admin","Approved","",""],
  ["rai@imerit.net","Imerit@123","RAI Team","User","Approved","",""],
  ["rai@imerit.net","Imerit@123","RAI Team","Manager","Approved","",""]
];

function extractSheetId(input) {
  const m = String(input || "").trim().match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  return m ? m[1] : String(input || "").trim();
}

function setupWorkbook(idOrUrl) {
  const id = idOrUrl ? extractSheetId(idOrUrl) : null;
  const ts = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd HH:mm:ss");
  const file = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create("Workflow Hub Data " + ts);

  if (!file.getSheetByName("Users")) {
    const u = file.insertSheet("Users");
    u.appendRow(USERS_HEADERS);
    DEFAULT_USERS.forEach(r => u.appendRow([r[0], hashPass(r[1]), r[2], r[3], r[4], r[5], r[6]]));
  }
  if (!file.getSheetByName("Config")) file.insertSheet("Config").appendRow(CONFIG_HEADERS);
  if (!file.getSheetByName("Data")) file.insertSheet("Data").appendRow(DATA_HEADERS);
  if (!file.getSheetByName("AuditLog")) file.insertSheet("AuditLog").appendRow(AUDIT_HEADERS); // ← NEW

  PropertiesService.getScriptProperties().setProperty(SHEET_ID_PROP, file.getId());
  return file.getUrl();
}
function initializeWorkbook(name) {

  const ts = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd HH:mm:ss");
  const file = SpreadsheetApp.create(name || ("Workflow Hub Data " + ts));
  const usersSheet = file.getSheets()[0].setName("Users");
  usersSheet.appendRow(USERS_HEADERS);
  DEFAULT_USERS.forEach(function(u) {
    usersSheet.appendRow([u[0], hashPass(u[1]), u[2], u[3], u[4], u[5], u[6]]);
  });

  const configSheet = file.insertSheet("Config");
  configSheet.appendRow(CONFIG_HEADERS);

  const dataSheet = file.insertSheet("Data");
  dataSheet.appendRow(DATA_HEADERS);
file.insertSheet("AuditLog").appendRow(AUDIT_HEADERS); // ← NEW
  PropertiesService.getScriptProperties().setProperty(SHEET_ID_PROP, file.getId());
  return file.getUrl();
}

/* Returns the URL of whichever sheet is currently in use (new or active). */
function getSheetUrl() {
  return ss().getUrl();
}

function ensureDefaultAdmin() {
  const sheet = sh("Users");
  DEFAULT_USERS.forEach(u => sheet.appendRow([u[0], hashPass(u[1]), ...u.slice(2)]));
}

/* ---------- password hashing ---------- */
function hashPass(p) {
  return p;
}

/* ---------- validation helpers ---------- */
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function assertValidEmail(email) {
  if (!email || !EMAIL_RE.test(String(email).trim())) {
    throw new Error("Please enter a valid email address.");
  }
}

function assertValidPassword(pass) {
  if (!pass || String(pass).length < 6) {
    throw new Error("Password must be at least 6 characters.");
  }
}

/* ================================================
   AUTH
   ================================================ */
function login(email, pass, role) {
  email = String(email || "").trim();
  pass  = String(pass || "");
  role  = String(role || "").trim();

  assertValidEmail(email);
  if (!pass) throw new Error("Please enter your password.");
  if (!role) throw new Error("Please select a role.");

  const data = sh("Users").getDataRange().getValues();
  const hashed = hashPass(pass);
  const gEmail = Session.getActiveUser().getEmail();

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const rEmail  = String(r[0]).toLowerCase().trim();
    const rPass   = String(r[1]).trim();
    const rRole   = String(r[3]).toLowerCase().trim();
    const rStatus = String(r[4]).trim();

    if (rEmail !== email.toLowerCase().trim()) continue;
    if (rRole  !== role.toLowerCase().trim())  continue;

    const ok = rPass === hashed || rPass === String(pass).trim();
    if (!ok) continue;

    if (rStatus !== "Approved") return { success: false, msg: "Account pending approval." };

    // upgrade legacy plain-text passwords silently
    if (rPass !== hashed) sh("Users").getRange(i + 1, 2).setValue(hashed);

    return { success: true, name: r[2], email: rEmail, role: rRole,
             googleEmail: gEmail, businessDate: bizDate() };
  }
  return { success: false, msg: "Invalid credentials." };
}

function signup(o) {
  o = o || {};
  const name  = String(o.name || "").trim();
  const email = String(o.email || "").trim();
  const role  = String(o.role || "").trim();
  const pass  = String(o.password || "");

  if (!name) throw new Error("Please enter your full name.");
  assertValidEmail(email);
  if (!role) throw new Error("Please select a role.");
  assertValidPassword(pass);

  const sheet = sh("Users");
  const data  = sheet.getDataRange().getValues();
  // Same email is now allowed to hold multiple accounts as long as each is a
  // different role. Duplicate check is on the (email, role) pair, not email alone.
  const dup   = data.slice(1).some(r =>
    String(r[0]).toLowerCase().trim() === email.toLowerCase().trim() &&
    String(r[3]).toLowerCase().trim() === role.toLowerCase().trim()
  );
  if (dup) throw new Error("An account with this email and role already exists.");
  sheet.appendRow([email, hashPass(pass), name, role, "Pending"]);
  return "Account created. Awaiting approval.";
}

/* ================================================
   PASSWORD RESET  (forgot password)
   Uses two extra columns on the Users sheet, appended
   automatically the first time they're needed:
     col 6 (F) = resetToken
     col 7 (G) = resetExpiry  (epoch ms)
   ================================================ */
const RESET_TOKEN_TTL_MS = 30 * 60 * 1000; // 30 minutes

function requestPasswordReset(email, role) {
  email = String(email || "").trim();
  role  = String(role || "").trim();
  assertValidEmail(email);
  if (!role) throw new Error("Please select a role.");

  const sheet = sh("Users");
  const data  = sheet.getDataRange().getValues();
  const genericMsg = "If an account with that email and role exists, a reset link has been sent.";

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0]).toLowerCase().trim() !== email.toLowerCase().trim()) continue;
    if (String(r[3]).toLowerCase().trim() !== role.toLowerCase().trim())  continue;

    const token  = Utilities.getUuid();
    const expiry = Date.now() + RESET_TOKEN_TTL_MS;
    sheet.getRange(i + 1, 6).setValue(token);
    sheet.getRange(i + 1, 7).setValue(expiry);

    const link = getScriptUrl() + "?token=" + encodeURIComponent(token);
    MailApp.sendEmail({
      to: email,
      subject: "Reset your Workflow Hub password",
      body: "Hi " + r[2] + ",\n\n"
        + "We received a request to reset the password for your " + role + " account.\n"
        + "Click the link below to choose a new password (valid for 30 minutes):\n\n"
        + link + "\n\n"
        + "If you didn't request this, you can safely ignore this email."
    });
    break; // don't leak whether multiple rows matched; just send once
  }
  return genericMsg;
}

function verifyResetToken(token) {
  token = String(token || "").trim();
  if (!token) throw new Error("Invalid reset link.");

  const data = sh("Users").getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[5] || "").trim() !== token) continue;
    if (!r[6] || Number(r[6]) < Date.now()) throw new Error("This reset link has expired. Please request a new one.");
    return { email: r[0], role: r[3], name: r[2] };
  }
  throw new Error("Invalid or expired reset link.");
}

function resetPasswordWithToken(token, newPass) {
  token = String(token || "").trim();
  assertValidPassword(newPass);

  const sheet = sh("Users");
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[5] || "").trim() !== token) continue;
    if (!r[6] || Number(r[6]) < Date.now()) throw new Error("This reset link has expired. Please request a new one.");

    sheet.getRange(i + 1, 2).setValue(hashPass(newPass));
    sheet.getRange(i + 1, 6).setValue("");
    sheet.getRange(i + 1, 7).setValue("");
    return "Password reset successful. You can now sign in.";
  }
  throw new Error("Invalid or expired reset link.");
}

/* ================================================
   CHANGE PASSWORD  (logged-in user, from Profile)
   ================================================ */
function changePassword(email, role, oldPass, newPass) {
  email = String(email || "").trim();
  role  = String(role || "").trim();
  oldPass = String(oldPass || "");
  assertValidEmail(email);
  if (!role) throw new Error("Missing role.");
  if (!oldPass) throw new Error("Please enter your current password.");
  assertValidPassword(newPass);

  const sheet = sh("Users");
  const data  = sheet.getDataRange().getValues();
  const hashedOld = hashPass(oldPass);

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0]).toLowerCase().trim() !== email.toLowerCase().trim()) continue;
    if (String(r[3]).toLowerCase().trim() !== role.toLowerCase().trim())  continue;

    const rPass = String(r[1]).trim();
    const ok = rPass === hashedOld || rPass === oldPass.trim();
    if (!ok) throw new Error("Current password is incorrect.");

    sheet.getRange(i + 1, 2).setValue(hashPass(newPass));
    return "Password updated successfully.";
  }
  throw new Error("Account not found.");
}

/* ================================================
   USERS / APPROVALS
   ================================================ */

function getAllUsers() {
  return sh("Users").getDataRange().getValues().slice(1)
    .map((r, i) => ({ row: i + 2, email: r[0], name: r[2], role: r[3], status: r[4] }));
}

function getPendingUsers(roleFilter) {
  const list = sh("Users").getDataRange().getValues().slice(1)
    .map((r, i) => ({ row: i + 2, email: r[0], name: r[2], role: r[3], status: r[4] }))
    .filter(u => u.status === "Pending");
  return roleFilter ? list.filter(u => u.role.toLowerCase() === String(roleFilter).toLowerCase()) : list;
}
function approveUser(row, restrictToRole) {
  if (restrictToRole && String(sh("Users").getRange(row,4).getValue()).toLowerCase() !== restrictToRole.toLowerCase())
    throw new Error("You can only approve User accounts.");
  sh("Users").getRange(row, 5).setValue("Approved");
  return true;
}
function rejectUser(row, restrictToRole) {
  if (restrictToRole && String(sh("Users").getRange(row,4).getValue()).toLowerCase() !== restrictToRole.toLowerCase())
    throw new Error("You can only reject User accounts.");
  sh("Users").getRange(row, 5).setValue("Rejected");
  return true;
}

/* ================================================
   FORM CONFIG
   ================================================ */
const bustCfg = () => CacheService.getScriptCache().remove("cfg");
function getFormConfig() {
  const cache = CacheService.getScriptCache(), hit = cache.get("cfg");
  if (hit) return JSON.parse(hit);
  const [head, ...rows] = sh("Config").getDataRange().getValues();
  const out = rows.map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  try { cache.put("cfg", JSON.stringify(out), 600); } catch (e) {}
  return out;
}

function saveFormConfig(rows) {
  const keys = rows.map(r => String(r[0] || "").trim());
  if (keys.some(k => !k)) throw new Error("Every field needs a Key.");
  if (new Set(keys).size !== keys.length) throw new Error("Field keys must be unique.");

  const s = sh("Config");
  s.clearContents();
  s.appendRow(CONFIG_HEADERS);
  if (rows.length) s.getRange(2, 1, rows.length, CONFIG_HEADERS.length).setValues(rows);
  SpreadsheetApp.flush();
  bustCfg();            // <- clears the cached config so the screen reloads fresh data
  return "Saved";
}

const OPTION_FIELD_TYPES = ["select","radio","checkbox","multi-select","multi-input"];
const MOPT_PW_PROP = "MANAGE_OPTIONS_PW";

function getConfigFieldsWithOptions() {
  const data = sh("Config").getDataRange().getValues();
  const head = data[0];
  const kI=head.indexOf("key"), lI=head.indexOf("label"), tI=head.indexOf("type"), oI=head.indexOf("options");
  return data.slice(1)
    .filter(r => OPTION_FIELD_TYPES.includes(String(r[tI]||"").trim()))
    .map(r => ({ key:String(r[kI]||"").trim(), label:String(r[lI]||r[kI]||"").trim(),
                  type:String(r[tI]||"").trim(), options:String(r[oI]||"").trim() }))
    .filter(f => f.key);
}

function addOptionsToField(key, newOptions) {
  key = String(key||"").trim();
  if (!key) throw new Error("No field selected.");
  newOptions = (newOptions||[]).map(o=>String(o).trim()).filter(Boolean);
  if (!newOptions.length) throw new Error("Add at least one option first.");

  const s = sh("Config");
  const data = s.getDataRange().getValues();
  const head = data[0];
  const kI = head.indexOf("key"), oI = head.indexOf("options");
  for (let i=1;i<data.length;i++){
    if (String(data[i][kI]).trim() !== key) continue;
    const existing = String(data[i][oI]||"").split(",").map(o=>o.trim()).filter(Boolean);
    newOptions.forEach(o => { if (!existing.includes(o)) existing.push(o); });
    s.getRange(i+1, oI+1).setValue(existing.join(","));
    return existing.join(",");
  }
  throw new Error("Field not found in Config.");
}

/* password gate — default "manager123" first time, change via saveMoptPassword */
function checkMoptPassword(pw) {
  const stored = PropertiesService.getScriptProperties().getProperty(MOPT_PW_PROP) || "manager123";
  if (String(pw||"") !== stored) throw new Error("Incorrect password.");
  return true;
}
function saveMoptPassword(oldPw, newPw) {
  checkMoptPassword(oldPw);
  if (!newPw || newPw.length < 4) throw new Error("New password must be at least 4 characters.");
  PropertiesService.getScriptProperties().setProperty(MOPT_PW_PROP, String(newPw));
  return "Password updated.";
}


/* ================================================
   DATA  —  read / write / sync
   ================================================ */
function getRawDatabase() {
  return sh("Data").getDataRange().getDisplayValues();
}



/* ---------- admin notification emails (hardcoded) ---------- */

const ADMIN_EMAILS_PROP = "ADMIN_NOTIFY_EMAILS";
function getAdminNotifyEmails() {
  const raw = PropertiesService.getScriptProperties().getProperty(ADMIN_EMAILS_PROP);
  return raw ? JSON.parse(raw) : ["souravmaya.parida@imerit.net"];
}
function saveAdminNotifyEmails(list) {
  const clean = (list||[]).map(e=>String(e).trim()).filter(e=>EMAIL_RE.test(e));
  PropertiesService.getScriptProperties().setProperty(ADMIN_EMAILS_PROP, JSON.stringify(clean));
  return clean;
}


function updateRawData(updates, editor) {
  const s = sh("Data");
  const lastRow = s.getLastRow(), lastCol = s.getLastColumn();
  const H = s.getRange(1, 1, 1, lastCol).getValues()[0];
  const idCol = H.indexOf("unique_id");
  if (idCol === -1) throw new Error("Data sheet is missing a 'unique_id' column.");

  // Build a unique_id -> row# map once, so every update looks itself up fresh.
  const idVals = lastRow > 1 ? s.getRange(2, idCol + 1, lastRow - 1, 1).getValues() : [];
  const uidToRow = {};
  idVals.forEach((r, i) => { uidToRow[String(r[0]).trim()] = i + 2; });

  const labels = fieldLabelMap();
  const changes = [];
  let recordUid = "";

  const rowCache = {};
  updates.forEach(u => {
    const uid = String(u.uid || "").trim(), row = uidToRow[uid];
    if (!uid || !row) return;
    const key = String(u.key || "").trim(), c = H.indexOf(key);
    if (c < 0) return;
    const vals = rowCache[row] || (rowCache[row] = s.getRange(row, 1, 1, lastCol).getValues()[0]);
    const oldVal = vals[c];
    if (String(oldVal) === String(u.val)) return;
    s.getRange(row, c + 1).setValue(u.val);
    recordUid = uid;
    changes.push({ row, key, oldVal, newVal: u.val, label: labels[key] || key || ("Column " + (c + 1)) });
  });

if (changes.length) {
    const loginLabel = editor && (editor.name || editor.email)
      ? `${editor.name || "Unknown"} (${editor.email || "no email"})`
      : "Unknown";
    const googleEmail = Session.getActiveUser().getEmail() || "Unknown";
    notifyAdminsOfEdit(loginLabel, googleEmail, changes, recordUid);
    try { logAudit("Edit", editor, recordUid, changes[0].row, changes); } catch (e) {}
  }
  return true;
}

function fieldLabelMap() {
  const map = {};
  getFormConfig().forEach(f => {
    const k = String(f.key || "").trim();
    if (k) map[k] = String(f.label || k).trim();
  });
  return map;
}

function notifyAdminsOfEdit(loginLabel, googleEmail, changes, recordUid) {
  const emails = getAdminNotifyEmails();
  if (!emails.length) return;
  const disp = v => (v === undefined || v === null || v === "") ? "(empty)" : String(v);

  const rowNum = changes[0].row;
  const lines = changes.map(c => `• ${c.label}: "${disp(c.oldVal)}" -> "${disp(c.newVal)}"`).join("\n");
  const body = `A data record was edited in Workflow Hub.\n\n`
    + `Edited by (login): ${loginLabel}\n`
    + `Google account: ${googleEmail}\n`
    + `Record: ${recordUid || ("Row " + rowNum)} (row ${rowNum})\n\n`
    + `Changes:\n${lines}`;

  emails.forEach(email => MailApp.sendEmail({ to: email, subject: "Workflow Hub — Data Record Edited", body }));
}

function syncFormData(p) {
  const s = sh("Data");
  const lastRow = s.getLastRow(), lastCol = s.getLastColumn();
  const H = s.getRange(1, 1, 1, lastCol).getValues()[0];
  const idC = H.indexOf("unique_id");
  if (idC === -1) throw new Error("Data sheet is missing a 'unique_id' column.");
  const idx = h => H.indexOf(h);

  const uid = String(p.unique_id || "").trim();
  if (!uid) throw new Error("Missing unique_id.");

  // Read ONLY the id column (fast), search from the bottom (new rows are at the end)
  let rowNum = -1;
  if (lastRow > 1) {
    const ids = s.getRange(2, idC + 1, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]).trim() === uid) { rowNum = i + 2; break; }
    }
  }
  const exists = rowNum > 0;
  const row = exists ? s.getRange(rowNum, 1, 1, lastCol).getValues()[0]
                     : Array(lastCol).fill("");
  if (exists && row[idx("submission_status")] === CLOSED) return "CLOSED"; // admin closed it: reject draft AND final
  const ts = Number(p.ts) || Math.floor(Date.now() / 1000);

  // ---- GUARDS ----
  if (exists && !p.isFinal) {
    const curStatus  = String(row[idx("submission_status")] || "");
    const curUpdated = Number(row[idx("updated_time")]) || 0;
    if (curStatus === "Submitted") return "SKIPPED_ALREADY_SUBMITTED"; // never downgrade
    if (curUpdated && ts < curUpdated) return "SKIPPED_STALE";         // late/out-of-order draft
  }

  const curStart = exists ? row[idx("start_time")] : "";
  const curSubTime = exists ? row[idx("submission_time")] : "";

  const full = {
    ...p.formData,
    unique_id:         uid,
    email:             p.email,
    google_email:      Session.getActiveUser().getEmail(),
    start_time:        curStart || p.interaction_start || ts,       // never overwritten once set
    custom_column10:   exists && row[idx("custom_column10")] ? row[idx("custom_column10")] : p.custom_column10,
    updated_time:      ts,
    submission_time:   p.isFinal ? (curSubTime || ts) : (curSubTime || ""),
    submission_status: p.isFinal ? "Submitted" : "Auto-Saved",
    duration:          p.work_duration,
    duration_break:    p.break_duration,
    break_details:     p.break_details
  };

  const vals = H.map((h, i) => full[h] !== undefined ? full[h] : row[i]);
  if (!exists) s.appendRow(vals);
  else s.getRange(rowNum, 1, 1, lastCol).setValues([vals]);
  return "OK";
}


function getUserHistory(email) {
  const s    = sh("Data");
  const data = s.getDataRange().getDisplayValues();
  if (data.length < 2) return [];
  const H      = data[0];
  const eIdx   = H.indexOf("email");
  const idIdx  = H.indexOf("unique_id");
  const stIdx  = H.indexOf("submission_status");
  const dtIdx  = H.indexOf("custom_column10");
  const subIdx = H.indexOf("submission_time");
  const wIdx   = H.indexOf("duration");
  if (eIdx === -1) return [];

  return data.slice(1)
    .filter(r => String(r[eIdx]).toLowerCase().trim() === email.toLowerCase().trim())
    .map(r => {
      const fields = {};
      H.forEach((h, i) => fields[h] = r[i]);
      return {
        id: idIdx>-1?r[idIdx]:"", date: dtIdx>-1?r[dtIdx]:"",
        status: stIdx>-1?r[stIdx]:"", submitted: subIdx>-1?r[subIdx]:"",
        work: wIdx>-1?r[wIdx]:"", fields
      };
    }).reverse();
}

/* ================================================
   ADMIN DASHBOARD STATS
   ================================================ */
function getAdminStats() {
  const u = sh("Users"), d = sh("Data"), today = bizDate();
  const st = u.getLastRow() > 1 ? u.getRange(2, 5, u.getLastRow() - 1, 1).getValues() : [];
  const lastRow = d.getLastRow(), lastCol = d.getLastColumn();
  const H = d.getRange(1, 1, 1, lastCol).getValues()[0];
  const si = H.indexOf("submission_status"), di = H.indexOf("custom_column10");
  let sub = 0, dr = 0;
  if (lastRow > 1 && si > -1 && di > -1) {
    const S = d.getRange(2, si + 1, lastRow - 1, 1).getValues();
    const D = d.getRange(2, di + 1, lastRow - 1, 1).getValues();
    D.forEach((r, i) => {
      const n = Number(r[0]);
      if ((n > 0 ? epochToBizDate(n) : String(r[0])) !== today) return;
      if (S[i][0] === "Submitted") sub++; else if (S[i][0] === "Auto-Saved") dr++;
    });
  }
  return {
    totalUsers: st.length,
    approved: st.filter(r => r[0] === "Approved").length,
    pending: st.filter(r => r[0] === "Pending").length,
    totalRecords: Math.max(0, lastRow - 1),
    submittedToday: sub, draftsToday: dr, today
  };
}

/* ================================================
   HELPERS
   ================================================ */
function bizDate() {
  const now = new Date();
  const hourIST = Number(Utilities.formatDate(now, "Asia/Kolkata", "H"));
  if (hourIST < 6) now.setDate(now.getDate() - 1);
  return Utilities.formatDate(now, "Asia/Kolkata", "yyyy-MM-dd");
}

function getBizDate() {
  return bizDate();
}

/* Maps any unix-seconds timestamp to the business-date string it falls
   under (same <6am-IST-counts-as-previous-day rule as bizDate()). Used to
   bucket custom_column10 (now stored as the entry's start_time epoch)
   into "today" for admin stats, without a second round trip per entry. */
function epochToBizDate(epochSec) {
  const d = new Date(Number(epochSec) * 1000);
  const hourIST = Number(Utilities.formatDate(d, "Asia/Kolkata", "H"));
  if (hourIST < 6) d.setDate(d.getDate() - 1);
  return Utilities.formatDate(d, "Asia/Kolkata", "yyyy-MM-dd");
}

//add project name 1
function saveProjectWorkflow(project, workflow) {
  const p = PropertiesService.getScriptProperties();
  p.setProperty("PROJECT_NAME", String(project||"").trim());
  p.setProperty("WORKFLOW_NAME", String(workflow||"").trim());
}
function getProjectWorkflow() {
  const p = PropertiesService.getScriptProperties();
  return { project: p.getProperty("PROJECT_NAME")||"", workflow: p.getProperty("WORKFLOW_NAME")||"" };
}



function setFieldOptions(key, optionsArr) {
  key = String(key || "").trim();
  const clean = (optionsArr || []).map(o => String(o).trim()).filter(Boolean);
  const s = sh("Config");
  const data = s.getDataRange().getValues();
  const head = data[0];
  const kI = head.indexOf("key"), oI = head.indexOf("options");
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][kI]).trim() !== key) continue;
    s.getRange(i + 1, oI + 1).setValue(clean.join(","));
    return clean.join(",");
  }
  throw new Error("Field not found in Config.");
}


const BREAK_OPTS_PROP = "BREAK_OPTIONS";
const DEFAULT_BREAK_OPTS = ["Tea","Lunch","Meeting","Technical","Personal"];
function getBreakOptions() {
  const raw = PropertiesService.getScriptProperties().getProperty(BREAK_OPTS_PROP);
  return raw ? JSON.parse(raw) : DEFAULT_BREAK_OPTS;
}
function saveBreakOptions(list) {
  const clean = (list||[]).map(o=>String(o).trim()).filter(Boolean);
  PropertiesService.getScriptProperties().setProperty(BREAK_OPTS_PROP, JSON.stringify(clean));
  return clean;
}


/* ================================================
   AUDIT LOG
   ================================================ */
const AUDIT_HEADERS = ["timestamp","editor_name","editor_email","google_email",
                        "action","row","record_id","changes"];

function ensureAuditLog(file) {
  file = file || ss();
  let s = file.getSheetByName("AuditLog");
  if (!s) { s = file.insertSheet("AuditLog"); s.appendRow(AUDIT_HEADERS); }
  return s;
}

/* changes = [{key, oldVal, newVal, label?}, ...] — stored as one JSON blob,
   so one row covers 1 field or 20 fields changed in the same save. */
function logAudit(action, editor, recordUid, rowNum, changes) {
  ensureAuditLog().appendRow([
    Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd HH:mm:ss"),
    (editor && editor.name) || "",
    (editor && editor.email) || "",
    Session.getActiveUser().getEmail() || "",
    action, rowNum, recordUid,
    JSON.stringify(changes)
  ]);
}


function deleteRawData(uid, editor) {
  uid = String(uid || "").trim();
  if (!uid) throw new Error("Missing record id.");

  const s = sh("Data");
  const lastRow = s.getLastRow(), lastCol = s.getLastColumn();
  const H = s.getRange(1, 1, 1, lastCol).getValues()[0];
  const idCol = H.indexOf("unique_id");
  if (idCol === -1) throw new Error("Data sheet is missing a 'unique_id' column.");

  const data = lastRow > 1 ? s.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
  const idx = data.findIndex(r => String(r[idCol]).trim() === uid);
  if (idx === -1) throw new Error("Record not found — it may already be deleted.");

  const rowNum = idx + 2;
  const snapshot = {};
  H.forEach((h, i) => { snapshot[h] = data[idx][i]; });
  s.deleteRow(rowNum);

  try { logAudit("Delete", editor, uid, rowNum, [{ key:"record", oldVal:snapshot, newVal:null }]); }
  catch (e) {}

  const emails = getAdminNotifyEmails();
  if (emails.length) {
    const loginLabel = editor && (editor.name || editor.email)
      ? `${editor.name || "Unknown"} (${editor.email || "no email"})` : "Unknown";
    const body = `A data record was deleted in Workflow Hub.\n\n`
      + `Deleted by (login): ${loginLabel}\n`
      + `Google account: ${Session.getActiveUser().getEmail() || "Unknown"}\n`
      + `Record: ${uid} (was row ${rowNum})`;
    emails.forEach(email => MailApp.sendEmail({ to: email, subject: "Workflow Hub — Data Record Deleted", body }));
  }
  return true;
}

function getAuditLog() {
  const s = ensureAuditLog(); // self-creates if missing, so this never throws
  return s.getDataRange().getDisplayValues();
}






























//DynamicFormClosed 1



const CLOSED = "Force Closed";
const hdr_ = s => s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0];
function rowOf_(s, H, uid) {
  const n = s.getLastRow() - 1; if (n < 1 || !uid) return 0;
  const f = s.getRange(2, H.indexOf("unique_id") + 1, n, 1)
    .createTextFinder(uid).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}

function getOpenSessions() {
  const [H, ...rows] = sh("Data").getDataRange().getDisplayValues();
  const c = k => H.indexOf(k);
  return rows.filter(r => r[c("submission_status")] === "Auto-Saved").reverse()
    .map(r => ({ uid:r[c("unique_id")], email:r[c("email")], start:r[c("start_time")],
                 updated:r[c("updated_time")], work:r[c("duration")] }));
}

function forceCloseSession(uid, editor) {
  uid = String(uid || "").trim();
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const s = sh("Data"), H = hdr_(s), row = rowOf_(s, H, uid);
    if (!row) throw new Error("Session not found.");
    const cell = s.getRange(row, H.indexOf("submission_status") + 1), old = cell.getValue();
    if (old !== "Auto-Saved") throw new Error("Session is already " + old + ".");
    cell.setValue(CLOSED);
    s.getRange(row, H.indexOf("updated_time") + 1).setValue(Math.floor(Date.now() / 1000));
    try { logAudit("Force Close", editor, uid, row, [{ key:"submission_status", oldVal:old, newVal:CLOSED }]); } catch (e) {}
  } finally { lock.releaseLock(); }
  return true;
}

function checkSessionStatus(uid) {
  const s = sh("Data"), H = hdr_(s), row = rowOf_(s, H, String(uid || "").trim());
  return row && s.getRange(row, H.indexOf("submission_status") + 1).getValue() === CLOSED ? "CLOSED" : "OK";
}
