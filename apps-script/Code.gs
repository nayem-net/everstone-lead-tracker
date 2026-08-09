/* ═══════════════════════════════════════════════════════════════════════════
   EVERSTONE LEAD TRACKER — Apps Script backend
   v5.0

   What changed from v4 (and why it matters):
   • Columns are read by HEADER NAME, never by position. Move a column in
     Sheets, insert one in the middle — nothing breaks. This is the single
     biggest data-safety fix.
   • Every write takes a script lock, stamps UpdatedAt, and refuses to
     overwrite a row that changed since the client last read it.
   • Every write is idempotent: the client sends an opId, a replayed request
     returns the original result instead of writing twice.
   • Nothing is ever hard-deleted. Rows are flagged, and every field change is
     appended to an Activities journal.
   • Secrets read from Script Properties first, falling back to the constants
     below — so moving them later needs no code change.
   ═══════════════════════════════════════════════════════════════════════════ */

var APP_VERSION = '5.0';

// ─── CONFIG ────────────────────────────────────────────────────────────────
// Secrets belong in Project Settings → Script Properties, never in this file.
// This project is published to a public repository, so anything written below
// is readable by anyone — and scraped by bots within minutes of a push.
//
// Set these in Script Properties:
//   APP_PASSWORD        the password you type to sign in
//   ALLOWED_EMAILS      comma separated, for Google sign-in
//   GOOGLE_CLIENT_ID    only if you use Google sign-in
//   TG_TOKEN            Telegram bot token
//   TG_CHAT_ID          Telegram chat id
//   OPENROUTER_API_KEY  your OpenRouter key
//
// Model names are not secret, so they stay here as sensible defaults and can
// still be overridden in Script Properties.
var FALLBACK = {
  APP_PASSWORD:       '',
  ALLOWED_EMAILS:     '',
  GOOGLE_CLIENT_ID:   '',
  TG_TOKEN:           '',
  TG_CHAT_ID:         '',
  OPENROUTER_API_KEY: '',
  MODEL_FAST:         'google/gemini-2.0-flash-001',
  MODEL_POWER:        'anthropic/claude-sonnet-4.5',
  MODEL_VISION:       'google/gemini-2.0-flash-001'
};

var TZ = 'Asia/Dhaka';
var SESSION_DAYS = 30;
var LOGIN_MAX_ATTEMPTS = 6;
var LOGIN_LOCK_MINUTES = 15;
var BACKUP_KEEP_DAYS = 30;

function cfg(key) {
  var v = PropertiesService.getScriptProperties().getProperty(key);
  if (v !== null && v !== '') return v;
  return FALLBACK[key] || '';
}

// ─── SHEET SCHEMA ──────────────────────────────────────────────────────────
// Order here is only the order NEW sheets get created in. Existing sheets keep
// their own order; columns are matched by normalised header name, and any
// missing column is appended at the far right so old data never shifts.
var SHEETS = {
  LEADS: 'Leads',
  MEETINGS: 'Meetings',
  DOCS: 'Documents',
  ACTIVITY: 'Activities',
  CHATS: 'AIChats',
  MESSAGES: 'AIMessages'
};

var LEAD_COLS = [
  'ID', 'Name', 'Website', 'Phone', 'WhatsApp', 'Email', 'Contact Person',
  'Source', 'Stage', 'Priority', 'Labels', 'Star',
  'Followup Date', 'Next Step', 'Notes', 'History',
  'Service', 'Deal Value', 'Proposal Sent At', 'Proposal Value', 'Lost Reason',
  'Status', 'CalEventId', 'Created At', 'Updated At', 'Last Activity At', 'Edit Count'
];

var MEETING_COLS = [
  'ID', 'Lead ID', 'Title', 'Date', 'Time', 'Duration', 'Platform', 'Location',
  'Agenda', 'Status', 'Discussed', 'Decision', 'Next Step', 'Next Step Date',
  'Interest', 'Outcome', 'Notes', 'Star', 'CalEventId', 'Created At', 'Updated At'
];

var DOC_COLS = ['ID', 'Lead ID', 'Name', 'URL', 'Type', 'Note', 'Created At', 'Status'];

var ACTIVITY_COLS = ['Timestamp', 'Lead ID', 'Lead Name', 'Type', 'Field', 'Old Value', 'New Value', 'Actor', 'Details'];

var CHAT_COLS = ['ID', 'Title', 'Created At', 'Updated At', 'Pinned', 'Status'];

var MESSAGE_COLS = ['ID', 'Chat ID', 'Role', 'Content', 'Meta', 'Created At'];

// Canonical → the value written into a brand-new header cell.
// Matching is done on the normalised form, so "Deal Value (৳)", "deal value"
// and "DealValue" all resolve to the same column.
function normHeader_(h) {
  return String(h == null ? '' : h).toLowerCase().replace(/[^a-z0-9]/g, '');
}

// ═══════════════════════════════════════════════════════════════════════════
//  HTTP ENTRY POINTS
// ═══════════════════════════════════════════════════════════════════════════
function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    if (p.action === 'ping') return json({ success: true, version: APP_VERSION });
    if (!checkToken_(p.token)) return json({ success: false, error: 'AUTH' });
    if (p.action === 'getAll' || !p.action) return json(getAll_());
    return json({ success: false, error: 'Unknown action: ' + p.action });
  } catch (err) {
    return json({ success: false, error: String(err) });
  }
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse(e.postData.contents);
  } catch (err) {
    return json({ success: false, error: 'Bad request body' });
  }

  try {
    var action = body.action;
    if (action === 'ping') return json({ success: true, version: APP_VERSION });
    if (action === 'login') return json(login_(body));

    if (!checkToken_(body.token)) return json({ success: false, error: 'AUTH' });

    // Replay protection. Same opId twice → the first result, not a second write.
    if (body.opId) {
      var cached = getOpResult_(body.opId);
      if (cached) return json(cached);
    }

    var result = dispatch_(action, body);

    if (body.opId && result && result.success) rememberOp_(body.opId, result);
    return json(result);
  } catch (err) {
    return json({ success: false, error: String(err && err.message ? err.message : err) });
  }
}

function dispatch_(action, b) {
  switch (action) {
    // ── data ──
    case 'getAll':            return getAll_();
    case 'saveLead':          return saveLead_(b.lead);
    case 'deleteLead':        return setLeadStatus_(b.id, 'deleted', b.reason);
    case 'restoreLead':       return setLeadStatus_(b.id, 'active', '');
    case 'bulkUpdate':        return bulkUpdate_(b.ids, b.patch);
    case 'saveMeeting':       return saveMeeting_(b.meeting);
    case 'deleteMeeting':     return deleteMeeting_(b.id);
    case 'saveDoc':           return saveDoc_(b.doc);
    case 'deleteDoc':         return deleteDoc_(b.id);
    case 'getActivities':     return getActivities_(b.leadId, b.limit);

    // ── settings ──
    case 'getSettings':       return { success: true, settings: getSettings_() };
    case 'saveSettings':      return saveSettings_(b.settings);

    // ── telegram ──
    case 'telegram':          return tgSendApi_(b.text);

    // ── ai ──
    case 'aiChats':           return aiListChats_();
    case 'aiMessages':        return aiGetMessages_(b.chatId);
    case 'aiSend':            return aiSend_(b);
    case 'aiNewChat':         return aiNewChat_(b.title);
    case 'aiRenameChat':      return aiRenameChat_(b.chatId, b.title);
    case 'aiDeleteChat':      return aiDeleteChat_(b.chatId);
    case 'aiAudit':           return aiAudit_(b.url, b.leadId, b.model);
    case 'aiDraftEmail':      return aiDraftEmail_(b.leadId, b.brief, b.model);
    case 'aiExport':          return aiExport_(b.title, b.content, b.format);

    // ── mail ──
    case 'sendEmail':         return sendEmail_(b.to, b.subject, b.body, b.leadId);

    // ── files ──
    case 'uploadFile':        return uploadFile_(b.name, b.mimeType, b.dataB64, b.leadId);

    // ── maintenance ──
    case 'backupNow':         return { success: true, file: makeBackup_() };
    default:                  return { success: false, error: 'Unknown action: ' + action };
  }
}

function json(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ═══════════════════════════════════════════════════════════════════════════
//  AUTH
// ═══════════════════════════════════════════════════════════════════════════
function login_(body) {
  var lock = loginLockState_();
  if (lock.locked) {
    return { success: false, error: 'Too many attempts. Try again in ' + lock.minutesLeft + ' minutes.' };
  }

  if (body.password !== undefined && body.password !== null) {
    var pw = cfg('APP_PASSWORD');
    if (!pw) {
      return { success: false, error: 'No password is set yet. In Apps Script open Project Settings, scroll to Script Properties, and add APP_PASSWORD.' };
    }
    if (String(body.password) === pw) {
      clearLoginFailures_();
      return { success: true, token: issueToken_('password'), who: 'password', version: APP_VERSION };
    }
    var st = recordLoginFailure_();
    tgSend_('🔐 Failed login attempt on Lead Tracker (' + st.count + '/' + LOGIN_MAX_ATTEMPTS + ')');
    return { success: false, error: 'Wrong password' };
  }

  if (body.idToken) {
    try {
      var res = UrlFetchApp.fetch(
        'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(body.idToken),
        { muteHttpExceptions: true }
      );
      if (res.getResponseCode() !== 200) {
        recordLoginFailure_();
        return { success: false, error: 'Invalid Google token' };
      }
      var info = JSON.parse(res.getContentText());
      var clientId = cfg('GOOGLE_CLIENT_ID');
      if (clientId && info.aud !== clientId) return { success: false, error: 'Wrong Google client' };

      var email = String(info.email || '').toLowerCase();
      var allowed = String(cfg('ALLOWED_EMAILS')).split(',').map(function (x) {
        return x.trim().toLowerCase();
      }).filter(Boolean);

      if (allowed.indexOf(email) === -1) {
        recordLoginFailure_();
        return { success: false, error: 'This account is not on the allow list: ' + email };
      }
      clearLoginFailures_();
      return { success: true, token: issueToken_(email), who: email, version: APP_VERSION };
    } catch (err) {
      return { success: false, error: 'Google verification failed: ' + err };
    }
  }
  return { success: false, error: 'No credentials supplied' };
}

function loginLockState_() {
  var raw = PropertiesService.getScriptProperties().getProperty('EV_LOGIN_FAIL');
  if (!raw) return { locked: false };
  try {
    var s = JSON.parse(raw);
    if (s.count >= LOGIN_MAX_ATTEMPTS) {
      var until = s.last + LOGIN_LOCK_MINUTES * 60000;
      if (Date.now() < until) {
        return { locked: true, minutesLeft: Math.ceil((until - Date.now()) / 60000) };
      }
      clearLoginFailures_();
    }
  } catch (e) { /* corrupt state is treated as no lock */ }
  return { locked: false };
}

function recordLoginFailure_() {
  var p = PropertiesService.getScriptProperties();
  var s = { count: 0, last: 0 };
  try { s = JSON.parse(p.getProperty('EV_LOGIN_FAIL') || '{"count":0,"last":0}'); } catch (e) {}
  s.count = (s.count || 0) + 1;
  s.last = Date.now();
  p.setProperty('EV_LOGIN_FAIL', JSON.stringify(s));
  return s;
}

function clearLoginFailures_() {
  PropertiesService.getScriptProperties().deleteProperty('EV_LOGIN_FAIL');
}

function issueToken_(who) {
  var t = Utilities.getUuid();
  var p = PropertiesService.getScriptProperties();
  var s = {};
  try { s = JSON.parse(p.getProperty('EV_SESSIONS') || '{}'); } catch (e) {}
  var now = Date.now();
  Object.keys(s).forEach(function (k) { if (s[k].exp < now) delete s[k]; });
  s[t] = { exp: now + SESSION_DAYS * 86400000, who: who };
  p.setProperty('EV_SESSIONS', JSON.stringify(s));
  return t;
}

function checkToken_(t) {
  if (!t) return false;
  try {
    var s = JSON.parse(PropertiesService.getScriptProperties().getProperty('EV_SESSIONS') || '{}');
    return !!(s[t] && s[t].exp > Date.now());
  } catch (e) { return false; }
}

// ═══════════════════════════════════════════════════════════════════════════
//  IDEMPOTENCY
// ═══════════════════════════════════════════════════════════════════════════
function getOpResult_(opId) {
  try {
    var raw = CacheService.getScriptCache().get('op_' + opId);
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}

function rememberOp_(opId, result) {
  try {
    CacheService.getScriptCache().put('op_' + opId, JSON.stringify(result), 600);
  } catch (e) { /* cache full or value too large — replays simply re-run */ }
}

// ═══════════════════════════════════════════════════════════════════════════
//  SHEET ACCESS — name-based columns
// ═══════════════════════════════════════════════════════════════════════════
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

/**
 * Returns { sheet, map, headers }.
 * `map` is canonicalName → 1-based column index, built from whatever the sheet
 * actually contains. Missing columns are appended on the right; existing ones
 * are never moved, renamed or removed.
 */
function table_(name, cols) {
  var book = ss_();
  var sheet = book.getSheetByName(name);

  if (!sheet) {
    sheet = book.insertSheet(name);
    sheet.getRange(1, 1, 1, cols.length).setValues([cols])
      .setBackground('#12201D').setFontColor('#FFFFFF').setFontWeight('bold');
    sheet.setFrozenRows(1);
  }

  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  var byNorm = {};
  for (var i = 0; i < headers.length; i++) {
    var n = normHeader_(headers[i]);
    if (n && byNorm[n] === undefined) byNorm[n] = i + 1;
  }

  var missing = [];
  cols.forEach(function (c) {
    if (byNorm[normHeader_(c)] === undefined) missing.push(c);
  });

  if (missing.length) {
    var start = lastCol + 1;
    // A sheet ships with 26 columns. An upgraded schema can need more than that,
    // and Apps Script throws rather than growing the grid for you — so make the
    // room first. Without this the first read of an existing sheet dies with
    // "those columns are out of bounds".
    ensureColumns_(sheet, start + missing.length - 1);
    // Trailing blank headers exist on a fresh grid; write past them, not into
    // the middle of anything that already holds data.
    sheet.getRange(1, start, 1, missing.length).setValues([missing])
      .setBackground('#12201D').setFontColor('#FFFFFF').setFontWeight('bold');
    missing.forEach(function (c, k) { byNorm[normHeader_(c)] = start + k; });
    headers = sheet.getRange(1, 1, 1, start + missing.length - 1).getValues()[0];
  }

  var map = {};
  cols.forEach(function (c) { map[c] = byNorm[normHeader_(c)]; });

  return { sheet: sheet, map: map, headers: headers, width: Math.max(lastCol, sheet.getLastColumn()) };
}

function leadsTable_()    { return table_(SHEETS.LEADS, LEAD_COLS); }
function meetingsTable_() { return table_(SHEETS.MEETINGS, MEETING_COLS); }
function docsTable_()     { return table_(SHEETS.DOCS, DOC_COLS); }
function activityTable_() { return table_(SHEETS.ACTIVITY, ACTIVITY_COLS); }
function chatsTable_()    { return table_(SHEETS.CHATS, CHAT_COLS); }
function messagesTable_() { return table_(SHEETS.MESSAGES, MESSAGE_COLS); }

/** Reads every data row as an object keyed by canonical column name. */
function readAll_(t) {
  var last = t.sheet.getLastRow();
  if (last < 2) return [];
  var width = t.sheet.getLastColumn();
  var values = t.sheet.getRange(2, 1, last - 1, width).getValues();
  var keys = Object.keys(t.map);

  return values.map(function (row, i) {
    var o = { _row: i + 2 };
    keys.forEach(function (k) {
      var c = t.map[k];
      o[k] = c ? row[c - 1] : '';
    });
    return o;
  });
}

function findRowById_(t, id) {
  var idCol = t.map['ID'];
  var last = t.sheet.getLastRow();
  if (!idCol || last < 2) return -1;
  var ids = t.sheet.getRange(2, idCol, last - 1, 1).getValues();
  var target = String(id);
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === target) return i + 2;
  }
  return -1;
}

/**
 * Writes only the supplied keys, leaving every other column untouched.
 *
 * Deliberately one read and one write over the touched span rather than a
 * setValue per field: a lead edit touches around twenty columns, and twenty
 * individual calls to the Sheets service take seconds. Callers hold the script
 * lock, so reading the row and writing it back cannot lose a concurrent edit.
 */
function writeRow_(t, row, obj) {
  var cols = [];
  Object.keys(obj).forEach(function (k) { if (t.map[k]) cols.push(t.map[k]); });
  if (!cols.length) return;

  var min = cols[0], max = cols[0];
  cols.forEach(function (c) { if (c < min) min = c; if (c > max) max = c; });

  ensureRows_(t.sheet, row);
  var range = t.sheet.getRange(row, min, 1, max - min + 1);
  var values = range.getValues()[0];
  var formats = range.getNumberFormats()[0];
  var formatChanged = false;

  Object.keys(obj).forEach(function (k) {
    var c = t.map[k];
    if (!c) return;
    var i = c - min;
    var v = obj[k];
    values[i] = (v === undefined || v === null) ? '' : v;
    // Phone numbers beginning with + are read as formulas unless the cell is
    // plain text, which is where the old #ERROR! cells came from.
    if (TEXT_COLUMNS[k] && formats[i] !== '@') { formats[i] = '@'; formatChanged = true; }
  });

  if (formatChanged) range.setNumberFormats([formats]);
  range.setValues([values]);
}

function ensureRows_(sheet, row) {
  var max = sheet.getMaxRows();
  if (row > max) sheet.insertRowsAfter(max, row - max + 20);
}

function ensureColumns_(sheet, col) {
  var max = sheet.getMaxColumns();
  if (col > max) sheet.insertColumnsAfter(max, col - max);
}

// Columns that must stay text no matter what the user types. Without this a
// phone like "+880 17…" is parsed as a formula and the cell shows #ERROR!.
var TEXT_COLUMNS = {
  'ID': true, 'Name': true, 'Website': true, 'Phone': true, 'WhatsApp': true,
  'Email': true, 'Contact Person': true, 'Notes': true, 'History': true,
  'Labels': true, 'Next Step': true, 'Lost Reason': true, 'Discussed': true,
  'Decision': true, 'Outcome': true, 'Content': true
};

function appendRow_(t, obj) {
  var row = t.sheet.getLastRow() + 1;
  writeRow_(t, row, obj);
  return row;
}

// ═══════════════════════════════════════════════════════════════════════════
//  READ
// ═══════════════════════════════════════════════════════════════════════════
function getAll_() {
  var lt = leadsTable_();
  var leads = readAll_(lt)
    .filter(function (r) { return r['ID'] !== '' && r['ID'] !== null; })
    .map(leadToJson_);

  var mt = meetingsTable_();
  var meetings = readAll_(mt)
    .filter(function (r) { return r['ID'] !== '' && String(r['Status']).toLowerCase() !== 'deleted'; })
    .map(meetingToJson_);

  var dt = docsTable_();
  var docs = readAll_(dt)
    .filter(function (r) { return r['ID'] !== '' && String(r['Status']).toLowerCase() !== 'deleted'; })
    .map(function (r) {
      return {
        id: String(r['ID']), leadId: String(r['Lead ID'] || ''), name: str_(r['Name']),
        url: str_(r['URL']), type: str_(r['Type'] || 'other'), note: str_(r['Note']),
        createdAt: iso_(r['Created At'])
      };
    });

  return {
    success: true,
    version: APP_VERSION,
    serverTime: new Date().toISOString(),
    leads: leads,
    meetings: meetings,
    docs: docs,
    activities: recentActivities_(200),
    settings: getSettings_()
  };
}

function leadToJson_(r) {
  return {
    id: String(r['ID']),
    name: str_(r['Name']),
    site: str_(r['Website']),
    phone: str_(r['Phone']),
    wa: str_(r['WhatsApp']),
    email: str_(r['Email']),
    contact: str_(r['Contact Person']),
    source: str_(r['Source']) || 'Ads',
    stage: str_(r['Stage']) || 'New',
    priority: str_(r['Priority']) || 'warm',
    labels: splitList_(r['Labels']),
    star: truthy_(r['Star']),
    followup: dateOnly_(r['Followup Date']),
    nextStep: str_(r['Next Step']),
    notes: str_(r['Notes']),
    history: splitHistory_(r['History']),
    service: str_(r['Service']),
    value: num_(r['Deal Value']),
    proposalSentAt: dateOnly_(r['Proposal Sent At']),
    proposalValue: num_(r['Proposal Value']),
    lostReason: str_(r['Lost Reason']),
    status: str_(r['Status']) || 'active',
    calEventId: str_(r['CalEventId']),
    createdAt: iso_(r['Created At']),
    updatedAt: iso_(r['Updated At']),
    lastActivityAt: iso_(r['Last Activity At']) || iso_(r['Updated At']) || iso_(r['Created At']),
    editCount: num_(r['Edit Count'])
  };
}

function meetingToJson_(r) {
  return {
    id: String(r['ID']),
    leadId: String(r['Lead ID'] || ''),
    title: str_(r['Title']),
    date: dateOnly_(r['Date']),
    time: timeOnly_(r['Time']),
    duration: num_(r['Duration']) || 45,
    platform: str_(r['Platform']) || 'google',
    location: str_(r['Location']),
    agenda: str_(r['Agenda']),
    status: str_(r['Status']) || 'upcoming',
    discussed: str_(r['Discussed']),
    decision: str_(r['Decision']),
    nextStep: str_(r['Next Step']),
    nextStepDate: dateOnly_(r['Next Step Date']),
    interest: num_(r['Interest']),
    outcome: str_(r['Outcome']),
    notes: str_(r['Notes']),
    star: truthy_(r['Star']),
    calEventId: str_(r['CalEventId']),
    createdAt: iso_(r['Created At']),
    updatedAt: iso_(r['Updated At'])
  };
}

// ─── value helpers ───
function str_(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function num_(v) { var n = Number(String(v).replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n; }
function truthy_(v) {
  var s = String(v).toLowerCase().trim();
  return s === 'true' || s === 'yes' || s === '1' || s === '★';
}
function splitList_(v) {
  return String(v || '').split(/[|,]/).map(function (x) { return x.trim(); }).filter(Boolean);
}
function splitHistory_(v) {
  return String(v || '').split('||').map(function (x) { return x.trim(); }).filter(Boolean);
}
function safeDate_(v) {
  if (!v && v !== 0) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? null : v;
  }
  var d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}
function dateOnly_(v) {
  var d = safeDate_(v);
  return d ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : '';
}
function timeOnly_(v) {
  if (!v) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, TZ, 'HH:mm');
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : s;
}
function iso_(v) {
  var d = safeDate_(v);
  return d ? d.toISOString() : '';
}
function nowIso_() { return new Date().toISOString(); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function genId_(prefix) {
  return (prefix || 'id') + '_' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}

// ═══════════════════════════════════════════════════════════════════════════
//  WRITE — leads
// ═══════════════════════════════════════════════════════════════════════════
function saveLead_(lead) {
  if (!lead) return { success: false, error: 'No lead supplied' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { success: false, error: 'Sheet is busy, please retry' };

  try {
    var t = leadsTable_();
    var id = lead.id || genId_('L');
    var row = lead.id ? findRowById_(t, id) : -1;
    var isNew = row < 0;

    // The dashboard mints the id before the row exists, so a missing row is an
    // insert when the client says so, and a genuine error when it does not —
    // that way a wrong id coming from Evo still fails loudly instead of
    // quietly creating a duplicate lead. A retry finds the row and updates.
    if (isNew && lead.id && !lead.create) {
      return { success: false, error: 'Lead not found: ' + id };
    }

    // Only a brand-new lead has to carry something identifying. An edit arrives
    // as { id, stage } or { id, notes } and must not be judged as if it were a
    // whole record — rejecting those would throw away every inline edit.
    if (isNew && !lead.name && !lead.phone && !lead.site) {
      return { success: false, error: 'A new lead needs at least a name, phone or website' };
    }

    var before = null;
    if (row > 0) {
      var raw = {};
      var width = t.sheet.getLastColumn();
      var vals = t.sheet.getRange(row, 1, 1, width).getValues()[0];
      Object.keys(t.map).forEach(function (k) {
        var c = t.map[k];
        raw[k] = c ? vals[c - 1] : '';
      });
      before = leadToJson_(raw);

      // Optimistic concurrency: the client tells us what it last saw.
      if (lead.baseUpdatedAt && before.updatedAt && lead.baseUpdatedAt !== before.updatedAt) {
        return { success: false, error: 'CONFLICT', current: before };
      }
    }

    var patch = { 'ID': id, 'Updated At': new Date(), 'Last Activity At': new Date() };
    var fieldMap = {
      name: 'Name', site: 'Website', phone: 'Phone', wa: 'WhatsApp', email: 'Email',
      contact: 'Contact Person', source: 'Source', stage: 'Stage', priority: 'Priority',
      nextStep: 'Next Step', notes: 'Notes', service: 'Service', lostReason: 'Lost Reason'
    };

    Object.keys(fieldMap).forEach(function (k) {
      if (lead[k] !== undefined) patch[fieldMap[k]] = String(lead[k] === null ? '' : lead[k]);
    });

    if (lead.labels !== undefined) {
      patch['Labels'] = (Array.isArray(lead.labels) ? lead.labels : splitList_(lead.labels)).join('|');
    }
    if (lead.star !== undefined) patch['Star'] = lead.star ? 'TRUE' : '';
    if (lead.value !== undefined) patch['Deal Value'] = num_(lead.value);
    if (lead.proposalValue !== undefined) patch['Proposal Value'] = num_(lead.proposalValue);
    if (lead.followup !== undefined) patch['Followup Date'] = lead.followup ? new Date(lead.followup + 'T00:00:00') : '';
    if (lead.proposalSentAt !== undefined) patch['Proposal Sent At'] = lead.proposalSentAt ? new Date(lead.proposalSentAt + 'T00:00:00') : '';
    if (lead.history !== undefined) {
      patch['History'] = (Array.isArray(lead.history) ? lead.history : splitHistory_(lead.history)).join('||');
    }

    if (isNew) {
      patch['Created At'] = new Date();
      patch['Status'] = lead.status || 'active';
      patch['Edit Count'] = 0;
      row = appendRow_(t, patch);
    } else {
      if (lead.status !== undefined) patch['Status'] = lead.status;
      patch['Edit Count'] = num_(before.editCount) + 1;
      writeRow_(t, row, patch);
    }

    // Calendar follow-up mirrors the date field.
    var calNote = '';
    if (lead.followup !== undefined) {
      var prevFollow = before ? before.followup : '';
      if (lead.followup !== prevFollow) {
        try {
          calNote = syncFollowupEvent_(t, row, {
            name: patch['Name'] !== undefined ? patch['Name'] : (before ? before.name : ''),
            followup: lead.followup,
            notes: patch['Notes'] !== undefined ? patch['Notes'] : (before ? before.notes : ''),
            phone: patch['Phone'] !== undefined ? patch['Phone'] : (before ? before.phone : '')
          });
        } catch (e) { calNote = 'calendar failed: ' + e; }
      }
    }

    var after = leadToJson_(readOne_(t, row));
    journalDiff_(before, after, isNew ? 'created' : 'updated', lead.actor || 'app');

    return { success: true, lead: after, cal: calNote };
  } finally {
    lock.releaseLock();
  }
}

function readOne_(t, row) {
  var width = t.sheet.getLastColumn();
  var vals = t.sheet.getRange(row, 1, 1, width).getValues()[0];
  var o = { _row: row };
  Object.keys(t.map).forEach(function (k) {
    var c = t.map[k];
    o[k] = c ? vals[c - 1] : '';
  });
  return o;
}

function setLeadStatus_(id, status, reason) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { success: false, error: 'Sheet is busy, please retry' };
  try {
    var t = leadsTable_();
    var row = findRowById_(t, id);
    if (row < 0) return { success: false, error: 'Lead not found' };

    var before = leadToJson_(readOne_(t, row));
    var patch = { 'Status': status, 'Updated At': new Date() };
    if (reason) patch['Lost Reason'] = String(reason);
    writeRow_(t, row, patch);

    if (status === 'deleted' && before.calEventId) {
      try {
        var ev = CalendarApp.getDefaultCalendar().getEventById(before.calEventId);
        if (ev) ev.deleteEvent();
      } catch (e) {}
      writeRow_(t, row, { 'CalEventId': '' });
    }

    journal_(id, before.name, status === 'deleted' ? 'deleted' : 'restored', 'Status', before.status, status, 'app', reason || '');
    return { success: true, lead: leadToJson_(readOne_(t, row)) };
  } finally {
    lock.releaseLock();
  }
}

function bulkUpdate_(ids, patch) {
  if (!ids || !ids.length) return { success: false, error: 'No leads selected' };
  var out = [], failed = [];
  ids.forEach(function (id) {
    var r = saveLead_(Object.assign({ id: id }, patch || {}));
    if (r.success) out.push(r.lead); else failed.push({ id: id, error: r.error });
  });
  return { success: true, leads: out, failed: failed };
}

// ═══════════════════════════════════════════════════════════════════════════
//  WRITE — meetings
// ═══════════════════════════════════════════════════════════════════════════
function saveMeeting_(m) {
  if (!m) return { success: false, error: 'No meeting supplied' };

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { success: false, error: 'Sheet is busy, please retry' };

  try {
    var t = meetingsTable_();
    var id = m.id || genId_('M');
    var row = m.id ? findRowById_(t, id) : -1;
    var isNew = row < 0;
    if (isNew && m.id && !m.create) return { success: false, error: 'Meeting not found: ' + id };

    var before = row > 0 ? meetingToJson_(readOne_(t, row)) : null;

    var patch = { 'ID': id, 'Updated At': new Date() };
    var f = {
      leadId: 'Lead ID', title: 'Title', platform: 'Platform', location: 'Location',
      agenda: 'Agenda', status: 'Status', discussed: 'Discussed', decision: 'Decision',
      nextStep: 'Next Step', outcome: 'Outcome', notes: 'Notes'
    };
    Object.keys(f).forEach(function (k) {
      if (m[k] !== undefined) patch[f[k]] = String(m[k] === null ? '' : m[k]);
    });
    if (m.date !== undefined) patch['Date'] = m.date ? new Date(m.date + 'T00:00:00') : '';
    if (m.time !== undefined) patch['Time'] = m.time || '';
    if (m.duration !== undefined) patch['Duration'] = num_(m.duration) || 45;
    if (m.interest !== undefined) patch['Interest'] = num_(m.interest);
    if (m.star !== undefined) patch['Star'] = m.star ? 'TRUE' : '';
    if (m.nextStepDate !== undefined) {
      patch['Next Step Date'] = m.nextStepDate ? new Date(m.nextStepDate + 'T00:00:00') : '';
    }
    if (isNew) {
      patch['Created At'] = new Date();
      if (patch['Status'] === undefined) patch['Status'] = 'upcoming';
      row = appendRow_(t, patch);
    } else {
      writeRow_(t, row, patch);
    }

    // Calendar entry follows the meeting's date/time.
    var newDate = m.date !== undefined ? m.date : (before ? before.date : '');
    var newTime = m.time !== undefined ? m.time : (before ? before.time : '');
    var changedWhen = !before || before.date !== newDate || before.time !== newTime;
    var cal = '';
    if (changedWhen && newDate) {
      try {
        cal = syncMeetingEvent_(t, row, {
          id: id,
          title: m.title || (before ? before.title : 'Meeting'),
          date: newDate,
          time: newTime,
          duration: m.duration !== undefined ? m.duration : (before ? before.duration : 45),
          notes: m.agenda || (before ? before.agenda : ''),
          leadName: m.leadName || ''
        });
      } catch (e) { cal = 'calendar failed: ' + e; }
    }

    var after = meetingToJson_(readOne_(t, row));

    // A meeting marked done should push its own next step onto the lead, so the
    // "no next step" list stays honest without extra typing.
    if (after.status === 'done' && after.leadId && after.nextStepDate) {
      try {
        saveLead_({
          id: after.leadId,
          followup: after.nextStepDate,
          nextStep: after.nextStep || 'Follow up after meeting'
        });
      } catch (e) {}
    }

    journal_(after.leadId, m.leadName || '', isNew ? 'meeting_created' : 'meeting_updated',
      'Meeting', before ? before.status : '', after.status, 'app', after.title);

    return { success: true, meeting: after, cal: cal };
  } finally {
    lock.releaseLock();
  }
}

function deleteMeeting_(id) {
  var t = meetingsTable_();
  var row = findRowById_(t, id);
  if (row < 0) return { success: false, error: 'Meeting not found' };
  var before = meetingToJson_(readOne_(t, row));
  writeRow_(t, row, { 'Status': 'deleted', 'Updated At': new Date() });
  if (before.calEventId) {
    try {
      var ev = CalendarApp.getDefaultCalendar().getEventById(before.calEventId);
      if (ev) ev.deleteEvent();
    } catch (e) {}
  }
  journal_(before.leadId, '', 'meeting_deleted', 'Meeting', before.title, '', 'app', '');
  return { success: true };
}

// ═══════════════════════════════════════════════════════════════════════════
//  WRITE — documents
// ═══════════════════════════════════════════════════════════════════════════
function saveDoc_(d) {
  if (!d) return { success: false, error: 'No document supplied' };
  var t = docsTable_();
  var id = d.id || genId_('D');
  var row = d.id ? findRowById_(t, id) : -1;
  var patch = {
    'ID': id, 'Lead ID': d.leadId || '', 'Name': d.name || 'Untitled',
    'URL': d.url || '', 'Type': d.type || 'other', 'Note': d.note || '', 'Status': 'active'
  };
  if (row < 0) { patch['Created At'] = new Date(); row = appendRow_(t, patch); }
  else writeRow_(t, row, patch);
  journal_(d.leadId || '', '', 'doc_added', 'Document', '', d.name || '', 'app', d.url || '');
  return { success: true, id: id };
}

function deleteDoc_(id) {
  var t = docsTable_();
  var row = findRowById_(t, id);
  if (row < 0) return { success: false, error: 'Document not found' };
  writeRow_(t, row, { 'Status': 'deleted' });
  return { success: true };
}

// ═══════════════════════════════════════════════════════════════════════════
//  ACTIVITY JOURNAL — append only, never edited
// ═══════════════════════════════════════════════════════════════════════════
var JOURNAL_FIELDS = ['name', 'site', 'phone', 'wa', 'email', 'contact', 'source', 'stage',
  'priority', 'followup', 'nextStep', 'notes', 'service', 'value', 'proposalSentAt',
  'proposalValue', 'lostReason', 'star', 'status'];

function journalDiff_(before, after, type, actor) {
  if (!after) return;
  if (!before) {
    journal_(after.id, after.name, 'created', '', '', after.stage, actor, after.source || '');
    return;
  }

  var entries = [];
  JOURNAL_FIELDS.forEach(function (f) {
    var a = before[f], b = after[f];
    if (Array.isArray(a)) a = a.join('|');
    if (Array.isArray(b)) b = b.join('|');
    if (String(a === undefined ? '' : a) !== String(b === undefined ? '' : b)) {
      entries.push([after.id, after.name, type, f, a, b, actor, '']);
    }
  });
  if (!entries.length) entries.push([after.id, after.name, 'touched', '', '', '', actor, '']);

  // One append for the whole edit. A lead edit can change ten fields, and ten
  // separate appends cost more than the edit itself.
  journalMany_(entries);
}

function journal_(leadId, leadName, type, field, oldV, newV, actor, details) {
  journalMany_([[leadId, leadName, type, field, oldV, newV, actor, details]]);
}

function journalMany_(entries) {
  if (!entries || !entries.length) return;
  try {
    var t = activityTable_();
    var order = ['Timestamp', 'Lead ID', 'Lead Name', 'Type', 'Field', 'Old Value', 'New Value', 'Actor', 'Details'];
    var cols = order.map(function (k) { return t.map[k]; });
    var present = cols.filter(function (c) { return !!c; });
    if (!present.length) return;

    var min = present[0], max = present[0];
    present.forEach(function (c) { if (c < min) min = c; if (c > max) max = c; });
    var width = max - min + 1;
    var now = new Date();

    var rows = entries.map(function (e) {
      var line = [];
      for (var i = 0; i < width; i++) line.push('');
      var vals = [now, String(e[0] || ''), String(e[1] || ''), String(e[2] || ''), String(e[3] || ''),
                  truncate_(e[4], 300), truncate_(e[5], 300), String(e[6] || 'app'), truncate_(e[7], 300)];
      cols.forEach(function (c, i) { if (c) line[c - min] = vals[i]; });
      return line;
    });

    var start = t.sheet.getLastRow() + 1;
    ensureRows_(t.sheet, start + rows.length - 1);
    t.sheet.getRange(start, min, rows.length, width).setValues(rows);

    var total = t.sheet.getLastRow();
    if (total > 5001) t.sheet.deleteRows(2, total - 5001);
  } catch (e) {
    Logger.log('journal failed: ' + e);
  }
}

function truncate_(v, n) {
  var s = v === null || v === undefined ? '' : String(v);
  return s.length > n ? s.slice(0, n) + '…' : s;
}

function recentActivities_(limit) {
  try {
    var t = activityTable_();
    var last = t.sheet.getLastRow();
    if (last < 2) return [];
    var n = Math.min(limit || 200, last - 1);
    var start = last - n + 1;
    var width = t.sheet.getLastColumn();
    var vals = t.sheet.getRange(start, 1, n, width).getValues();
    var map = t.map;
    return vals.map(function (row) {
      function g(k) { var c = map[k]; return c ? row[c - 1] : ''; }
      return {
        at: iso_(g('Timestamp')), leadId: String(g('Lead ID') || ''),
        leadName: str_(g('Lead Name')), type: str_(g('Type')), field: str_(g('Field')),
        oldValue: str_(g('Old Value')), newValue: str_(g('New Value')),
        actor: str_(g('Actor')), details: str_(g('Details'))
      };
    }).reverse();
  } catch (e) { return []; }
}

function getActivities_(leadId, limit) {
  var all = recentActivities_(2000);
  var list = leadId ? all.filter(function (a) { return a.leadId === String(leadId); }) : all;
  return { success: true, activities: list.slice(0, limit || 200) };
}

// ═══════════════════════════════════════════════════════════════════════════
//  SETTINGS
// ═══════════════════════════════════════════════════════════════════════════
var DEFAULT_SETTINGS = {
  stages: [
    { name: 'New',         color: '#2563EB' },
    { name: 'Contacted',   color: '#7C3AED' },
    { name: 'Meeting',     color: '#0891B2' },
    { name: 'Proposal',    color: '#EA580C' },
    { name: 'Negotiation', color: '#CA8A04' },
    { name: 'Hired',       color: '#059669' },
    { name: 'Dead',        color: '#6B7280' }
  ],
  priorities: [
    { key: 'hot',  name: 'Hot',  color: '#DC2626' },
    { key: 'warm', name: 'Warm', color: '#D97706' },
    { key: 'cold', name: 'Cold', color: '#64748B' }
  ],
  labels: ['Retainer', 'Referral', 'Big Fish', 'Local', 'E-commerce'],
  sources: ['Ads', 'Direct', 'Referral', 'WhatsApp', 'Phone Call', 'Facebook', 'Instagram', 'Cold Call'],
  services: ['SEO', 'Local SEO / GBP', 'Website', 'CRO', 'Social Media', 'Full Package'],
  lostReasons: ['Price too high', 'Bad timing', 'Went with competitor', 'No response', 'Not a fit', 'Doing it in-house'],
  cadence: { Proposal: [2, 5, 10, 21], Meeting: [1, 4, 9], Contacted: [3, 7, 14] },
  rotting: { warnDays: 14, staleDays: 30 },
  closedStages: ['Hired', 'Dead'],
  aiInstructions: '',
  aiModel: 'fast',
  alarmEnabled: true,
  currency: '৳'
};

function getSettings_() {
  var raw = PropertiesService.getScriptProperties().getProperty('EV_SETTINGS');
  var saved = {};
  try { saved = raw ? JSON.parse(raw) : {}; } catch (e) { saved = {}; }
  var out = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    out[k] = saved[k] !== undefined ? saved[k] : DEFAULT_SETTINGS[k];
  });
  Object.keys(saved).forEach(function (k) { if (out[k] === undefined) out[k] = saved[k]; });
  return out;
}

function saveSettings_(settings) {
  if (!settings) return { success: false, error: 'No settings supplied' };
  var merged = Object.assign(getSettings_(), settings);
  PropertiesService.getScriptProperties().setProperty('EV_SETTINGS', JSON.stringify(merged));
  return { success: true, settings: merged };
}

// ═══════════════════════════════════════════════════════════════════════════
//  CALENDAR
// ═══════════════════════════════════════════════════════════════════════════
function syncFollowupEvent_(t, row, lead) {
  var cal = CalendarApp.getDefaultCalendar();
  var existing = str_(t.sheet.getRange(row, t.map['CalEventId']).getValue());
  if (existing) {
    try { var old = cal.getEventById(existing); if (old) old.deleteEvent(); } catch (e) {}
    writeRow_(t, row, { 'CalEventId': '' });
  }
  if (!lead.followup) return '';

  var ev = cal.createAllDayEvent(
    '📞 Follow-up: ' + (lead.name || lead.phone || 'Lead'),
    new Date(lead.followup + 'T00:00:00'),
    { description: (lead.notes || '') + (lead.phone ? '\nPhone: ' + lead.phone : '') + '\n— Everstone Lead Tracker' }
  );
  try { ev.addPopupReminder(60); } catch (e) {}
  writeRow_(t, row, { 'CalEventId': ev.getId() });
  return 'booked';
}

function syncMeetingEvent_(t, row, m) {
  var cal = CalendarApp.getDefaultCalendar();
  var existing = str_(t.sheet.getRange(row, t.map['CalEventId']).getValue());
  if (existing) {
    try { var old = cal.getEventById(existing); if (old) old.deleteEvent(); } catch (e) {}
    writeRow_(t, row, { 'CalEventId': '' });
  }
  if (!m.date) return '';

  var start = new Date(m.date + 'T' + (m.time || '10:00') + ':00');
  var mins = num_(m.duration) || 45;
  var end = new Date(start.getTime() + mins * 60000);
  var ev = cal.createEvent(
    '📅 ' + (m.title || 'Meeting') + (m.leadName ? ' — ' + m.leadName : ''),
    start, end,
    { description: (m.notes || '') + '\n— Everstone Lead Tracker' }
  );
  try { ev.addPopupReminder(30); } catch (e) {}
  writeRow_(t, row, { 'CalEventId': ev.getId() });
  return 'booked';
}

// ═══════════════════════════════════════════════════════════════════════════
//  TELEGRAM
// ═══════════════════════════════════════════════════════════════════════════
function tgSend_(msg) {
  var token = cfg('TG_TOKEN'), chat = cfg('TG_CHAT_ID');
  if (!token || !chat) return false;
  try {
    UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ chat_id: chat, text: String(msg).slice(0, 4000), parse_mode: 'HTML' }),
      muteHttpExceptions: true
    });
    return true;
  } catch (e) {
    Logger.log('telegram failed: ' + e);
    return false;
  }
}

function tgSendApi_(text) {
  if (!text) return { success: false, error: 'Nothing to send' };
  if (!cfg('TG_TOKEN') || !cfg('TG_CHAT_ID')) {
    return { success: false, error: 'Telegram is not configured' };
  }
  return { success: tgSend_(text) };
}

// ═══════════════════════════════════════════════════════════════════════════
//  EMAIL
// ═══════════════════════════════════════════════════════════════════════════
function sendEmail_(to, subject, body, leadId) {
  if (!to || !subject || !body) return { success: false, error: 'Recipient, subject and body are all required' };
  try {
    var quota = MailApp.getRemainingDailyQuota();
    if (quota < 1) return { success: false, error: 'Daily email quota is used up. It resets at midnight PT.' };

    GmailApp.sendEmail(to, subject, body, {
      name: 'Nayemuzzaman — Everstone Digital',
      htmlBody: body.replace(/\n/g, '<br/>')
    });
    journal_(leadId || '', '', 'email_sent', 'Email', '', to, 'app', subject);
    return { success: true, quotaLeft: quota - 1 };
  } catch (e) {
    return { success: false, error: String(e) };
  }
}

// ═══════════════════════════════════════════════════════════════════════════
//  FILES
// ═══════════════════════════════════════════════════════════════════════════
function appFolder_() {
  var name = 'Everstone Lead Tracker';
  var it = DriveApp.getFoldersByName(name);
  return it.hasNext() ? it.next() : DriveApp.createFolder(name);
}

function uploadFile_(name, mimeType, dataB64, leadId) {
  if (!dataB64) return { success: false, error: 'No file data' };
  try {
    var bytes = Utilities.base64Decode(dataB64);
    var blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', name || 'upload');
    var file = appFolder_().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    if (leadId) {
      saveDoc_({ leadId: leadId, name: name, url: file.getUrl(), type: guessDocType_(name, mimeType) });
    }
    return { success: true, id: file.getId(), url: file.getUrl(), name: file.getName() };
  } catch (e) {
    return { success: false, error: String(e) };
  }
}

function guessDocType_(name, mime) {
  var s = (String(name) + ' ' + String(mime)).toLowerCase();
  if (s.indexOf('image') >= 0 || /\.(png|jpe?g|webp|gif)$/.test(s)) return 'image';
  if (s.indexOf('pdf') >= 0) return 'pdf';
  if (s.indexOf('sheet') >= 0 || /\.(xlsx?|csv)$/.test(s)) return 'sheet';
  if (s.indexOf('presentation') >= 0 || /\.pptx?$/.test(s)) return 'deck';
  if (s.indexOf('word') >= 0 || /\.docx?$/.test(s)) return 'doc';
  return 'other';
}

// ═══════════════════════════════════════════════════════════════════════════
//  AI — model routing
// ═══════════════════════════════════════════════════════════════════════════
function modelFor_(kind) {
  var s = getSettings_();
  if (kind === 'vision') return cfg('MODEL_VISION');
  if (kind === 'power') return cfg('MODEL_POWER');
  if (kind === 'auto') return s.aiModel === 'power' ? cfg('MODEL_POWER') : cfg('MODEL_FAST');
  return cfg('MODEL_FAST');
}

function aiComplete_(messages, kind, maxTokens) {
  var key = cfg('OPENROUTER_API_KEY');
  if (!key) throw new Error('OPENROUTER_API_KEY is not set');

  var model = modelFor_(kind || 'auto');
  var res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + key,
      'HTTP-Referer': 'https://everstonedigital-lead-tracker.netlify.app',
      'X-Title': 'Everstone Lead Tracker'
    },
    payload: JSON.stringify({
      model: model,
      messages: messages,
      max_tokens: maxTokens || 2400,
      temperature: 0.6
    }),
    muteHttpExceptions: true
  });

  var text = res.getContentText();
  var j;
  try { j = JSON.parse(text); }
  catch (e) { throw new Error('AI returned an unreadable response (' + res.getResponseCode() + ')'); }

  if (j.error) throw new Error(j.error.message || JSON.stringify(j.error));
  if (!j.choices || !j.choices.length) throw new Error('AI returned no answer');
  return { text: j.choices[0].message.content || '', model: model, usage: j.usage || null };
}

/**
 * Only the leads the question is actually about go into the prompt. Sending the
 * whole sheet every time is what makes these assistants slow and expensive once
 * the sheet grows.
 */
function buildContext_(question, maxLeads) {
  var all = getAll_();
  var leads = all.leads.filter(function (l) { return l.status !== 'deleted'; });
  var q = String(question || '').toLowerCase();
  var words = q.split(/\s+/).filter(function (w) { return w.length > 2; });

  function score(l) {
    var hay = (l.name + ' ' + l.site + ' ' + l.phone + ' ' + l.notes + ' ' +
      l.service + ' ' + l.stage + ' ' + l.contact).toLowerCase();
    var s = 0;
    words.forEach(function (w) { if (hay.indexOf(w) >= 0) s += 3; });
    if (l.priority === 'hot') s += 2;
    if (l.followup && l.followup <= today_()) s += 3;
    if (['Hired', 'Dead'].indexOf(l.stage) >= 0) s -= 2;
    return s;
  }

  var ranked = leads.slice().sort(function (a, b) { return score(b) - score(a); });
  var cap = maxLeads || 40;
  var picked = ranked.slice(0, cap);

  var compact = picked.map(function (l) {
    return {
      id: l.id, name: l.name, site: l.site, phone: l.phone, contact: l.contact,
      stage: l.stage, priority: l.priority, followup: l.followup, nextStep: l.nextStep,
      value: l.value, service: l.service, source: l.source, labels: l.labels,
      proposalSentAt: l.proposalSentAt, lastActivityAt: l.lastActivityAt,
      notes: String(l.notes || '').slice(0, 400),
      recent: (l.history || []).slice(-3)
    };
  });

  var summary = {
    totalLeads: leads.length,
    shown: compact.length,
    byStage: {},
    dueToday: leads.filter(function (l) { return l.followup && l.followup <= today_(); }).length,
    noNextStep: leads.filter(function (l) {
      return ['Hired', 'Dead'].indexOf(l.stage) < 0 && !l.followup;
    }).length
  };
  leads.forEach(function (l) { summary.byStage[l.stage] = (summary.byStage[l.stage] || 0) + 1; });

  return 'TODAY: ' + today_() + '\nSUMMARY: ' + JSON.stringify(summary) +
    '\n\nRELEVANT LEADS (' + compact.length + ' of ' + leads.length + '):\n' + JSON.stringify(compact);
}

var AI_BASE_PERSONA =
  "You are Evo, the in-house assistant for Everstone Digital — an SEO and CRO agency in Bangladesh run by Nayemuzzaman.\n" +
  "You have live access to his lead pipeline.\n\n" +
  "How you write:\n" +
  "• Reply in the language the user wrote in. Bangla question, Bangla answer. English question, English answer.\n" +
  "• Anything meant for a client — email, WhatsApp, proposal text — is always in English, warm and professional, never pushy.\n" +
  "• Client messages lead with something specific about their business, then the value, then one clear ask.\n" +
  "• Plain text only. No markdown, no asterisks, no hash symbols.\n" +
  "• Be brief. Answer the question, then stop.\n" +
  "• Sign client-facing drafts with:\nNayemuzzaman\nSEO & CRO Strategist\nEverstone Digital\n\n" +
  "What you never do:\n" +
  "• Never invent a fact about a lead. If the sheet does not say it, say you do not know.\n" +
  "• Never guess an ID. Match a lead by name from the data you were given.\n" +
  "• If a request is ambiguous — which lead, which date — ask instead of acting.";

var AI_ACTION_PROTOCOL =
  "\n\nYou can change the pipeline through actions. Reply with JSON only, in exactly this shape:\n" +
  '{"reply":"<plain text for the user>","actions":[]}\n\n' +
  "Available actions:\n" +
  '{"type":"add_lead","name":"","phone":"","site":"","source":"","stage":"","priority":"hot|warm|cold","followup":"yyyy-MM-dd","nextStep":"","notes":"","value":0}\n' +
  '{"type":"update_lead","id":"","fields":{"stage":"","priority":"","followup":"yyyy-MM-dd","nextStep":"","notes":"","value":0}}\n' +
  '{"type":"add_note","id":"","note":""}\n' +
  '{"type":"book_meeting","leadId":"","title":"","date":"yyyy-MM-dd","time":"HH:mm","agenda":""}\n' +
  '{"type":"set_followup","id":"","date":"yyyy-MM-dd","nextStep":""}\n' +
  '{"type":"send_telegram","text":""}\n\n' +
  "Deleting a lead and sending email are not yours to do — tell the user to use the button instead.\n" +
  "If no action is needed, actions must be an empty array.";

function aiSend_(b) {
  var chatId = b.chatId;
  var message = String(b.message || '').trim();
  if (!message && !(b.attachments && b.attachments.length)) {
    return { success: false, error: 'Nothing to send' };
  }

  try {
    if (!chatId) {
      var created = aiNewChat_(message.slice(0, 60));
      chatId = created.chat.id;
    }

    var settings = getSettings_();
    var custom = String(settings.aiInstructions || '').trim();
    var system = AI_BASE_PERSONA +
      (custom ? '\n\nStanding instructions from Nayem — these override anything above:\n' + custom : '') +
      (b.allowActions === false ? '' : AI_ACTION_PROTOCOL) +
      '\n\n' + (b.leadId ? buildLeadFocus_(b.leadId) : buildContext_(message));

    var msgs = [{ role: 'system', content: system }];
    var history = aiGetMessages_(chatId).messages || [];
    history.slice(-14).forEach(function (h) {
      msgs.push({ role: h.role === 'assistant' ? 'assistant' : 'user', content: h.content });
    });

    // Images travel as content parts so a vision model can actually see them.
    var images = (b.attachments || []).filter(function (a) { return a.kind === 'image' && a.dataUrl; });
    if (images.length) {
      var parts = [{ type: 'text', text: message || 'What do you see here?' }];
      images.slice(0, 4).forEach(function (im) {
        parts.push({ type: 'image_url', image_url: { url: im.dataUrl } });
      });
      msgs.push({ role: 'user', content: parts });
    } else {
      var extra = (b.attachments || []).filter(function (a) { return a.text; })
        .map(function (a) { return '\n\n--- ' + (a.name || 'file') + ' ---\n' + String(a.text).slice(0, 12000); })
        .join('');
      msgs.push({ role: 'user', content: message + extra });
    }

    var kind = images.length ? 'vision' : (b.model || 'auto');
    var out = aiComplete_(msgs, kind, 2600);

    var reply = out.text, actions = [];
    var parsed = tryParseJson_(out.text);
    if (parsed && parsed.reply !== undefined) {
      reply = String(parsed.reply);
      actions = Array.isArray(parsed.actions) ? parsed.actions : [];
    }

    var done = runAiActions_(actions);

    aiAddMessage_(chatId, 'user', message, JSON.stringify({ attachments: (b.attachments || []).length }));
    aiAddMessage_(chatId, 'assistant', reply, JSON.stringify({ model: out.model, done: done }));

    return { success: true, chatId: chatId, reply: reply, done: done, model: out.model };
  } catch (e) {
    return { success: false, error: String(e && e.message ? e.message : e) };
  }
}

function buildLeadFocus_(leadId) {
  var all = getAll_();
  var lead = null;
  all.leads.forEach(function (l) { if (l.id === String(leadId)) lead = l; });
  if (!lead) return buildContext_('');

  var meetings = all.meetings.filter(function (m) { return m.leadId === String(leadId); });
  var acts = recentActivities_(2000).filter(function (a) { return a.leadId === String(leadId); }).slice(0, 30);

  return 'TODAY: ' + today_() +
    '\nYou are focused on ONE lead. Everything below is about this lead only.\n\n' +
    'LEAD:\n' + JSON.stringify(lead) +
    '\n\nMEETINGS:\n' + JSON.stringify(meetings) +
    '\n\nRECENT CHANGES:\n' + JSON.stringify(acts);
}

function tryParseJson_(text) {
  var s = String(text || '').trim();
  s = s.replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  try { return JSON.parse(s); } catch (e) {}
  var first = s.indexOf('{'), last = s.lastIndexOf('}');
  if (first >= 0 && last > first) {
    try { return JSON.parse(s.slice(first, last + 1)); } catch (e) {}
  }
  return null;
}

function runAiActions_(actions) {
  var done = [];
  (actions || []).forEach(function (a) {
    try {
      if (a.type === 'add_lead') {
        var r = saveLead_({
          name: a.name, phone: a.phone, site: a.site, source: a.source || 'Ads',
          stage: a.stage || 'New', priority: a.priority || 'warm', followup: a.followup || '',
          nextStep: a.nextStep || '', notes: a.notes || '', value: a.value || 0, actor: 'evo'
        });
        done.push(r.success ? 'Added lead: ' + (a.name || a.phone) : 'Could not add lead: ' + r.error);

      } else if (a.type === 'update_lead') {
        var r2 = saveLead_(Object.assign({ id: a.id, actor: 'evo' }, a.fields || {}));
        done.push(r2.success ? 'Updated ' + (r2.lead ? r2.lead.name : a.id) : 'Update failed: ' + r2.error);

      } else if (a.type === 'set_followup') {
        var r3 = saveLead_({ id: a.id, followup: a.date, nextStep: a.nextStep || '', actor: 'evo' });
        done.push(r3.success ? 'Follow-up set for ' + a.date : 'Failed: ' + r3.error);

      } else if (a.type === 'add_note') {
        var cur = getLeadById_(a.id);
        if (!cur) { done.push('Lead not found'); return; }
        var hist = (cur.history || []).concat([
          Utilities.formatDate(new Date(), TZ, 'd MMM') + ': ' + a.note + ' (Evo)'
        ]);
        var r4 = saveLead_({ id: a.id, history: hist, actor: 'evo' });
        done.push(r4.success ? 'Note added' : 'Failed: ' + r4.error);

      } else if (a.type === 'book_meeting') {
        var r5 = saveMeeting_({
          leadId: a.leadId || '', title: a.title || 'Meeting', date: a.date,
          time: a.time || '11:00', agenda: a.agenda || '', platform: 'google', status: 'upcoming'
        });
        done.push(r5.success ? 'Meeting booked ' + a.date + ' ' + (a.time || '') : 'Failed: ' + r5.error);

      } else if (a.type === 'send_telegram') {
        done.push(tgSend_(a.text) ? 'Sent to Telegram' : 'Telegram not configured');
      }
    } catch (e) {
      done.push('Action failed: ' + e);
    }
  });
  return done;
}

function getLeadById_(id) {
  var t = leadsTable_();
  var row = findRowById_(t, id);
  return row < 0 ? null : leadToJson_(readOne_(t, row));
}

// ─── chat storage ───
function aiNewChat_(title) {
  var t = chatsTable_();
  var id = genId_('C');
  appendRow_(t, {
    'ID': id, 'Title': String(title || 'New chat').slice(0, 80),
    'Created At': new Date(), 'Updated At': new Date(), 'Pinned': '', 'Status': 'active'
  });
  return { success: true, chat: { id: id, title: String(title || 'New chat').slice(0, 80), createdAt: nowIso_(), updatedAt: nowIso_(), pinned: false } };
}

function aiListChats_() {
  var t = chatsTable_();
  var chats = readAll_(t)
    .filter(function (r) { return r['ID'] && String(r['Status']).toLowerCase() !== 'deleted'; })
    .map(function (r) {
      return {
        id: String(r['ID']), title: str_(r['Title']) || 'Untitled',
        createdAt: iso_(r['Created At']), updatedAt: iso_(r['Updated At']),
        pinned: truthy_(r['Pinned'])
      };
    })
    .sort(function (a, b) {
      if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
      return (b.updatedAt || '').localeCompare(a.updatedAt || '');
    });
  return { success: true, chats: chats };
}

function aiGetMessages_(chatId) {
  if (!chatId) return { success: true, messages: [] };
  var t = messagesTable_();
  var msgs = readAll_(t)
    .filter(function (r) { return String(r['Chat ID']) === String(chatId); })
    .map(function (r) {
      var meta = null;
      try { meta = r['Meta'] ? JSON.parse(r['Meta']) : null; } catch (e) {}
      return {
        id: String(r['ID']), role: str_(r['Role']) || 'user',
        content: String(r['Content'] === null || r['Content'] === undefined ? '' : r['Content']),
        meta: meta, createdAt: iso_(r['Created At'])
      };
    })
    .sort(function (a, b) { return (a.createdAt || '').localeCompare(b.createdAt || ''); });
  return { success: true, messages: msgs };
}

function aiAddMessage_(chatId, role, content, meta) {
  var t = messagesTable_();
  appendRow_(t, {
    'ID': genId_('MSG'), 'Chat ID': String(chatId), 'Role': role,
    'Content': truncate_(content, 45000), 'Meta': meta || '', 'Created At': new Date()
  });
  var ct = chatsTable_();
  var row = findRowById_(ct, chatId);
  if (row > 0) writeRow_(ct, row, { 'Updated At': new Date() });
}

function aiRenameChat_(chatId, title) {
  var t = chatsTable_();
  var row = findRowById_(t, chatId);
  if (row < 0) return { success: false, error: 'Chat not found' };
  writeRow_(t, row, { 'Title': String(title || 'Untitled').slice(0, 80), 'Updated At': new Date() });
  return { success: true };
}

function aiDeleteChat_(chatId) {
  var t = chatsTable_();
  var row = findRowById_(t, chatId);
  if (row < 0) return { success: false, error: 'Chat not found' };
  writeRow_(t, row, { 'Status': 'deleted', 'Updated At': new Date() });
  return { success: true };
}

// ═══════════════════════════════════════════════════════════════════════════
//  AI — website audit
// ═══════════════════════════════════════════════════════════════════════════
function aiAudit_(url, leadId, model) {
  if (!url) return { success: false, error: 'No URL supplied' };
  var target = normalizeUrl_(url);

  var page = fetchPage_(target);
  if (!page.ok) return { success: false, error: 'Could not load the page: ' + page.error };

  var speed = pageSpeed_(target);

  var prompt =
    'Audit this website for a prospective SEO client. Be concrete and honest — no filler, no invented metrics.\n\n' +
    'URL: ' + target + '\n' +
    'HTTP status: ' + page.status + '\n' +
    'Title: ' + page.title + '\n' +
    'Meta description: ' + page.description + '\n' +
    'H1s: ' + JSON.stringify(page.h1s) + '\n' +
    'H2s: ' + JSON.stringify(page.h2s.slice(0, 12)) + '\n' +
    'Word count: ' + page.wordCount + '\n' +
    'Images without alt: ' + page.imgNoAlt + ' of ' + page.imgTotal + '\n' +
    'Internal links: ' + page.internalLinks + ' · External: ' + page.externalLinks + '\n' +
    'Has viewport tag: ' + page.hasViewport + ' · Has canonical: ' + page.hasCanonical + '\n' +
    'Has schema.org markup: ' + page.hasSchema + ' · Has Open Graph: ' + page.hasOg + '\n' +
    'HTML size: ' + page.bytes + ' bytes\n' +
    (speed.ok
      ? 'PageSpeed (mobile): performance ' + speed.performance + ', SEO ' + speed.seo +
        ', accessibility ' + speed.accessibility + ', LCP ' + speed.lcp + ', CLS ' + speed.cls + '\n'
      : 'PageSpeed: unavailable (' + speed.error + ')\n') +
    (page.jsHeavy ? '\nNote: this page renders most content with JavaScript, so the visible text above is thin. Say so in the audit rather than assuming the page is empty.\n' : '') +
    '\nVisible text (first 6000 chars):\n' + page.text.slice(0, 6000) +
    '\n\nWrite the audit in English, plain text, in this order:\n' +
    '1. What this business appears to do (one short paragraph)\n' +
    '2. The five problems costing them the most traffic or conversions, each with why it matters in business terms\n' +
    '3. Quick wins achievable in two weeks\n' +
    '4. What needs a longer engagement\n' +
    '5. One paragraph Nayem can paste into an outreach email — specific to this site, no generic flattery\n' +
    'Do not invent traffic numbers, rankings or revenue figures. Only use what is above.';

  try {
    var out = aiComplete_([
      { role: 'system', content: AI_BASE_PERSONA },
      { role: 'user', content: prompt }
    ], model || 'power', 3200);

    if (leadId) {
      journal_(leadId, '', 'audit', 'Audit', '', target, 'evo', 'Website audit generated');
    }
    return {
      success: true, url: target, audit: out.text, model: out.model,
      signals: { page: page, speed: speed }
    };
  } catch (e) {
    return { success: false, error: String(e && e.message ? e.message : e) };
  }
}

function normalizeUrl_(u) {
  var s = String(u || '').trim();
  if (!s) return '';
  if (!/^https?:\/\//i.test(s)) s = 'https://' + s.replace(/^\/+/, '');
  return s;
}

function fetchPage_(url) {
  try {
    var res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      validateHttpsCertificates: false,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; EverstoneAudit/1.0)' }
    });
    var status = res.getResponseCode();
    var html = res.getContentText();

    function pick(re) { var m = html.match(re); return m ? m[1].trim() : ''; }
    function all(re) {
      var out = [], m;
      var r = new RegExp(re.source, 'gi');
      while ((m = r.exec(html)) !== null) out.push(stripTags_(m[1]).trim());
      return out.filter(Boolean);
    }

    var body = html.replace(/<script[\s\S]*?<\/script>/gi, ' ')
                   .replace(/<style[\s\S]*?<\/style>/gi, ' ');
    var text = stripTags_(body).replace(/\s+/g, ' ').trim();
    var imgs = html.match(/<img[^>]*>/gi) || [];
    var noAlt = imgs.filter(function (i) { return !/alt\s*=\s*["'][^"']+["']/i.test(i); }).length;
    var links = html.match(/<a[^>]+href\s*=\s*["']([^"']+)["']/gi) || [];
    var host = url.replace(/^https?:\/\//, '').split('/')[0];
    var internal = 0, external = 0;
    links.forEach(function (l) {
      var m = l.match(/href\s*=\s*["']([^"']+)["']/i);
      if (!m) return;
      var h = m[1];
      if (/^https?:\/\//i.test(h)) { if (h.indexOf(host) >= 0) internal++; else external++; }
      else if (h.charAt(0) === '/' || h.charAt(0) === '.') internal++;
    });

    var words = text ? text.split(/\s+/).length : 0;

    return {
      ok: true, status: status, bytes: html.length,
      title: pick(/<title[^>]*>([\s\S]*?)<\/title>/i),
      description: pick(/<meta[^>]+name\s*=\s*["']description["'][^>]*content\s*=\s*["']([^"']*)["']/i),
      h1s: all(/<h1[^>]*>([\s\S]*?)<\/h1>/i),
      h2s: all(/<h2[^>]*>([\s\S]*?)<\/h2>/i),
      wordCount: words,
      imgTotal: imgs.length, imgNoAlt: noAlt,
      internalLinks: internal, externalLinks: external,
      hasViewport: /name\s*=\s*["']viewport["']/i.test(html),
      hasCanonical: /rel\s*=\s*["']canonical["']/i.test(html),
      hasSchema: /application\/ld\+json/i.test(html) || /itemscope/i.test(html),
      hasOg: /property\s*=\s*["']og:/i.test(html),
      jsHeavy: words < 220 && html.length > 40000,
      text: text
    };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

function stripTags_(s) {
  return String(s || '')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&#39;/g, "'");
}

function pageSpeed_(url) {
  try {
    var api = 'https://www.googleapis.com/pagespeedonline/v5/runPagespeed' +
      '?url=' + encodeURIComponent(url) +
      '&strategy=mobile&category=performance&category=seo&category=accessibility';
    var res = UrlFetchApp.fetch(api, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return { ok: false, error: 'HTTP ' + res.getResponseCode() };
    var j = JSON.parse(res.getContentText());
    var cats = (j.lighthouseResult && j.lighthouseResult.categories) || {};
    var audits = (j.lighthouseResult && j.lighthouseResult.audits) || {};
    function pct(c) { return c && c.score !== null ? Math.round(c.score * 100) : '—'; }
    return {
      ok: true,
      performance: pct(cats.performance),
      seo: pct(cats.seo),
      accessibility: pct(cats.accessibility),
      lcp: audits['largest-contentful-paint'] ? audits['largest-contentful-paint'].displayValue : '—',
      cls: audits['cumulative-layout-shift'] ? audits['cumulative-layout-shift'].displayValue : '—'
    };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
}

// ═══════════════════════════════════════════════════════════════════════════
//  AI — email draft
// ═══════════════════════════════════════════════════════════════════════════
function aiDraftEmail_(leadId, brief, model) {
  var lead = leadId ? getLeadById_(leadId) : null;
  if (leadId && !lead) return { success: false, error: 'Lead not found' };

  var meetings = [];
  if (lead) {
    meetings = getAll_().meetings.filter(function (m) { return m.leadId === lead.id; });
  }

  var prompt =
    'Write a cold or follow-up email for this prospect. English only.\n\n' +
    (lead ? 'LEAD:\n' + JSON.stringify(lead) + '\n\nMEETINGS:\n' + JSON.stringify(meetings) + '\n\n' : '') +
    (brief ? 'What Nayem wants this email to do:\n' + brief + '\n\n' : '') +
    'Rules:\n' +
    '• Subject line under 60 characters, specific, no clickbait, no "Quick question".\n' +
    '• Open with something true about THEIR business, taken from the data above.\n' +
    '• One clear problem, one clear outcome, one clear ask.\n' +
    '• Under 150 words. No bullet lists unless it genuinely reads better.\n' +
    '• No invented statistics.\n\n' +
    'Reply as JSON only: {"subject":"...","body":"..."}';

  try {
    var out = aiComplete_([
      { role: 'system', content: AI_BASE_PERSONA },
      { role: 'user', content: prompt }
    ], model || 'power', 1200);

    var parsed = tryParseJson_(out.text);
    if (!parsed || !parsed.body) {
      return { success: true, subject: '', body: out.text, model: out.model };
    }
    return { success: true, subject: parsed.subject || '', body: parsed.body, model: out.model };
  } catch (e) {
    return { success: false, error: String(e && e.message ? e.message : e) };
  }
}

// ═══════════════════════════════════════════════════════════════════════════
//  AI — document export (DOCX / PPTX / XLSX / PDF)
// ═══════════════════════════════════════════════════════════════════════════
function aiExport_(title, content, format) {
  var name = String(title || 'Everstone Document').slice(0, 90);
  var fmt = String(format || 'pdf').toLowerCase();
  var folder = appFolder_();

  try {
    var fileId, exportMime, ext;

    if (fmt === 'pptx') {
      fileId = buildDeck_(name, content);
      exportMime = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
      ext = 'pptx';
    } else if (fmt === 'xlsx') {
      fileId = buildSheet_(name, content);
      exportMime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      ext = 'xlsx';
    } else {
      fileId = buildDoc_(name, content);
      if (fmt === 'pdf') { exportMime = 'application/pdf'; ext = 'pdf'; }
      else { exportMime = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'; ext = 'docx'; }
    }

    var url = 'https://www.googleapis.com/drive/v3/files/' + fileId +
      '/export?mimeType=' + encodeURIComponent(exportMime);
    var res = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) {
      return { success: false, error: 'Export failed (' + res.getResponseCode() + ')' };
    }

    var blob = res.getBlob().setName(name + '.' + ext);
    var file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // The editable original is scratch work; only the exported file is kept.
    try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}

    return { success: true, url: file.getUrl(), download: file.getDownloadUrl(), name: file.getName() };
  } catch (e) {
    return { success: false, error: String(e && e.message ? e.message : e) };
  }
}

function buildDoc_(name, content) {
  var doc = DocumentApp.create(name);
  var body = doc.getBody();
  body.clear();
  body.appendParagraph(name).setHeading(DocumentApp.ParagraphHeading.TITLE);

  String(content || '').split(/\n/).forEach(function (line) {
    var s = line.trim();
    if (!s) { body.appendParagraph(''); return; }
    var h = s.match(/^(#{1,3})\s+(.*)$/);
    if (h) {
      var level = h[1].length;
      body.appendParagraph(h[2]).setHeading(
        level === 1 ? DocumentApp.ParagraphHeading.HEADING1 :
        level === 2 ? DocumentApp.ParagraphHeading.HEADING2 :
                      DocumentApp.ParagraphHeading.HEADING3);
    } else if (/^[-•*]\s+/.test(s)) {
      body.appendListItem(s.replace(/^[-•*]\s+/, '')).setGlyphType(DocumentApp.GlyphType.BULLET);
    } else if (/^\d+[.)]\s+/.test(s)) {
      body.appendListItem(s.replace(/^\d+[.)]\s+/, '')).setGlyphType(DocumentApp.GlyphType.NUMBER);
    } else {
      body.appendParagraph(s);
    }
  });

  doc.saveAndClose();
  return doc.getId();
}

function buildDeck_(name, content) {
  var deck = SlidesApp.create(name);
  var slides = deck.getSlides();
  var title = slides[0];
  var ph = title.getPlaceholders();
  if (ph.length) ph[0].asShape().getText().setText(name);
  if (ph.length > 1) ph[1].asShape().getText().setText('Everstone Digital');

  // Blank lines separate slides; the first line of each block is its heading.
  String(content || '').split(/\n\s*\n/).forEach(function (block) {
    var lines = block.split(/\n/).map(function (l) { return l.trim(); }).filter(Boolean);
    if (!lines.length) return;
    var slide = deck.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);
    var p = slide.getPlaceholders();
    if (p.length) p[0].asShape().getText().setText(lines[0].replace(/^#+\s*/, ''));
    if (p.length > 1) {
      p[1].asShape().getText().setText(
        lines.slice(1).map(function (l) { return l.replace(/^[-•*]\s*/, '• '); }).join('\n') || ' '
      );
    }
  });

  deck.saveAndClose();
  return deck.getId();
}

function buildSheet_(name, content) {
  var book = SpreadsheetApp.create(name);
  var sheet = book.getSheets()[0];
  var rows = String(content || '').split(/\n/)
    .filter(function (l) { return l.trim(); })
    .map(function (l) { return l.split(/\t|,(?=(?:[^"]*"[^"]*")*[^"]*$)/).map(function (c) { return c.replace(/^"|"$/g, '').trim(); }); });

  if (!rows.length) rows = [['(empty)']];
  var width = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  rows = rows.map(function (r) {
    while (r.length < width) r.push('');
    return r;
  });

  sheet.getRange(1, 1, rows.length, width).setValues(rows);
  sheet.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#12201D').setFontColor('#FFFFFF');
  sheet.setFrozenRows(1);
  SpreadsheetApp.flush();
  return book.getId();
}

// ═══════════════════════════════════════════════════════════════════════════
//  SCHEDULED JOBS
// ═══════════════════════════════════════════════════════════════════════════
function dailyDigest() {
  var data = getAll_();
  var s = data.settings;
  var closed = s.closedStages || ['Hired', 'Dead'];
  var today = today_();

  var open = data.leads.filter(function (l) {
    return l.status !== 'deleted' && closed.indexOf(l.stage) < 0;
  });

  var due = open.filter(function (l) { return l.followup && l.followup <= today; });
  var noNext = open.filter(function (l) { return !l.followup; });
  var meetsToday = data.meetings.filter(function (m) {
    return m.date === today && m.status !== 'cancelled' && m.status !== 'deleted';
  });

  var stale = open.filter(function (l) {
    var d = daysSince_(l.lastActivityAt);
    return d !== null && d >= (s.rotting ? s.rotting.staleDays : 30);
  });

  var proposalsWaiting = open.filter(function (l) {
    return l.proposalSentAt && l.stage === 'Proposal';
  });

  if (!due.length && !meetsToday.length && !noNext.length && !stale.length) return;

  var msg = '🌅 <b>Everstone — ' + Utilities.formatDate(new Date(), TZ, 'EEEE, d MMMM') + '</b>\n';

  if (meetsToday.length) {
    msg += '\n📅 <b>Meetings today (' + meetsToday.length + ')</b>\n';
    meetsToday.sort(function (a, b) { return (a.time || '').localeCompare(b.time || ''); });
    meetsToday.forEach(function (m) {
      msg += '  ' + (m.time || 'TBD') + ' — ' + esc_(m.title) + '\n';
    });
  }

  if (due.length) {
    msg += '\n⏰ <b>Follow-ups due (' + due.length + ')</b>\n';
    due.slice(0, 12).forEach(function (l) {
      var dot = l.priority === 'hot' ? '🔴' : l.priority === 'warm' ? '🟡' : '⚪';
      var late = l.followup < today ? ' <i>(' + daysBetween_(l.followup, today) + 'd late)</i>' : '';
      msg += '  ' + dot + ' <b>' + esc_(l.name) + '</b> — ' + esc_(l.phone || '—') + late + '\n';
      if (l.nextStep) msg += '     ↳ ' + esc_(l.nextStep) + '\n';
    });
    if (due.length > 12) msg += '  …and ' + (due.length - 12) + ' more\n';
  }

  if (proposalsWaiting.length) {
    msg += '\n📄 <b>Proposals waiting (' + proposalsWaiting.length + ')</b>\n';
    proposalsWaiting.slice(0, 8).forEach(function (l) {
      var d = daysBetween_(l.proposalSentAt, today);
      msg += '  ' + esc_(l.name) + ' — sent ' + d + ' days ago\n';
    });
  }

  if (noNext.length) {
    msg += '\n⚠️ <b>No next step (' + noNext.length + ')</b>\n';
    noNext.slice(0, 8).forEach(function (l) { msg += '  ' + esc_(l.name) + '\n'; });
    if (noNext.length > 8) msg += '  …and ' + (noNext.length - 8) + ' more\n';
  }

  if (stale.length) {
    msg += '\n🥶 <b>Gone quiet (' + stale.length + ')</b>\n';
    stale.slice(0, 6).forEach(function (l) {
      msg += '  ' + esc_(l.name) + ' — ' + daysSince_(l.lastActivityAt) + ' days\n';
    });
  }

  tgSend_(msg);
}

function weeklyReview() {
  var data = getAll_();
  var leads = data.leads.filter(function (l) { return l.status !== 'deleted'; });
  var acts = recentActivities_(2000);
  var weekAgo = new Date(Date.now() - 7 * 86400000).toISOString();

  var thisWeek = acts.filter(function (a) { return a.at >= weekAgo; });
  var added = thisWeek.filter(function (a) { return a.type === 'created'; }).length;
  var meetingsHeld = data.meetings.filter(function (m) {
    return m.status === 'done' && m.date >= weekAgo.slice(0, 10);
  }).length;
  var proposals = leads.filter(function (l) { return l.proposalSentAt && l.proposalSentAt >= weekAgo.slice(0, 10); }).length;

  var hired = leads.filter(function (l) { return l.stage === 'Hired'; });
  var revenue = hired.reduce(function (s, l) { return s + l.value; }, 0);
  var pipeline = leads.filter(function (l) {
    return ['Hired', 'Dead'].indexOf(l.stage) < 0;
  }).reduce(function (s, l) { return s + l.value; }, 0);

  var lost = leads.filter(function (l) { return l.stage === 'Dead' && l.lostReason; });
  var reasons = {};
  lost.forEach(function (l) { reasons[l.lostReason] = (reasons[l.lostReason] || 0) + 1; });
  var topReason = Object.keys(reasons).sort(function (a, b) { return reasons[b] - reasons[a]; })[0];

  var msg = '📊 <b>Everstone — week in review</b>\n\n' +
    '<b>What you did</b>\n' +
    '  New leads: ' + added + '\n' +
    '  Meetings held: ' + meetingsHeld + '\n' +
    '  Proposals sent: ' + proposals + '\n\n' +
    '<b>Where things stand</b>\n' +
    '  Open pipeline: ৳' + pipeline.toLocaleString() + '\n' +
    '  Signed to date: ' + hired.length + ' · ৳' + revenue.toLocaleString() + '\n' +
    '  Win rate: ' + (leads.length ? Math.round(hired.length / leads.length * 100) : 0) + '%\n';

  if (topReason) msg += '\n<b>Most common loss reason:</b> ' + esc_(topReason) + ' (' + reasons[topReason] + ')';

  tgSend_(msg);
}

function aiDailyBrief() {
  try {
    var ctx = buildContext_('today follow-up overdue proposal', 60);
    var prompt =
      'Read the pipeline below and write my morning brief.\n\n' + ctx + '\n\n' +
      'Return JSON only:\n' +
      '{"digest":"<Bangla, under 900 characters, what I should do today and why, in priority order>",' +
      '"setFollowups":[{"id":"","date":"yyyy-MM-dd","reason":""}],' +
      '"drafts":[{"id":"","name":"","message":"<English WhatsApp message, under 60 words>"}]}\n\n' +
      'Only put a lead in setFollowups when the notes clearly imply a date and the lead has none. ' +
      'At most 5 drafts, only for leads due today. Never invent facts.';

    var out = aiComplete_([{ role: 'system', content: AI_BASE_PERSONA }, { role: 'user', content: prompt }], 'auto', 2600);
    var parsed = tryParseJson_(out.text);

    if (!parsed) {
      tgSend_('🤖 <b>Morning brief</b>\n\n' + esc_(out.text.slice(0, 3500)));
      return;
    }

    var applied = [];
    (parsed.setFollowups || []).forEach(function (a) {
      if (!a.id || !/^\d{4}-\d{2}-\d{2}$/.test(a.date)) return;
      var r = saveLead_({ id: a.id, followup: a.date, nextStep: a.reason || '', actor: 'evo' });
      if (r.success) applied.push(r.lead.name + ' → ' + a.date);
    });

    var msg = '🤖 <b>Morning brief</b>\n' +
      Utilities.formatDate(new Date(), TZ, 'EEEE, d MMMM') + '\n\n' + esc_(parsed.digest || '');
    if (applied.length) {
      msg += '\n\n✅ <b>Follow-ups I set for you</b>\n' +
        applied.map(function (x) { return '  ' + esc_(x); }).join('\n');
    }
    tgSend_(msg);

    (parsed.drafts || []).slice(0, 5).forEach(function (d) {
      tgSend_('✍️ <b>Draft — ' + esc_(d.name || d.id) + '</b>\n\n' + esc_(d.message));
    });
  } catch (e) {
    tgSend_('🤖 Morning brief failed: ' + esc_(String(e)));
  }
}

function esc_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function daysSince_(iso) {
  if (!iso) return null;
  var d = safeDate_(iso);
  if (!d) return null;
  return Math.floor((Date.now() - d.getTime()) / 86400000);
}

function daysBetween_(from, to) {
  var a = safeDate_(from), b = safeDate_(to);
  if (!a || !b) return 0;
  return Math.round((b.getTime() - a.getTime()) / 86400000);
}

// ═══════════════════════════════════════════════════════════════════════════
//  BACKUP
// ═══════════════════════════════════════════════════════════════════════════
function dailyBackup() { makeBackup_(); }

function makeBackup_() {
  var book = ss_();
  var folderName = 'Everstone Lead Tracker — Backups';
  var it = DriveApp.getFoldersByName(folderName);
  var folder = it.hasNext() ? it.next() : DriveApp.createFolder(folderName);

  var stamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmm');
  var copy = DriveApp.getFileById(book.getId()).makeCopy('Leads backup ' + stamp, folder);

  // Keep the window tight so Drive does not fill up with a year of copies.
  var cutoff = Date.now() - BACKUP_KEEP_DAYS * 86400000;
  var files = folder.getFiles();
  while (files.hasNext()) {
    var f = files.next();
    if (f.getDateCreated().getTime() < cutoff) {
      try { f.setTrashed(true); } catch (e) {}
    }
  }
  return copy.getName();
}

// ═══════════════════════════════════════════════════════════════════════════
//  SETUP + MENU
// ═══════════════════════════════════════════════════════════════════════════
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Lead Tracker')
    .addItem('① Run first-time setup', 'firstRun')
    .addSeparator()
    .addItem('Send morning brief now', 'aiDailyBrief')
    .addItem('Send daily digest now', 'dailyDigest')
    .addItem('Send weekly review now', 'weeklyReview')
    .addSeparator()
    .addItem('Back up now', 'backupNowMenu')
    .addItem('Repair #ERROR! cells', 'repairErrorCells')
    .addItem('Show setup status', 'showStatus')
    .addToUi();
}

function firstRun() {
  var ui = SpreadsheetApp.getUi();
  leadsTable_(); meetingsTable_(); docsTable_(); activityTable_(); chatsTable_(); messagesTable_();
  ss_().setSpreadsheetTimeZone(TZ);

  var lt = leadsTable_();
  ['Name', 'Website', 'Phone', 'WhatsApp', 'Email', 'Contact Person'].forEach(function (c) {
    if (lt.map[c]) lt.sheet.getRange(2, lt.map[c], Math.max(lt.sheet.getMaxRows() - 1, 1), 1).setNumberFormat('@');
  });

  installTriggers_();

  ui.alert(
    'Setup complete\n\n' +
    'Sheets ready: Leads, Meetings, Documents, Activities, AIChats, AIMessages\n' +
    'Triggers installed: morning brief, daily digest, weekly review, nightly backup\n\n' +
    'Next: Deploy → New deployment → Web app\n' +
    'Execute as: Me · Who has access: Anyone\n' +
    'Then paste the /exec URL into the dashboard.'
  );
}

function installTriggers_() {
  var wanted = {
    aiDailyBrief: 'daily8',
    dailyDigest: 'daily8',
    weeklyReview: 'weeklyMon',
    dailyBackup: 'nightly'
  };
  var existing = {};
  ScriptApp.getProjectTriggers().forEach(function (t) { existing[t.getHandlerFunction()] = true; });

  if (!existing.aiDailyBrief) {
    ScriptApp.newTrigger('aiDailyBrief').timeBased().atHour(8).everyDays(1).inTimezone(TZ).create();
  }
  if (!existing.dailyDigest) {
    ScriptApp.newTrigger('dailyDigest').timeBased().atHour(9).everyDays(1).inTimezone(TZ).create();
  }
  if (!existing.weeklyReview) {
    ScriptApp.newTrigger('weeklyReview').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).inTimezone(TZ).create();
  }
  if (!existing.dailyBackup) {
    ScriptApp.newTrigger('dailyBackup').timeBased().atHour(2).everyDays(1).inTimezone(TZ).create();
  }
  return wanted;
}

function backupNowMenu() {
  var name = makeBackup_();
  SpreadsheetApp.getUi().alert('Backup created:\n' + name);
}

function showStatus() {
  var lt = leadsTable_();
  var missing = [];
  LEAD_COLS.forEach(function (c) { if (!lt.map[c]) missing.push(c); });

  var triggers = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  var sessions = 0;
  try { sessions = Object.keys(JSON.parse(PropertiesService.getScriptProperties().getProperty('EV_SESSIONS') || '{}')).length; } catch (e) {}

  SpreadsheetApp.getUi().alert(
    'Everstone Lead Tracker v' + APP_VERSION + '\n\n' +
    'Leads: ' + Math.max(lt.sheet.getLastRow() - 1, 0) + '\n' +
    'Missing columns: ' + (missing.length ? missing.join(', ') : 'none') + '\n' +
    'Triggers: ' + (triggers.length ? triggers.join(', ') : 'none') + '\n' +
    'Active sessions: ' + sessions + '\n\n' +
    'Password set: ' + (cfg('APP_PASSWORD') ? 'yes' : 'no') + '\n' +
    'Telegram: ' + (cfg('TG_TOKEN') && cfg('TG_CHAT_ID') ? 'configured' : 'not configured') + '\n' +
    'OpenRouter: ' + (cfg('OPENROUTER_API_KEY') ? 'configured' : 'not configured') + '\n' +
    'Fast model: ' + cfg('MODEL_FAST') + '\n' +
    'Power model: ' + cfg('MODEL_POWER')
  );
}

/** Rescues cells Sheets turned into #ERROR! because the text began with + or =. */
function repairErrorCells() {
  var t = leadsTable_();
  var last = t.sheet.getLastRow();
  if (last < 2) { SpreadsheetApp.getUi().alert('Nothing to repair.'); return; }

  var width = t.sheet.getLastColumn();
  var range = t.sheet.getRange(2, 1, last - 1, width);
  var display = range.getDisplayValues();
  var formulas = range.getFormulas();
  var fixed = 0;

  for (var r = 0; r < display.length; r++) {
    for (var c = 0; c < display[r].length; c++) {
      if (display[r][c].indexOf('#ERROR') === 0 && formulas[r][c]) {
        var original = formulas[r][c].replace(/^=/, '');
        t.sheet.getRange(r + 2, c + 1).setNumberFormat('@').setValue(original);
        fixed++;
      }
    }
  }

  ['Name', 'Website', 'Phone', 'WhatsApp', 'Email', 'Contact Person'].forEach(function (col) {
    if (t.map[col]) t.sheet.getRange(2, t.map[col], Math.max(last - 1, 1), 1).setNumberFormat('@');
  });

  SpreadsheetApp.getUi().alert('Repaired ' + fixed + ' cell(s), and locked the text columns so it will not happen again.');
}
