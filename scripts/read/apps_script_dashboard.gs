// ═══════════════════════════════════════════════════════════════════════
// TIMELY TOOLBOX WORKSHOP — DASHBOARD DATA SCRIPT (Apps Script 2)
// Deploy as Web App: Execute as Me, Access: Anyone
// ═══════════════════════════════════════════════════════════════════════

// Explicit sheet reference — works whether this project is container-bound
// or standalone, and survives the project ever being recreated/duplicated.
// The sheet this script works on is NOT stored in the code. Set it once per
// Apps Script project: Project Settings → Script properties → add
//   SHEET_ID = <the long code in the Google Sheet's address bar>
// This keeps the code identical for every garage and safe to keep in GitHub.
function getSheetId_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('SHEET_ID is not set. Open Project Settings → Script properties and add SHEET_ID.');
  return id;
}
function getSheet() { return SpreadsheetApp.openById(getSheetId_()); }

function getConfig() {
  const ss = getSheet();
  let ws   = ss.getSheetByName('Config');
  if (!ws) return {};
  const data = ws.getDataRange().getValues();
  const cfg  = {};

  // Valid setting keys — only these are treated as settings
  const VALID_KEYS = [
    'Workshop Name','Dashboard PIN','Management Emails','Ops Team Emails',
    'Internal Ops WhatsApp','Daily Report Time','Survey Reminder Days',
    'Foreman Names','Form Access Token','Finance PIN','Budget Threshold %',
    'Senior Management WhatsApp','HR PIN','Ops WhatsApp Group Link',
    'Currency Symbol','Country Dialing Code','Work Day Start','Work Day End',
    'Working Days','Senior Chargehand Role','Allow PIN In URL'
  ];

  data.forEach(row => {
    const key = (row[0]||'').toString().trim();
    const val = (row[1]||'').toString().trim();
    // Only include rows that are actual settings (not headers/section labels)
    if (key && val && VALID_KEYS.includes(key)) {
      cfg[key] = val;
    }
  });
  return cfg;
}

// ═══════════════════════════════════════════════════════════════════════
// GARAGE CONFIG — everything garage-specific lives in the sheet:
//   • Config sheet  → Workshop Name, Currency Symbol, Country Dialing Code,
//                     Work Day Start/End, Working Days, Senior Chargehand Role
//   • "Stages" sheet    → the workflow: stages, sections, departments,
//                         chargehands, sign-offs, WhatsApp wording, colours
//   • "Job Types" sheet → which stages each type of job goes through
// If a sheet is missing, built-in defaults (Timely Toolbox Workshop) are used,
// so nothing breaks before setupGarageConfig() has been run.
// Identical copy lives in BOTH scripts (they share no code).
// ═══════════════════════════════════════════════════════════════════════
const GARAGE_CACHE_KEY_ = 'ttw_garage_cfg_v1';
const STAGE_HEADERS_ = ['Stage ID','Stage Name','Short Code','Section','Summary Code','Department','Chargehand Role','Sign-off Roles','Colour','Customer Message','Ops Message','Owned By','Active'];
const JOBTYPE_HEADERS_ = ['Job Type ID','Job Type Name','Stages','Kind'];
const DEFAULT_GARAGE_SETTINGS_ = [
  ['Currency Symbol','$'], ['Country Dialing Code','263'],
  ['Work Day Start','8'], ['Work Day End','17'],
  ['Working Days','Mon,Tue,Wed,Thu,Fri,Sat'],
  ['Senior Chargehand Role','Senior Chargehand']
];
const _OPS = (txt) => '[{workshop} UPDATE] Vehicle *{reg}* | Owner: {owner} | Stage: ' + txt + ' | Job: {job} | Date: {date}';
const DEFAULT_STAGES_ = [
  ['reception',"Receiving the Customer's Vehicle",'REC','','','','','Customer Service; Security Officer','#9e9e9e',
    'Hello {customer}, this is {workshop}. We confirm receipt of your vehicle *{reg}* on {date}. Your vehicle is now in our care, work will commence shortly and we will keep you posted. Thank you for doing business with us.',
    _OPS('Reception — vehicle received')],
  ['handover','Handover to the Workshop','HND','','','','Senior Chargehand','Workshop Foreman; Customer Service; Security Officer; Senior Chargehand','#607d8b','',
    _OPS('Workshop Handover — vehicle handed to workshop team')],
  ['strip','Stripping','STR','Stripping','STR','Stripping','Chargehand – Stripping','Workshop Foreman; Quality Controller; Chargehand – Stripping','#ff9800','',
    _OPS('Stripping — complete')],
  ['pb','Panel Beating','PB','Panel Beating','PB','Panel Beating','Chargehand – Panel Beating','Workshop Foreman; Quality Controller; Chargehand – Panel Beating','#f44336',
    'Hello {customer}, an update on your vehicle *{reg}* at {workshop}: Panel Beating has been completed. Your vehicle is progressing well. We will keep you updated. Thank you for your patience.',
    _OPS('Panel Beating — complete')],
  ['paint','Preparation & Painting','PNT','Prep & Painting','PnP','Preparation & Painting','Chargehand – Preparation & Painting','Workshop Foreman; Quality Controller; Chargehand – Preparation & Painting','#9c27b0',
    'Hello {customer}, an update on your vehicle *{reg}* at {workshop}: Preparation & Painting has been completed. Your vehicle is looking great! We will notify you as it progresses. Thank you.',
    _OPS('Preparation & Painting — complete')],
  ['polish','Polishing & Buffing','POL','Polishing & Buffing','PoB','Polishing & Buffing','Chargehand – Polishing & Buffing','Workshop Foreman; Quality Controller; Chargehand – Polishing & Buffing','#2196f3',
    'Hello {customer}, great news on your vehicle *{reg}* at {workshop}: Polishing & Buffing is done. Your vehicle is nearing completion. Please ensure payment is arranged as per our terms & conditions prior to collection. Thank you.',
    _OPS('Polishing & Buffing — complete')],
  ['fit','Fitting','FIT','Fitting','FIT','Fitting','Chargehand – Fitting','Workshop Foreman; Quality Controller; Chargehand – Fitting','#ffb300','',
    _OPS('Fitting — complete')],
  ['detailing','Detailing','DET','Detailing','Det','Detailing','Chargehand – Detailing','Workshop Foreman; Quality Controller; Chargehand – Detailing; Customer Service','#00bcd4',
    'Hello {customer}, your vehicle *{reg}* at {workshop} has completed Detailing and is almost ready for collection. Kindly ensure payment is arranged as per our terms and conditions prior to collection. Thank you for doing business with us.',
    _OPS('Detailing — complete')],
  ['mechanics','Mechanics','MEC','Mechanics','Mech','Mechanics','Chargehand – Mechanics','Workshop Foreman; Quality Controller; Chargehand – Mechanics','#795548',
    'Hello {customer}, your vehicle *{reg}* at {workshop} is now fully serviced and ready for collection. Kindly arrange full settlement of the bill with our Finance Team upon arrival and collect the vehicle from the Customer Service Reception. Thank you for doing business with us.',
    _OPS('Mechanics — complete')],
  ['road_test','Road Test','RTT','Mechanics','Mech','Mechanics','Chargehand – Mechanics','Workshop Foreman; Quality Controller; Chargehand – Mechanics','#607d8b','',
    _OPS('Road Test — completed and passed')],
  ['wash_repair','Car Wash – Workshop Repairer','CWR','Car Wash – Workshop','CWR','Car Wash','Chargehand – Car Wash','Workshop Foreman; Customer Service; Security Officer; Chargehand – Car Wash','#03a9f4',
    'Hello {customer}, your vehicle *{reg}* at {workshop} is now fully complete and ready for collection. Please ensure full payment is settled upon arrival. We look forward to seeing you. Thank you for choosing {workshop}!',
    _OPS('Car Wash (Workshop Repairer) — SERVICE COMPLETE, ready for collection')],
  ['wash_drivin','Car Wash – Drive-in','CWD','Car Wash – Drive-in','CWD','Car Wash','Chargehand – Car Wash','Workshop Foreman; Customer Service; Security Officer; Chargehand – Car Wash','#29b6f6',
    'Hello {customer}, your vehicle *{reg}* has been washed and is ready for collection at {workshop}. Thank you for choosing us!',
    _OPS('Car Wash (Drive-in) — complete, vehicle ready')],
  ['collection','Collection Bay','COL','','','','','','#4caf50','',
    _OPS('Collection Bay — vehicle collected by owner')]
];
// Owned By (last column): 'Reception' = done at the reception desk, everything else = workshop.
DEFAULT_STAGES_.forEach(r => { r[11] = (r[0] === 'reception') ? 'Reception' : ''; r[12] = ''; });
// Rework and Custom list only their FIXED stages here. The app adds the sections
// ticked as responsible (rework) or picked (custom) between them, in the order
// the stages appear on the Stages sheet.
const DEFAULT_JOBTYPES_ = [
  ['full_pb','Panel Beating & Spray Painting','reception, handover, strip, pb, paint, polish, fit, detailing, wash_repair, collection',''],
  ['respray','Respray without Panel Beating','reception, handover, strip, paint, polish, fit, detailing, wash_repair, collection',''],
  ['accident','Accident Damaged','reception, handover, strip, pb, paint, polish, fit, detailing, mechanics, road_test, wash_repair, collection',''],
  ['mech','Mechanical Only','reception, handover, mechanics, road_test, wash_repair, collection',''],
  ['detail','Detailing & Wash','reception, handover, detailing, wash_repair, collection',''],
  ['drivin','Drive-in Car Wash','reception, wash_drivin, collection',''],
  ['rework','Rework (Customer Complaint)','reception, handover, wash_repair, collection','Rework'],
  ['custom','Custom','wash_repair, collection','Custom']
];

function slug_(s) { return (s||'').toString().toLowerCase().replace(/[^a-z0-9]+/g,'_').replace(/^_+|_+$/g,''); }
function splitList_(s) { return (s||'').toString().split(/[;,\n→]/).map(x => x.trim()).filter(Boolean); }

// Reads a table whose header row contains `headers[0]` in column A (within the first rows)
function readTable_(ws, firstHeader) {
  if (!ws) return null;
  const v = ws.getDataRange().getValues();
  let h = -1;
  for (let i = 0; i < Math.min(v.length, 6); i++) {
    if ((v[i][0]||'').toString().trim().toLowerCase() === firstHeader.toLowerCase()) { h = i; break; }
  }
  if (h < 0) return null;
  const idx = {};
  v[h].forEach((x, j) => { const k = (x||'').toString().trim().toLowerCase(); if (k) idx[k] = j; });
  const rows = [];
  for (let i = h + 1; i < v.length; i++) {
    const o = {};
    Object.keys(idx).forEach(k => { o[k] = (v[i][idx[k]] == null ? '' : v[i][idx[k]]).toString().trim(); });
    if (Object.values(o).some(x => x)) rows.push(o);
  }
  return rows;
}

function parseWorkDays_(s) {
  const names = ['sun','mon','tue','wed','thu','fri','sat'];
  const txt = (s||'').toString().toLowerCase().replace(/\s/g,'');
  const days = {};
  const rng = txt.match(/^([a-z]{3})[a-z]*-([a-z]{3})[a-z]*$/);
  if (rng) {
    let a = names.indexOf(rng[1]), b = names.indexOf(rng[2]);
    if (a >= 0 && b >= 0) { for (let d = a; ; d = (d+1)%7) { days[d] = true; if (d === b) break; } }
  } else {
    txt.split(/[,;]/).forEach(t => { const i = names.indexOf(t.slice(0,3)); if (i >= 0) days[i] = true; });
  }
  const out = Object.keys(days).map(Number).sort();
  return out.length ? out : [1,2,3,4,5,6];
}

function buildGarageConfig_(cfg, stageRows, jtRows, source) {
  const num = (v, d) => { const n = parseFloat(v); return isNaN(n) ? d : n; };
  const settings = {
    name: cfg['Workshop Name'] || 'Timely Toolbox Workshop',
    currency: cfg['Currency Symbol'] || '$',
    dialCode: (cfg['Country Dialing Code'] || '263').replace(/[^0-9]/g,''),
    workStart: num(cfg['Work Day Start'], 8),
    workEnd: num(cfg['Work Day End'], 17),
    workDays: parseWorkDays_(cfg['Working Days'] || 'Mon,Tue,Wed,Thu,Fri,Sat'),
    seniorRole: cfg['Senior Chargehand Role'] || 'Senior Chargehand'
  };
  const seen = {};
  const stages = [];
  stageRows.forEach(r => {
    const id = (r['stage id']||'').trim();
    if (!id || seen[id]) return;
    seen[id] = true;
    const ch = r['chargehand role']||'';
    let dept = r['department']||'';
    if (!dept && ch && ch !== settings.seniorRole) dept = ch.split(/[–-]/).slice(1).join('-').trim();
    stages.push({
      id, label: r['stage name'] || id, short: r['short code'] || id.slice(0,3).toUpperCase(),
      section: r['section']||'', code: r['summary code']||'',
      department: dept, chargehand: ch,
      signoffs: splitList_(r['sign-off roles']), color: r['colour'] || r['color'] || '',
      customerMsg: r['customer message']||'', opsMsg: r['ops message']||'',
      owner: /^reception/i.test(r['owned by']||'') ? 'reception' : 'workshop',
      active: !/^(no|false|0|inactive|retired)$/i.test((r['active']||'').trim())
    });
  });
  // Sheets made before the "Owned By" column existed: the stage with id
  // 'reception' is the reception desk's (so existing garages keep working).
  const hasOwnerCol = stageRows.length && ('owned by' in stageRows[0]);
  if (!hasOwnerCol) stages.forEach(s => { if (s.id === 'reception') s.owner = 'reception'; });
  const jobTypes = [];
  const jseen = {};
  jtRows.forEach(r => {
    const id = (r['job type id']||'').trim();
    if (!id || jseen[id]) return; jseen[id] = true;
    const kind = (r['kind']||'').toLowerCase();
    jobTypes.push({ id, name: r['job type name'] || id,
      stages: splitList_(r['stages']).filter(s => seen[s]),
      rework: kind === 'rework', custom: kind === 'custom' });
  });
  // derived: sections (daily totals) and departments (teams / rework blame)
  const sections = [], sIdx = {};
  stages.forEach(s => {
    if (!s.section) return;
    const key = slug_(s.section);
    if (!(key in sIdx)) { sIdx[key] = sections.length; sections.push({ key, label: s.section, code: s.code || '', stages: [], active: false }); }
    const sec = sections[sIdx[key]]; sec.stages.push(s.id); if (!sec.code && s.code) sec.code = s.code;
    if (s.active) sec.active = true;
  });
  const departments = [], dIdx = {};
  stages.forEach(s => {
    if (!s.department) return;
    if (!(s.department in dIdx)) { dIdx[s.department] = departments.length; departments.push({ name: s.department, stages: [], active: false }); }
    departments[dIdx[s.department]].stages.push(s.id);
    if (s.active) departments[dIdx[s.department]].active = true;
  });
  return { settings, stages, jobTypes, sections, departments, source };
}

function getGarageConfig_(fresh) {
  const cache = CacheService.getScriptCache();
  if (!fresh) {
    const hit = cache.get(GARAGE_CACHE_KEY_);
    if (hit) { try { return JSON.parse(hit); } catch(e) {} }
  }
  const ss = getSheet();
  const cfg = getConfig();
  const toObjs = (arr, hdrs) => arr.map(a => { const o = {}; hdrs.forEach((h, i) => o[h.toLowerCase()] = (a[i]||'').toString()); return o; });
  let stageRows = readTable_(ss.getSheetByName('Stages'), 'Stage ID');
  let jtRows    = readTable_(ss.getSheetByName('Job Types'), 'Job Type ID');
  let source = 'sheet';
  if (!stageRows || !stageRows.some(r => r['stage id'])) { stageRows = toObjs(DEFAULT_STAGES_, STAGE_HEADERS_); source = 'defaults'; }
  if (!jtRows || !jtRows.some(r => r['job type id'])) { jtRows = toObjs(DEFAULT_JOBTYPES_, JOBTYPE_HEADERS_); }
  const out = buildGarageConfig_(cfg, stageRows, jtRows, source);
  try { cache.put(GARAGE_CACHE_KEY_, JSON.stringify(out), 300); } catch(e) {}
  return out;
}

// Run ONCE (and again after big changes) from the Apps Script editor:
// creates the Stages and Job Types sheets pre-filled with the current
// workflow, and adds the new settings to the bottom of the Config sheet.
// Never overwrites anything that already exists.
function setupGarageConfig() {
  const ss = getSheet();
  const mk = (name, headers, rows, widths) => {
    if (ss.getSheetByName(name)) return;
    const ws = ss.insertSheet(name);
    ws.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
    ws.getRange(2, 1, rows.length, headers.length).setValues(rows);
    ws.setFrozenRows(1);
    widths.forEach((w, i) => ws.setColumnWidth(i + 1, w));
    ws.getRange(2, 1, rows.length, headers.length).setWrap(true).setVerticalAlignment('top');
  };
  mk('Stages', STAGE_HEADERS_, DEFAULT_STAGES_, [110,190,70,170,90,170,230,330,80,330,330,110,70]);
  // Existing Stages sheet from before the reception/workshop split: add the Owned By column
  const stSheet = ss.getSheetByName('Stages');
  if (stSheet) {
    const hv = stSheet.getRange(1, 1, 1, Math.max(stSheet.getLastColumn(), 1)).getValues()[0].map(x => (x||'').toString().trim().toLowerCase());
    if (hv.indexOf('owned by') < 0) {
      const col = hv.length + 1;
      stSheet.getRange(1, col).setValue('Owned By').setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
      const idCol = hv.indexOf('stage id') + 1 || 1;
      const ids = stSheet.getRange(2, idCol, Math.max(stSheet.getLastRow() - 1, 1), 1).getValues();
      stSheet.getRange(2, col, ids.length, 1).setValues(ids.map(r => [(r[0]||'').toString().trim() === 'reception' ? 'Reception' : '']));
    }
  }
  // Stages sheet from before the Active column existed: add it (blank = active)
  const st2 = ss.getSheetByName('Stages');
  if (st2) {
    const hv2 = st2.getRange(1, 1, 1, Math.max(st2.getLastColumn(), 1)).getValues()[0].map(x => (x||'').toString().trim().toLowerCase());
    if (hv2.indexOf('active') < 0) st2.getRange(1, hv2.length + 1).setValue('Active').setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
  }
  mk('Job Types', JOBTYPE_HEADERS_, DEFAULT_JOBTYPES_, [110,230,520,90]);

  let cw = ss.getSheetByName('Config');
  if (!cw) { getConfig(); cw = ss.getSheetByName('Config'); }
  const have = {};
  cw.getDataRange().getValues().forEach(r => { have[(r[0]||'').toString().trim()] = true; });
  const missing = DEFAULT_GARAGE_SETTINGS_.filter(r => !have[r[0]]);
  if (missing.length) {
    const start = cw.getLastRow() + 3;
    cw.getRange(start, 1).setValue('GARAGE SETTINGS').setFontWeight('bold');
    cw.getRange(start + 1, 1, 1, 2).setValues([['Setting','Value']]).setFontWeight('bold');
    cw.getRange(start + 2, 1, missing.length, 2).setValues(missing);
    cw.getRange(start + 2 + missing.length, 1).setValue('Working Days: e.g. Mon,Tue,Wed,Thu,Fri,Sat or Mon-Fri. Work Day Start/End are hours (24h).').setFontStyle('italic');
  }
  CacheService.getScriptCache().remove(GARAGE_CACHE_KEY_);
  Logger.log('Garage config sheets ready. Edit the Stages / Job Types sheets and Config settings to suit your garage.');
}

// ── CORS helper ──────────────────────────────────────────────────────
// Sheet text is data, never markup: angle brackets become full-width look-alikes on the way out, so
// nothing stored in the sheet can ever open an HTML tag in a page (also covers text stored before this fix).
function neutralise_(v) {
  if (typeof v === 'string') return v.indexOf('<') < 0 && v.indexOf('>') < 0 ? v : v.replace(/</g, '\uFF1C').replace(/>/g, '\uFF1E');
  if (Array.isArray(v)) return v.map(neutralise_);
  if (v && typeof v === 'object' && !(v instanceof Date)) { const o = {}; Object.keys(v).forEach(k => { o[k] = neutralise_(v[k]); }); return o; }
  return v;
}
function corsResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(neutralise_(data)))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Brute-force protection ───────────────────────────────────────────
// Every PIN / token check goes through a "gate". After too many wrong tries the gate stays shut for
// 15 minutes (even for the right PIN), so a PIN can't be guessed by script. Counters live in the script
// cache. Trade-off: someone hammering a PIN can lock the real user out for 15 minutes; run clearPinLocks()
// from the Apps Script editor to reopen at once.
const GATE_RULES_ = { dash: 5, fin: 5, hr: 5, person: 5, staff: 5, token: 30 };   // wrong tries allowed per window
const GATE_WINDOW_S_ = 900;
function gateKey_(kind, who) { return 'ttw_gate_' + sha256Hex_(kind + '|' + (who || '')).slice(0, 40); }
function gateRead_(key) { try { const v = CacheService.getScriptCache().get(key); return v ? JSON.parse(v) : { n: 0, first: 0, until: 0 }; } catch (e) { return { n: 0, first: 0, until: 0 }; } }
function gateCheck_(kind, who) {
  const g = gateRead_(gateKey_(kind, who)), now = Date.now();
  if (g.until && g.until > now) {
    const e = new Error('Too many wrong attempts. Try again in ' + Math.max(1, Math.ceil((g.until - now) / 60000)) + ' minute(s).');
    e.ttwLocked = true; throw e;
  }
}
function gateFail_(kind, who) {
  const key = gateKey_(kind, who), cache = CacheService.getScriptCache(), now = Date.now();
  let lock = null, have = false; try { lock = LockService.getScriptLock(); have = lock.tryLock(3000); } catch (e) {}
  try {
    let g = gateRead_(key);
    if (!g.first || now - g.first > GATE_WINDOW_S_ * 1000) g = { n: 0, first: now, until: 0 };
    g.n++;
    let ttl = Math.max(60, Math.ceil(GATE_WINDOW_S_ - (now - g.first) / 1000));
    if (g.n >= (GATE_RULES_[kind] || 5)) { g.until = now + GATE_WINDOW_S_ * 1000; ttl = GATE_WINDOW_S_; Logger.log('SECURITY: ' + kind + ' gate locked for 15 min after ' + g.n + ' failures'); }
    cache.put(key, JSON.stringify(g), Math.min(ttl, 21600));
  } finally { if (have) lock.releaseLock(); }
}
function gateOpen_(kind, who, ok) { gateCheck_(kind, who); if (!ok) gateFail_(kind, who); return ok; }
function clearPinLocks() {   // run from the editor if a real user got locked out
  const c = CacheService.getScriptCache(); const keys = [];
  ['dash', 'fin', 'hr', 'token'].forEach(k => keys.push(gateKey_(k, '')));
  getStaffList(getSheet()).forEach(st => { keys.push(gateKey_('staff', st.name)); keys.push(gateKey_('person', st.name)); });
  c.removeAll(keys); Logger.log('PIN locks cleared');
}

// ── PIN verification ─────────────────────────────────────────────────
function verifyPin(pin) {
  const cfg = getConfig();
  return gateOpen_('dash', '', (cfg['Dashboard PIN']||'1234') === (pin||'').toString().trim());
}

function verifyFinancePin(pin) {
  const cfg = getConfig();
  return gateOpen_('fin', '', !!cfg['Finance PIN'] && cfg['Finance PIN'] === (pin||'').toString().trim());
}

function verifyHrPin(pin) {
  const cfg = getConfig();
  return gateOpen_('hr', '', !!cfg['HR PIN'] && cfg['HR PIN'] === (pin||'').toString().trim());
}

// Settings still on the factory defaults (the repo is public, so these are known to everyone)
function securityWarnings_() {
  const cfg = getConfig(), w = [];
  const dflt = (v, list) => !v || list.indexOf(v.toString().trim()) >= 0;
  if (dflt(cfg['Dashboard PIN'], ['1234'])) w.push('Dashboard PIN is still the default (1234)');
  if (dflt(cfg['Finance PIN'], ['5678'])) w.push('Finance PIN is still the default (5678)');
  if (dflt(cfg['HR PIN'], ['9012'])) w.push('HR PIN is still the default (9012)');
  if (dflt(cfg['Form Access Token'], ['TTW2024', 'CHANGE-ME-123'])) w.push('Form Access Token is still the default');
  return w;
}

// ═══════════════════════════════════════════════════════════════════════
// MAIN GET HANDLER
// ═══════════════════════════════════════════════════════════════════════
function doGet(e) { return handleRequest_((e && e.parameter) || {}, false); }

// POST carries the same requests with the PIN/token in the body (not in the web address, so it never lands
// in browser history or server logs). Body: JSON text, e.g. {"action":"verify","pin":"1234"}.
function doPost(e) {
  let params = {};
  try { params = JSON.parse((e && e.postData && e.postData.contents) || '{}') || {}; } catch (err) { return corsResponse({ ok: false, error: 'Bad request' }); }
  Object.keys(params).forEach(k => { if (params[k] !== null && typeof params[k] === 'object') params[k] = JSON.stringify(params[k]); else if (params[k] !== undefined && typeof params[k] !== 'string') params[k] = String(params[k]); });
  return handleRequest_(params, true);
}

function handleRequest_(params, viaPost) {
  try {
    const action = params.action || 'verify';
    // PINs/tokens in the web address are tolerated during the move to POST; set Config "Allow PIN In URL" = no to refuse them
    if (!viaPost && (params.pin || params.token) && ((getConfig()['Allow PIN In URL'] || 'yes').toString().trim().toLowerCase() === 'no')) {
      return corsResponse({ ok: false, error: 'Update the app: PINs in the web address are switched off. Reload the page.' });
    }
    const pin    = params.pin   || '';

    // Garage-wide settings + workflow (non-sensitive, no PIN) — the front-ends
    // load this to name themselves and to build their stage lists.
    if (action === 'garage_config') {
      return corsResponse({ ok: true, data: getGarageConfig_(params.fresh === '1') });
    }
    // (garage globals are loaded lower down, only for the dashboard data actions —
    //  staff / PIN / finance requests must stay fast)

    // PIN verification
    if (action === 'verify') {
      { const okp = verifyPin(pin); return corsResponse({ ok: okp, action: 'verify', warnings: okp ? securityWarnings_() : [] }); }
    }

    // Finance interface — general screen unlock, separate from Dashboard PIN
    if (action === 'verify_finance') {
      return corsResponse({ ok: verifyFinancePin(pin), action: 'verify_finance' });
    }

    // Finance personnel names for the "who are you" identification step —
    // gated by the general Finance PIN, no individual PIN needed just to list names
    if (action === 'finance_names') {
      if (!verifyFinancePin(pin)) return corsResponse({ ok:false, error:'Invalid Finance PIN' });
      const ss = getSheet();
      const personnel = getFinancePersonnel(ss);
      return corsResponse({ ok:true, data: personnel.map(p => ({ name:p.name, role:p.role })) });
    }

    // Identify a specific finance person by name + individual PIN
    if (action === 'verify_finance_person') {
      const ss = getSheet();
      const person = verifyFinancePerson(ss, params.name||'', params.pin||'');
      if (!person) return corsResponse({ ok:false });
      const perm = getFinancePermissionMatrix(ss);
      const permissions = Object.keys(perm.matrix).filter(a => financeCan(perm, a, person.role));
      return corsResponse({ ok:true, name: person.name, role: person.role, permissions });
    }

    // Active jobs cost view — requires a valid finance person AND permission
    // to view job costing/reports per the Config permission matrix
    if (action === 'finance_active_jobs') {
      const ss = getSheet();
      const person = verifyFinancePerson(ss, params.name||'', params.pin||'');
      if (!person) return corsResponse({ ok:false, error:'Invalid finance PIN' });
      const perm = getFinancePermissionMatrix(ss);
      if (!financeCan(perm, 'View Job Costing / Reports', person.role)) {
        return corsResponse({ ok:false, error:'Not authorized to view job costing' });
      }
      return corsResponse({ ok:true, data: getActiveJobsFinance(ss) });
    }

    if (action === 'finance_cost_entries') {
      const ss = getSheet();
      const person = verifyFinancePerson(ss, params.name||'', params.pin||'');
      if (!person) return corsResponse({ ok:false, error:'Invalid finance PIN' });
      const perm = getFinancePermissionMatrix(ss);
      if (!financeCan(perm, 'View Job Costing / Reports', person.role)) {
        return corsResponse({ ok:false, error:'Not authorized to view cost entries' });
      }
      return corsResponse({ ok:true, data: getCostEntriesRaw(ss) });
    }

    // Billing & Revenue — invoices, payments, per-job profit, rework impact.
    // Same permission as the other finance views.
    if (action === 'finance_billing') {
      const ss = getSheet();
      const person = verifyFinancePerson(ss, params.name||'', params.pin||'');
      if (!person) return corsResponse({ ok:false, error:'Invalid finance PIN' });
      const perm = getFinancePermissionMatrix(ss);
      if (!financeCan(perm, 'View Job Costing / Reports', person.role)) {
        return corsResponse({ ok:false, error:'Not authorized to view billing' });
      }
      return corsResponse({ ok:true, data: getBillingData(ss) });
    }

    // Per-vehicle finance search and card — same permission as the other finance views.
    if (action === 'finance_vehicle_search' || action === 'finance_vehicle') {
      const ss = getSheet();
      const person = verifyFinancePerson(ss, params.name||'', params.pin||'');
      if (!person) return corsResponse({ ok:false, error:'Invalid finance PIN' });
      const perm = getFinancePermissionMatrix(ss);
      if (!financeCan(perm, 'View Job Costing / Reports', person.role)) {
        return corsResponse({ ok:false, error:'Not authorized to view job costing' });
      }
      return corsResponse({ ok:true, data: action === 'finance_vehicle' ? getVehicleFinance_(ss, params.reg||'') : searchFinanceVehicles_(ss, params.q||'') });
    }

    // Minimal config needed to build the client-side budget-alert WhatsApp
    // link — gated by the general Finance PIN only, no individual PIN needed
    if (action === 'finance_alert_config') {
      if (!verifyFinancePin(pin)) return corsResponse({ ok:false, error:'Invalid Finance PIN' });
      const cfg = getConfig();
      return corsResponse({ ok:true, data: {
        seniorManagementWhatsApp: cfg['Senior Management WhatsApp'] || '',
        workshopName: cfg['Workshop Name'] || 'Timely Toolbox Workshop'
      }});
    }

    // HR interface — view-only, single PIN tier (no per-person identification
    // or roles, unlike Finance, since this has no write actions to gate)
    if (action === 'verify_hr') {
      return corsResponse({ ok: verifyHrPin(pin), action: 'verify_hr' });
    }
    if (action === 'hr_attendance') {
      if (!verifyHrPin(pin)) return corsResponse({ ok:false, error:'Invalid HR PIN' });
      const ss = getSheet();
      return corsResponse({ ok:true, data: { records: getAttendanceData(ss), compliment: getTodaysCompliment(ss) } });
    }

    // Staff list — uses form token, not dashboard PIN
    // Returns names + roles only (no PINs exposed)
    if (action === 'staff') {
      const token = params.token || '';
      if (!verifyFormToken(token)) {
        return corsResponse({ ok: false, error: 'Invalid form token' });
      }
      const ss    = getSheet();
      const staff = getStaffList(ss);
      // Return names + roles + departments — PINs stay on server
      return corsResponse({ ok: true, data: staff.map(s => ({ name: s.name, role: s.role, department: s.department, departments: s.department.split(/[;,]/).map(x => x.trim()).filter(Boolean), pinLen: (s.pin||'').length })) });
    }

    // Form settings that live in Config (form token only). Currently: the
    // Ops WhatsApp group invite link, so it can be changed in the sheet
    // without touching the app.
    if (action === 'form_config') {
      if (!verifyFormToken(params.token || '')) {
        return corsResponse({ ok: false, error: 'Invalid form token' });
      }
      const cfg = getConfig();
      return corsResponse({ ok: true, data: { opsGroupLink: cfg['Ops WhatsApp Group Link'] || '' } });
    }

    // Unfinished cars the server knows about (for a device that opens without them).
    if (action === 'open_cars') {
      if (!verifyFormToken(params.token || '')) return corsResponse({ ok: false, error: 'Invalid form token' });
      const meta = {};
      const data = getOpenCars_(parseInt(params.days || '14') || 14, meta);
      return corsResponse({ ok: true, data: data, meta: meta });
    }

    // Incoming cars (reception → workshop). Form token only.
    // Returns every Waiting car plus cars accepted in the last 3 days, so
    // reception can see "accepted by workshop" and the workshop can recover
    // its list on a new device.
    if (action === 'incoming_list') {
      if (!verifyFormToken(params.token || '')) return corsResponse({ ok: false, error: 'Invalid form token' });
      const ws = getSheet().getSheetByName('Incoming');
      const out = [];
      if (ws && ws.getLastRow() > 1) {
        const rows = ws.getRange(2, 1, ws.getLastRow() - 1, 11).getValues();
        const cutoff = Date.now() - 3 * 24 * 3600 * 1000;
        rows.forEach(r => {
          const status = (r[7] || '').toString();
          const when = Date.parse(r[8] || r[1]) || 0;
          if (status === 'Waiting' || when >= cutoff) {
            let car = null; try { car = JSON.parse(r[10]); } catch (x) {}
            out.push({ id: r[0].toString(), receivedAt: (r[1] instanceof Date ? r[1].toISOString() : r[1]).toString(),
              reg: r[2], customer: r[3], status: status, acceptedAt: (r[8] instanceof Date ? r[8].toISOString() : (r[8]||'')).toString(),
              acceptedBy: r[9], car: car });
          }
        });
      }
      return corsResponse({ ok: true, data: out });
    }

    // Previous visits for a registration (reception has no local history).
    if (action === 'vehicle_lookup') {
      if (!verifyFormToken(params.token || '')) return corsResponse({ ok: false, error: 'Invalid form token' });
      const reg = (params.reg || '').toString().replace(/\s+/g, '').toUpperCase();
      const out = [];
      if (reg) {
        ['Vehicle History'].forEach(name => {
          const ws = getSheet().getSheetByName(name);
          if (!ws || ws.getLastRow() < 2) return;
          const vals = ws.getDataRange().getValues();
          let h = 0; while (h < vals.length - 1 && vals[h].map(x => (x||'').toString().toLowerCase()).indexOf('reg') < 0 &&
            vals[h].map(x => (x||'').toString().toLowerCase()).join('|').indexOf('reg') < 0) h++;
          const head = vals[h].map(x => (x||'').toString());
          const ri = head.findIndex(x => /reg/i.test(x));
          if (ri < 0) return;
          for (let i = h + 1; i < vals.length; i++) {
            if ((vals[i][ri]||'').toString().replace(/\s+/g, '').toUpperCase() === reg) {
              const o = {}; head.forEach((k, j) => { const v = vals[i][j]; o[k] = v instanceof Date ? v.toISOString() : v; });
              out.push(o);
            }
          }
        });
      }
      return corsResponse({ ok: true, data: out.slice(-5) });
    }

    // Offline sign-off pack — per person: salt + verifier (a scrambled check
    // value). The PIN itself is never sent. Lets the form check a PIN with no
    // signal; every offline sign-off is re-checked server-side on sync.
    if (action === 'offline_pack') {
      const token = params.token || '';
      if (!verifyFormToken(token)) {
        return corsResponse({ ok: false, error: 'Invalid form token' });
      }
      const cache = CacheService.getScriptCache();
      if (params.fresh !== '1') {
        const hit = cache.get('ttw_offline_pack');
        if (hit) return corsResponse({ ok: true, data: JSON.parse(hit), cached: true });
      }
      const staff = getStaffList(getSheet());
      const people = {};
      staff.forEach(st => {
        if (people[st.name]) return;
        const salt = ttwSalt_(st.name);
        people[st.name] = { salt: salt, v: ttwVerifier_(ttwKdf_(st.pin, salt)) };
      });
      const pack = { iter: OFFLINE_KDF_ITER, people: people, generatedAt: new Date().toISOString() };
      cache.put('ttw_offline_pack', JSON.stringify(pack), 21600); // 6 hours
      return corsResponse({ ok: true, data: pack });
    }

    // Verify PIN action — validate name+pin combo for sign-off
    if (action === 'verify_signoff') {
      const token = params.token || '';
      if (!verifyFormToken(token)) {
        return corsResponse({ ok: false, error: 'Invalid form token' });
      }
      const name = params.name || '';
      const pin  = params.pin  || '';
      const ss   = getSheet();
      const staff = getStaffList(ss);
      gateCheck_('staff', name);
      const person = staff.find(s => s.name === name && s.pin === pin);
      if (!person) gateFail_('staff', name);
      return corsResponse({ ok: !!person, name: person?.name||'', role: person?.role||'' });
    }

    // All other actions require valid dashboard PIN
    if (!verifyPin(pin)) {
      return corsResponse({ ok: false, error: 'Invalid PIN' });
    }

    const ss = getSheet();
    loadGarageGlobals_();

    switch (action) {
      case 'config':       return corsResponse({ ok:true, data: getSafeConfig() });
      case 'today':        return corsResponse({ ok:true, data: getTodayData(ss) });
      case 'pipeline':     return corsResponse({ ok:true, data: getPipelineData(ss) });
      case 'trends':       return corsResponse({ ok:true, data: getTrendsData(ss) });
      case 'rework':       return corsResponse({ ok:true, data: getReworkData(ss) });
      case 'followups':    return corsResponse({ ok:true, data: getFollowUpsData(ss) });
      case 'vehicle':      return corsResponse({ ok:true, data: getVehicleHistory(ss, params.reg||'') });
      case 'vehicle_finance':        return corsResponse({ ok:true, data: getVehicleFinance_(ss, params.reg||'') });
      case 'vehicle_finance_search': return corsResponse({ ok:true, data: searchFinanceVehicles_(ss, params.q||'') });
      case 'backlog_export': return corsResponse({ ok:true, data: getBacklogExport_(ss) });
      case 'custodian_performance': return corsResponse({ ok:true, data: getCustodianPerformance(ss) });
      case 'attendance':   return corsResponse({ ok:true, data: getAttendanceData(ss) });
      case 'all':          return corsResponse({ ok:true, data: getAllData(ss, params.fresh === '1') });
      case 'mark_sent':    return corsResponse({ ok:true, data: markSurveySent(ss, params.reg||'') });
      case 'clean_followups': return corsResponse({ ok:true, data: cleanFollowUpDuplicates(ss) });
      default:             return corsResponse({ ok:false, error: 'Unknown action' });
    }
  } catch(err) {
    if (err && err.ttwLocked) return corsResponse({ ok:false, error: err.message, locked: true });
    return corsResponse({ ok:false, error: err.toString() });
  }
}

// ═══════════════════════════════════════════════════════════════════════
// DATA FETCHERS
// ═══════════════════════════════════════════════════════════════════════

function getFormToken() {
  const cfg = getConfig();
  return (cfg['Form Access Token']||'TTW2024').trim();
}

function verifyFormToken(token) {
  return !!token && gateOpen_('token', '', token.toString().trim() === getFormToken());
}

// ── Offline sign-off helpers (identical copy lives in the write script) ──
const OFFLINE_KDF_ITER = 200;
function hex_(bytes) { return bytes.map(b => ((b < 0 ? b + 256 : b)).toString(16).padStart(2, '0')).join(''); }
function sha256Hex_(str) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8)); }
function ttwSalt_(name) { return sha256Hex_('ttw-salt|' + name).slice(0, 32); }
function ttwKdf_(pin, salt) {
  let h = salt + ':' + pin;
  for (let i = 0; i < OFFLINE_KDF_ITER; i++) h = sha256Hex_(h + ':' + pin);
  return h;
}
function ttwVerifier_(k) { return sha256Hex_('verify|' + k); }

function getStaffList(ss) {
  if (!ss) ss = getSheet();
  const ws = ss.getSheetByName('Config');
  if (!ws) return [];
  const data = ws.getDataRange().getValues();
  let staffStart = -1;
  for (let i = 0; i < data.length; i++) {
    if ((data[i][0]||'').toString().trim() === 'STAFF & SIGN-OFF PERSONNEL') { staffStart = i; break; }
  }
  if (staffStart < 0) return [];
  // Map columns by header name so a missing/added Department column cannot break parsing
  let idx = { name:0, pin:1, role:2, department:-1, active:3 };
  for (let h = staffStart + 1; h <= staffStart + 2 && h < data.length; h++) {
    if ((data[h][0]||'').toString().trim().toLowerCase() === 'name') {
      const hdr = data[h].map(c => (c||'').toString().trim().toLowerCase());
      idx = { name: hdr.indexOf('name'), pin: hdr.indexOf('pin'), role: hdr.indexOf('role'),
              department: hdr.indexOf('department'), active: hdr.indexOf('active') };
      if (idx.pin < 0) idx.pin = 1;
      if (idx.role < 0) idx.role = 2;
      break;
    }
  }
  const cell = (row, k) => k >= 0 ? (row[k]||'').toString().trim() : '';
  const staff = [];
  for (let i = staffStart + 3; i < data.length; i++) {
    const name = cell(data[i], idx.name), pin = cell(data[i], idx.pin), role = cell(data[i], idx.role);
    const department = cell(data[i], idx.department);
    const active = cell(data[i], idx.active).toLowerCase();
    if (!name && !pin && !role) break;
    if (name && pin && role && active !== 'no') staff.push({ name, pin, role, department });
  }
  return staff;
}

// ── Finance Personnel roster — separate from workshop sign-off staff ───
// Same layout convention as STAFF & SIGN-OFF PERSONNEL: header row, note
// row, column-header row, then data rows until the first blank row.
function getFinancePersonnel(ss) {
  if (!ss) ss = getSheet();
  const ws = ss.getSheetByName('Config');
  if (!ws) return [];
  const data = ws.getDataRange().getValues();

  let start = -1;
  for (let i = 0; i < data.length; i++) {
    if ((data[i][0]||'').toString().trim() === 'FINANCE PERSONNEL') { start = i; break; }
  }
  if (start < 0) return [];

  const personnel = [];
  for (let i = start + 3; i < data.length; i++) {
    const name   = (data[i][0]||'').toString().trim();
    const pin    = (data[i][1]||'').toString().trim();
    const role   = (data[i][2]||'').toString().trim();
    const active = (data[i][3]||'').toString().trim().toLowerCase();
    if (!name && !pin && !role) break;
    if (name && pin && role && active !== 'no') {
      personnel.push({ name, pin, role });
    }
  }
  return personnel;
}

// ── Finance Permission Matrix — configurable in Config, default-deny ───
// Layout: header row, note row, then "Action | Role1 | Role2 | ..." header,
// then one row per action with Yes/No per role, until the first blank row.
function getFinancePermissionMatrix(ss) {
  if (!ss) ss = getSheet();
  const ws = ss.getSheetByName('Config');
  if (!ws) return { roles: [], matrix: {} };
  const data = ws.getDataRange().getValues();

  let start = -1;
  for (let i = 0; i < data.length; i++) {
    if ((data[i][0]||'').toString().trim() === 'FINANCE PERMISSION MATRIX') { start = i; break; }
  }
  if (start < 0) return { roles: [], matrix: {} };

  const headerRow = data[start + 2] || [];
  const roles = headerRow.slice(1).map(r => (r||'').toString().trim()).filter(Boolean);

  const matrix = {};
  for (let i = start + 3; i < data.length; i++) {
    const action = (data[i][0]||'').toString().trim();
    if (!action) break; // blank row = end of matrix
    matrix[action] = {};
    roles.forEach((role, idx) => {
      const cell = (data[i][idx + 1]||'').toString().trim().toLowerCase();
      matrix[action][role] = (cell === 'yes'); // default-deny: anything else is No
    });
  }
  return { roles, matrix };
}

// Default-deny permission check: unrecognized action or role never grants access
function financeCan(permData, action, role) {
  if (!permData || !permData.matrix || !permData.matrix[action]) return false;
  return permData.matrix[action][role] === true;
}

// Looks up a Finance Personnel by name + PIN. Returns {name, role} or null.
function verifyFinancePerson(ss, name, pin) {
  const personnel = getFinancePersonnel(ss);
  gateCheck_('person', name);
  const person = personnel.find(p => p.name === name && p.pin === pin);
  if (!person) gateFail_('person', name);
  return person ? { name: person.name, role: person.role } : null;
}

function getSafeConfig() {
  const cfg = getConfig();
  // Return config but hide PIN
  const safe = Object.assign({}, cfg);
  delete safe['Dashboard PIN'];
  return safe;
}

function fmtDate(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return val.toString().substring(0, 10);
}

function fmtTime(val) {
  if (!val) return '';
  if (val instanceof Date) return Utilities.formatDate(val, Session.getScriptTimeZone(), 'HH:mm');
  return val.toString().substring(0, 5);
}

function getTodayData(ss) {
  const today = fmtDate(new Date());
  const dsWs  = ss.getSheetByName('Daily Summary');
  if (!dsWs) return null;
  const data  = dsWs.getDataRange().getValues();
  const hdrs  = data[1]; // row0=title, row1=headers
  for (let i = 2; i < data.length; i++) {
    const rowDate = fmtDate(data[i][1]);
    if (rowDate === today) {
      const row = {};
      hdrs.forEach((h,j) => {
        row[h] = data[i][j] instanceof Date ? fmtDate(data[i][j]) : data[i][j];
      });
      return row;
    }
  }
  return null;
}

// Filled from the garage config at the start of every request
// (see loadGarageGlobals_). Stage id → label; stage id → its chargehand role
// (stages without one, e.g. reception/collection, are excluded from custodian
// performance); department name → stage ids (used to charge rework back).
const STAGE_LABELS = {};
const STAGE_CHARGEHAND_ROLE = {};
const REWORK_SECTION_STAGES = {};
let WORK_START_HOUR = 8;
let WORK_END_HOUR   = 17;
let WORK_DAYS       = [1,2,3,4,5,6];

function loadGarageGlobals_() {
  const g = getGarageConfig_(false);
  Object.keys(STAGE_LABELS).forEach(k => delete STAGE_LABELS[k]);
  Object.keys(STAGE_CHARGEHAND_ROLE).forEach(k => delete STAGE_CHARGEHAND_ROLE[k]);
  Object.keys(REWORK_SECTION_STAGES).forEach(k => delete REWORK_SECTION_STAGES[k]);
  g.stages.forEach(st => {
    STAGE_LABELS[st.id] = st.label;
    if (st.chargehand) STAGE_CHARGEHAND_ROLE[st.id] = st.chargehand;
  });
  g.departments.forEach(d => {
    const ids = d.stages.filter(id => STAGE_CHARGEHAND_ROLE[id]);
    if (ids.length) REWORK_SECTION_STAGES[d.name] = ids;
  });
  WORK_START_HOUR = g.settings.workStart;
  WORK_END_HOUR   = g.settings.workEnd;
  WORK_DAYS       = g.settings.workDays;
  return g;
}

// ── Reading only what's needed ─────────────────────────────────────────
// Stage Transitions grows every day, so reading the whole sheet gets slower forever. Rows are appended in
// date order (a re-sent day is deleted and re-appended at the end), so the recent rows are at the bottom:
// read backwards in chunks and stop once a whole chunk is older than the window. Returns the same shape as
// getDataRange().getValues() (header rows first) so existing code that does data.slice(2) is unchanged.
const ST_WINDOW_DAYS_ = 45;
function stRowDay_(r) { const v = r[11] || r[1]; return v instanceof Date ? fmtDate(v) : (v || '').toString().substring(0, 10); }
function readStageRows_(ss, days) {
  const ws = ss.getSheetByName('Stage Transitions');
  if (!ws) return null;
  const last = ws.getLastRow(), cols = ws.getLastColumn();
  if (last <= 2 || !cols) return ws.getDataRange().getValues();
  const cut = new Date(); cut.setDate(cut.getDate() - (days || ST_WINDOW_DAYS_));
  const cutStr = Utilities.formatDate(cut, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const head = ws.getRange(1, 1, 2, cols).getValues();
  let end = last, out = [];
  const CHUNK = 1500;
  while (end > 2) {
    const start = Math.max(3, end - CHUNK + 1);
    const rows = ws.getRange(start, 1, end - start + 1, cols).getValues();
    out = rows.concat(out);
    if (!rows.some(r => stRowDay_(r) >= cutStr)) break;      // this whole chunk is older than the window
    end = start - 1;
  }
  return head.concat(out);
}

// CacheService holds ~100 KB per key, so a big answer is stored in pieces
function bigCachePut_(key, text, ttl) {
  const c = CacheService.getScriptCache(), SZ = 30000, n = Math.ceil(text.length / SZ), all = {};
  if (n > 40) return;                                            // too big to be worth caching
  for (let i = 0; i < n; i++) all[key + ':' + i] = text.substr(i * SZ, SZ);
  all[key + ':n'] = String(n);
  try { c.putAll(all, ttl); } catch (e) {}
}
function bigCacheGet_(key) {
  try {
    const c = CacheService.getScriptCache(), n = parseInt(c.get(key + ':n') || '0', 10);
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push(key + ':' + i);
    const got = c.getAll(keys); let out = '';
    for (let i = 0; i < n; i++) { const part = got[key + ':' + i]; if (part == null) return null; out += part; }
    return out;
  } catch (e) { return null; }
}

function getPipelineData(ss, rows) {
  // All vehicles currently in the workshop (from Stage Transitions)
  const data = rows || readStageRows_(ss);
  if (!data) return [];
  const hdrs = data[0];

  // Get unique vehicles from today + recent days (last 7 days)
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 7);
  const cutoffStr = cutoff.toISOString().split('T')[0];

  const vehicles = {};
  // Skip rows where reg looks like a header or placeholder
  const HEADER_VALUES = ['Reg #', 'REG #', '← Data populated', '', null, undefined];
  data.slice(2)
    .filter(r => {
      const reg = (r[2]||'').toString().trim();
      if (!reg || HEADER_VALUES.includes(reg)) return false;
      if (reg.startsWith('←')) return false;
      const dateVal = (r[1]||'').toString();
      return dateVal >= cutoffStr;
    })
    .forEach(r => {
      const reg = r[2];
      if (!reg) return;
      // Sheet rows are oldest-first and every sync re-writes a whole day, so the vehicle's CURRENT
      // state (stage, hold, custodian…) comes from its newest day. Sign-off rows are skipped for this:
      // they name the stage that was just signed off, not the one the car is in now.
      const rowDay = r[1] instanceof Date ? fmtDate(r[1]) : (r[1]||'').toString().substring(0,10);
      const isSignoffRow = (r[9]||'').toString() === 'Sign-off recorded';
      const known = vehicles[reg];
      if (known && !isSignoffRow && rowDay >= (known._stateDay || '')) {
        known._stateDay = rowDay;
        known.ownerName = r[3]; known.ownerPhone = r[4]; known.jobType = r[5]; known.isRework = r[6]==='Yes';
        known.currentStage = r[7]; if (r[8] && r[8] !== 'Stage Label') known.stageLabel = r[8]; else known.stageLabel = STAGE_LABELS[r[7]] || r[7];
        known.custodian = r[18]; known.estimate = r[19];
        known.onHold = r[15]==='Yes'; known.holdEstimate = r[16]; known.holdSupplier = r[17];
        known._collected = /collected/i.test((r[9]||'').toString());
      }
      if (!vehicles[reg]) {
        vehicles[reg] = {
          reg: r[2], ownerName: r[3], ownerPhone: r[4],
          jobType: r[5], isRework: r[6]==='Yes',
          currentStage: r[7], stageLabel: r[8], _stateDay: isSignoffRow ? '' : rowDay, _collected: /collected/i.test((r[9]||'').toString()),
          custodian: r[18], estimate: r[19],
          onHold: r[15]==='Yes', holdEstimate: r[16], holdSupplier: r[17],
          lastEvent: r[9],
          lastEventTime: r[10] instanceof Date ? Utilities.formatDate(r[10], Session.getScriptTimeZone(), 'HH:mm') : (r[10]||'').toString().substring(0,5),
          lastEventDay: r[11] instanceof Date ? fmtDate(r[11]) : (r[11]||'').toString().substring(0,10),
          signoffs: [], events: []
        };
      }
      // Accumulate events and signoffs
      if (r[9]) vehicles[reg].events.push({ event:r[9], time:r[10], day:r[11] });
      if (r[12]) vehicles[reg].signoffs.push({ role:r[12], name:r[13], time:r[14] });
      const evtTime = r[10] instanceof Date
        ? Utilities.formatDate(r[10], Session.getScriptTimeZone(), 'HH:mm')
        : (r[10]||'').toString().substring(0,5);
      const evtDay = r[11] instanceof Date ? fmtDate(r[11]) : (r[11]||'').toString().substring(0,10);
      if ((evtDay + ' ' + evtTime) >= ((vehicles[reg].lastEventDay||'') + ' ' + (vehicles[reg].lastEventTime||''))) {
        vehicles[reg].lastEvent     = r[9];
        vehicles[reg].lastEventTime = evtTime;
        vehicles[reg].lastEventDay  = evtDay;
      }
    });

  // Timing for the Snapshot report: arrival, when the current stage began, and hold time.
  // Uses every row of the car's current visit (not just the last 7 days), oldest first.
  const tzP = Session.getScriptTimeZone();
  const dOf = x => x instanceof Date ? fmtDate(x) : (x||'').toString().substring(0,10);
  const tOf = x => x instanceof Date ? Utilities.formatDate(x, tzP, 'HH:mm') : (x||'').toString().substring(0,5);
  const evByReg = {};
  data.slice(2).forEach(r => {
    const reg = (r[2]||'').toString().trim();
    if (!reg || !vehicles[reg]) return;
    const ev = (r[9]||'').toString();
    if (!ev || ev === 'Sign-off recorded') return;
    const day = dOf(r[11]) || dOf(r[1]); if (!day) return;
    (evByReg[reg] = evByReg[reg] || []).push({ ts: day + ' ' + (tOf(r[10]) || '00:00'), ev: ev, stage: (r[7]||'').toString() });
  });
  Object.keys(evByReg).forEach(reg => {
    const v = vehicles[reg];
    const seen = {}; let list = evByReg[reg].filter(e => { const k = e.ts + '|' + e.ev; if (seen[k]) return false; seen[k] = true; return true; });
    list.sort((a, b) => a.ts < b.ts ? -1 : a.ts > b.ts ? 1 : 0);
    // a collected event ends the previous visit
    let cut = -1; list.forEach((e, i) => { if (/collected/i.test(e.ev)) cut = i; });
    if (cut >= 0) list = list.slice(cut + 1);
    if (!list.length) return;
    v.arrivedAt = list[0].ts;
    { const w = new Date(); w.setDate(w.getDate() - ST_WINDOW_DAYS_ + 2); v.arrivedClipped = list[0].ts.substring(0, 10) <= Utilities.formatDate(w, tzP, 'yyyy-MM-dd'); }   // history may start before the window
    v.stageSince = list[0].ts;
    let holdStart = '', heldMins = 0;
    const toMs = ts => new Date(ts.replace(' ', 'T') + ':00').getTime();
    list.forEach(e => {
      if (/^Stage complete:/i.test(e.ev) && e.stage === v.currentStage) v.stageSince = e.ts;
      if (/^Placed on hold/i.test(e.ev) && !holdStart) holdStart = e.ts;
      else if (/^On hold resolved/i.test(e.ev) && holdStart) { heldMins += Math.max(0, Math.round((toMs(e.ts) - toMs(holdStart)) / 60000)); holdStart = ''; }
    });
    v.heldMins = heldMins;                       // finished holds, in minutes
    v.holdSince = v.onHold ? (holdStart || '') : '';
  });

  // The pipeline is "in the workshop now": cars already collected by their owner drop out
  return Object.values(vehicles).filter(v => !v._collected).map(v => { delete v._collected; delete v._stateDay; return v; });
}

function getTrendsData(ss) {
  const dsWs = ss.getSheetByName('Daily Summary');
  if (!dsWs) return [];
  const data = dsWs.getDataRange().getValues();
  const hdrs = data[1]; // row0=title, row1=headers

  // Last 30 days
  const cutoff = new Date();
  cutoff.setDate(cutoff.getDate() - 30);
  const cutoffStr = cutoff.toISOString().split('T')[0];

  return data.slice(2)
    .filter(r => {
      const dateVal = fmtDate(r[1]);
      return dateVal && dateVal >= cutoffStr;
    })
    .map(r => {
      const row = {};
      hdrs.forEach((h,j) => {
        row[h] = r[j] instanceof Date ? fmtDate(r[j]) : r[j];
      });
      return row;
    })
    .sort((a,b) => (a['Date']||'') > (b['Date']||'') ? 1 : -1);
}

function getReworkData(ss) {
  const rwWs = ss.getSheetByName('Rework Log');
  if (!rwWs) return [];
  const data = rwWs.getDataRange().getValues();
  const hdrs = data[1]; // row0=title, row1=headers
  return data.slice(2)
    .filter(r => r[0] && !r[0].toString().startsWith('←') && r[2])
    .map(r => {
      const row = {};
      hdrs.forEach((h,j) => row[h] = r[j]);
      return row;
    });
}

function markSurveySent(ss, reg) {
  if (!reg) return { ok:false, error:'No reg provided' };
  const ws = ss.getSheetByName('Follow-ups');
  if (!ws) return { ok:false, error:'No Follow-ups sheet' };
  const data  = ws.getDataRange().getValues();
  const clean = reg.toUpperCase().replace(/\s+/g,'');
  for (let i = 1; i < data.length; i++) {
    const rowReg = (data[i][0]||'').toString().toUpperCase().replace(/\s+/g,'');
    if (rowReg === clean) {
      ws.getRange(i+1, 6).setValue('Yes'); // Column F = Survey Sent
      return { ok:true, reg };
    }
  }
  return { ok:false, error:'Reg not found in Follow-ups' };
}

function cleanFollowUpDuplicates(ss) {
  // Remove duplicate follow-up rows — keep only the first occurrence per reg
  const ws = ss.getSheetByName('Follow-ups');
  if (!ws) return { removed:0 };
  const data = ws.getDataRange().getValues();
  const seen = new Set();
  let removed = 0;
  // Iterate bottom-up to safely delete rows
  for (let i = data.length-1; i >= 1; i--) {
    const reg = (data[i][0]||'').toString().toUpperCase().replace(/\s+/g,'');
    if (!reg || reg === 'REG #') { ws.deleteRow(i+1); removed++; continue; }
    if (seen.has(reg)) { ws.deleteRow(i+1); removed++; }
    else seen.add(reg);
  }
  return { removed };
}

function getFollowUpsData(ss) {
  const fuWs = ss.getSheetByName('Follow-ups');
  if (!fuWs) return [];
  const today = new Date().toISOString().split('T')[0];
  const sentCutoff = new Date(Date.now() - 30 * 864e5).toISOString().split('T')[0];
  const staleCutoff = new Date(Date.now() - 90 * 864e5).toISOString().split('T')[0];
  const data  = fuWs.getDataRange().getValues();
  const hdrs  = data[1]; // row0=title, row1=headers
  return data.slice(2)
    .filter(r => r[0] && !r[0].toString().startsWith('←') && r[0] !== 'Reg #')
    .map(r => {
      const row = {};
      hdrs.forEach((h,j) => {
        // Format date fields as plain strings
        row[h] = r[j] instanceof Date ? fmtDate(r[j]) : r[j];
      });
      // Parse due date safely
      const dueStr  = row['Survey Due Date']  ? row['Survey Due Date'].toString().substring(0,10)  : '';
      const collStr = row['Collection Date']  ? row['Collection Date'].toString().substring(0,10)  : '';
      row['Survey Due Date']  = dueStr;
      row['Collection Date']  = collStr;
      const sent = (row['Survey Sent']||'').toString().toLowerCase() === 'yes';
      row._status = sent ? 'sent' : dueStr === today ? 'due' : dueStr < today ? 'overdue' : 'upcoming';
      return row;
    })
    // Sent surveys drop off the dashboard after 30 days, and unsent ones more than 90 days overdue (they stay in
    // the sheet), so this answer doesn't grow forever.
    .filter(row => row._status === 'sent' ? (row['Collection Date'] || '9999') >= sentCutoff : (row['Survey Due Date'] || '9999') >= staleCutoff);
}

function getVehicleHistory(ss, reg) {
  if (!reg) return null;
  const vhWs = ss.getSheetByName('Vehicle History');
  if (!vhWs) return null;
  const data  = vhWs.getDataRange().getValues();
  const hdrs  = data[1]; // row0=title, row1=headers
  const clean = reg.toUpperCase().replace(/\s+/g,'');
  for (let i = 2; i < data.length; i++) {
    const cellVal = (data[i][0]||'').toString();
    if (cellVal.startsWith('←')) continue;
    if (cellVal.toUpperCase().replace(/\s+/g,'') === clean) {
      const row = {};
      hdrs.forEach((h,j) => row[h] = data[i][j]);
      // Also get all stage transitions for this reg
      const stWs = ss.getSheetByName('Stage Transitions');
      row.transitions = [];
      if (stWs) {
        const stData = stWs.getDataRange().getValues();
        stData.slice(1).filter(r => (r[2]||'').toUpperCase().replace(/\s+/g,'')===clean)
          .forEach(r => row.transitions.push({ date: r[11] ? fmtDate(r[11]) : fmtDate(r[1]), stage:r[7], event:r[9], time: fmtTime(r[10]), signedBy:r[13] }));
      }
      return row;
    }
  }
  return null;
}

// ── Custodian performance ──────────────────────────────────────────────
// Estimate vs Actual per (vehicle, stage), credited to the CUSTODIAN who held
// the car (falls back to the signing chargehand for older rows with no
// custodian). The chargehand who approved the stage is kept as signedBy.
//  • Stage window  = earliest logged event of that stage → chargehand sign-off.
//  • Mid-stage handover: "Custodian: <name>" events split the window; each
//    custodian gets their share of the hours and of the estimate.
//  • On-hold periods (Placed on hold → On hold resolved) are subtracted.
//  • Only working hours count (outside Work Day Start/End and non-working days excluded) — set
//    USE_WORKING_HOURS = false to count raw elapsed time instead.
const USE_WORKING_HOURS = true;
// Work day start/end hours and working days come from Config (see loadGarageGlobals_)

// Hours of [a,b] that fall inside working hours (ms)
function workMs_(a, b) {
  if (b <= a) return 0;
  if (!USE_WORKING_HOURS) return b - a;
  let total = 0;
  const d = new Date(a); d.setHours(0,0,0,0);
  while (d < b) {
    if (WORK_DAYS.indexOf(d.getDay()) >= 0) { // only configured working days
      const ws = new Date(d); ws.setHours(WORK_START_HOUR,0,0,0);
      const we = new Date(d); we.setHours(WORK_END_HOUR,0,0,0);
      const s = Math.max(ws, a), e = Math.min(we, b);
      if (e > s) total += e - s;
    }
    d.setDate(d.getDate() + 1);
  }
  return total;
}

// Active (non-held) working ms inside [s,e], given hold intervals
function activeMs_(s, e, holds) {
  if (e <= s) return 0;
  let segs = [[s, e]];
  holds.forEach(h => {
    const next = [];
    segs.forEach(sg => {
      if (h[1] <= sg[0] || h[0] >= sg[1]) { next.push(sg); return; }
      if (h[0] > sg[0]) next.push([sg[0], h[0]]);
      if (h[1] < sg[1]) next.push([h[1], sg[1]]);
    });
    segs = next;
  });
  return segs.reduce((t, sg) => t + workMs_(sg[0], sg[1]), 0);
}

function getCustodianPerformance(ss) {
  const stWs = ss.getSheetByName('Stage Transitions');
  if (!stWs) return [];
  const data = stWs.getDataRange().getValues();
  const groups = {};

  data.slice(1).forEach(r => {
    const reg = (r[2]||'').toString().trim();
    if (!reg || reg === 'Reg #' || reg.startsWith('←')) return;
    const stageId = (r[7]||'').toString().trim();
    if (!STAGE_CHARGEHAND_ROLE[stageId]) return; // only chargehand-tracked stages

    const day  = r[11] ? fmtDate(r[11]) : fmtDate(r[1]);
    const time = fmtTime(r[10]);
    if (!day || !time) return;
    const dt = new Date(day + 'T' + time + ':00');
    if (isNaN(dt)) return;

    const isRw = (r[6]||'').toString().trim().toLowerCase() === 'yes';
    const key = reg + '|||' + stageId + '|||' + (isRw ? 'R' : 'N');
    if (!groups[key]) groups[key] = { reg, stageId, isRework: isRw, entryDT: dt, estimate: '', custodianCol: '', events: {}, signer: null };
    const g = groups[key];
    if (dt < g.entryDT) g.entryDT = dt;
    if (g.estimate === '' && r[19] !== '' && r[19] != null) g.estimate = r[19];
    const colCust = (r[18]||'').toString().trim();
    if (colCust) g.custodianCol = colCust; // latest custodian recorded for the stage

    const event = (r[9]||'').toString().trim();
    if (event && event !== 'Sign-off recorded') g.events[dt.getTime() + '|' + event] = { dt: dt, event: event };

    const role = (r[12]||'').toString().trim();
    if (role === STAGE_CHARGEHAND_ROLE[stageId]) {
      g.signer = { name: (r[13]||'').toString().trim(), dt: dt, day: day };
    }
  });

  const records = [];
  Object.values(groups).forEach(g => {
    if (!g.signer) return; // stage not yet signed off by its chargehand
    if (g.isRework) return; // redo work on a rework visit is not a fresh job; the rework is charged back to the original custodian (below)
    const start = g.entryDT, end = g.signer.dt;
    if (end < start) return; // bad/out-of-order data

    const evs = Object.values(g.events).sort((a, b) => a.dt - b.dt);

    // Hold intervals within this stage
    const holds = [];
    let holdStart = null;
    evs.forEach(e => {
      if (/^Placed on hold/i.test(e.event) && holdStart === null) holdStart = e.dt;
      else if (/^On hold resolved/i.test(e.event) && holdStart !== null) { holds.push([holdStart, e.dt]); holdStart = null; }
    });
    if (holdStart !== null) holds.push([holdStart, end]);
    const holdHrs = holds.reduce((t, h) => t + workMs_(Math.max(h[0], start), Math.min(h[1], end)), 0) / 3600000;

    // Custodian segments: time before the first assignment goes to the first custodian
    const assigns = evs.filter(e => /^Custodian:/i.test(e.event)).map(e => ({
      dt: e.dt, name: e.event.replace(/^Custodian:\s*/i, '').trim()
    })).filter(a => a.name && !/^\(?cleared\)?$/i.test(a.name));
    let segments;
    const fallbackName = g.custodianCol || g.signer.name || 'Unassigned';
    if (!assigns.length) {
      segments = [{ name: fallbackName, s: start, e: end }];
    } else {
      segments = [];
      assigns.forEach((a, i) => {
        const s = i === 0 ? start : a.dt;
        const e = i + 1 < assigns.length ? assigns[i + 1].dt : end;
        if (e > s) segments.push({ name: a.name, s: s, e: e });
      });
      if (!segments.length) segments = [{ name: fallbackName, s: start, e: end }];
    }

    const segActive = segments.map(sg => activeMs_(sg.s, sg.e, holds) / 3600000);
    const totalActive = segActive.reduce((t, x) => t + x, 0);
    const estimateHrs = parseFloat(g.estimate) || 0;

    segments.forEach((sg, i) => {
      const actual = segActive[i];
      const share = totalActive > 0 ? actual / totalActive : 1 / segments.length;
      const estShare = estimateHrs * share;
      records.push({
        reg: g.reg,
        stage: g.stageId,
        stageLabel: STAGE_LABELS[g.stageId] || g.stageId,
        custodian: sg.name,
        signedBy: g.signer.name,
        date: g.signer.day,
        estimateHrs: Math.round(estShare * 100) / 100,
        actualHrs: Math.round(actual * 100) / 100,
        varianceHrs: Math.round((actual - estShare) * 100) / 100,
        holdHrs: Math.round(holdHrs * share * 100) / 100,
        hasEstimate: estimateHrs > 0,
        shared: segments.length > 1,
        kind: 'job'
      });
    });
  });
  return records.concat(getReworkAttributions_(ss, records));
}

// Charge each rework back to whoever held that vehicle in the responsible
// section on the earlier (non-rework) visit. One rework per complaint.
function getReworkAttributions_(ss, jobRecords) {
  const rw = getReworkData(ss);
  const seen = {};
  const out = [];
  rw.forEach(r => {
    const reg = (r['Reg #']||'').toString().trim();
    const complaint = (r['Complaint']||'').toString().trim();
    const date = r['Date'] ? fmtDate(r['Date']) : '';
    if (!reg) return;
    const key = reg + '|||' + complaint;
    if (seen[key]) return; // sheet repeats the row for each day the rework is open
    seen[key] = true;
    const sections = (r['Responsible Sections']||'').toString().split(',').map(x => x.trim()).filter(Boolean);
    sections.forEach(sec => {
      const stageIds = REWORK_SECTION_STAGES[sec] || [];
      // Latest earlier job on this reg in this section (same-day or before the rework was logged)
      const hits = jobRecords.filter(j => j.reg === reg && stageIds.indexOf(j.stage) >= 0 && (!date || j.date <= date));
      const latestDate = hits.reduce((m, j) => j.date > m ? j.date : m, '');
      const latest = hits.filter(j => j.date === latestDate);
      const names = {};
      latest.forEach(j => { names[j.custodian] = j.stage; });
      const list = Object.keys(names);
      if (!list.length) list.push('Unattributed');
      list.forEach(n => out.push({
        kind: 'rework', reg: reg, custodian: n,
        stage: names[n] || stageIds[0] || '', stageLabel: sec,
        date: date, complaint: complaint
      }));
    });
  });
  return out;
}

// Offline sign-offs whose proof failed the server check (last 7 days).
// Stage Transitions column V = Verification status.
function getUnverifiedSignoffs(ss, rows) {
  const data = rows || readStageRows_(ss);
  if (!data) return [];
  const cutoff = new Date(); cutoff.setDate(cutoff.getDate() - 7); cutoff.setHours(0,0,0,0);
  const seen = {}, out = [];
  data.slice(1).forEach(r => {
    const status = (r[21]||'').toString();
    if (status.indexOf('UNVERIFIED') !== 0) return;
    const day = r[11] ? fmtDate(r[11]) : fmtDate(r[1]);
    const d = new Date(day + 'T00:00:00');
    if (isNaN(d) || d < cutoff) return;
    const key = [r[2], r[7], r[12], r[13], day].join('|');
    if (seen[key]) return; seen[key] = true;
    out.push({ reg: r[2], stage: STAGE_LABELS[r[7]] || r[7], role: r[12], name: r[13],
               day: day, time: fmtTime(r[14]), note: status });
  });
  return out;
}

function getAttendanceData(ss) {
  const ws = ss.getSheetByName('Attendance');
  if (!ws) return [];
  const data = ws.getDataRange().getValues();
  return data.slice(1)
    .filter(r => r[2] && r[2] !== 'Staff Name')
    .map(r => ({
      date: r[1] instanceof Date ? fmtDate(r[1]) : (r[1]||'').toString().substring(0,10),
      name: r[2], role: r[3],
      present: (r[4]||'').toString().trim().toLowerCase() === 'yes'
    }));
}

// Today's staff compliment — present count, total recorded, percentage, and
// the actual names of anyone marked absent. Used by the Dashboard Overview
// KPI, the HR summary, and the daily email report.
function getTodaysCompliment(ss) {
  const today = fmtDate(new Date());
  const rows = getAttendanceData(ss).filter(r => r.date === today);
  const total = rows.length;
  const present = rows.filter(r => r.present).length;
  const absentNames = rows.filter(r => !r.present).map(r => r.name);
  const percent = total ? Math.round(present / total * 100) : 0;
  return { date: today, present, total, percent, absentNames };
}

// ── Run manually in the Apps Script editor to verify the Config layout ──
// Checks View > Logs (or Executions) for output.
function testFinanceConfig() {
  const ss = getSheet();
  const cfg = getConfig();
  Logger.log('Finance PIN set: ' + (cfg['Finance PIN'] ? 'yes' : 'NO — add it to Config'));
  Logger.log('Budget Threshold %: ' + (cfg['Budget Threshold %'] || 'NOT SET'));

  const personnel = getFinancePersonnel(ss);
  Logger.log('Finance Personnel found: ' + personnel.length);
  personnel.forEach(p => Logger.log('  ' + p.name + ' — ' + p.role));
  if (!personnel.length) Logger.log('  ✗ No rows found — check "FINANCE PERSONNEL" header text and row layout');

  const perm = getFinancePermissionMatrix(ss);
  Logger.log('Permission Matrix roles: ' + perm.roles.join(', '));
  Object.keys(perm.matrix).forEach(action => {
    const line = perm.roles.map(r => r + '=' + (perm.matrix[action][r] ? 'Yes' : 'No')).join(', ');
    Logger.log('  ' + action + ' -> ' + line);
  });
  if (!Object.keys(perm.matrix).length) Logger.log('  ✗ No rows found — check "FINANCE PERMISSION MATRIX" header text and row layout');
}

// Joins current vehicle context (from the pipeline) with any estimate set
// in Job Costing and the running total from Cost Entries. Includes vehicles
// with financial activity even if they've since left the 7-day pipeline
// window, so nothing silently disappears from a foreman's or accountant's view.
// Budget status trusts the Blocked flag written by Apps Script 1's
// evaluateBudget() at write-time, rather than recomputing threshold math
// here too — one source of truth for what counts as "over budget".
function getActiveJobsFinance(ss) {
  const pipeline = getPipelineData(ss);
  const pipelineByReg = {};
  pipeline.forEach(v => pipelineByReg[(v.reg||'').toUpperCase().replace(/\s+/g,'')] = v);

  const jobCosting = {};
  const jcWs = ss.getSheetByName('Job Costing');
  if (jcWs) {
    jcWs.getDataRange().getValues().slice(1).forEach(r => {
      const reg = (r[0]||'').toString().trim();
      if (!reg) return;
      jobCosting[reg.toUpperCase().replace(/\s+/g,'')] = {
        estimate: parseFloat(r[1]) || 0, setBy: r[2]||'', setAt: r[3]||'',
        blocked: (r[4]||'').toString().trim().toLowerCase() === 'yes',
        approvedCeiling: parseFloat(r[5]) || 0, approvedBy: r[6]||'', approvedAt: r[7]||'',
        // Original estimate = the first figure ever set (older rows: the figure on file when tracking began)
        original: (r[8] === '' || r[8] == null) ? (parseFloat(r[1]) || 0) : (parseFloat(r[8]) || 0),
        originalAt: fmtStamp_(r[9]) || fmtStamp_(r[3]), revisions: parseInt(r[10]) || 0
      };
    });
  }

  const actuals = {};
  const lastActivity = {};
  const ceWs = ss.getSheetByName('Cost Entries');
  if (ceWs) {
    ceWs.getDataRange().getValues().slice(1).forEach(r => {
      const reg = (r[0]||'').toString().trim();
      if (!reg) return;
      const key = reg.toUpperCase().replace(/\s+/g,'');
      actuals[key] = (actuals[key] || 0) + (parseFloat(r[3]) || 0);
      const entryDate = r[6] instanceof Date ? fmtDate(r[6]) : (r[6]||'').toString().substring(0,10);
      if (entryDate && (!lastActivity[key] || entryDate > lastActivity[key])) lastActivity[key] = entryDate;
    });
  }

  const allRegs = new Set();
  Object.keys(pipelineByReg).forEach(k => allRegs.add(k));
  Object.keys(jobCosting).forEach(k => allRegs.add(k));
  Object.keys(actuals).forEach(k => allRegs.add(k));

  const jobs = [];
  allRegs.forEach(key => {
    if (!key) return;
    const p = pipelineByReg[key] || {};
    const jc = jobCosting[key] || {};
    const estimate = jc.estimate || 0;
    const actual   = Math.round((actuals[key] || 0) * 100) / 100;
    const variance = Math.round((actual - estimate) * 100) / 100;
    let status = 'No Estimate Set';
    if (jc.blocked) status = 'Pending Approval';
    else if (estimate > 0) status = 'Within Budget';
    jobs.push({
      reg: p.reg || key,
      ownerName: p.ownerName || '',
      stageLabel: p.stageLabel || '',
      estimate, actual, variance, status,
      originalEstimate: jc.original || 0, originalSetAt: (jc.originalAt || '').toString().substring(0,10),
      estimateSetAt: fmtStamp_(jc.setAt).substring(0,10), revisions: jc.revisions || 0,
      setBy: jc.setBy || '',
      approvedCeiling: jc.approvedCeiling || 0,
      approvedBy: jc.approvedBy || '',
      approvedAt: jc.approvedAt || '',
      lastActivityDate: lastActivity[key] || (jc.setAt ? jc.setAt.toString().substring(0,10) : '')
    });
  });
  return jobs.sort((a,b) => a.reg.localeCompare(b.reg));
}

// Raw cost entries for the Reports tab's category breakdown (Parts/Labor/
// Sublet/Sundries) — period filtering happens client-side, same pattern as
// Custodian Performance and Attendance.
function getCostEntriesRaw(ss) {
  const ws = ss.getSheetByName('Cost Entries');
  if (!ws) return [];
  return ws.getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => ({
      reg: r[0], category: r[1]||'Other', amount: parseFloat(r[3])||0,
      enteredBy: r[4]||'', date: r[6] instanceof Date ? fmtDate(r[6]) : (r[6]||'').toString().substring(0,10)
    }));
}

function fmtStamp_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  return v.toString();
}

// ── Per-vehicle finance card & search ────────────────────────────────────
// Everything one vehicle has in Finance: the estimate (original + current),
// every cost entry, the invoice, every payment and any rework charge. Dated,
// so the page can show the position "as at" any day. Totals are worked out
// client-side from these rows.
function getVehicleFinance_(ss, regIn) {
  const clean = v => (v||'').toString().toUpperCase().replace(/\s+/g,'');
  const key = clean(regIn);
  if (!key) return null;
  const tz = Session.getScriptTimeZone();
  const dateOf = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : (v||'').toString().substring(0,10);
  const timeOf = v => v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : (v||'').toString().substring(0,5);
  const rowsOf = name => { const ws = ss.getSheetByName(name); return ws && ws.getLastRow() > 1 ? ws.getDataRange().getValues().slice(1) : []; };

  const out = { reg: '', ownerName: '', stage: '', collected: false, estimate: null, costs: [], invoice: null, payments: [], reworkCharged: 0, found: false };
  const g = (typeof getGarageConfig_ === 'function') ? getGarageConfig_(false) : { stages: [] };
  const stageLabel = {}; (g.stages || []).forEach(st => { stageLabel[st.id] = st.label || st.id; });

  rowsOf('Vehicle History').forEach(r => {
    if (clean(r[0]) !== key) return;
    out.reg = (r[0]||'').toString(); out.ownerName = (r[1]||'').toString();
    const st = (r[8]||'').toString(); out.stage = stageLabel[st] || st;
    out.collected = (r[10]||'').toString().trim().toLowerCase() === 'yes'; out.found = true;
  });
  rowsOf('Job Costing').forEach(r => {
    if (clean(r[0]) !== key) return;
    out.reg = out.reg || (r[0]||'').toString(); out.found = true;
    const cur = parseFloat(r[1]) || 0;
    out.estimate = {
      current: cur, setBy: (r[2]||'').toString(), setAt: fmtStamp_(r[3]),
      original: (r[8] === '' || r[8] == null) ? cur : (parseFloat(r[8]) || 0),
      originalAt: fmtStamp_(r[9]) || fmtStamp_(r[3]), revisions: parseInt(r[10]) || 0,
      blocked: (r[4]||'').toString().trim().toLowerCase() === 'yes',
      approvedCeiling: parseFloat(r[5]) || 0, approvedBy: (r[6]||'').toString(), approvedAt: fmtStamp_(r[7])
    };
  });
  rowsOf('Cost Entries').forEach(r => {
    if (clean(r[0]) !== key) return;
    out.reg = out.reg || (r[0]||'').toString(); out.found = true;
    out.costs.push({ date: dateOf(r[6]), time: timeOf(r[7]), category: (r[1]||'Other').toString(), description: (r[2]||'').toString(),
      amount: parseFloat(r[3]) || 0, by: (r[4]||'').toString() });
  });
  rowsOf('Revenue').forEach(r => {
    if (clean(r[0]) !== key) return;
    out.reg = out.reg || (r[0]||'').toString(); out.found = true;
    out.invoice = { amount: parseFloat(r[1]) || 0, ref: (r[2]||'').toString(), by: (r[3]||'').toString(), at: fmtStamp_(r[4]).substring(0,16),
      previous: (r[5] === '' || r[5] == null) ? null : (parseFloat(r[5]) || 0) };
  });
  rowsOf('Payments').forEach(r => {
    if (clean(r[0]) !== key) return;
    out.reg = out.reg || (r[0]||'').toString(); out.found = true;
    out.payments.push({ date: dateOf(r[6]), time: timeOf(r[7]), amount: parseFloat(r[1]) || 0, method: (r[2]||'').toString(),
      reference: (r[3]||'').toString(), by: (r[4]||'').toString() });
  });
  // Rework charged: latest outcome per complaint (same rule as the Billing tab)
  const rw = {};
  getReworkData(ss).forEach(r => {
    if (clean(r['Reg #']) !== key) return;
    const c = (r['Complaint']||'').toString().trim();
    const o = (r['Billing Outcome']||'').toString().trim().toLowerCase();
    if (!rw[c]) rw[c] = 0;
    if (o) rw[c] = o === 'absorbed' ? 0 : (parseFloat(r['Amount Charged']) || 0);
  });
  out.reworkCharged = Math.round(Object.keys(rw).reduce((t, c) => t + rw[c], 0) * 100) / 100;
  out.costs.sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  out.payments.sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  if (!out.reg) out.reg = regIn.toString().trim().toUpperCase();
  return out;
}

// Suggestions for the search box: registrations or owner names containing the text.
function searchFinanceVehicles_(ss, q) {
  const clean = v => (v||'').toString().toUpperCase().replace(/\s+/g,'');
  const needle = clean(q), nameNeedle = (q||'').toString().trim().toLowerCase();
  if (!needle) return [];
  const found = {};
  const add = (reg, owner) => {
    const k = clean(reg); if (!k) return;
    if (!found[k]) found[k] = { reg: reg.toString().trim(), ownerName: '' };
    if (owner && !found[k].ownerName) found[k].ownerName = owner.toString();
  };
  const rowsOf = name => { const ws = ss.getSheetByName(name); return ws && ws.getLastRow() > 1 ? ws.getDataRange().getValues().slice(1) : []; };
  rowsOf('Vehicle History').forEach(r => add(r[0], r[1]));
  ['Job Costing', 'Cost Entries', 'Revenue', 'Payments'].forEach(n => rowsOf(n).forEach(r => add(r[0], '')));
  const res = Object.keys(found).map(k => found[k]).filter(x => clean(x.reg).indexOf(needle) >= 0 ||
    (nameNeedle.length >= 2 && x.ownerName.toLowerCase().indexOf(nameNeedle) >= 0));
  res.sort((a, b) => (clean(a.reg) === needle ? 0 : 1) - (clean(b.reg) === needle ? 0 : 1) || a.reg.localeCompare(b.reg));
  return res.slice(0, 15);
}

// Everything the Billing & Revenue tab needs; period filtering and the
// profit maths happen client-side, same pattern as Reports.
function getBillingData(ss) {
  const clean = v => (v||'').toString().toUpperCase().replace(/\s+/g,'');
  const dateOf = v => v instanceof Date ? fmtDate(v) : (v||'').toString().substring(0,10);
  const round2 = n => Math.round(n * 100) / 100;

  // Owner names from Stage Transitions (covers cars already collected)
  const owners = {};
  const stWs = ss.getSheetByName('Stage Transitions');
  if (stWs) stWs.getDataRange().getValues().slice(1).forEach(r => {
    const reg = (r[2]||'').toString().trim();
    if (reg && r[3] && !reg.startsWith('←')) owners[clean(reg)] = r[3];
  });

  const invoices = {};
  const rvWs = ss.getSheetByName('Revenue');
  if (rvWs) rvWs.getDataRange().getValues().slice(1).forEach(r => {
    const reg = (r[0]||'').toString().trim();
    if (!reg) return;
    invoices[clean(reg)] = { reg, amount: parseFloat(r[1]) || 0, ref: r[2]||'', by: r[3]||'',
      at: dateOf(r[4]), previous: r[5] === '' || r[5] == null ? null : (parseFloat(r[5]) || 0) };
  });

  const payments = [];
  const pyWs = ss.getSheetByName('Payments');
  if (pyWs) pyWs.getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0]) return;
    payments.push({ reg: r[0], amount: parseFloat(r[1]) || 0, method: r[2]||'', reference: r[3]||'',
      receivedBy: r[4]||'', date: dateOf(r[6]) });
  });

  const costs = [];
  const ceWs = ss.getSheetByName('Cost Entries');
  if (ceWs) ceWs.getDataRange().getValues().slice(1).forEach(r => {
    if (!r[0]) return;
    costs.push({ reg: r[0], amount: parseFloat(r[3]) || 0, date: dateOf(r[6]) });
  });

  // Rework: one entry per complaint; billing outcome/amount = latest recorded
  const rwMap = {};
  getReworkData(ss).forEach(r => {
    const reg = (r['Reg #']||'').toString().trim();
    if (!reg) return;
    const complaint = (r['Complaint']||'').toString().trim();
    const key = clean(reg) + '|' + complaint;
    const date = dateOf(r['Date']);
    const outcome = (r['Billing Outcome']||'').toString().trim().toLowerCase();
    const amt = parseFloat(r['Amount Charged']) || 0;
    if (!rwMap[key]) rwMap[key] = { reg, complaint, sections: r['Responsible Sections']||'', date, outcome: '', charged: 0 };
    const e = rwMap[key];
    if (date && (!e.date || date < e.date)) e.date = date;
    if (outcome) { e.outcome = outcome; e.charged = outcome === 'absorbed' ? 0 : amt; }
  });
  const rework = Object.values(rwMap).map(e => {
    const reworkCost = round2(costs.filter(c => clean(c.reg) === clean(e.reg) && c.date >= (e.date || '')).reduce((t, c) => t + c.amount, 0));
    return Object.assign(e, { ownerName: owners[clean(e.reg)] || '', reworkCost, impact: round2(e.charged - reworkCost) });
  });

  // Per-job rollup
  const regs = {};
  Object.keys(invoices).forEach(k => regs[k] = invoices[k].reg);
  costs.forEach(c => { regs[clean(c.reg)] = regs[clean(c.reg)] || c.reg; });
  payments.forEach(c => { regs[clean(c.reg)] = regs[clean(c.reg)] || c.reg; });
  rework.forEach(c => { regs[clean(c.reg)] = regs[clean(c.reg)] || c.reg; });
  const jobs = Object.keys(regs).map(k => {
    const inv = invoices[k];
    const paid = round2(payments.filter(p => clean(p.reg) === k).reduce((t, p) => t + p.amount, 0));
    const cost = round2(costs.filter(c => clean(c.reg) === k).reduce((t, c) => t + c.amount, 0));
    const reworkCharged = round2(rework.filter(r => clean(r.reg) === k).reduce((t, r) => t + r.charged, 0));
    return {
      reg: regs[k], ownerName: owners[k] || '',
      invoiceAmount: inv ? inv.amount : 0, hasInvoice: !!inv, invoiceRef: inv ? inv.ref : '',
      invoicedAt: inv ? inv.at : '', invoicedBy: inv ? inv.by : '', previousAmount: inv ? inv.previous : null,
      paid, cost, reworkCharged
    };
  }).sort((a, b) => a.reg.localeCompare(b.reg));

  return { jobs, payments, costs, rework };
}

function getAllData(ss, fresh) {
  // The same answer is reused for 60 s (managers opening the dashboard together, 5-minute auto-refresh);
  // the Refresh button passes fresh=1 to skip it. PIN was already checked before we get here.
  const KEY = 'ttw_all_v1';
  if (!fresh) {
    const hit = bigCacheGet_(KEY);
    if (hit) { try { const d = JSON.parse(hit); d.cached = true; return d; } catch (e) {} }
  }
  const rows = readStageRows_(ss);               // one read of the recent Stage Transitions, shared below
  const out = {
    today:    getTodayData(ss),
    pipeline: getPipelineData(ss, rows),
    trends:   getTrendsData(ss),
    rework:   getReworkData(ss),
    followups:getFollowUpsData(ss),
    compliment: getTodaysCompliment(ss),
    unverified: getUnverifiedSignoffs(ss, rows),
    config:   getSafeConfig(),
    timestamp: new Date().toISOString()
  };
  try { bigCachePut_(KEY, JSON.stringify(out), 60); } catch (e) {}
  return out;
}

function getOpenCars_(days, meta) {
  meta = meta || {};
  const ss = getSheet();
  const tz = Session.getScriptTimeZone();
  const normReg = v => (v || '').toString().toUpperCase().replace(/\s+/g, '');
  const dstr = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : (v || '').toString().substring(0, 10);
  const tstr = v => v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : (v || '').toString().substring(0, 5);
  const table = (name, firstHeader) => {
    const ws = ss.getSheetByName(name);
    if (!ws || ws.getLastRow() < 2) return null;
    const vals = ws.getDataRange().getValues();
    let h = 0;
    while (h < Math.min(3, vals.length) && (vals[h][0] || '').toString().trim() !== firstHeader) h++;
    if (h >= Math.min(3, vals.length)) return null;
    const idx = {}; vals[h].forEach((c, i) => { idx[(c || '').toString().trim().toLowerCase()] = i; });
    return { rows: vals.slice(h + 1), idx };
  };

  const vh = table('Vehicle History', 'Reg #') || { rows: [], idx: {} };
  const g = getGarageConfig_(false);
  const cutoff = Utilities.formatDate(new Date(Date.now() - days * 24 * 3600 * 1000), tz, 'yyyy-MM-dd');
  const jobById = {}; (g.jobTypes || []).forEach(j => { jobById[j.id] = j; });
  const knownStage = {}; (g.stages || []).forEach(st => { knownStage[st.id] = true; });

  // 1. candidates from Vehicle History
  const cand = {};
  const histLast = {};   // reg -> latest Last Seen (any row), so the Incoming step can tell if history already knows a visit
  vh.rows.forEach(r => {
    const reg = normReg(r[vh.idx['reg #']]);
    if (!reg) return;
    const ls = dstr(r[vh.idx['last seen']]);
    if (ls) { if (!histLast[reg] || ls > histLast[reg]) histLast[reg] = ls; if (!meta.lastSync || ls > meta.lastSync) meta.lastSync = ls; }
    if ((r[vh.idx['collected']] || '').toString().trim().toLowerCase() === 'yes') return;
    const last = dstr(r[vh.idx['last seen']]);
    if (!last || last < cutoff) return;
    const jt = (r[vh.idx['last job type']] || '').toString();
    const stage = (r[vh.idx['last stage reached']] || '').toString();
    if (!stage || !knownStage[stage]) return;
    const job = jobById[jt];
    if (job && job.stages && job.stages.length && job.stages[job.stages.length - 1] === stage) return; // journey finished
    cand[reg] = { reg: (r[vh.idx['reg #']] || '').toString(), ownerName: (r[vh.idx['owner name']] || '').toString(),
      ownerPhone: (r[vh.idx['owner phone']] || '').toString(), ownerEmail: (r[vh.idx['owner email']] || '').toString(), jobType: jt, currentStageId: stage,
      job: (r[vh.idx['last job description']] || '').toString(), lastSeen: last,
      stages: (job && job.stages && !job.rework && !job.custom) ? job.stages.slice() : null, fixedStages: (job && job.stages) ? job.stages.slice() : [],
      isRework: !!(job && job.rework), approx: false,
      statusLog: [], signoffs: {}, stageCustodians: {}, stageEstimates: {}, _seen: [] };
  });
  const regs = Object.keys(cand);
  meta.fromHistory = regs.length;

  // 2. events, sign-offs, custodian/estimate per stage from Stage Transitions
  const stt = table('Stage Transitions', 'Day ID');
  if (stt) {
    const I = stt.idx;
    stt.rows.forEach(r => {
      const c = cand[normReg(r[I['reg #']])]; if (!c) return;
      const stage = (r[I['stage']] || '').toString();
      const ev = (r[I['event']] || '').toString();
      const day = dstr(r[I['day of event']]) || dstr(r[I['date']]);
      const time = tstr(r[I['timestamp']]);
      if (ev === 'Sign-off recorded') {
        const role = (r[I['signed by (role)']] || '').toString();
        if (role && stage) {
          (c.signoffs[stage] = c.signoffs[stage] || {})[role] = {
            name: (r[I['signed by (name)']] || '').toString(), time: tstr(r[I['sign-off time']]) || time, day: day,
            mode: (r[I['verification']] || '').toString().indexOf('Verified online') === 0 ? 'online' : 'restored' };
        }
      } else if (ev) {
        c.statusLog.push({ time: time, day: day, event: ev, stage: stage });
        if (stage && c._seen.indexOf(stage) < 0) c._seen.push(stage);
      }
      const cu = (r[I['custodian']] || '').toString(), es = (r[I['estimate (hrs)']] || '').toString();
      if (stage && cu) c.stageCustodians[stage] = cu;
      if (stage && es) c.stageEstimates[stage] = es;
    });
  }

  // 3. rework details from the Rework Log (latest uncollected row per reg)
  const rw = table('Rework Log', 'Day ID');
  if (rw) {
    rw.rows.forEach(r => {
      const c = cand[normReg(r[rw.idx['reg #']])]; if (!c) return;
      if ((r[rw.idx['collected']] || '').toString().trim().toLowerCase() === 'yes') return;
      c.isRework = true;
      c.reworkComplaint = (r[rw.idx['complaint']] || '').toString();
      c.reworkSections = (r[rw.idx['responsible sections']] || '').toString().split(',').map(x => x.trim()).filter(Boolean);
    });
  }

  // 4. finish each car
  const out = [];
  regs.forEach(reg => {
    const c = cand[reg];
    let stages = c.stages;
    if (!stages) {
      // Rework / custom / unknown job type: the stage list was chosen per car and is not stored.
      // Rebuild it from the fixed stages, the stages it went through and where it is now, in workshop order.
      const order = {}; (g.stages || []).forEach((st, i) => { order[st.id] = i; });
      const set = {}; c.fixedStages.concat(c._seen, [c.currentStageId]).forEach(id => { if (knownStage[id]) set[id] = true; });
      stages = Object.keys(set).sort((a, b) => order[a] - order[b]);
      c.approx = !c.isRework || !jobById[c.jobType];
    }
    if (stages.indexOf(c.currentStageId) < 0) return;
    c.stages = stages;
    c.custodian = c.stageCustodians[c.currentStageId] || '';
    c.estimate  = c.stageEstimates[c.currentStageId] || '';
    c.statusLog = c.statusLog.slice(-200);
    delete c._seen; delete c.fixedStages;
    out.push(c);
  });

  // 5. Cars accepted by the workshop from reception that the daily sync has not reported yet.
  //    The Incoming sheet knows them (job type, stages, reception sign-offs); history does not.
  let fromIncoming = 0;
  const inc = ss.getSheetByName('Incoming');
  if (inc && inc.getLastRow() > 1) {
    const rows = inc.getRange(2, 1, inc.getLastRow() - 1, 11).getValues();
    const ownerOf = {}; (g.stages || []).forEach(st => { ownerOf[st.id] = st.owner || (st.id === 'reception' ? 'reception' : 'workshop'); });
    const latest = {};   // newest accepted row per reg
    rows.forEach(r => {
      if ((r[7] || '').toString() !== 'Accepted') return;
      const reg = normReg(r[2]); if (!reg) return;
      const t = Date.parse(r[8] instanceof Date ? r[8].toISOString() : r[8]) || 0;
      if (!t || t < Date.now() - days * 24 * 3600 * 1000) return;
      if (!latest[reg] || t > latest[reg].t) latest[reg] = { t: t, r: r };
    });
    Object.keys(latest).forEach(reg => {
      const accDay = Utilities.formatDate(new Date(latest[reg].t), tz, 'yyyy-MM-dd');
      if (histLast[reg] && histLast[reg] >= accDay) return;         // the daily sync already reported this visit
      let x = null; try { x = JSON.parse(latest[reg].r[10]); } catch (e) {}
      if (!x || !(x.stages || []).length || x.stages.some(id => !knownStage[id])) return;
      let first = x.stages.find(id => ownerOf[id] !== 'reception'); if (!first) first = x.stages[x.stages.length - 1];
      const incomingId = (latest[reg].r[0] || '').toString();
      const car = { reg: x.reg || latest[reg].r[2], ownerName: x.ownerName || '', ownerPhone: x.ownerPhone || '', jobType: x.jobType || '',
        currentStageId: first, job: x.job || '', lastSeen: accDay, stages: x.stages.slice(), isRework: !!x.isRework,
        reworkComplaint: x.reworkComplaint || '', reworkSections: x.reworkSections || [], approx: false,
        statusLog: (x.statusLog || []).concat([{ time: Utilities.formatDate(new Date(latest[reg].t), tz, 'HH:mm'), day: accDay, event: 'Accepted by workshop from reception', stage: first }]),
        signoffs: x.signoffs || {}, stageCustodians: {}, stageEstimates: x.stageEstimates || {}, custodian: '', estimate: x.estimate || '',
        incomingId: incomingId, handoff: { stage: first, incomingId: incomingId }, fromIncoming: true };
      const at = out.findIndex(o => normReg(o.reg) === reg);
      if (at >= 0) out.splice(at, 1);                                  // an older, unfinished visit of the same car: the new visit wins
      out.push(car); fromIncoming++;
    });
  }
  meta.fromIncoming = fromIncoming;
  meta.total = out.length;
  return out;
}

// ═══════════════════════════════════════════════════════════════════════
// BACKLOG EXPORT — the five data tabs in the same column layout as the
// "Vehicle Backlog Template" (dates as yyyy-mm-dd text), so an export can be
// kept as a backup and loaded again through the Backlog Import page.
// ═══════════════════════════════════════════════════════════════════════
function getBacklogExport_(ss) {
  const tz = Session.getScriptTimeZone();
  const pad = n => (n < 10 ? '0' : '') + n;
  const cell = (v, kind) => {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) {
      if (kind === 'time')  return Utilities.formatDate(v, tz, 'HH:mm');
      if (kind === 'stamp') return Utilities.formatDate(v, tz, 'yyyy-MM-dd HH:mm');
      return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
    }
    return v.toString();
  };
  const grab = (name, width, kinds) => {
    const ws = ss.getSheetByName(name);
    if (!ws || ws.getLastRow() < 2) return [];
    let vals = ws.getDataRange().getValues();
    let h = 0;
    // header row: first row whose first cell is "Reg #" (title rows are skipped)
    while (h < Math.min(3, vals.length) && (vals[h][0] || '').toString().trim() !== 'Reg #') h++;
    if (h >= Math.min(3, vals.length)) h = 0;
    return vals.slice(h + 1).filter(r => (r[0] || '').toString().trim()).map(r => {
      const o = [];
      for (let i = 0; i < width; i++) o.push(cell(r[i], kinds[i]));
      return o;
    });
  };
  return {
    vehicles:  grab('Vehicle History', 15, { 11: 'stamp' }).map(r => r.slice(0, 12).concat([r[14]])),
    estimates: grab('Job Costing', 4, { 3: 'stamp' }),
    costs:     grab('Cost Entries', 8, { 6: 'date', 7: 'time' }),
    invoices:  grab('Revenue', 5, { 4: 'stamp' }),
    payments:  grab('Payments', 8, { 6: 'date', 7: 'time' })
  };
}
