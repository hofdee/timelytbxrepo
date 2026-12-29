// ═══════════════════════════════════════════════════════════════════════
// TIMELY TOOLBOX WORKSHOP — FORM SUBMISSION SCRIPT (Apps Script 1)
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

// ── Config reader ────────────────────────────────────────────────────
function getConfig() {
  const ss  = getSheet();
  let ws    = ss.getSheetByName('Config');
  if (!ws)  ws = createConfigSheet(ss);
  const data = ws.getDataRange().getValues();
  const cfg  = {};

  const VALID_KEYS = [
    'Workshop Name','Dashboard PIN','Management Emails','Ops Team Emails',
    'Internal Ops WhatsApp','Daily Report Time','Survey Reminder Days',
    'Foreman Names','Form Access Token','Finance PIN','Budget Threshold %',
    'Senior Management WhatsApp','HR PIN','Ops WhatsApp Group Link',
    'Currency Symbol','Country Dialing Code','Work Day Start','Work Day End',
    'Working Days','Senior Chargehand Role',
    'Backup Emails','Backup Keep Days','Backup Hour',
    'Environment','Test Email','Customer Emails','Reply-To Email','Allow PIN In URL','Enforce Form Token'
  ];

  // Setting names are matched ignoring capitals and stray spaces ("Test email " still counts as "Test Email")
  const canon = {}; VALID_KEYS.forEach(k => { canon[k.toLowerCase().replace(/\s+/g, ' ')] = k; });
  data.forEach(row => {
    const raw = (row[0]||'').toString().replace(/[\u00A0\u200B]/g, ' ').trim().replace(/\s+/g, ' ').toLowerCase();
    const key = canon[raw];
    const val = (row[1]||'').toString().trim();
    if (key && val) cfg[key] = val;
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

// ═══════════════════════════════════════════════════════════════════════
// ONE-TIME MIGRATION — split "Stripping & Fitting" into Stripping and Fitting
// Run migrateStripFit() ONCE from the Apps Script editor (take a copy of the
// sheet first). Safe to run again: it only adds what is missing.
//   • adds the Active column to Stages (blank = active)
//   • adds the Stripping and Fitting stages and retires the old combined one
//     (it stays in the sheet, inactive, so cars already in progress can finish)
//   • updates the job types that used it; rework and custom jobs keep only
//     their fixed stages (the app adds the chosen sections between them)
// It does NOT touch the Config staff list — see the reminder it prints.
// ═══════════════════════════════════════════════════════════════════════
function migrateStripFit() {
  setupGarageConfig();                       // creates anything missing, adds Owned By / Active columns
  const ss = getSheet();
  const out = [];
  const find = (ws, firstHeader) => {
    const v = ws.getDataRange().getValues();
    for (let i = 0; i < Math.min(v.length, 6); i++) {
      if ((v[i][0]||'').toString().trim().toLowerCase() === firstHeader.toLowerCase()) {
        const idx = {}; v[i].forEach((x, j) => { const k = (x||'').toString().trim().toLowerCase(); if (k) idx[k] = j; });
        return { h: i, idx, vals: v };
      }
    }
    return null;
  };

  // ── Stages ──
  const ws = ss.getSheetByName('Stages');
  let t = find(ws, 'Stage ID');
  if (!t) throw new Error('Stages sheet has no "Stage ID" header');
  const rowOf = id => { const f = find(ws, 'Stage ID'); for (let i = f.h + 1; i < f.vals.length; i++) if ((f.vals[i][0]||'').toString().trim() === id) return i + 1; return 0; };
  const def = id => DEFAULT_STAGES_.find(r => r[0] === id);
  const addStage = (id, afterIds) => {
    if (rowOf(id)) return;
    let after = 0;
    for (const a of afterIds) { after = rowOf(a); if (after) break; }
    if (!after) after = ws.getLastRow();
    ws.insertRowAfter(after);
    const f = find(ws, 'Stage ID');
    const row = new Array(Math.max(ws.getLastColumn(), STAGE_HEADERS_.length)).fill('');
    STAGE_HEADERS_.forEach((hn, i) => { const c = f.idx[hn.toLowerCase()]; if (c !== undefined) row[c] = def(id)[i] == null ? '' : def(id)[i]; });
    ws.getRange(after + 1, 1, 1, row.length).setValues([row]).setWrap(true).setVerticalAlignment('top');
    out.push('Added stage: ' + id);
  };
  addStage('strip', ['handover', 'sf']);
  addStage('fit',   ['polish', 'paint', 'pb', 'strip']);

  t = find(ws, 'Stage ID');
  const col = n => t.idx[n];
  const sfRow = rowOf('sf');
  if (sfRow && col('active') !== undefined) {
    ws.getRange(sfRow, col('active') + 1).setValue('No');
    out.push('Old "Stripping & Fitting" stage kept but set inactive');
  }
  // friendlier names for the first two stages, only if still the original wording
  [['reception', 'Reception', "Receiving the Customer's Vehicle"], ['handover', 'Workshop Handover', 'Handover to the Workshop']].forEach(([id, oldN, newN]) => {
    const r = rowOf(id); if (!r) return;
    const c = ws.getRange(r, col('stage name') + 1);
    if ((c.getValue()||'').toString().trim() === oldN) { c.setValue(newN); out.push('Renamed ' + id + ' → ' + newN); }
  });

  // ── Job Types ──
  const jws = ss.getSheetByName('Job Types');
  const jt = find(jws, 'Job Type ID');
  if (jt) {
    const cId = jt.idx['job type id'], cName = jt.idx['job type name'], cSt = jt.idx['stages'], cKind = jt.idx['kind'];
    const after = ['detailing','mechanics','road_test','wash_repair','wash_drivin','collection'];
    const renames = { 'Full Panel Beat & Respray': 'Panel Beating & Spray Painting', 'Respray Only (no Panel Beat)': 'Respray without Panel Beating', 'Accident Damage (Full)': 'Accident Damaged' };
    for (let i = jt.h + 1; i < jt.vals.length; i++) {
      const r = jt.vals[i], rowNo = i + 1;
      if (!(r[cId]||'').toString().trim()) continue;
      const kind = (cKind !== undefined ? (r[cKind]||'') : '').toString().toLowerCase();
      let list = splitList_(r[cSt]);
      const nm = (r[cName]||'').toString().trim();
      if (renames[nm]) { jws.getRange(rowNo, cName + 1).setValue(renames[nm]); out.push('Renamed job type → ' + renames[nm]); }
      if (kind === 'rework') {
        if (list.indexOf('sf') >= 0 || list.length > 5) {
          jws.getRange(rowNo, cSt + 1).setValue('reception, handover, wash_repair, collection');
          out.push('Rework now lists only its fixed stages');
        }
        continue;
      }
      if (kind === 'custom') {
        if (!list.length) { jws.getRange(rowNo, cSt + 1).setValue('wash_repair, collection'); out.push('Custom now always ends with Car Wash'); }
        continue;
      }
      if (list.indexOf('sf') < 0) continue;
      list = list.map(x => x === 'sf' ? 'strip' : x);
      if (list.indexOf('fit') < 0) {
        let at = list.indexOf('polish');
        if (at >= 0) at += 1;
        else {
          at = list.length;
          for (let k = list.indexOf('strip') + 1; k < list.length; k++) { if (after.indexOf(list[k]) >= 0) { at = k; break; } }
        }
        list.splice(at, 0, 'fit');
      }
      jws.getRange(rowNo, cSt + 1).setValue(list.join(', '));
      out.push('Updated job type ' + r[cId] + ': ' + list.join(' → '));
    }
  }

  CacheService.getScriptCache().remove(GARAGE_CACHE_KEY_);
  out.push('');
  out.push('STILL TO DO BY HAND (Config sheet, staff list):');
  out.push('  • Add a staff member with role "Chargehand – Stripping", department "Stripping"');
  out.push('  • Add a staff member with role "Chargehand – Fitting",  department "Fitting"');
  out.push('  • Set the Department of each technician/custodian to Stripping or Fitting (no longer "Stripping & Fitting")');
  const msg = out.join('\n');
  Logger.log(msg);
  return msg;
}

function createConfigSheet(ss) {
  const ws = ss.insertSheet('Config');
  ws.getRange('A1:B1').setValues([['Setting','Value']]);
  ws.getRange('A1:B1').setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
  const defaults = [
    ['Workshop Name',       'Timely Toolbox Workshop'],
    ['Dashboard PIN',       '1234'],
    ['Management Emails',   'manager@workshop.co.zw'],
    ['Ops Team Emails',     'ops@workshop.co.zw'],
    ['Internal Ops WhatsApp','0771234567'],
    ['Daily Report Time',   '7'],
    ['Survey Reminder Days','7'],
    ['Foreman Names',       'Workshop Foreman'],
    ['Finance PIN',         '5678'],
    ['Budget Threshold %',  '10'],
    ['Senior Management WhatsApp', '0771234567'],
    ['HR PIN',              '9012'],
    ['Ops WhatsApp Group Link', ''],
    ['Backup Emails',       ''],
    ['Backup Keep Days',    '90'],
    ['Backup Hour',         '23'],
  ].concat(DEFAULT_GARAGE_SETTINGS_);
  ws.getRange(2, 1, defaults.length, 2).setValues(defaults);
  ws.setColumnWidth(1, 200);
  ws.setColumnWidth(2, 300);
  ws.setFrozenRows(1);
  return ws;
}

// ═══════════════════════════════════════════════════════════════════════
// FINANCE — Personnel roster + permission matrix
// Mirrors the identical functions in Apps Script 2. These two scripts are
// separate deployments with no shared code, so this is kept in sync
// manually — same convention already used for getConfig() above.
// ═══════════════════════════════════════════════════════════════════════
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
    if (!action) break;
    matrix[action] = {};
    roles.forEach((role, idx) => {
      const cell = (data[i][idx + 1]||'').toString().trim().toLowerCase();
      matrix[action][role] = (cell === 'yes');
    });
  }
  return { roles, matrix };
}

function financeCan(permData, action, role) {
  if (!permData || !permData.matrix || !permData.matrix[action]) return false;
  return permData.matrix[action][role] === true;
}

function verifyFinancePerson(ss, name, pin) {
  const personnel = getFinancePersonnel(ss);
  gateCheck_('person', name);
  const person = personnel.find(p => p.name === name && p.pin === pin);
  if (!person) gateFail_('person', name);
  return person ? { name: person.name, role: person.role } : null;
}

// ═══════════════════════════════════════════════════════════════════════
// FINANCE — Job Costing (estimate summary) & Cost Entries (append-only log)
// ═══════════════════════════════════════════════════════════════════════
function getOrCreateJobCostingSheet(ss) {
  let ws = ss.getSheetByName('Job Costing');
  if (!ws) {
    ws = ss.insertSheet('Job Costing');
    const hdrs = ['Reg #','Estimate Vehicle Cost','Set By','Set At','Blocked','Approved Ceiling','Approved By','Approved At','Original Estimate','Original Set At','Revisions'];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  } else if (ws.getLastColumn() < 11 || (ws.getRange(1, 9).getValue() || '') === '') {
    // Older sheet: add the columns that keep the ORIGINAL estimate (for estimation-efficiency reporting)
    ws.getRange(1, 9, 1, 3).setValues([['Original Estimate','Original Set At','Revisions']]);
    formatHeaderRow(ws, 1, 11);
  }
  return ws;
}

function getOrCreateCostEntriesSheet(ss) {
  let ws = ss.getSheetByName('Cost Entries');
  if (!ws) {
    ws = ss.insertSheet('Cost Entries');
    const hdrs = ['Reg #','Category','Description','Amount','Entered By','Role','Date','Time'];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  }
  return ws;
}

function getOrCreateRevenueSheet(ss) {
  let ws = ss.getSheetByName('Revenue');
  if (!ws) {
    ws = ss.insertSheet('Revenue');
    const hdrs = ['Reg #','Invoice Amount','Invoice Ref','Set By','Set At','Previous Amount'];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  }
  return ws;
}

function getOrCreatePaymentsSheet(ss) {
  let ws = ss.getSheetByName('Payments');
  if (!ws) {
    ws = ss.insertSheet('Payments');
    const hdrs = ['Reg #','Amount','Method','Reference','Received By','Role','Date','Time'];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  }
  return ws;
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Finds a Job Costing row by reg. Returns {rowIdx, estimate, blocked, approvedCeiling} or null.
function getJobCostingRow(ss, reg) {
  const ws = getOrCreateJobCostingSheet(ss);
  const data = ws.getDataRange().getValues();
  const cleanReg = reg.replace(/\s+/g,'');
  for (let i = 1; i < data.length; i++) {
    if ((data[i][0]||'').toString().toUpperCase().replace(/\s+/g,'') === cleanReg) {
      return {
        ws, rowIdx: i+1,
        estimate: parseFloat(data[i][1]) || 0,
        blocked: (data[i][4]||'').toString().trim().toLowerCase() === 'yes',
        approvedCeiling: parseFloat(data[i][5]) || 0
      };
    }
  }
  return null;
}

function sumCostEntries(ss, reg) {
  const ws = ss.getSheetByName('Cost Entries');
  if (!ws) return 0;
  const cleanReg = reg.replace(/\s+/g,'');
  let total = 0;
  ws.getDataRange().getValues().slice(1).forEach(r => {
    if ((r[0]||'').toString().toUpperCase().replace(/\s+/g,'') === cleanReg) total += (parseFloat(r[3]) || 0);
  });
  return Math.round(total * 100) / 100;
}

// Recomputes actual cost vs the current reference point (approved ceiling if
// one exists, otherwise the estimate) and updates the Blocked flag if the
// job newly crosses the threshold. Returns whether this call caused a NEW
// flag event (i.e. transitioned from not-blocked to blocked) so the caller
// can decide whether to surface a fresh alert.
function evaluateBudget(ss, reg) {
  const row = getJobCostingRow(ss, reg);
  if (!row) return { flagged:false, actual: sumCostEntries(ss, reg), estimate:0, reference:0 };

  const actual = sumCostEntries(ss, reg);
  const reference = row.approvedCeiling > 0 ? row.approvedCeiling : row.estimate;
  const cfg = getConfig();
  const thresholdPct = parseFloat(cfg['Budget Threshold %']) || 10;

  const wasBlocked = row.blocked;
  const overThreshold = reference > 0 && actual > reference * (1 + thresholdPct / 100);
  const nowBlocked = overThreshold; // no reference (no estimate yet) never blocks

  if (nowBlocked !== wasBlocked) {
    row.ws.getRange(row.rowIdx, 5).setValue(nowBlocked ? 'Yes' : 'No');
  }

  return {
    flagged: nowBlocked && !wasBlocked, // true only on the transition into blocked
    actual, estimate: row.estimate, reference, thresholdPct
  };
}

function handleSetEstimate(ss, params) {
  const reg      = (params.reg||'').toString().trim().toUpperCase();
  const estimate = parseFloat(params.estimate);
  const name = params.name||'', pin = params.pin||'';
  if (!reg || isNaN(estimate)) return jsonOut({ ok:false, error:'Missing reg or estimate' });

  const person = verifyFinancePerson(ss, name, pin);
  if (!person) return jsonOut({ ok:false, error:'Invalid finance PIN' });
  const perm = getFinancePermissionMatrix(ss);
  if (!financeCan(perm, 'Set Estimate Vehicle Cost', person.role)) {
    return jsonOut({ ok:false, error:'Not authorized to set estimates' });
  }

  const ws = getOrCreateJobCostingSheet(ss);
  const data = ws.getDataRange().getValues();
  let rowIdx = -1;
  const cleanReg = reg.replace(/\s+/g,'');
  for (let i = 1; i < data.length; i++) {
    if ((data[i][0]||'').toString().toUpperCase().replace(/\s+/g,'') === cleanReg) { rowIdx = i+1; break; }
  }
  const now = new Date();
  const stamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  if (rowIdx > 0) {
    // Keep the first figure ever set as the "original" (rows from before this existed: the figure on file now)
    const ex = ws.getRange(rowIdx, 1, 1, 11).getValues()[0];
    const had = parseFloat(ex[1]) || 0;
    const orig = (ex[8] === '' || ex[8] == null) ? had : ex[8];
    const origAt = (ex[9] === '' || ex[9] == null) ? (ex[3] instanceof Date ? Utilities.formatDate(ex[3], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : ex[3]) : ex[9];
    const revs = (parseInt(ex[10]) || 0) + (had !== estimate ? 1 : 0);
    ws.getRange(rowIdx, 1, 1, 4).setValues([[reg, estimate, person.name, stamp]]);
    ws.getRange(rowIdx, 9, 1, 3).setValues([[orig, origAt, revs]]);
  } else {
    ws.appendRow([reg, estimate, person.name, stamp, 'No', '', '', '', estimate, stamp, 0]);
  }

  const evalResult = evaluateBudget(ss, reg);
  return jsonOut({ ok:true, reg, estimate, setBy: person.name, budgetFlagged: evalResult.flagged, actual: evalResult.actual, reference: evalResult.reference, thresholdPct: evalResult.thresholdPct });
}

function handleLogCostEntry(ss, params) {
  const reg         = (params.reg||'').toString().trim().toUpperCase();
  const category    = (params.category||'').toString().trim();
  const description = (params.description||'').toString().trim();
  const amount      = parseFloat(params.amount);
  const name = params.name||'', pin = params.pin||'';
  if (!reg || !category || isNaN(amount)) return jsonOut({ ok:false, error:'Missing reg, category, or amount' });

  const person = verifyFinancePerson(ss, name, pin);
  if (!person) return jsonOut({ ok:false, error:'Invalid finance PIN' });
  const perm = getFinancePermissionMatrix(ss);
  if (!financeCan(perm, 'Log Cost Entry', person.role)) {
    return jsonOut({ ok:false, error:'Not authorized to log cost entries' });
  }

  const existing = getJobCostingRow(ss, reg);
  if (existing && existing.blocked) {
    return jsonOut({ ok:false, error:'This job is pending Director approval — cost entries are blocked until approved.' });
  }

  const ws = getOrCreateCostEntriesSheet(ss);
  const now = new Date();
  ws.appendRow([
    reg, category, description, amount, person.name, person.role,
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm')
  ]);

  const evalResult = evaluateBudget(ss, reg);
  return jsonOut({ ok:true, reg, amount, budgetFlagged: evalResult.flagged, actual: evalResult.actual, estimate: evalResult.estimate, reference: evalResult.reference, thresholdPct: evalResult.thresholdPct });
}

function handleApproveBudget(ss, params) {
  const reg = (params.reg||'').toString().trim().toUpperCase();
  const name = params.name||'', pin = params.pin||'';
  if (!reg) return jsonOut({ ok:false, error:'Missing reg' });

  const person = verifyFinancePerson(ss, name, pin);
  if (!person) return jsonOut({ ok:false, error:'Invalid finance PIN' });
  const perm = getFinancePermissionMatrix(ss);
  if (!financeCan(perm, 'Approve Budget Overrun', person.role)) {
    return jsonOut({ ok:false, error:'Not authorized to approve budget overruns' });
  }

  const row = getJobCostingRow(ss, reg);
  if (!row || !row.blocked) {
    return jsonOut({ ok:false, error:'Nothing pending approval for this vehicle' });
  }

  const actual = sumCostEntries(ss, reg);
  const now = new Date();
  row.ws.getRange(row.rowIdx, 5, 1, 4).setValues([[
    'No', actual, person.name, Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
  ]]);

  return jsonOut({ ok:true, reg, approvedCeiling: actual, approvedBy: person.name });
}

// ── Billing & Revenue ───────────────────────────────────────────────────
// One invoice total per vehicle (re-setting it keeps the previous amount for
// audit) plus an itemised payments log. Both gated by the Config permission
// matrix action "Record Invoice / Payment" (default-deny).
function sumPayments_(ss, reg) {
  const ws = ss.getSheetByName('Payments');
  if (!ws) return 0;
  const cleanReg = reg.replace(/\s+/g,'');
  let total = 0;
  ws.getDataRange().getValues().slice(1).forEach(r => {
    if ((r[0]||'').toString().toUpperCase().replace(/\s+/g,'') === cleanReg) total += (parseFloat(r[1]) || 0);
  });
  return Math.round(total * 100) / 100;
}

function getInvoiceRow_(ss, reg) {
  const ws = getOrCreateRevenueSheet(ss);
  const data = ws.getDataRange().getValues();
  const cleanReg = reg.replace(/\s+/g,'');
  for (let i = 1; i < data.length; i++) {
    if ((data[i][0]||'').toString().toUpperCase().replace(/\s+/g,'') === cleanReg) {
      return { ws, rowIdx: i+1, amount: parseFloat(data[i][1]) || 0 };
    }
  }
  return null;
}

function handleSetInvoice(ss, params) {
  const reg    = (params.reg||'').toString().trim().toUpperCase();
  const amount = parseFloat(params.amount);
  const ref    = (params.ref||'').toString().trim();
  const name = params.name||'', pin = params.pin||'';
  if (!reg || isNaN(amount) || amount < 0) return jsonOut({ ok:false, error:'Enter a reg number and a valid invoice amount' });

  const person = verifyFinancePerson(ss, name, pin);
  if (!person) return jsonOut({ ok:false, error:'Invalid finance PIN' });
  const perm = getFinancePermissionMatrix(ss);
  if (!financeCan(perm, 'Record Invoice / Payment', person.role)) {
    return jsonOut({ ok:false, error:'Not authorized to record invoices' });
  }

  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  const existing = getInvoiceRow_(ss, reg);
  let previous = '';
  if (existing) {
    previous = existing.amount;
    existing.ws.getRange(existing.rowIdx, 1, 1, 6).setValues([[reg, amount, ref, person.name, now, previous]]);
  } else {
    getOrCreateRevenueSheet(ss).appendRow([reg, amount, ref, person.name, now, '']);
  }
  const paid = sumPayments_(ss, reg);
  return jsonOut({ ok:true, reg, amount, previous, paid, balance: Math.round((amount - paid) * 100) / 100 });
}

function handleLogPayment(ss, params) {
  const reg       = (params.reg||'').toString().trim().toUpperCase();
  const amount    = parseFloat(params.amount);
  const method    = (params.method||'').toString().trim() || 'Other';
  const reference = (params.reference||'').toString().trim();
  const name = params.name||'', pin = params.pin||'';
  if (!reg || isNaN(amount) || amount <= 0) return jsonOut({ ok:false, error:'Enter a reg number and a payment amount above zero' });

  const person = verifyFinancePerson(ss, name, pin);
  if (!person) return jsonOut({ ok:false, error:'Invalid finance PIN' });
  const perm = getFinancePermissionMatrix(ss);
  if (!financeCan(perm, 'Record Invoice / Payment', person.role)) {
    return jsonOut({ ok:false, error:'Not authorized to record payments' });
  }

  const tz = Session.getScriptTimeZone(), now = new Date();
  getOrCreatePaymentsSheet(ss).appendRow([
    reg, amount, method, reference, person.name, person.role,
    Utilities.formatDate(now, tz, 'yyyy-MM-dd'), Utilities.formatDate(now, tz, 'HH:mm')
  ]);
  const inv = getInvoiceRow_(ss, reg);
  const invoiced = inv ? inv.amount : 0;
  const paid = sumPayments_(ss, reg);
  return jsonOut({ ok:true, reg, amount, paid, invoiced, balance: Math.round((invoiced - paid) * 100) / 100, hasInvoice: !!inv });
}

// ═══════════════════════════════════════════════════════════════════════
// MAIN GET HANDLER — finance write actions only. Daily form submissions
// still go through doPost below, untouched.
// ═══════════════════════════════════════════════════════════════════════
// ── Brute-force protection + input hygiene (same idea as the read script) ──
// Wrong PINs/tokens are counted; after too many the gate stays shut for 15 minutes (even for the right one).
// Run clearPinLocks() from the editor if a real user gets locked out.
const GATE_RULES_ = { dash: 5, person: 5, token: 30 };
const GATE_WINDOW_S_ = 900;
function gateKey_(kind, who) { return 'ttw_gate_' + sha256Hex_(kind + '|' + (who || '')).slice(0, 40); }
function gateRead_(key) { try { const v = CacheService.getScriptCache().get(key); return v ? JSON.parse(v) : { n: 0, first: 0, until: 0 }; } catch (e) { return { n: 0, first: 0, until: 0 }; } }
function gateCheck_(kind, who) {
  const g = gateRead_(gateKey_(kind, who)), now = Date.now();
  if (g.until && g.until > now) { const e = new Error('Too many wrong attempts. Try again in ' + Math.max(1, Math.ceil((g.until - now) / 60000)) + ' minute(s).'); e.ttwLocked = true; throw e; }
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
function clearPinLocks() {
  const keys = [gateKey_('dash', ''), gateKey_('token', '')];
  try { getFinancePersonnel(getSheet()).forEach(p => keys.push(gateKey_('person', p.name))); } catch (e) {}
  CacheService.getScriptCache().removeAll(keys); Logger.log('PIN locks cleared');
}
function dashPinOk_(pin) { return gateOpen_('dash', '', ((getConfig()['Dashboard PIN'] || '1234') + '') === (pin || '').toString().trim()); }
function formTokenOk_(token) { return gateOpen_('token', '', (token || '').toString().trim() === ((getConfig()['Form Access Token'] || 'TTW2024') + '').trim()); }
// Text from the phones is data, never markup: angle brackets become full-width look-alikes before anything is stored.
function neutralise_(v) {
  if (typeof v === 'string') return v.indexOf('<') < 0 && v.indexOf('>') < 0 ? v : v.replace(/</g, '\uFF1C').replace(/>/g, '\uFF1E');
  if (Array.isArray(v)) return v.map(neutralise_);
  if (v && typeof v === 'object' && !(v instanceof Date)) { const o = {}; Object.keys(v).forEach(k => { o[k] = neutralise_(v[k]); }); return o; }
  return v;
}

function doGet(e) {
  try {
    const params = neutralise_(e.parameter || {});
    const action = params.action || '';
    const ss = getSheet();

    if (action === 'set_estimate')   return handleSetEstimate(ss, params);
    if (action === 'log_cost_entry') return handleLogCostEntry(ss, params);
    if (action === 'approve_budget') return handleApproveBudget(ss, params);
    if (action === 'set_invoice')    return handleSetInvoice(ss, params);
    if (action === 'log_payment')    return handleLogPayment(ss, params);

    return jsonOut({ ok:false, error:'Unknown action' });
  } catch (err) {
    return jsonOut({ ok:false, error: err && err.ttwLocked ? err.message : err.toString() });
  }
}

// ═══════════════════════════════════════════════════════════════════════
// MAIN POST HANDLER
// ═══════════════════════════════════════════════════════════════════════
function doPost(e) {
  // Every reply is JSON the phone can read: {status:'ok'|'stale'|'busy'|'error'}.
  // The form only treats a day as synced when it gets 'ok' (or 'stale').
  const reply = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
  let lock = null;
  try {
    const data = neutralise_(JSON.parse(e.postData.contents));

    // Who is allowed to write? Form actions need the Form Access Token; import/backup need the Dashboard PIN
    // (checked in their own branch below). Config "Enforce Form Token" = no switches the token check off.
    const pinActions = { backlog_import: 1, backup_now: 1, backup_status: 1, set_estimate: 1, log_cost_entry: 1, approve_budget: 1, set_invoice: 1, log_payment: 1 };   // PIN-checked in their own handlers
    if (!pinActions[data.action] && !/^(no|off|false|0)$/i.test(((getConfig()['Enforce Form Token']) || 'yes').toString().trim())) {
      if (!formTokenOk_(data.token)) return reply({ status: 'error', message: 'Invalid form token — open Settings on the form and re-enter it' });
    }

    // One write at a time. Two phones (or a retry arriving while the first
    // attempt is still running) would otherwise delete and re-append each
    // other's rows for the same day.
    lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return reply({ status: 'busy' });

    // Ignore an older copy of a day that arrives after a newer one
    // (a delayed retry from a phone that had lost signal).
    // Finance writes (finance person's name + PIN, checked inside each handler) — POST keeps the PIN out of the web address
    const FIN_ACTIONS = { set_estimate: handleSetEstimate, log_cost_entry: handleLogCostEntry, approve_budget: handleApproveBudget, set_invoice: handleSetInvoice, log_payment: handleLogPayment };
    if (FIN_ACTIONS[data.action]) return FIN_ACTIONS[data.action](getSheet(), data);

    // Reception → workshop handoff (small, separate from the daily report)
    if (data.action === 'incoming_submit' || data.action === 'incoming_accept') {
      const r = data.action === 'incoming_submit' ? incomingSubmit_(getSheet(), data) : incomingAccept_(getSheet(), data);
      SpreadsheetApp.flush();
      return reply(r);
    }

    // Customer email (form token) — one email per button tap, built server-side from fixed templates
    if (data.action === 'send_customer_email') {
      return reply(sendCustomerEmail_(getSheet(), data));
    }

    // Backlog import and backups (management PIN) — separate from the daily report
    if (data.action === 'backlog_import') {
      const r = backlogImport_(getSheet(), data);
      SpreadsheetApp.flush();
      return reply(r);
    }
    if (data.action === 'backup_now' || data.action === 'backup_status') {
      if (!dashPinOk_(data.pin)) return reply({ status: 'error', message: 'Invalid PIN' });
      if (data.action === 'backup_now') return reply({ status: 'ok', backup: runBackup_(true) });
      const last = PropertiesService.getScriptProperties().getProperty('ttw_last_backup');
      return reply({ status: 'ok', backup: last ? JSON.parse(last) : null });
    }

    const props = PropertiesService.getScriptProperties();
    const key = 'ttw_last_' + data.day_id;
    const prev = props.getProperty(key) || '';
    const stamp = (data.submitted_at || '').toString();
    if (prev && stamp && stamp < prev) return reply({ status: 'stale', day_id: data.day_id });

    const ss = getSheet();
    writeDailySummary(ss, data);
    writeStageTransitions(ss, data);   // replaces old Vehicle Log (one row per transition)
    writeVehicleHistory(ss, data);
    writeReworkLog(ss, data);
    writeFollowUps(ss, data);
    writeAttendance(ss, data);
    SpreadsheetApp.flush();

    if (stamp) props.setProperty(key, stamp);
    // Tidy: forget day stamps older than 30 days
    try {
      const cutoff = Date.now() - 30 * 24 * 3600 * 1000;
      const all = props.getProperties();
      Object.keys(all).forEach(k => {
        if (k.indexOf('ttw_last_') === 0) {
          const t = Date.parse(all[k]); if (!isNaN(t) && t < cutoff) props.deleteProperty(k);
        }
      });
    } catch (ignore) {}

    return reply({ status: 'ok', day_id: data.day_id, vehicles: (data.vehicles || []).length });

  } catch (err) {
    console.error('doPost error:', err);
    return reply({ status: 'error', message: err && err.ttwLocked ? err.message : err.toString() });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (ignore) {} }
  }
}

// ═══════════════════════════════════════════════════════════════════════
// SHEET 1 — Daily Summary  (upsert by day_id)
// ═══════════════════════════════════════════════════════════════════════
function writeDailySummary(ss, data) {
  // Section columns come from the garage config (Stages sheet → Section).
  // Columns are matched BY NAME, so existing sheets keep working and any new
  // section simply gets its own columns added on the right.
  const g = getGarageConfig_(false);
  const sectionOf = {};
  g.sections.forEach(sec => sec.stages.forEach(id => { sectionOf[id] = sec; }));
  const pre  = ['Day ID','Date','Staff','Synced At','Final'];
  const post = ['Total Vehicles','New Jobs','Rework','Completed','On Hold','Comments'];
  const codeOf = sec => sec.code || sec.label;
  const wanted = pre.concat(
    g.sections.map(sec => sec.label),
    g.sections.map(sec => codeOf(sec) + ' Done'),
    g.sections.map(sec => codeOf(sec) + ' Bal'),
    post);

  let ws = ss.getSheetByName('Daily Summary');
  if (!ws) {
    ws = ss.insertSheet('Daily Summary');
    ws.appendRow(wanted);
    formatHeaderRow(ws, 1, wanted.length);
  }
  // Find the header row (row 1, or row 2 when a title row sits above it)
  const all = ws.getDataRange().getValues();
  let hRow = 0;
  for (let i = 0; i < Math.min(all.length, 4); i++) {
    if ((all[i][0]||'').toString().trim() === 'Day ID') { hRow = i; break; }
  }
  let hdrs = all[hRow].map(x => (x||'').toString().trim());
  while (hdrs.length && !hdrs[hdrs.length-1]) hdrs.pop();
  const missing = wanted.filter(h => hdrs.indexOf(h) < 0);
  if (missing.length) {
    ws.getRange(hRow + 1, hdrs.length + 1, 1, missing.length).setValues([missing])
      .setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
    hdrs = hdrs.concat(missing);
  }

  const vehicles = data.vehicles || [];
  const vals = {};
  g.sections.forEach(sec => { vals[sec.label] = 0; vals[codeOf(sec)+' Done'] = 0; vals[codeOf(sec)+' Bal'] = 0; });
  let totalV=0, newJobs=0, reworkV=0, completedV=0, onHoldV=0;
  vehicles.forEach(v => {
    const sec = sectionOf[v.currentStageId];
    if (sec) {
      vals[sec.label]++;
      if (v.collected) vals[codeOf(sec)+' Done']++;
      else vals[codeOf(sec)+' Bal']++;
    }
    totalV++;
    if (v.isRework) reworkV++; else newJobs++;
    if (v.collected) completedV++;
    else if (v.onHold) onHoldV++;
  });

  // Ensure dates are plain strings to prevent Google Sheets auto-conversion
  const safeDate = (data.date||'').toString().substring(0,10);
  const safeSyncedAt = (data.submitted_at||'').toString().substring(0,19).replace('T',' ');
  Object.assign(vals, {
    'Day ID': data.day_id, 'Date': safeDate, 'Staff': data.staff, 'Synced At': safeSyncedAt,
    'Final': data.is_final, 'Total Vehicles': totalV, 'New Jobs': newJobs, 'Rework': reworkV,
    'Completed': completedV, 'On Hold': onHoldV, 'Comments': data.comments || ''
  });
  const row = hdrs.map(h => (h in vals) ? vals[h] : '');

  let found = -1;
  for (let i = hRow + 1; i < all.length; i++) {
    if (all[i][0] === data.day_id) { found = i + 1; break; }
  }
  if (found > 0) ws.getRange(found, 1, 1, row.length).setValues([row]);
  else ws.appendRow(row);
}

// ═══════════════════════════════════════════════════════════════════════
// SHEET 2 — Stage Transitions  (ONE ROW PER STAGE TRANSITION PER VEHICLE)
// This replaces the old Vehicle Log and enables proper reporting
// ═══════════════════════════════════════════════════════════════════════
// ── Offline sign-off verification (KDF helpers identical to the read script) ──
const OFFLINE_KDF_ITER = 200;
function hex_(bytes) { return bytes.map(b => ((b < 0 ? b + 256 : b)).toString(16).padStart(2, '0')).join(''); }
function sha256Hex_(str) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8)); }
function ttwSalt_(name) { return sha256Hex_('ttw-salt|' + name).slice(0, 32); }
function ttwKdf_(pin, salt) {
  let h = salt + ':' + pin;
  for (let i = 0; i < OFFLINE_KDF_ITER; i++) h = sha256Hex_(h + ':' + pin);
  return h;
}

// name -> pin, read from the Config staff table (columns found by header name)
function getPinMap_(ss) {
  const map = {};
  const ws = ss.getSheetByName('Config');
  if (!ws) return map;
  const data = ws.getDataRange().getValues();
  let start = -1;
  for (let i = 0; i < data.length; i++) {
    if ((data[i][0]||'').toString().trim() === 'STAFF & SIGN-OFF PERSONNEL') { start = i; break; }
  }
  if (start < 0) return map;
  let nameIdx = 0, pinIdx = 1;
  for (let h = start + 1; h <= start + 2 && h < data.length; h++) {
    if ((data[h][0]||'').toString().trim().toLowerCase() === 'name') {
      const hdr = data[h].map(c => (c||'').toString().trim().toLowerCase());
      nameIdx = hdr.indexOf('name'); pinIdx = hdr.indexOf('pin'); if (pinIdx < 0) pinIdx = 1;
      break;
    }
  }
  for (let i = start + 3; i < data.length; i++) {
    const name = (data[i][nameIdx]||'').toString().trim();
    const pin  = (data[i][pinIdx]||'').toString().trim();
    if (!name && !pin) break;
    if (name && pin && !map[name]) map[name] = pin;
  }
  return map;
}

// Check one sign-off. Online ones were checked live by the read script;
// offline ones carry a proof (HMAC over the sign-off details keyed by a value
// only derivable from the PIN), re-computed here against the real PIN.
function verifySignoff_(ctx, reg, stageId, role, so) {
  if (so.mode !== 'offline') return so.mode === 'online' ? 'Verified online' : '';
  if (!so.proof || !so.nonce) return 'UNVERIFIED — offline sign-off with no proof';
  if (!ctx.pins) ctx.pins = getPinMap_(ctx.ss);
  const pin = ctx.pins[so.name];
  if (!pin) return 'UNVERIFIED — name not on staff list';
  const salt = ttwSalt_(so.name);
  const cache = CacheService.getScriptCache();
  const ck = 'k|' + so.name + '|' + sha256Hex_(pin + salt).slice(0, 12);
  let k = cache.get(ck);
  if (!k) { k = ttwKdf_(pin, salt); cache.put(ck, k, 600); }
  const msg = [so.name, role, reg, stageId, so.day || '', so.time || '', so.nonce].join('|');
  const expect = hex_(Utilities.computeHmacSha256Signature(msg, k));
  return expect === so.proof ? 'Verified offline' : 'UNVERIFIED — offline proof did not match the PIN';
}

function writeStageTransitions(ss, data) {
  let ws = ss.getSheetByName('Stage Transitions');
  if (!ws) {
    ws = ss.insertSheet('Stage Transitions');
    const hdrs = [
      'Day ID','Date','Reg #','Owner Name','Owner Phone','Job Type','Is Rework',
      'Stage','Stage Label','Event','Timestamp','Day of Event',
      'Signed By (Role)','Signed By (Name)','Sign-off Time',
      'On Hold','Hold Estimate','Hold Supplier',
      'Custodian','Estimate (hrs)','Comments','Verification'
    ];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  }
  // Older sheets: add the Verification column header (column V) if missing
  // (header sits in row 1, or row 2 when a title row is above it)
  const hRowST = ((ws.getRange(1, 1).getValue()||'').toString().trim() === 'Day ID') ? 1 : 2;
  if (!ws.getRange(hRowST, 22).getValue()) {
    ws.getRange(hRowST, 22).setValue('Verification').setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
  }
  const vctx = { ss: ss };

  // Delete existing rows for this day_id
  deleteRowsByCol(ws, 0, data.day_id);
  const outRows = [];

  (data.vehicles || []).forEach(v => {
    const statusLog = v.statusLog || [];
    const stageEstimates = v.stageEstimates || {};
    const stageCust = v.stageCustodians || {};
    const custodianFor = (stageId) => (stageCust[stageId] !== undefined && stageCust[stageId] !== '')
      ? stageCust[stageId] : (Object.keys(stageCust).length ? '' : (v.custodian || ''));
    const estimateFor = (stageId) => (stageEstimates[stageId] !== undefined && stageEstimates[stageId] !== '')
      ? stageEstimates[stageId] : (v.estimate || '');

    // Write one row per log event
    statusLog.forEach(entry => {
      const rowStage = entry.stage || v.currentStageId;
      outRows.push([
        data.day_id, data.date,
        v.reg, v.ownerName||'', v.ownerPhone||'',
        v.jobType||'', v.isRework ? 'Yes':'No',
        rowStage, entry.stageLabel || '',
        entry.event || '', entry.time || '', entry.day || data.date,
        '', '', '',  // sign-offs written separately below
        v.onHold ? 'Yes':'No', v.holdEstimate||'', v.holdSupplier||'',
        custodianFor(rowStage), estimateFor(rowStage), '', ''
      ]);
    });

    // Write sign-off rows — one per sign-off per stage
    Object.entries(v.signoffs || {}).forEach(([stageId, roles]) => {
      Object.entries(roles).forEach(([role, so]) => {
        outRows.push([
          data.day_id, data.date,
          v.reg, v.ownerName||'', v.ownerPhone||'',
          v.jobType||'', v.isRework ? 'Yes':'No',
          stageId, '', 'Sign-off recorded',
          so.time||'', so.day||data.date,
          role, so.name||'', so.time||'',
          '', '', '',
          custodianFor(stageId), estimateFor(stageId), '',
          verifySignoff_(vctx, v.reg, stageId, role, so)
        ]);
      });
    });
  });
  appendRows_(ws, outRows);
}

// ═══════════════════════════════════════════════════════════════════════
// SHEET 3 — Vehicle History  (cumulative cross-day per reg)
// ═══════════════════════════════════════════════════════════════════════
function writeVehicleHistory(ss, data) {
  let ws = ss.getSheetByName('Vehicle History');
  if (!ws) {
    ws = ss.insertSheet('Vehicle History');
    const hdrs = [
      'Reg #','Owner Name','Owner Phone','Total Visits','Rework Count',
      'First Seen','Last Seen','Last Job Type','Last Stage Reached',
      'Last Job Description','Collected','Collected At',
      'Lifetime Stage Events','Lifetime Sign-offs','Owner Email'
    ];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  } else {
    vhEnsureEmailHeader_(ws);
  }

  const allData = ws.getDataRange().getValues();
  const idxOf = {};                          // reg -> index in allData
  for (let i = 1; i < allData.length; i++) {
    const k = (allData[i][0]||'').toString().toUpperCase().replace(/\s+/g,'');
    if (k && !(k in idxOf)) idxOf[k] = i;
  }
  let minChanged = -1, maxChanged = -1;
  const newRows = [];

  (data.vehicles || []).forEach(v => {
    if (!v.reg) return;
    const reg = v.reg.toUpperCase().replace(/\s+/g,'');

    const stageHistory = (v.statusLog||[])
      .map(e => `[${e.day||''} ${e.time}] ${e.event}`).join(' | ');
    const signoffStr = [];
    Object.entries(v.signoffs||{}).forEach(([stage, roles]) => {
      Object.entries(roles).forEach(([role, so]) => {
        signoffStr.push(`${stage}/${role}: ${so.name} @ ${so.time} (${so.day})`);
      });
    });

    if (reg in idxOf) {
      const i  = idxOf[reg];
      const ex = allData[i];
      while (ex.length < 15) ex.push('');
      // A day is synced many times; only the first sync of a day is a new visit.
      const lastSeen = ex[6] instanceof Date ? Utilities.formatDate(ex[6], Session.getScriptTimeZone(), 'yyyy-MM-dd') : (ex[6]||'').toString().substring(0, 10);
      const newDay   = lastSeen !== (data.date||'').toString().substring(0, 10);
      const visits   = parseInt(ex[3]||'0') + (newDay ? 1 : 0);
      const reworks  = parseInt(ex[4]||'0') + (newDay && v.isRework ? 1 : 0);
      const prevHist = ex[12]||'';
      const prevSO   = ex[13]||'';
      const upd = [
        v.reg, v.ownerName||ex[1], v.ownerPhone||ex[2],
        visits, reworks,
        ex[5]||data.date, data.date,
        v.jobType||'', v.currentStageId||'',
        v.job||'', v.collected?'Yes':'No', v.collectedAt||'',
        mergeSegs_(prevHist, `[${data.date}] `, stageHistory, true),
        mergeSegs_(prevSO,   `[${data.date}] `, signoffStr.join(' || '), false),
        (v.ownerEmail || ex[14] || '').toString().trim()
      ];
      for (let c = 0; c < 15; c++) ex[c] = upd[c];
      if (minChanged < 0 || i < minChanged) minChanged = i;
      if (i > maxChanged) maxChanged = i;
    } else {
      newRows.push([
        v.reg, v.ownerName||'', v.ownerPhone||'',
        1, v.isRework?1:0,
        data.date, data.date,
        v.jobType||'', v.currentStageId||'',
        v.job||'', v.collected?'Yes':'No', v.collectedAt||'',
        mergeSegs_('', `[${data.date}] `, stageHistory, true),
        mergeSegs_('', `[${data.date}] `, signoffStr.join(' || '), false),
        (v.ownerEmail || '').toString().trim()
      ]);
    }
  });

  // One write for the span of updated rows, one write for all new rows
  if (minChanged > 0) {
    const block = allData.slice(minChanged, maxChanged + 1).map(r => { const o = r.slice(0, 15); while (o.length < 15) o.push(''); return o; });
    ws.getRange(minChanged + 1, 1, block.length, 15).setValues(block);
  }
  appendRows_(ws, newRows);
}

// Older sheets have no "Owner Email" column (O). Add its heading on the heading row
// (row 1, or row 2 when a title row sits above it).
function vhEnsureEmailHeader_(ws) {
  if (ws.getMaxColumns() < 15) ws.insertColumnsAfter(ws.getMaxColumns(), 15 - ws.getMaxColumns());
  const top = ws.getRange(1, 1, Math.min(3, ws.getMaxRows()), 15).getValues();
  let h = 0;
  for (let i = 0; i < top.length; i++) { if ((top[i][0] || '').toString().trim() === 'Reg #') { h = i; break; } }
  if (!(top[h][14] || '').toString().trim()) ws.getRange(h + 1, 15).setValue('Owner Email').setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
}

// A Vehicle History "lifetime" cell is a list of per-day entries joined by ' ||| ', each starting
// with "[date] ". A day is synced many times, so today's entry is REPLACED, never added again
// (adding it each sync grew the cell past Sheets' 50,000-character limit). Exact repeats left by
// the old behaviour are dropped, and the oldest entries go first if the cell still gets too long.
const CELL_CAP_ = 45000;
function mergeSegs_(prev, prefix, fresh, keepEmpty) {
  const seen = {}, out = [];
  (prev || '').toString().split(' ||| ').forEach(sg => {
    if (!sg || sg.indexOf(prefix) === 0 || seen[sg]) return;
    seen[sg] = true; out.push(sg);
  });
  if (fresh || keepEmpty) out.push(prefix + (fresh || ''));
  while (out.length > 1 && out.join(' ||| ').length > CELL_CAP_) out.shift();
  const r = out.join(' ||| ');
  return r.length > CELL_CAP_ ? r.slice(r.length - CELL_CAP_) : r;
}

// ═══════════════════════════════════════════════════════════════════════
// SHEET 4 — Rework Log  (separate, excluded from main stats)
// ═══════════════════════════════════════════════════════════════════════
function writeReworkLog(ss, data) {
  let ws = ss.getSheetByName('Rework Log');
  if (!ws) {
    ws = ss.insertSheet('Rework Log');
    const hdrs = [
      'Day ID','Date','Reg #','Owner Name','Owner Phone',
      'Complaint','Responsible Sections','Previous Visit Date','Previous Job',
      'Current Stage','On Hold','Collected','Collected At',
      'Billing Outcome','Amount Charged','Stage History','Sign-offs'
    ];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  }

  deleteRowsByCol(ws, 0, data.day_id);
  const rwRows = [];

  (data.vehicles||[]).filter(v => v.isRework).forEach(v => {
    const stageHist = (v.statusLog||[]).map(e=>`[${e.time}] ${e.event}`).join(' | ');
    const soStr = [];
    Object.entries(v.signoffs||{}).forEach(([stage,roles]) => {
      Object.entries(roles).forEach(([role,so]) => soStr.push(`${stage}/${role}: ${so.name}`));
    });
    const prevVisit = (v.prevVisits||[]).slice(-1)[0];

    rwRows.push([
      data.day_id, data.date,
      v.reg, v.ownerName||'', v.ownerPhone||'',
      v.reworkComplaint||'',
      (v.reworkSections||[]).join(', '),
      prevVisit ? prevVisit.date : '',
      prevVisit ? prevVisit.job  : '',
      v.currentStageId||'', v.onHold?'Yes':'No',
      v.collected?'Yes':'No', v.collectedAt||'',
      v.billingOutcome||'', v.billingAmount||'',
      stageHist, soStr.join(' || ')
    ]);
  });
  appendRows_(ws, rwRows);
}

// ═══════════════════════════════════════════════════════════════════════
// SHEET 5 — Follow-ups  (post-collection survey tracker)
// ═══════════════════════════════════════════════════════════════════════
function writeFollowUps(ss, data) {
  const cfg = getConfig();
  const surveyDays = parseInt(cfg['Survey Reminder Days']||'7');

  let ws = ss.getSheetByName('Follow-ups');
  if (!ws) {
    ws = ss.insertSheet('Follow-ups');
    ws.appendRow(['Reg #','Owner Name','Owner Phone','Collection Date',
      'Survey Due Date','Survey Sent','Survey Response','WhatsApp Link','Notes']);
    formatHeaderRow(ws, 1, 9);
    ws.setFrozenRows(1);
  }

  const allData = ws.getDataRange().getValues();
  const seen = {};
  allData.forEach((row, i) => { if (i > 0) { const k = (row[0]||'').toString().toUpperCase().replace(/\s+/g,''); if (k) seen[k] = true; } });
  const wn   = cfg['Workshop Name'] || 'Timely Toolbox Workshop';
  const dial = getGarageConfig_(false).settings.dialCode;
  const fuRows = [];

  (data.vehicles||[]).filter(v => v.collected && !v.isRework && v.reg).forEach(v => {
    const reg = v.reg.toUpperCase().replace(/\s+/g,'');

    // Match by reg number ONLY — one follow-up row per vehicle ever
    if (seen[reg]) return;
    seen[reg] = true;

    // Write dates as plain YYYY-MM-DD strings to avoid Date object serialization
    const collDateObj = new Date(data.date);
    collDateObj.setDate(collDateObj.getDate() + surveyDays);
    const collDateStr = data.date.toString().substring(0, 10);
    const dueDate     = Utilities.formatDate(collDateObj, Session.getScriptTimeZone(), 'yyyy-MM-dd');

    const phone = (v.ownerPhone||'').replace(/[^0-9]/g,'');
    const intl  = phone.startsWith('0') ? dial+phone.slice(1) : phone;
    const msg   = encodeURIComponent(
      `Hello ${v.ownerName||'valued customer'}, we hope you are enjoying your vehicle *${v.reg}* after your recent service at ${wn}. We would love to hear your feedback! Your response helps us serve you better. Thank you!`
    );
    const waLink = intl ? `https://wa.me/${intl}?text=${msg}` : '';

    fuRows.push([v.reg, v.ownerName||'', v.ownerPhone||'',
      collDateStr, dueDate, 'No', '', waLink, '']);
  });
  appendRows_(ws, fuRows);
}

// ═══════════════════════════════════════════════════════════════════════
// SHEET 6 — Attendance  (one row per staff member per day)
// ═══════════════════════════════════════════════════════════════════════
function writeAttendance(ss, data) {
  let ws = ss.getSheetByName('Attendance');
  if (!ws) {
    ws = ss.insertSheet('Attendance');
    const hdrs = ['Day ID','Date','Staff Name','Role','Present'];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
  }

  deleteRowsByCol(ws, 0, data.day_id);

  appendRows_(ws, (data.attendance || []).map(a =>
    [data.day_id, data.date, a.name||'', a.role||'', a.present ? 'Yes' : 'No']));
}

// ═══════════════════════════════════════════════════════════════════════
// DAILY EMAIL REPORT — triggered at configured time each morning
// ═══════════════════════════════════════════════════════════════════════
function sendDailyReport() {
  const cfg = getConfig();
  const g   = getGarageConfig_(false);
  const cur = g.settings.currency;
  const ss  = getSheet();
  const mgmtEmails = (cfg['Management Emails']||'').split(',').map(e=>e.trim()).filter(Boolean);
  const opsEmails  = (cfg['Ops Team Emails']||'').split(',').map(e=>e.trim()).filter(Boolean);
  if (!mgmtEmails.length && !opsEmails.length) return;

  // Sheets turns "2026-11-01" text into real dates, so every comparison goes
  // through dateStr_(). "Today" uses the spreadsheet's timezone (not UTC).
  const tz       = ss.getSpreadsheetTimeZone();
  const dateStr_ = v => v instanceof Date
    ? Utilities.formatDate(v, tz, 'yyyy-MM-dd')
    : (v||'').toString().trim().substring(0,10);
  const calToday = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const wn       = cfg['Workshop Name'] || 'Timely Toolbox Workshop';
  const dsWs     = ss.getSheetByName('Daily Summary');
  const stWs     = ss.getSheetByName('Stage Transitions');
  const rwWs     = ss.getSheetByName('Rework Log');
  const fuWs     = ss.getSheetByName('Follow-ups');

  // The report covers the most recent day that has a Daily Summary at or
  // before today. At 7am the workshop hasn't opened yet, so this is the last
  // day worked (yesterday, or Saturday on a Monday) rather than an empty today.
  let today = calToday;
  if (dsWs) {
    const days = dsWs.getDataRange().getValues().slice(1).map(r => dateStr_(r[1])).filter(d => /^\d{4}-\d{2}-\d{2}$/.test(d) && d <= calToday).sort();
    if (days.length) today = days[days.length-1];
  }

  // Get the report day's summary row
  let todaySummary = null, dsHdr = [];
  if (dsWs) {
    const dsData = dsWs.getDataRange().getValues();
    for (let i = 0; i < Math.min(dsData.length, 4); i++) {
      if ((dsData[i][0]||'').toString().trim() === 'Day ID') { dsHdr = dsData[i].map(x => (x||'').toString().trim()); break; }
    }
    for (let i = 1; i < dsData.length; i++) {
      if (dateStr_(dsData[i][1]) === today) { todaySummary = dsData[i]; break; }
    }
  }

  // Stage transition counts for today
  let stageBreakdown = '';
  if (stWs) {
    const stData = stWs.getDataRange().getValues();
    const stageCounts = {};
    stData.slice(1).filter(r => dateStr_(r[1])===today && !r[17]).forEach(r => {
      const stage = r[8]||r[7]||'Unknown';
      stageCounts[stage] = (stageCounts[stage]||0) + 1;
    });
    stageBreakdown = Object.entries(stageCounts)
      .map(([s,n]) => `  • ${s}: ${n} event(s)`).join('\n');
  }

  // Active reworks today
  let reworkInfo = '';
  if (rwWs) {
    const rwData = rwWs.getDataRange().getValues();
    const todayRework = rwData.slice(1).filter(r => dateStr_(r[1])===today);
    if (todayRework.length) {
      reworkInfo = '\n\nREWORK VEHICLES:\n' +
        todayRework.map(r => `  • ${r[2]} (${r[3]||'—'}) — ${r[6]||'complaint noted'}`).join('\n');
    }
  }

  // Follow-ups due today
  let fuInfo = '';
  if (fuWs) {
    const fuData = fuWs.getDataRange().getValues();
    const dueSurveys = fuData.slice(1).filter(r => dateStr_(r[4])===calToday && r[5]!=='Yes');
    if (dueSurveys.length) {
      fuInfo = '\n\nSURVEYS DUE TODAY:\n' +
        dueSurveys.map(r => `  • ${r[0]} — ${r[1]||'—'} (collected ${r[3]})`).join('\n');
    }
  }

  // Pending budget approvals — backup channel alongside the in-app WhatsApp
  // alert, in case that gets missed or the alert button never gets tapped
  let budgetInfo = '';
  const jcWs = ss.getSheetByName('Job Costing');
  if (jcWs) {
    const pending = jcWs.getDataRange().getValues().slice(1).filter(r => (r[4]||'').toString().trim().toLowerCase() === 'yes');
    if (pending.length) {
      budgetInfo = '\n\nPENDING BUDGET APPROVALS:\n' +
        pending.map(r => {
          const reg = r[0]||'—';
          const estimate = parseFloat(r[1]) || 0;
          const actual = sumCostEntries(ss, reg.toString());
          return `  • ${reg} — estimate ${cur}${estimate.toFixed(2)}, actual ${cur}${actual.toFixed(2)} — needs Director approval`;
        }).join('\n');
    }
  }

  const ts = todaySummary;
  // Pull a value from today's summary row by column name
  const tv = h => { const i = dsHdr.indexOf(h); return (ts && i >= 0 && ts[i] !== '') ? ts[i] : (ts && i >= 0 ? 0 : '—'); };
  const sectionLines = g.sections.filter(sec => sec.active !== false || Number(tv(sec.label)) > 0).map(sec => `  • ${sec.label}: ${tv(sec.label)}`).join('\n');

  // Today's compliment — present/total/% and absent names, straight from
  // the Attendance sheet. Self-contained here since Apps Script 1 and 2
  // don't share code; mirrors getTodaysCompliment() in Apps Script 2.
  let complimentLine = ts ? tv('Staff') : 'Not yet recorded';
  let absentInfo = '';
  const attWs = ss.getSheetByName('Attendance');
  if (attWs) {
    const attRows = attWs.getDataRange().getValues().slice(1).filter(r => {
      if (!r[2] || r[2] === 'Staff Name') return false;
      return dateStr_(r[1]) === today;
    });
    if (attRows.length) {
      const presentRows = attRows.filter(r => (r[4]||'').toString().trim().toLowerCase() === 'yes');
      const absentRows  = attRows.filter(r => (r[4]||'').toString().trim().toLowerCase() !== 'yes');
      const pct = Math.round(presentRows.length / attRows.length * 100);
      complimentLine = `${ts ? tv('Staff') : 'Recorded'} — ${presentRows.length}/${attRows.length} present (${pct}%)`;
      if (absentRows.length) {
        absentInfo = '\n\nABSENT:\n' + absentRows.map(r => `  • ${r[2]} (${r[3]||'—'})`).join('\n');
      }
    }
  }

  // Offline sign-offs that failed the server check today
  let unverifiedInfo = '';
  if (stWs) {
    const bad = stWs.getDataRange().getValues().slice(1).filter(r => dateStr_(r[1])===today && (r[21]||'').toString().indexOf('UNVERIFIED') === 0);
    const seenU = {};
    const lines = [];
    bad.forEach(r => {
      const k = [r[2], r[7], r[12], r[13]].join('|');
      if (seenU[k]) return; seenU[k] = true;
      lines.push(`  • ${r[2]} — ${r[12]} signed by ${r[13]} (${r[21]})`);
    });
    if (lines.length) unverifiedInfo = '\n\nUNVERIFIED SIGN-OFFS (please review):\n' + lines.join('\n');
  }

  const subject = `[${wn}] Daily Workshop Report — ${today}`;
  const body = `Good morning,

Here is the workshop report for ${wn}.

REPORT FOR: ${today}${today !== calToday ? ' (last day with recorded activity)' : ''}${ts ? '' : '\n⚠ No Daily Summary was recorded for this day — the form may not have synced.'}
STAFF COMPLIMENT: ${complimentLine}

VEHICLE SUMMARY:
  • Total vehicles: ${tv('Total Vehicles')}
  • New jobs: ${tv('New Jobs')}
  • Rework: ${tv('Rework')}
  • Completed: ${tv('Completed')}
  • On hold: ${tv('On Hold')}

SECTION BREAKDOWN (vehicles currently):
${sectionLines}

STAGE ACTIVITY:
${stageBreakdown || '  No stage events recorded yet'}
${reworkInfo}
${fuInfo}
${budgetInfo}
${absentInfo}${unverifiedInfo}

This is an automated report from ${wn} Vehicle Journey Management System.`;

  const allRecipients = [...new Set([...mgmtEmails, ...opsEmails])];
  allRecipients.forEach(email => {
    try { sendMail_({ to: email, subject: subject, body: body }); } catch(err) { console.error('Email failed:', email, err); }
  });
}

// ═══════════════════════════════════════════════════════════════════════
// SURVEY CHECKER — runs daily, highlights due follow-ups
// ═══════════════════════════════════════════════════════════════════════
function checkDueSurveys() {
  const ss    = getSheet();
  const ws    = ss.getSheetByName('Follow-ups');
  if (!ws) return;

  const tz    = ss.getSpreadsheetTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const data  = ws.getDataRange().getValues();
  let dueCnt  = 0;

  for (let i = 1; i < data.length; i++) {
    const dv    = data[i][4];
    const due   = dv instanceof Date ? Utilities.formatDate(dv, tz, 'yyyy-MM-dd') : (dv||'').toString().trim().substring(0,10);
    const sent  = (data[i][5]||'').toString().trim().toLowerCase();
    const range = ws.getRange(i+1, 1, 1, 9);
    if      (sent === 'yes') range.setBackground('#e8f5e9');
    else if (due  === today) { range.setBackground('#fff9c4'); dueCnt++; }
    else if (due  <  today)  range.setBackground('#fce8e6');
    else                      range.setBackground('#ffffff');
  }

  if (dueCnt > 0) sendDailyReport();
}

// ═══════════════════════════════════════════════════════════════════════
// SETUP — run once to install triggers
// ═══════════════════════════════════════════════════════════════════════
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  const cfg  = getConfig();
  const hour = parseInt(cfg['Daily Report Time']||'7');

  ScriptApp.newTrigger('sendDailyReport')
    .timeBased().everyDays(1).atHour(hour).create();
  ScriptApp.newTrigger('checkDueSurveys')
    .timeBased().everyDays(1).atHour(hour).create();
  ScriptApp.newTrigger('nightlyBackup')
    .timeBased().everyDays(1).atHour(Math.min(23, Math.max(0, parseInt(cfg['Backup Hour']||'23', 10) || 23))).create();

  Logger.log('Triggers set for ' + hour + ':00 daily');
}

// ═══════════════════════════════════════════════════════════════════════
// HELPERS
// ═══════════════════════════════════════════════════════════════════════
function upsertRow(ws, colIdx, matchVal, rowData) {
  const all = ws.getDataRange().getValues();
  let found = -1;
  for (let i = 1; i < all.length; i++) {
    if (all[i][colIdx] === matchVal) { found = i+1; break; }
  }
  if (found > 0) ws.getRange(found, 1, 1, rowData.length).setValues([rowData]);
  else ws.appendRow(rowData);
}

// Delete every row whose column (colIdx, 0-based) equals matchVal.
// Matching rows are removed in contiguous blocks, bottom-up, so a normal day
// (rows written together) costs ONE sheet call instead of one per row.
function deleteRowsByCol(ws, colIdx, matchVal) {
  const last = ws.getLastRow();
  if (last < 2) return;
  const tz = Session.getScriptTimeZone();
  const norm = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : (v === null || v === undefined ? '' : v.toString());
  const target = norm(matchVal);
  const col = ws.getRange(1, colIdx + 1, last, 1).getValues();
  let i = last - 1;                       // index in col; sheet row = i + 1
  while (i >= 1) {
    if (norm(col[i][0]) === target) {
      let j = i;
      while (j - 1 >= 1 && norm(col[j - 1][0]) === target) j--;
      // Sheets will not delete every non-frozen row. If this block reaches the very
      // bottom of the sheet (a sheet holding only this day's rows), keep a spare row.
      if (i + 1 >= ws.getMaxRows()) ws.insertRowsAfter(ws.getMaxRows(), 1);
      ws.deleteRows(j + 1, i - j + 1);
      i = j - 1;
    } else i--;
  }
}

// Append many rows with ONE write (instead of one appendRow call per row).
function appendRows_(ws, rows) {
  if (!rows || !rows.length) return;
  const width = rows.reduce((m, r) => Math.max(m, r.length), 0);
  const padded = rows.map(r => { const c = r.slice(); while (c.length < width) c.push(''); return c; });
  const start = ws.getLastRow() + 1;
  const needRows = start + padded.length - 1 - ws.getMaxRows();
  if (needRows > 0) ws.insertRowsAfter(ws.getMaxRows(), needRows);
  const needCols = width - ws.getMaxColumns();
  if (needCols > 0) ws.insertColumnsAfter(ws.getMaxColumns(), needCols);
  ws.getRange(start, 1, padded.length, width).setValues(padded);
}

function formatHeaderRow(ws, row, numCols) {
  const r = ws.getRange(row, 1, 1, numCols);
  r.setFontWeight('bold').setBackground('#1A3C5E')
   .setFontColor('#ffffff').setFontFamily('Arial').setFontSize(10);
  ws.setFrozenRows(row);
}


// ═══════════════════════════════════════════════════════════════════════
// INCOMING — cars received at reception, waiting for the workshop to accept
// One row per car. 'Payload' holds the full car record as JSON.
// ═══════════════════════════════════════════════════════════════════════
const INCOMING_HEADERS_ = ['Incoming ID','Received At','Reg','Customer','Phone','Job Type','Received By','Status','Accepted At','Accepted By','Payload'];

function getIncomingSheet_(ss) {
  let ws = ss.getSheetByName('Incoming');
  if (!ws) {
    ws = ss.insertSheet('Incoming');
    ws.getRange(1, 1, 1, INCOMING_HEADERS_.length).setValues([INCOMING_HEADERS_])
      .setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
    ws.setFrozenRows(1);
    ws.setColumnWidth(11, 300);
  }
  return ws;
}

function incomingFind_(ws, id) {
  const last = ws.getLastRow();
  if (last < 2) return 0;
  const ids = ws.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0].toString() === id) return i + 2;
  return 0;
}

// Idempotent: resending the same Incoming ID never creates a second row,
// and never reopens a car the workshop already accepted.
function incomingSubmit_(ss, data) {
  const car = data.car || {};
  const id  = (data.incoming_id || car.incoming_id || '').toString();
  if (!id) return { status: 'error', message: 'missing incoming_id' };
  const ws  = getIncomingSheet_(ss);
  const row = incomingFind_(ws, id);
  if (row) {
    const st = ws.getRange(row, 8).getValue();
    return { status: 'ok', incoming_id: id, duplicate: true, state: st };
  }
  ws.appendRow([id, data.received_at || new Date().toISOString(), car.reg || '', car.customer || '',
    car.phone || '', car.jobType || car.job_type || '', data.received_by || '', 'Waiting', '', '',
    JSON.stringify(car)]);
  return { status: 'ok', incoming_id: id, duplicate: false, state: 'Waiting' };
}

// The workshop accepts: first accept wins, a repeat is harmless.
function incomingAccept_(ss, data) {
  const id = (data.incoming_id || '').toString();
  const ws = getIncomingSheet_(ss);
  const row = incomingFind_(ws, id);
  if (!row) return { status: 'error', message: 'unknown incoming_id' };
  const st = ws.getRange(row, 8).getValue();
  if (st === 'Accepted') return { status: 'ok', incoming_id: id, state: 'Accepted', already: true };
  ws.getRange(row, 8, 1, 3).setValues([['Accepted', data.accepted_at || new Date().toISOString(), data.accepted_by || '']]);
  return { status: 'ok', incoming_id: id, state: 'Accepted' };
}

// ═══════════════════════════════════════════════════════════════════════
// BACKLOG IMPORT — loads the filled-in "Vehicle Backlog Template" into the
// system tabs. Sent by the Backlog Import page as {action:'backlog_import'}
// with the Dashboard PIN. mode 'preview' only checks and reports; mode
// 'commit' writes the rows that passed. Safe to run twice: cars, estimates and
// invoices already in the sheet are skipped (unless "overwrite" is ticked), and
// cost / payment lines already there are never added again.
// ═══════════════════════════════════════════════════════════════════════
function bl_S_(v) { return (v === null || v === undefined) ? '' : v.toString().trim(); }
function bl_reg_(v) { return bl_S_(v).toUpperCase().replace(/\s+/g, ''); }
function bl_num_(v) {
  const s = bl_S_(v).replace(/[\s,]/g, '').replace(/^[^0-9.\-]+/, '');
  if (s === '' || isNaN(Number(s))) return null;
  return Number(s);
}
// '' = empty, null = not a date, else {d:'yyyy-MM-dd', t:'HH:mm' or ''}
function bl_date_(v) {
  const s = bl_S_(v);
  if (!s) return '';
  const m = s.match(/^(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  const y = +m[1], mo = +m[2], d = +m[3];
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  const p2 = n => (n < 10 ? '0' : '') + n;
  const t = m[4] !== undefined ? p2(+m[4]) + ':' + m[5] : '';
  if (m[4] !== undefined && (+m[4] > 23 || +m[5] > 59)) return null;
  return { d: y + '-' + p2(mo) + '-' + p2(d), t: t };
}
function bl_time_(v) {          // '' | null | 'HH:mm'
  const s = bl_S_(v);
  if (!s) return '';
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m || +m[1] > 23 || +m[2] > 59) return null;
  return (+m[1] < 10 ? '0' : '') + (+m[1]) + ':' + m[2];
}
function bl_yn_(v) {            // true | false | '' (blank) | null (not understood)
  const s = bl_S_(v).toLowerCase();
  if (!s) return '';
  if (/^(yes|y|true|1)$/.test(s)) return true;
  if (/^(no|n|false|0)$/.test(s)) return false;
  return null;
}

function backlogImport_(ss, data) {
  const cfg = getConfig();
  if (!dashPinOk_(bl_S_(data.pin))) return { status: 'error', message: 'Invalid PIN' };
  const commit = data.mode === 'commit';
  const overwrite = !!data.overwrite;
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const nowStamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
  const g = getGarageConfig_(false);
  const jobById = {}, jobByName = {}; g.jobTypes.forEach(j => { jobById[j.id] = j; jobByName[j.name.toLowerCase()] = j; });
  const stageById = {}, stageByName = {}; g.stages.forEach(s => { stageById[s.id] = s; stageByName[s.label.toLowerCase()] = s; });
  const deptByName = {}; g.departments.forEach(d => { deptByName[d.name.toLowerCase()] = d; });
  const resolveJob = t => jobById[t] || jobByName[t.toLowerCase()] || null;
  const resolveStage = t => stageById[t] || stageByName[t.toLowerCase()] || null;

  const issues = [];
  const issue = (sheet, row, level, msg) => issues.push({ sheet: sheet, row: row, level: level, msg: msg });
  const sum = {
    vehicles: { add: 0, update: 0, skip: 0, error: 0, open: 0 },
    estimates: { add: 0, update: 0, skip: 0, error: 0 },
    costs: { add: 0, skip: 0, error: 0 },
    invoices: { add: 0, update: 0, skip: 0, error: 0 },
    payments: { add: 0, skip: 0, error: 0 }
  };
  const dateStr = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : bl_S_(v).substring(0, 10);
  const timeStr = v => v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : bl_S_(v).substring(0, 5);
  const readTab = name => { const ws = ss.getSheetByName(name); return (ws && ws.getLastRow() > 1) ? ws.getDataRange().getValues().slice(1) : []; };

  // ── Vehicles ───────────────────────────────────────────────────────
  const vhWs = ss.getSheetByName('Vehicle History');
  const vhRows = readTab('Vehicle History');
  const vhIdx = {};   // reg key -> 0-based index in vhRows
  vhRows.forEach((r, i) => { const k = bl_reg_(r[0]); if (k && !(k in vhIdx)) vhIdx[k] = i; });
  const knownRegs = {}; Object.keys(vhIdx).forEach(k => { knownRegs[k] = true; });
  const planV = [], seenV = {};

  (data.vehicles || []).forEach(v => {
    const row = v.row;
    const regRaw = bl_S_(v.reg).toUpperCase();
    const key = bl_reg_(v.reg);
    if (!key) { issue('Vehicles', row, 'error', 'Reg # is missing'); sum.vehicles.error++; return; }
    if (seenV[key]) { issue('Vehicles', row, 'error', 'Reg ' + regRaw + ' is already on row ' + seenV[key] + ' — each car goes on one row'); sum.vehicles.error++; return; }
    seenV[key] = row; knownRegs[key] = true;
    let bad = false;
    const err = msg => { issue('Vehicles', row, 'error', msg); bad = true; };
    const dt = (label, val) => { const x = bl_date_(val); if (x === null) { err(label + ' "' + bl_S_(val) + '" is not a date — use yyyy-mm-dd, e.g. 2026-11-30'); return ''; } return x ? x.d : ''; };
    const firstSeen = dt('First Seen', v.firstSeen), lastSeen = dt('Last Seen', v.lastSeen), received = dt('Date Received', v.received);
    let collectedAt = '';
    { const x = bl_date_(v.collectedAt); if (x === null) err('Collected At "' + bl_S_(v.collectedAt) + '" is not a date — use yyyy-mm-dd'); else if (x) collectedAt = x.d + (x.t ? ' ' + x.t : ''); }
    let collected = bl_yn_(v.collected);
    if (collected === null) { err('Collected must be Yes or No'); collected = false; }
    if (collected === '') { collected = false; issue('Vehicles', row, 'warn', 'Collected is blank — treated as No'); }
    const jobTxt = bl_S_(v.jobType);
    const job = jobTxt ? resolveJob(jobTxt) : null;
    if (jobTxt && !job) issue('Vehicles', row, 'warn', 'Job type "' + jobTxt + '" is not in your Job Types tab — stored as typed');
    const curTxt = bl_S_(v.curStage);
    const open = !collected && !!curTxt;
    let stage = null;
    if (curTxt) {
      stage = resolveStage(curTxt);
      if (!stage) { if (open) err('Current Stage "' + curTxt + '" is not a stage in your Stages tab (see the Lists sheet)'); }
      else if (open && job && !job.rework && !job.custom && job.stages.length && job.stages.indexOf(stage.id) < 0) err('Stage "' + stage.label + '" is not part of the ' + job.name + ' job — pick one of its stages');
    }
    if (open && !job) err('A car still in the workshop needs a valid Last Job Type');
    const lastStageTxt = bl_S_(v.stage);
    const lastStage = lastStageTxt ? resolveStage(lastStageTxt) : null;
    if (lastStageTxt && !lastStage && !open) issue('Vehicles', row, 'warn', 'Last Stage Reached "' + lastStageTxt + '" is not a known stage — stored as typed');
    let rework = bl_yn_(v.rework);
    if (rework === null) { err('Rework? must be Yes or No'); rework = false; }
    if (rework === '') rework = !!(job && job.rework);
    let sections = [];
    if (open && rework) {
      bl_S_(v.sections).split(/[,;\/]/).map(x => x.trim()).filter(Boolean).forEach(sx => {
        const d = deptByName[sx.toLowerCase()];
        if (d) sections.push(d); else err('Section "' + sx + '" is not a department in your Stages tab');
      });
      if (!bl_S_(v.complaint)) issue('Vehicles', row, 'warn', 'Rework car without a complaint');
    }
    let visits = bl_num_(v.visits), reworks = bl_num_(v.reworks);
    if (bl_S_(v.visits) && visits === null) err('Total Visits must be a number');
    if (bl_S_(v.reworks) && reworks === null) err('Rework Count must be a number');
    const email = bl_S_(v.email);
    if (email && !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(email)) err('Owner Email "' + email + '" does not look like an email address');
    const hold = bl_yn_(v.onHold);
    if (hold === null) err('On Hold? must be Yes or No');
    const est = bl_S_(v.estHours);
    if (est && (bl_num_(est) === null)) err('Stage Estimate (hours) must be a whole number');
    if (bad) { sum.vehicles.error++; return; }

    const exists = key in vhIdx;
    if (exists && !overwrite) { sum.vehicles.skip++; issue('Vehicles', row, 'info', regRaw + ' is already in Vehicle History — skipped'); return; }
    if (open && !received) issue('Vehicles', row, 'warn', 'Date Received is blank — today is used');
    planV.push({
      row: row, key: key, exists: exists, idx: vhIdx[key], open: open, reg: regRaw,
      owner: bl_S_(v.owner), phone: bl_S_(v.phone), email: email,
      visits: visits === null ? 1 : visits, reworks: reworks === null ? (rework ? 1 : 0) : reworks,
      // a car still in the workshop is "seen today" so it comes back to the foreman's list
      firstSeen: open ? (received || firstSeen || today) : (firstSeen || lastSeen || received || ''),
      lastSeen: open ? today : (lastSeen || firstSeen || received || ''),
      jobType: job ? job.id : jobTxt, stage: open ? stage.id : (lastStage ? lastStage.id : lastStageTxt),
      desc: bl_S_(v.job), collected: collected, collectedAt: collected ? (collectedAt || lastSeen || '') : '',
      received: received || today, job: job, curStage: stage, rework: rework, sections: sections,
      complaint: bl_S_(v.complaint), custodian: bl_S_(v.custodian), est: est, onHold: hold === true,
      holdWhy: bl_S_(v.holdWhy), billing: bl_S_(v.billing), charged: bl_S_(v.charged)
    });
    sum.vehicles[exists ? 'update' : 'add']++;
    if (open) sum.vehicles.open++;
  });

  // ── Estimates ──────────────────────────────────────────────────────
  const jcRows = readTab('Job Costing'); const jcIdx = {};
  jcRows.forEach((r, i) => { const k = bl_reg_(r[0]); if (k && !(k in jcIdx)) jcIdx[k] = i; });
  const planE = [], seenE = {};
  (data.estimates || []).forEach(e => {
    const row = e.row, key = bl_reg_(e.reg);
    if (!key) { issue('Estimates', row, 'error', 'Reg # is missing'); sum.estimates.error++; return; }
    if (seenE[key]) { issue('Estimates', row, 'error', 'Reg ' + bl_S_(e.reg).toUpperCase() + ' is also on row ' + seenE[key] + ' — one estimate per car'); sum.estimates.error++; return; }
    seenE[key] = row;
    const amt = bl_num_(e.amount);
    if (amt === null || amt < 0) { issue('Estimates', row, 'error', 'Estimate Vehicle Cost must be a number (e.g. 1250.50)'); sum.estimates.error++; return; }
    const at = bl_date_(e.setAt);
    if (at === null) { issue('Estimates', row, 'error', 'Set At is not a date — use yyyy-mm-dd hh:mm'); sum.estimates.error++; return; }
    if (!knownRegs[key]) issue('Estimates', row, 'warn', bl_S_(e.reg).toUpperCase() + ' is not on the Vehicles sheet or in Vehicle History');
    const exists = key in jcIdx;
    if (exists && !overwrite) { sum.estimates.skip++; issue('Estimates', row, 'info', bl_S_(e.reg).toUpperCase() + ' already has an estimate — skipped'); return; }
    planE.push({ row: row, key: key, exists: exists, idx: jcIdx[key], reg: bl_S_(e.reg).toUpperCase(), amount: amt,
      setBy: bl_S_(e.setBy) || 'Backlog import', setAt: at ? at.d + ' ' + (at.t || '00:00') : nowStamp });
    sum.estimates[exists ? 'update' : 'add']++;
  });

  // ── Cost entries and payments (line items: never added twice) ──────
  const occ = (rows, keyFn) => { const m = {}; rows.forEach(r => { const k = keyFn(r); m[k] = (m[k] || 0) + 1; }); return m; };
  const costKeyOf = (reg, cat, desc, amt, d, t) => [bl_reg_(reg), bl_S_(cat).toLowerCase(), bl_S_(desc).toLowerCase(), Number(amt), d, t].join('|');
  const existingCost = occ(readTab('Cost Entries'), r => costKeyOf(r[0], r[1], r[2], r[3], dateStr(r[6]), timeStr(r[7])));
  const fileCost = {}, planC = [];
  (data.costs || []).forEach(c => {
    const row = c.row;
    const amt = bl_num_(c.amount), d = bl_date_(c.date), t = bl_time_(c.time);
    if (!bl_reg_(c.reg)) { issue('Cost Entries', row, 'error', 'Reg # is missing'); sum.costs.error++; return; }
    if (!bl_S_(c.category)) { issue('Cost Entries', row, 'error', 'Category is missing'); sum.costs.error++; return; }
    if (amt === null) { issue('Cost Entries', row, 'error', 'Amount must be a number'); sum.costs.error++; return; }
    if (d === null || t === null) { issue('Cost Entries', row, 'error', 'Date must be yyyy-mm-dd and Time hh:mm'); sum.costs.error++; return; }
    if (!d) issue('Cost Entries', row, 'warn', 'Date is blank — today is used (this affects as-at views)');
    if (!knownRegs[bl_reg_(c.reg)]) issue('Cost Entries', row, 'warn', bl_S_(c.reg).toUpperCase() + ' is not on the Vehicles sheet or in Vehicle History');
    const dd = d ? d.d : today, tt = t || '00:00';
    const k = costKeyOf(c.reg, c.category, c.description, amt, dd, tt);
    fileCost[k] = (fileCost[k] || 0) + 1;
    if (fileCost[k] <= (existingCost[k] || 0)) { sum.costs.skip++; return; }
    planC.push([bl_S_(c.reg).toUpperCase(), bl_S_(c.category), bl_S_(c.description), amt, bl_S_(c.by) || 'Backlog import', bl_S_(c.role), dd, tt]);
    sum.costs.add++;
  });
  const payKeyOf = (reg, amt, method, ref, d, t) => [bl_reg_(reg), Number(amt), bl_S_(method).toLowerCase(), bl_S_(ref).toLowerCase(), d, t].join('|');
  const existingPay = occ(readTab('Payments'), r => payKeyOf(r[0], r[1], r[2], r[3], dateStr(r[6]), timeStr(r[7])));
  const filePay = {}, planP = [];
  (data.payments || []).forEach(p => {
    const row = p.row;
    const amt = bl_num_(p.amount), d = bl_date_(p.date), t = bl_time_(p.time);
    if (!bl_reg_(p.reg)) { issue('Payments', row, 'error', 'Reg # is missing'); sum.payments.error++; return; }
    if (amt === null || amt <= 0) { issue('Payments', row, 'error', 'Amount must be a number above zero'); sum.payments.error++; return; }
    if (d === null || t === null) { issue('Payments', row, 'error', 'Date must be yyyy-mm-dd and Time hh:mm'); sum.payments.error++; return; }
    if (!d) issue('Payments', row, 'warn', 'Date is blank — today is used');
    if (!knownRegs[bl_reg_(p.reg)]) issue('Payments', row, 'warn', bl_S_(p.reg).toUpperCase() + ' is not on the Vehicles sheet or in Vehicle History');
    const dd = d ? d.d : today, tt = t || '00:00', method = bl_S_(p.method) || 'Other';
    const k = payKeyOf(p.reg, amt, method, p.reference, dd, tt);
    filePay[k] = (filePay[k] || 0) + 1;
    if (filePay[k] <= (existingPay[k] || 0)) { sum.payments.skip++; return; }
    planP.push([bl_S_(p.reg).toUpperCase(), amt, method, bl_S_(p.reference), bl_S_(p.by) || 'Backlog import', bl_S_(p.role), dd, tt]);
    sum.payments.add++;
  });

  // ── Invoices ───────────────────────────────────────────────────────
  const rvRows = readTab('Revenue'); const rvIdx = {};
  rvRows.forEach((r, i) => { const k = bl_reg_(r[0]); if (k && !(k in rvIdx)) rvIdx[k] = i; });
  const planI = [], seenI = {};
  (data.invoices || []).forEach(x => {
    const row = x.row, key = bl_reg_(x.reg);
    if (!key) { issue('Invoices', row, 'error', 'Reg # is missing'); sum.invoices.error++; return; }
    if (seenI[key]) { issue('Invoices', row, 'error', 'Reg ' + bl_S_(x.reg).toUpperCase() + ' is also on row ' + seenI[key] + ' — one invoice total per car'); sum.invoices.error++; return; }
    seenI[key] = row;
    const amt = bl_num_(x.amount);
    if (amt === null || amt < 0) { issue('Invoices', row, 'error', 'Invoice Amount must be a number'); sum.invoices.error++; return; }
    const at = bl_date_(x.setAt);
    if (at === null) { issue('Invoices', row, 'error', 'Set At is not a date — use yyyy-mm-dd hh:mm'); sum.invoices.error++; return; }
    if (!knownRegs[key]) issue('Invoices', row, 'warn', bl_S_(x.reg).toUpperCase() + ' is not on the Vehicles sheet or in Vehicle History');
    const exists = key in rvIdx;
    if (exists && !overwrite) { sum.invoices.skip++; issue('Invoices', row, 'info', bl_S_(x.reg).toUpperCase() + ' already has an invoice — skipped'); return; }
    planI.push({ key: key, exists: exists, idx: rvIdx[key], prev: exists ? rvRows[rvIdx[key]][1] : '', reg: bl_S_(x.reg).toUpperCase(), amount: amt,
      ref: bl_S_(x.ref), setBy: bl_S_(x.setBy) || 'Backlog import', setAt: at ? at.d + ' ' + (at.t || '00:00') : nowStamp });
    sum.invoices[exists ? 'update' : 'add']++;
  });

  const errorCount = issues.filter(i => i.level === 'error').length;
  const out = { status: 'ok', mode: commit ? 'commit' : 'preview', summary: sum, errors: errorCount,
    issues: issues.slice(0, 400), issuesTotal: issues.length };
  if (!commit) return out;

  // ── Commit: write what passed ──────────────────────────────────────
  // Vehicle History
  let ws = vhWs;
  if (!ws && planV.length) {
    ws = ss.insertSheet('Vehicle History');
    const hdrs = ['Reg #','Owner Name','Owner Phone','Total Visits','Rework Count','First Seen','Last Seen','Last Job Type','Last Stage Reached','Last Job Description','Collected','Collected At','Lifetime Stage Events','Lifetime Sign-offs','Owner Email'];
    ws.appendRow(hdrs); formatHeaderRow(ws, 1, hdrs.length);
  } else if (planV.length) {
    vhEnsureEmailHeader_(ws);
  }
  const vhRow = p => [p.reg, p.owner, p.phone, p.visits, p.reworks, p.firstSeen, p.lastSeen, p.jobType, p.stage, p.desc, p.collected ? 'Yes' : 'No', p.collectedAt];
  planV.filter(p => p.exists).forEach(p => {
    const ex = vhRows[p.idx];
    const cur = vhRow(p);
    // keep what is already known when the template leaves a cell blank
    if (!p.owner) cur[1] = ex[1]; if (!p.phone) cur[2] = ex[2];
    ws.getRange(p.idx + 2, 1, 1, 12).setValues([cur]);
    if (p.email) ws.getRange(p.idx + 2, 15).setValue(p.email);
  });
  const newV = planV.filter(p => !p.exists);
  if (newV.length) {
    const start = ws.getLastRow() + 1;
    const need = start + newV.length - 1 - ws.getMaxRows();
    if (need > 0) ws.insertRowsAfter(ws.getMaxRows(), need);
    ws.getRange(start, 3, newV.length, 1).setNumberFormat('@');   // keep the phone's leading 0
    appendRows_(ws, newV.map(p => vhRow(p).concat(['', '', p.email])));
  }

  // Cars still in the workshop: events + rework details so they show on the pipeline and restore on the form
  planV.filter(p => p.open).forEach(p => {
    const label = id => (stageById[id] || {}).label || id;
    const log = [];
    if (p.rework) {
      const seen = {};
      p.sections.forEach(d => (d.stages || []).forEach(sid => { if (sid !== p.curStage.id && !seen[sid] && stageById[sid] && stageById[sid].active) { seen[sid] = true; log.push({ time: '08:00', day: p.received, event: 'Rework section: ' + d.name + ' (backlog import)', stage: sid, stageLabel: label(sid) }); } }));
    }
    if (p.onHold) log.push({ time: '08:00', day: p.received, event: 'Placed on hold — awaiting spares' + (p.holdWhy ? ' (' + p.holdWhy + ')' : ''), stage: p.curStage.id, stageLabel: label(p.curStage.id) });
    log.push({ time: '08:00', day: p.received, event: 'Backlog import: now at ' + label(p.curStage.id), stage: p.curStage.id, stageLabel: label(p.curStage.id) });
    const car = {
      reg: p.reg, ownerName: p.owner, ownerPhone: p.phone, jobType: p.jobType, isRework: p.rework,
      currentStageId: p.curStage.id, statusLog: log, signoffs: {}, onHold: p.onHold, holdSupplier: p.holdWhy, holdEstimate: '',
      stageCustodians: p.custodian ? (function () { const o = {}; o[p.curStage.id] = p.custodian; return o; })() : {},
      stageEstimates: p.est ? (function () { const o = {}; o[p.curStage.id] = p.est; return o; })() : {},
      collected: false, reworkComplaint: p.complaint, reworkSections: p.sections.map(d => d.name),
      billingOutcome: p.billing, billingAmount: p.charged
    };
    const pk = { day_id: 'backlog-' + p.key, date: p.received, vehicles: [car] };
    writeStageTransitions(ss, pk);
    if (p.rework) writeReworkLog(ss, pk);
  });

  // Estimates (first figure stays the "original")
  if (planE.length) {
    const jc = getOrCreateJobCostingSheet(ss);
    planE.filter(p => p.exists).forEach(p => {
      const ex = jc.getRange(p.idx + 2, 1, 1, 11).getValues()[0];
      const had = parseFloat(ex[1]) || 0;
      const orig = (ex[8] === '' || ex[8] == null) ? had : ex[8];
      const origAt = (ex[9] === '' || ex[9] == null) ? (ex[3] instanceof Date ? Utilities.formatDate(ex[3], tz, 'yyyy-MM-dd HH:mm') : ex[3]) : ex[9];
      const revs = (parseInt(ex[10]) || 0) + (had !== p.amount ? 1 : 0);
      jc.getRange(p.idx + 2, 1, 1, 4).setValues([[p.reg, p.amount, p.setBy, p.setAt]]);
      jc.getRange(p.idx + 2, 9, 1, 3).setValues([[orig, origAt, revs]]);
    });
    appendRows_(jc, planE.filter(p => !p.exists).map(p => [p.reg, p.amount, p.setBy, p.setAt, 'No', '', '', '', p.amount, p.setAt, 0]));
  }
  if (planC.length) appendRows_(getOrCreateCostEntriesSheet(ss), planC);
  if (planP.length) appendRows_(getOrCreatePaymentsSheet(ss), planP);
  if (planI.length) {
    const rv = getOrCreateRevenueSheet(ss);
    planI.filter(p => p.exists).forEach(p => rv.getRange(p.idx + 2, 1, 1, 6).setValues([[p.reg, p.amount, p.ref, p.setBy, p.setAt, p.prev]]));
    appendRows_(rv, planI.filter(p => !p.exists).map(p => [p.reg, p.amount, p.ref, p.setBy, p.setAt, '']));
  }

  // One log line per commit so the import can be traced
  let lg = ss.getSheetByName('Import Log');
  if (!lg) { lg = ss.insertSheet('Import Log'); const h = ['When','Vehicles added','Vehicles updated','Open cars','Estimates','Cost entries','Invoices','Payments','Skipped (already there)','Rows with errors']; lg.appendRow(h); formatHeaderRow(lg, 1, h.length); }
  lg.appendRow([nowStamp, sum.vehicles.add, sum.vehicles.update, sum.vehicles.open, sum.estimates.add + sum.estimates.update, sum.costs.add,
    sum.invoices.add + sum.invoices.update, sum.payments.add,
    sum.vehicles.skip + sum.estimates.skip + sum.costs.skip + sum.invoices.skip + sum.payments.skip,
    sum.vehicles.error + sum.estimates.error + sum.costs.error + sum.invoices.error + sum.payments.error]);
  return out;
}

// ═══════════════════════════════════════════════════════════════════════
// NIGHTLY BACKUP — a dated copy of the whole Google Sheet goes into a Drive
// folder, older copies are deleted after "Backup Keep Days" (default 90), and
// the workbook is emailed (as .xlsx) to "Backup Emails" (default: Management
// Emails). Runs from a daily trigger (setupBackupTrigger) and from the
// "Back up now" button on the Backlog Import page.
// Config sheet settings (all optional): Backup Emails, Backup Keep Days, Backup Hour.
// ═══════════════════════════════════════════════════════════════════════
function backupFolder_(wn) {   // wn already carries the [STAGING] tag on a staging sheet
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('BACKUP_FOLDER_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (ignore) {} }
  const name = 'TTW Backups - ' + wn;
  const it = DriveApp.getFoldersByName(name);
  const f = it.hasNext() ? it.next() : DriveApp.createFolder(name);
  props.setProperty('BACKUP_FOLDER_ID', f.getId());
  return f;
}

function runBackup_(manual) {
  const cfg = getConfig();
  const wn = (cfg['Workshop Name'] || 'Workshop') + (isStaging_() ? ' [STAGING]' : '');
  const tz = Session.getScriptTimeZone();
  const keep = Math.max(7, parseInt(cfg['Backup Keep Days'] || '90', 10) || 90);
  const now = new Date();
  const prefix = wn + ' backup ';
  const name = prefix + Utilities.formatDate(now, tz, 'yyyy-MM-dd HHmm');
  const res = { at: Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm'), manual: !!manual, name: name, pruned: 0, emailed: false, attached: false };
  const folder = backupFolder_(wn);
  const copy = DriveApp.getFileById(getSheetId_()).makeCopy(name, folder);
  res.url = copy.getUrl(); res.folderUrl = folder.getUrl();

  // delete copies older than the retention window (only files that carry our own name prefix)
  const cutoff = Utilities.formatDate(new Date(now.getTime() - keep * 24 * 3600 * 1000), tz, 'yyyy-MM-dd');
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next(), nm = f.getName();
    if (nm.indexOf(prefix) !== 0) continue;
    const m = nm.match(/(\d{4}-\d{2}-\d{2})/);
    if (m && m[1] < cutoff) { f.setTrashed(true); res.pruned++; }
  }

  const to = (cfg['Backup Emails'] || cfg['Management Emails'] || '').split(',').map(e => e.trim()).filter(Boolean);
  if (to.length) {
    let blob = null;
    try {
      const r = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + getSheetId_() + '/export?format=xlsx',
        { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) { blob = r.getBlob().setName(name + '.xlsx'); }
    } catch (ignore) {}
    const attach = blob && blob.getBytes().length < 20 * 1024 * 1024;
    sendMail_({
      to: to.join(','), subject: wn + ' — ' + (manual ? 'manual' : 'nightly') + ' backup ' + Utilities.formatDate(now, tz, 'yyyy-MM-dd'),
      htmlBody: '<p>A backup of the ' + wn + ' workshop sheet was saved.</p>' +
        '<p><a href="' + res.url + '">Open the Drive copy</a> · <a href="' + res.folderUrl + '">Backup folder</a> (copies older than ' + keep + ' days are deleted automatically).</p>' +
        '<p>' + (attach ? 'The workbook is attached as an Excel file.' : 'The workbook was too large to attach — use the Drive copy.') + '</p>',
      attachments: attach ? [blob] : []
    });
    res.emailed = true; res.attached = !!attach;
  }
  PropertiesService.getScriptProperties().setProperty('ttw_last_backup', JSON.stringify(res));
  return res;
}

function nightlyBackup() {
  try { runBackup_(false); }
  catch (err) {
    console.error('nightlyBackup failed:', err);
    try {
      const cfg = getConfig();
      const to = (cfg['Backup Emails'] || cfg['Management Emails'] || '').split(',').map(e => e.trim()).filter(Boolean);
      if (to.length) sendMail_({ to: to.join(','), subject: (cfg['Workshop Name'] || 'Workshop') + ' — BACKUP FAILED',
        body: 'The nightly backup did not complete: ' + err + '\n\nOpen the Apps Script project (write script) and run nightlyBackup once to see the error, or re-run setupBackupTrigger.' });
    } catch (ignore) {}
  }
}

// Run once from the Apps Script editor: grants Drive/Email access, sets the nightly trigger, and takes a first backup.
function setupBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'nightlyBackup') ScriptApp.deleteTrigger(t); });
  const hour = Math.min(23, Math.max(0, parseInt(getConfig()['Backup Hour'] || '23', 10) || 23));
  ScriptApp.newTrigger('nightlyBackup').timeBased().everyDays(1).atHour(hour).create();
  const r = runBackup_(true);
  Logger.log('Nightly backup set for ' + hour + ':00. First copy: ' + r.url);
  return r;
}

// ═══════════════════════════════════════════════════════════════════════
// STAGING SAFETY — set Config "Environment" = staging on a practice copy of
// the sheet. All email then goes only to Config "Test Email" (or is dropped if
// that is blank), subjects get a [STAGING] prefix, backups use their own folder
// name, and stagingAnonymise() can scrub phone numbers copied from production.
// ═══════════════════════════════════════════════════════════════════════
function isStaging_() { return /^stag/i.test((getConfig()['Environment'] || '').toString().trim()); }

// Every email in the system goes through here.
function sendMail_(opts) {
  if (isStaging_()) {
    const cfg = getConfig();
    const test = (cfg['Test Email'] || '').toString().trim();
    if (!test) { console.log('STAGING: email not sent (set "Test Email" in Config):', opts.subject); return false; }
    const o = {};
    Object.keys(opts).forEach(k => { if (k !== 'cc' && k !== 'bcc') o[k] = opts[k]; });
    const was = (opts.to || '').toString();
    o.to = test;
    o.subject = '[STAGING] ' + (opts.subject || '');
    if (o.htmlBody) o.htmlBody = '<p><i>Staging copy — would have gone to: ' + was + '</i></p>' + o.htmlBody;
    else o.body = 'Staging copy — would have gone to: ' + was + '\n\n' + (o.body || '');
    MailApp.sendEmail(o);
    return true;
  }
  MailApp.sendEmail(opts);
  return true;
}

// Run once on the STAGING script after copying production data. Refuses to run unless Config says Environment = staging.
function stagingAnonymise() {
  if (!isStaging_()) throw new Error('Not a staging sheet: set Config "Environment" to staging first.');
  const ss = getSheet(), fake = '0770000000';
  let cells = 0;
  ss.getSheets().forEach(ws => {
    const lr = ws.getLastRow(), lc = ws.getLastColumn();
    if (lr < 2 || lc < 1) return;
    const vals = ws.getDataRange().getValues();
    // header row = first of the first 3 rows that holds a recognisable heading
    let h = 0; for (let i = 0; i < Math.min(3, vals.length); i++) { if (vals[i].some(c => /phone|email|whatsapp|payload|reg #/i.test((c || '').toString()))) { h = i; break; } }
    vals[h].forEach((head, c) => {
      const t = (head || '').toString();
      const isPhone = /phone/i.test(t), isEmail = /e-?mail/i.test(t) && !/^to$/i.test(t), isLink = /whatsapp link/i.test(t), isPayload = /^payload/i.test(t);
      if (!isPhone && !isEmail && !isLink && !isPayload) return;
      const rng = ws.getRange(h + 2, c + 1, vals.length - h - 1, 1);
      const col = rng.getValues().map(r => {
        const v = r[0]; if (v === '' || v === null) return [v];
        cells++;
        if (isPhone) return [fake];
        if (isEmail) return ['customer@example.invalid'];
        if (isLink) return [''];
        return [v.toString().replace(/("(?:ownerPhone|phone)"\s*:\s*")[^"]*(")/g, '$1' + fake + '$2').replace(/("ownerEmail"\s*:\s*")[^"]*(")/g, '$1customer@example.invalid$2')];
      });
      if (isPhone) rng.setNumberFormat('@');
      rng.setValues(col);
    });
  });
  // Email Log: the addresses customers were emailed on production are not in a staging copy's log, but scrub the column anyway
  const el = ss.getSheetByName('Email Log');
  if (el && el.getLastRow() > 1) { const n = el.getLastRow() - 1; el.getRange(2, 3, n, 1).setValues(Array.from({ length: n }, () => ['customer@example.invalid'])); cells += n; }
  Logger.log('Scrubbed ' + cells + ' cells. Also change every PIN in the Config and Staff tabs, and check Management Emails.');
  return cells;
}

// ═══════════════════════════════════════════════════════════════════════
// CUSTOMER EMAIL — the "Email customer" button next to "WhatsApp customer".
// The form sends only: token, reg, owner, job, kind (stage|hold|resume|rework),
// stage, holdLabel, to, sent_by. The message text is built HERE from the same
// wording as the WhatsApp messages (stage wording = Stages sheet "Customer Message"),
// so the form cannot be used to send free text. Limits: 3 emails per car per day,
// Google's daily quota, optional Config switch "Customer Emails" = off.
// Every send is written to the "Email Log" tab.
// ═══════════════════════════════════════════════════════════════════════
const EMAIL_LOG_HEADERS_ = ['When','Reg #','To','Kind','Stage','Subject','Sent By','Status','Key'];
const EMAIL_PER_CAR_DAY_ = 3;

function getEmailLogSheet_(ss) {
  let ws = ss.getSheetByName('Email Log');
  if (!ws) {
    ws = ss.insertSheet('Email Log');
    ws.getRange(1, 1, 1, EMAIL_LOG_HEADERS_.length).setValues([EMAIL_LOG_HEADERS_])
      .setFontWeight('bold').setBackground('#1A3C5E').setFontColor('#ffffff');
    ws.setFrozenRows(1);
  }
  return ws;
}
function emailClean_(v, max) { return (v === null || v === undefined ? '' : v.toString()).replace(/[\u0000-\u001f\u007f]+/g, ' ').trim().substring(0, max); }
function emailEsc_(t) { return t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function emailHtml_(text, wn, reg) {
  const body = emailEsc_(text).replace(/\*([^*\n]+)\*/g, '<b>$1</b>').replace(/\n/g, '<br>');
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.55;color:#202124;max-width:560px">' +
    '<p>' + body + '</p>' +
    '<hr style="border:none;border-top:1px solid #dadce0;margin:18px 0 10px">' +
    '<p style="font-size:12px;color:#5f6368">' + emailEsc_(wn) + ' &middot; vehicle ' + emailEsc_(reg) + '</p></div>';
}

function sendCustomerEmail_(ss, data) {
  const cfg = getConfig();
  if (!formTokenOk_(bl_S_(data.token))) return { status: 'error', message: 'Invalid form token' };
  if (/^(off|no|false|0)$/i.test(cfg['Customer Emails'] || '')) return { status: 'error', message: 'Customer emails are switched off for this workshop (Config: Customer Emails).' };
  const to = emailClean_(data.to, 120);
  if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(to)) return { status: 'error', message: 'That email address does not look right.' };
  const reg = emailClean_(data.reg, 15).toUpperCase();
  if (!/^[A-Z0-9 \-]{2,15}$/.test(reg)) return { status: 'error', message: 'Missing or invalid registration number.' };
  const kind = emailClean_(data.kind, 12);
  const g = getGarageConfig_(false);
  const wn = g.settings.name;
  const owner = emailClean_(data.owner, 60) || 'valued customer';
  const job = emailClean_(data.job, 120) || '—';
  const tz = Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  let stageId = emailClean_(data.stage, 40), text = '';
  if (kind === 'stage') {
    const st = g.stages.filter(x => x.id === stageId)[0];
    if (!st || !st.customerMsg) return { status: 'error', message: 'This stage has no customer message.' };
    text = st.customerMsg.replace(/\{customer\}/g, owner).replace(/\{owner\}/g, owner).replace(/\{reg\}/g, reg)
      .replace(/\{job\}/g, job).replace(/\{workshop\}/g, wn).replace(/\{stage\}/g, st.label).replace(/\{date\}/g, emailClean_(data.date, 12) || today);
  } else if (kind === 'rework') {
    stageId = '';
    text = 'Hello ' + owner + ', we acknowledge receipt of your vehicle *' + reg + '* at ' + wn + ' and are attending to your concerns. Our team is working to resolve this and we will keep you updated on progress. Thank you for your patience.';
  } else if (kind === 'hold') {
    stageId = '';
    const lbl = emailClean_(data.holdLabel, 60) || 'a period of time';
    text = 'Hello ' + owner + ', we wish to advise that your vehicle *' + reg + '* at ' + wn + ' has been placed on hold awaiting the delivery of spare parts. The process should take approximately ' + lbl + ' and we will keep you posted. Thank you for doing business with us.';
  } else if (kind === 'resume') {
    stageId = '';
    text = 'Hello ' + owner + ', good news! The spare parts for your vehicle *' + reg + '* at ' + wn + ' have arrived and work has resumed. We will keep you updated on progress. Thank you for your patience.';
  } else return { status: 'error', message: 'Unknown message type.' };

  const subject = wn + ': update on vehicle ' + reg;
  const key = [reg.replace(/\s+/g, ''), kind, stageId, today].join('|');
  const ws = getEmailLogSheet_(ss);
  const last = ws.getLastRow();
  const rows = last > 1 ? ws.getRange(Math.max(2, last - 999), 1, Math.min(1000, last - 1), 9).getValues() : [];
  const dstr = v => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : (v || '').toString().substring(0, 10);
  let perCar = 0, same = null;
  rows.forEach(r => {
    if (dstr(r[0]) !== today || (r[7] || '').toString().indexOf('Sent') !== 0) return;
    if ((r[1] || '').toString().toUpperCase().replace(/\s+/g, '') === reg.replace(/\s+/g, '')) perCar++;
    if ((r[8] || '').toString() === key) same = r;
  });
  if (same && !data.resend) {
    const w = same[0] instanceof Date ? Utilities.formatDate(same[0], tz, 'HH:mm') : (same[0] || '').toString().substring(11, 16);
    return { status: 'ok', duplicate: true, at: w };
  }
  if (perCar >= EMAIL_PER_CAR_DAY_) return { status: 'error', message: 'Already emailed this customer ' + EMAIL_PER_CAR_DAY_ + ' times today.' };
  try { if (MailApp.getRemainingDailyQuota() < 1) return { status: 'error', message: 'The daily email limit has been reached. Try again tomorrow.' }; } catch (ignore) {}

  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  const by = emailClean_(data.sent_by, 40);
  let status = 'Sent';
  try {
    const sent = sendMail_({ to: to, subject: subject, body: text.replace(/\*/g, ''), htmlBody: emailHtml_(text, wn, reg),
      name: wn, replyTo: (cfg['Reply-To Email'] || '').trim() || undefined });
    if (sent === false) status = 'Not sent (staging: no Test Email found in this sheet\'s Config)';
  } catch (err) {
    ws.appendRow([stamp, reg, to, kind, stageId, subject, by, 'Failed: ' + emailClean_(err, 120), key]);
    return { status: 'error', message: 'The email could not be sent: ' + emailClean_(err, 120) };
  }
  ws.appendRow([stamp, reg, to, kind, stageId, subject, by, status, key]);
  if (status !== 'Sent') return { status: 'error', message: status };
  return { status: 'ok', sent: true, at: stamp.substring(11, 16) };
}
