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
    'Working Days','Senior Chargehand Role'
  ];

  data.forEach(row => {
    const key = (row[0]||'').toString().trim();
    const val = (row[1]||'').toString().trim();
    if (key && val && VALID_KEYS.includes(key)) cfg[key] = val;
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
  const person = personnel.find(p => p.name === name && p.pin === pin);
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
function doGet(e) {
  try {
    const params = e.parameter || {};
    const action = params.action || '';
    const ss = getSheet();

    if (action === 'set_estimate')   return handleSetEstimate(ss, params);
    if (action === 'log_cost_entry') return handleLogCostEntry(ss, params);
    if (action === 'approve_budget') return handleApproveBudget(ss, params);
    if (action === 'set_invoice')    return handleSetInvoice(ss, params);
    if (action === 'log_payment')    return handleLogPayment(ss, params);

    return jsonOut({ ok:false, error:'Unknown action' });
  } catch (err) {
    return jsonOut({ ok:false, error: err.toString() });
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
    const data = JSON.parse(e.postData.contents);

    // One write at a time. Two phones (or a retry arriving while the first
    // attempt is still running) would otherwise delete and re-append each
    // other's rows for the same day.
    lock = LockService.getScriptLock();
    if (!lock.tryLock(30000)) return reply({ status: 'busy' });

    // Ignore an older copy of a day that arrives after a newer one
    // (a delayed retry from a phone that had lost signal).
    // Reception → workshop handoff (small, separate from the daily report)
    if (data.action === 'incoming_submit' || data.action === 'incoming_accept') {
      const r = data.action === 'incoming_submit' ? incomingSubmit_(getSheet(), data) : incomingAccept_(getSheet(), data);
      SpreadsheetApp.flush();
      return reply(r);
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
    return reply({ status: 'error', message: err.toString() });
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
      'Lifetime Stage Events','Lifetime Sign-offs'
    ];
    ws.appendRow(hdrs);
    formatHeaderRow(ws, 1, hdrs.length);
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
      while (ex.length < 14) ex.push('');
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
        mergeSegs_(prevSO,   `[${data.date}] `, signoffStr.join(' || '), false)
      ];
      for (let c = 0; c < 14; c++) ex[c] = upd[c];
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
        mergeSegs_('', `[${data.date}] `, signoffStr.join(' || '), false)
      ]);
    }
  });

  // One write for the span of updated rows, one write for all new rows
  if (minChanged > 0) {
    const block = allData.slice(minChanged, maxChanged + 1).map(r => r.slice(0, 14));
    ws.getRange(minChanged + 1, 1, block.length, 14).setValues(block);
  }
  appendRows_(ws, newRows);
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
    try { MailApp.sendEmail(email, subject, body); } catch(err) { console.error('Email failed:', email, err); }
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
