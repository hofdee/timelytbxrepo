// ═══ Practice data: a small garage with a few weeks of history, built by feeding the REAL scripts ═══
const DEMO_PINS = { dashboard: '1234', finance: '5678', hr: '9012' };
function dayStr(off) { const d = new Date(); d.setDate(d.getDate() + off); return fmtDate(d, TZ, 'yyyy-MM-dd'); }
function stamp(off, hhmm) { return new Date(dayStr(off) + 'T' + hhmm + ':00'); }
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function addMin(hhmm, m) { const [h, mi] = hhmm.split(':').map(Number); const t = h * 60 + mi + m; return pad2(Math.floor(t / 60) % 24) + ':' + pad2(t % 60); }

function seedWorkbook(TEMPLATE, BACK) {
  // 1. blank garage from the template, then give it a demo identity
  WB.sheets = []; WB.props = {};
  TEMPLATE.forEach(t => { WB.sheets.push(new Sheet(WB, t.name, JSON.parse(JSON.stringify(t.rows)))); });
  const cfg = WB.getSheetByName('Config');
  const setCfg = (k, v) => { cfg.g.forEach(r => { if (r[0] === k) r[1] = v; }); };
  setCfg('Workshop Name', 'Demo Auto Garage'); setCfg('Form Access Token', 'DEMO');
  setCfg('Management Emails', ''); setCfg('Ops Team Emails', ''); setCfg('Country Dialing Code', '263');
  const g = BACK.read.getGarageConfig_(true);
  const stageById = {}; g.stages.forEach(s => { stageById[s.id] = s; });
  const jobById = {}; g.jobTypes.forEach(j => { jobById[j.id] = j; });
  // staff directory from Config
  const staff = []; let inStaff = false;
  cfg.g.forEach(r => {
    if (r[0] === 'STAFF & SIGN-OFF PERSONNEL') { inStaff = true; return; }
    if (r[0] === 'FINANCE PERSONNEL') inStaff = false;
    if (inStaff && r[0] && r[0] !== 'Name' && r[2] && String(r[0]).length < 40 && r[1]) staff.push({ name: r[0], role: r[2], dept: r[3] });
  });
  const nameOfRole = role => (staff.find(s => s.role === role) || {}).name || role;
  const attendanceFor = dayOff => staff.map((s, i) => ({ name: s.name, role: s.role, present: !((i + dayOff + 20) % 11 === 0) }));

  // 2. the cars
  const CARS = [
    // collected (finished) jobs
    { reg: 'DEM 1021', owner: 'T. Moyo', job: 'respray', desc: 'Toyota Hilux — bumper and bonnet respray', start: -13, steps: [[-13,0],[-13,1],[-12,2],[-11,3],[-10,4],[-9,5],[-9,6],[-9,7],[-9,8]], collect: -9 },
    { reg: 'DEM 1034', owner: 'R. Ncube', job: 'accident', desc: 'Mazda 3 — front-end collision repair', start: -12, steps: [[-12,0],[-12,1],[-11,2],[-9,3],[-8,4],[-7,5],[-6,6],[-6,7],[-6,8],[-5,9],[-5,10],[-5,11]], collect: -5 },
    { reg: 'DEM 1047', owner: 'P. Dube', job: 'full_pb', desc: 'Ford Ranger — rear quarter panel and paint', start: -11, steps: [[-11,0],[-11,1],[-10,2],[-8,3],[-6,4],[-5,5],[-4,6],[-4,7],[-3,8],[-3,9]], collect: -3 },
    { reg: 'DEM 1052', owner: 'S. Banda', job: 'mech', desc: 'VW Polo — clutch replacement', start: -10, steps: [[-10,0],[-10,1],[-9,2],[-8,3],[-8,4],[-8,5]], collect: -8 },
    { reg: 'DEM 1066', owner: 'L. Sibanda', job: 'detail', desc: 'Honda Fit — full detail', start: -9, steps: [[-9,0],[-9,1],[-9,2],[-8,3],[-8,4]], collect: -8 },
    { reg: 'DEM 1073', owner: 'K. Mutasa', job: 'full_pb', desc: 'Nissan Navara — side panel and respray', start: -8, steps: [[-8,0],[-8,1],[-7,2],[-6,3],[-5,4],[-4,5],[-3,6],[-2,7],[-1,8],[-1,9]], collect: -1 },
    { reg: 'DEM 1088', owner: 'N. Phiri', job: 'respray', desc: 'Toyota Corolla — full respray', start: -7, steps: [[-7,0],[-7,1],[-6,2],[-5,3],[-4,4],[-3,5],[-2,6],[-2,7],[-2,8]], collect: -2 },
    // a rework that came back and was collected, billing absorbed
    { reg: 'DEM 1021', owner: 'T. Moyo', job: 'rework', desc: 'Rework — paint peeling at bonnet edge', start: -4, steps: [[-4,0],[-4,1],[-3,2],[-2,3],[-2,4]], collect: -2, rework: { complaint: 'Paint peeling at the bonnet edge', sections: ['Preparation & Painting'], outcome: 'absorbed' } },
    // in the workshop today
    { reg: 'DEM 2001', owner: 'M. Zhou', job: 'accident', desc: 'Toyota Fortuner — side impact, door and quarter panel', start: -6, steps: [[-6,0],[-6,1],[-5,2],[-3,3],[-1,4]] },
    { reg: 'DEM 2014', owner: 'C. Hove', job: 'full_pb', desc: 'Mazda CX-5 — tailgate and bumper', start: -4, steps: [[-4,0],[-4,1],[-3,2],[-1,3]] },
    { reg: 'DEM 2022', owner: 'E. Mpofu', job: 'respray', desc: 'Toyota Vitz — colour change respray', start: -3, steps: [[-3,0],[-3,1],[-2,2],[-1,3],[0,4]] },
    { reg: 'DEM 2031', owner: 'D. Gumbo', job: 'mech', desc: 'Hyundai i20 — gearbox repair', start: -2, steps: [[-2,0],[-2,1],[-1,2]], hold: { from: -1, supplier: 'AutoParts Ltd', est: '3 days' } },
    { reg: 'DEM 2040', owner: 'B. Ndlovu', job: 'full_pb', desc: 'Ford Fiesta — door and wing', start: -7, steps: [[-7,0],[-7,1],[-6,2],[-5,3],[-3,4],[-2,5],[-1,6]], partial: 1 },
    { reg: 'DEM 2055', owner: 'F. Chirwa', job: 'detail', desc: 'Toyota Hiace — interior and exterior detail', start: -1, steps: [[-1,0],[-1,1],[0,2],[0,3]] },
    { reg: 'DEM 1073', owner: 'K. Mutasa', job: 'rework', desc: 'Rework — rattle from rear bumper', start: 0, steps: [[0,0],[0,1],[0,2]], rework: { complaint: 'Rattle from the rear bumper after fitting', sections: ['Fitting'] } }
  ];
  const HRS = { strip: 3, pb: 8, paint: 6, polish: 3, fit: 4, detailing: 2, mechanics: 6, road_test: 1, wash_repair: 1, wash_drivin: 1, handover: 0, reception: 0, collection: 0 };

  // Rework lists only its fixed stages plus the departments that were ticked (as the form does)
  function stagesFor(spec) {
    const fixed = jobById[spec.job].stages.slice();
    if (!spec.rework) return fixed;
    const ids = []; spec.rework.sections.forEach(n => { const d = g.departments.find(x => x.name === n); if (d) d.stages.forEach(id => { if (ids.indexOf(id) < 0) ids.push(id); }); });
    const order = g.stages.map(x => x.id);
    const mid = ids.filter(id => fixed.indexOf(id) < 0).sort((a, b) => order.indexOf(a) - order.indexOf(b));
    return fixed.slice(0, 2).concat(mid, fixed.slice(2));
  }
  function vehicleAt(spec, D) {
    const stages = stagesFor(spec);
    let idx = 0; spec.steps.forEach(([off, i]) => { if (off <= D) idx = i; });
    const collected = spec.collect != null && spec.collect <= D;
    if (collected) idx = stages.length - 1;
    const log = [{ time: '08:15', day: dayStr(spec.start), event: spec.rework ? 'Rework vehicle received' : 'Vehicle added', stage: stages[0] }];
    const signoffs = {}, stageCust = {}, stageEst = {};
    let mv = 0;
    spec.steps.forEach(([off, i], k) => {
      if (off > D || k === 0) return;
      const prev = spec.steps[k - 1][1]; if (i === prev) return;
      const t0 = addMin('09:10', 55 * (mv++ % 6));
      // sign off the stage being left
      const left = stages[prev], ls = stageById[left];
      (ls.signoffs || []).forEach(role => {
        (signoffs[left] = signoffs[left] || {})[role] = { name: nameOfRole(role), time: addMin(t0, -6), day: dayStr(off), mode: 'online' };
      });
      const to = stages[i], ts = stageById[to];
      log.push({ time: t0, day: dayStr(off), event: 'Stage complete: ' + ls.label + ' → ' + ts.label, stage: to });
      if (ts.chargehand && ts.chargehand !== 'Senior Chargehand') {
        const who = nameOfRole(ts.chargehand); stageCust[to] = who; stageEst[to] = HRS[to] || 2;
        log.push({ time: addMin(t0, 4), day: dayStr(off), event: 'Custodian: ' + who, stage: to });
      }
    });
    const cur = stages[idx], cs = stageById[cur];
    if (spec.partial && !collected && cs.signoffs && cs.signoffs.length) {
      (signoffs[cur] = signoffs[cur] || {})[cs.signoffs[0]] = { name: nameOfRole(cs.signoffs[0]), time: '10:05', day: dayStr(D), mode: 'online' };
    }
    const v = {
      id: 1, reg: spec.reg, ownerName: spec.owner, ownerPhone: '0771000' + spec.reg.slice(-3), ownerEmail: spec.owner.toLowerCase().replace(/[^a-z]/g, '') + '@example.com', jobType: spec.job, stages,
      isRework: !!spec.rework, reworkComplaint: spec.rework ? spec.rework.complaint : '', reworkSections: spec.rework ? spec.rework.sections : [],
      currentStageId: cur, job: spec.desc, custodian: stageCust[cur] || '', estimate: stageEst[cur] || '', timeSpent: '',
      stageEstimates: stageEst, stageCustodians: stageCust, statusLog: log, onHold: false, onHoldLog: [], signoffs, collapsed: true, prevVisits: []
    };
    if (spec.hold && spec.hold.from <= D) {
      v.onHold = true; v.holdSupplier = spec.hold.supplier; v.holdEstimate = spec.hold.est;
      log.push({ time: '14:20', day: dayStr(spec.hold.from), event: 'Placed on hold — awaiting spares (' + spec.hold.supplier + ') | Est: ' + spec.hold.est, stage: cur });
    }
    if (collected) {
      v.collected = true; v.collectedAt = '15:40 · ' + dayStr(spec.collect);
      if (spec.rework) { v.billingOutcome = spec.rework.outcome || 'absorbed'; v.billingAmount = ''; }
      log.push({ time: '15:40', day: dayStr(spec.collect), event: spec.rework ? 'Rework vehicle collected — Billing: ' + v.billingOutcome : 'Vehicle collected by owner', stage: cur });
    }
    return v;
  }

  // 3. one daily sync per day, exactly as the foreman's form sends it
  const startDay = Math.min(...CARS.map(c => c.start));
  for (let D = startDay; D <= 0; D++) {
    const vehicles = CARS.filter(c => c.start <= D && (c.collect == null || c.collect >= D)).map(c => vehicleAt(c, D));
    const date = dayStr(D);
    const payload = { day_id: date.replace(/-/g, '') + '_' + btoa(date).slice(0, 6), date, staff: 'Full', is_final: D < 0, vehicles, attendance: attendanceFor(D), comments: D === 0 ? '' : 'Normal day.', submitted_at: new Date(Math.min(stamp(D, '17:00').getTime(), Date.now() - 60000)).toISOString() };   // today's seed must not look newer than a device used before 17:00 (the server would call that device's save "stale")
    PINNED_NOW = D < 0 ? stamp(D, '17:00') : null;
    const r = BACK.write.doPost({ postData: { contents: JSON.stringify(Object.assign({ token: 'DEMO' }, payload)) }, parameter: {} });
    const j = JSON.parse(r.getContent()); if (j.status !== 'ok') console.warn('[demo seed] day', date, j);
  }

  // 4. finance, through the real finance actions, stamped on the right days
  const FM = { name: 'Finance Manager', pin: '1357' }, ACC = { name: 'Accountant', pin: '2468' }, DIR = { name: 'Director', pin: '4680' };
  const fin = (off, who, params) => {
    PINNED_NOW = stamp(off, '10:30');
    const out = JSON.parse(BACK.write.doGet({ parameter: Object.assign({ name: who.name, pin: who.pin }, params) }).getContent());
    if (!out.ok) console.warn('[demo seed] finance', params, out.error);
    return out;
  };
  const est = (off, reg, amount) => fin(off, FM, { action: 'set_estimate', reg, estimate: amount });
  const cost = (off, reg, category, description, amount) => fin(off, FM, { action: 'log_cost_entry', reg, category, description, amount });
  const inv = (off, reg, amount, ref) => fin(off, ACC, { action: 'set_invoice', reg, amount, ref });
  const pay = (off, reg, amount, method, reference) => fin(off, ACC, { action: 'log_payment', reg, amount, method, reference });

  est(-12, 'DEM 1021', 450); cost(-12, 'DEM 1021', 'Parts', 'Paint and primer', 160); cost(-11, 'DEM 1021', 'Labor', 'Spray painter, 2 days', 190); cost(-10, 'DEM 1021', 'Sundries', 'Masking and abrasives', 40);
  inv(-9, 'DEM 1021', 700, 'INV-1001'); pay(-9, 'DEM 1021', 400, 'Cash', 'RCT-5001'); pay(-8, 'DEM 1021', 300, 'EcoCash', 'EC-77120');

  est(-11, 'DEM 1034', 1800); cost(-10, 'DEM 1034', 'Parts', 'Bumper, grille, headlamp', 1500); cost(-8, 'DEM 1034', 'Labor', 'Panel beating', 450); cost(-6, 'DEM 1034', 'Sublet', 'Wheel alignment', 100);
  fin(-6, DIR, { action: 'approve_budget', reg: 'DEM 1034' });
  inv(-5, 'DEM 1034', 3100, 'INV-1002'); pay(-5, 'DEM 1034', 2000, 'Bank transfer', 'TRF-3321');

  est(-10, 'DEM 1047', 900); cost(-9, 'DEM 1047', 'Parts', 'Quarter panel', 420); cost(-6, 'DEM 1047', 'Labor', 'Panel beating and paint', 480); cost(-4, 'DEM 1047', 'Sundries', 'Consumables', 40);
  inv(-3, 'DEM 1047', 1500, 'INV-1003'); pay(-3, 'DEM 1047', 1500, 'Bank transfer', 'TRF-3340');

  est(-9, 'DEM 1052', 300); cost(-8, 'DEM 1052', 'Parts', 'Clutch kit', 180); cost(-8, 'DEM 1052', 'Labor', 'Fitting', 75);
  inv(-8, 'DEM 1052', 480, 'INV-1004'); pay(-8, 'DEM 1052', 480, 'Cash', 'RCT-5002');

  est(-8, 'DEM 1066', 80); cost(-8, 'DEM 1066', 'Sundries', 'Detailing products', 35); cost(-8, 'DEM 1066', 'Labor', 'Detailer', 50);
  inv(-8, 'DEM 1066', 150, 'INV-1005'); pay(-8, 'DEM 1066', 150, 'Cash', 'RCT-5003');

  est(-8, 'DEM 1073', 1200); est(-6, 'DEM 1073', 1300); cost(-6, 'DEM 1073', 'Parts', 'Side panel', 520); cost(-4, 'DEM 1073', 'Labor', 'Panel beating and paint', 560); cost(-2, 'DEM 1073', 'Sundries', 'Consumables', 160);
  inv(-1, 'DEM 1073', 1900, 'INV-1006'); inv(-1, 'DEM 1073', 2000, 'INV-1006'); pay(-1, 'DEM 1073', 1000, 'EcoCash', 'EC-78003');

  est(-7, 'DEM 1088', 600); cost(-5, 'DEM 1088', 'Parts', 'Paint', 210); cost(-3, 'DEM 1088', 'Labor', 'Spray painter', 270);
  inv(-2, 'DEM 1088', 900, 'INV-1007');

  // the rework on DEM 1021 cost money and was not charged
  cost(-3, 'DEM 1021', 'Sundries', 'Rework — paint', 35); cost(-2, 'DEM 1021', 'Labor', 'Rework — respray of bonnet edge', 40);

  // jobs still in the workshop
  est(-5, 'DEM 2001', 2400); cost(-5, 'DEM 2001', 'Parts', 'Door and quarter panel', 900); cost(-3, 'DEM 2001', 'Labor', 'Panel beating', 700); cost(-2, 'DEM 2001', 'Parts', 'Paint and lacquer', 750); cost(-1, 'DEM 2001', 'Sublet', 'Window regulator', 400);
  est(-3, 'DEM 2014', 1500); cost(-3, 'DEM 2014', 'Parts', 'Tailgate', 450); cost(-1, 'DEM 2014', 'Labor', 'Panel beating', 150);
  est(-2, 'DEM 2022', 500); cost(-2, 'DEM 2022', 'Parts', 'Paint', 180); cost(-1, 'DEM 2022', 'Labor', 'Spray painter', 120);
  est(-1, 'DEM 2031', 350); cost(-1, 'DEM 2031', 'Labor', 'Gearbox strip down', 120);
  est(-6, 'DEM 2040', 1100); cost(-5, 'DEM 2040', 'Parts', 'Door and wing', 520); cost(-2, 'DEM 2040', 'Labor', 'Panel beating and paint', 460);
  est(0, 'DEM 2055', 90); cost(0, 'DEM 2055', 'Sundries', 'Detailing products', 30); cost(0, 'DEM 2055', 'Labor', 'Detailer', 40);

  // 5. two cars waiting at the reception desk for the workshop to accept
  const waiting = [
    { reg: 'DEM 3001', owner: 'G. Tembo', job: 'full_pb', desc: 'Toyota Corolla — rear bumper and respray' },
    { reg: 'DEM 3002', owner: 'H. Ndebele', job: 'accident', desc: 'BMW 320i — front-left collision damage' }
  ];
  waiting.forEach((w, i) => {
    const stages = jobById[w.job].stages.slice(), rs = stageById['reception'];
    const signoffs = { reception: {} };
    (rs.signoffs || []).forEach(role => { signoffs.reception[role] = { name: nameOfRole(role), time: '09:0' + (3 + i), day: dayStr(0), mode: 'online' }; });
    const car = { reg: w.reg, ownerName: w.owner, ownerPhone: '0771000' + w.reg.slice(-3), customer: w.owner, phone: '0771000' + w.reg.slice(-3), ownerEmail: w.owner.toLowerCase().replace(/[^a-z]/g, '') + '@example.com', jobType: w.job, stages, isRework: false, reworkComplaint: '', reworkSections: [],
      job: w.desc, estimate: '', stageEstimates: {}, statusLog: [{ time: '09:00', day: dayStr(0), event: 'Vehicle added', stage: 'reception' }], signoffs, lastReceptionStage: 'reception' };
    PINNED_NOW = null;
    BACK.write.doPost({ parameter: {}, postData: { contents: JSON.stringify({ token: 'DEMO', action: 'incoming_submit', incoming_id: w.reg.replace(/\s/g, '') + '-DEMO' + i, received_at: new Date().toISOString(), received_by: 'Customer Service, Security Officer', car }) } });
  });
  PINNED_NOW = null;
  WB.props.demoSeeded = '1'; WB.props.demoSeedDay = dayStr(0);
}
