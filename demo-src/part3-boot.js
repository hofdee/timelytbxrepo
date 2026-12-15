// ═══ Boot: storage, backends, fetch routing, banner ═══
const READ_URL = 'https://demo.ttw.invalid/read', WRITE_URL = 'https://demo.ttw.invalid/write';
const BACK = { read: compileBackend(BACKEND_READ_SRC), write: compileBackend(BACKEND_WRITE_SRC) };
// The sample garage is dated from the day it is built; on a new day it is rebuilt so "today" is always today
if (!WB.reloadFromStorage() || WB.props.demoSeeded !== '1' || WB.props.demoSeedDay !== dayStr(0)) {
  Object.keys(REAL_LS).filter(k => k.indexOf(DEMO_NS) === 0).forEach(k => REAL_LS.removeItem(k));
  seedWorkbook(SEED_TEMPLATE, BACK); WB.save();
}
// point the pages at the practice server
const P = (k, v) => { if (!storageApi.getItem(k)) storageApi.setItem(k, v); };
storageApi.setItem('ttw_dashUrl', READ_URL); storageApi.setItem('ttw_sheetUrl', WRITE_URL); storageApi.setItem('ttw_formToken', 'DEMO');
const wantRole = qs.get('role'); if (wantRole === 'reception' || wantRole === 'workshop') storageApi.setItem('ttw_deviceRole', wantRole);

const realFetch = window.fetch.bind(window);
window.fetch = async function (input, opts) {
  const url = typeof input === 'string' ? input : (input && input.url) || '';
  const isRead = url.indexOf(READ_URL) === 0, isWrite = url.indexOf(WRITE_URL) === 0;
  if (!isRead && !isWrite) return realFetch(input, opts);
  await new Promise(r => setTimeout(r, 80 + Math.random() * 140));
  WB.reloadFromStorage();                         // other tabs may have changed it
  const be = isRead ? BACK.read : BACK.write;
  const u = new URL(url), parameter = {}; u.searchParams.forEach((v, k) => { parameter[k] = v; });
  let out;
  try {
    if (opts && opts.method === 'POST') out = be.doPost({ parameter, postData: { contents: String(opts.body || '') } });
    else out = be.doGet({ parameter });
  } catch (err) { out = { getContent: () => JSON.stringify({ ok: false, status: 'error', error: String(err), message: String(err) }) }; }
  if (WB.dirty) WB.save();
  return new Response(out.getContent(), { status: 200, headers: { 'Content-Type': 'application/json' } });
};

// ── banner ──
function demoReset() { Object.keys(REAL_LS).filter(k => k.indexOf(DEMO_NS) === 0).forEach(k => REAL_LS.removeItem(k)); try { sessionStorage.removeItem(DEMO_NS + 'box'); } catch (e) {} location.href = (document.querySelector('meta[name=demo-hub]') || {}).content || 'index.html'; }
function demoBanner() {
  const bar = document.createElement('div');
  bar.id = 'demoBar';
  bar.style.cssText = 'position:fixed;left:0;right:0;bottom:0;z-index:2147483000;background:#202124;color:#fff;font:12px/1.3 system-ui,sans-serif;padding:7px 12px;display:flex;gap:12px;align-items:center;flex-wrap:wrap';
  bar.innerHTML = '<b style="background:#f9ab00;color:#202124;border-radius:4px;padding:2px 7px">DEMO</b><span style="flex:1;min-width:180px">Practice data only — nothing here touches a real garage. Everything you do stays in this browser.</span>' +
    '<a href="index.html" style="color:#8ab4f8;text-decoration:none">Demo menu</a><a href="#" id="demoPins" style="color:#8ab4f8;text-decoration:none">PINs</a><a href="#" id="demoReset" style="color:#f28b82;text-decoration:none">Reset demo</a>';
  document.body.appendChild(bar); document.body.style.paddingBottom = '44px';
  const pins = document.createElement('div');
  pins.style.cssText = 'position:fixed;right:12px;bottom:46px;z-index:2147483000;background:#fff;color:#202124;border:1px solid #dadce0;border-radius:10px;padding:12px 14px;font:12px/1.6 system-ui,sans-serif;box-shadow:0 4px 18px rgba(0,0,0,.25);display:none;max-width:290px';
  pins.innerHTML = '<b>Practice PINs</b><br>Management dashboard: 1234<br>Finance page: 5678<br>HR page: 9012<br>Foreman form token: DEMO (already set)<br><b style="display:block;margin-top:6px">People (sign-offs)</b>Workshop Foreman 1111 · Quality Controller 2222 · Customer Service 3333 · Security Officer 4444 · Senior Chargehand 5555 · PB 6666 · Paint 7777 · Stripping 8888 · Fitting 8899 · Polish 9999 · Detailing 1212 · Mechanics 2323 · Car Wash 3434<br><b style="display:block;margin-top:6px">Finance people</b>Finance Manager 1357 · Accountant 2468 · Foreman (Finance) 3579 · Director 4680';
  document.body.appendChild(pins);
  document.getElementById('demoPins').onclick = e => { e.preventDefault(); pins.style.display = pins.style.display === 'none' ? 'block' : 'none'; };
  document.getElementById('demoReset').onclick = e => { e.preventDefault(); if (confirm('Reset the demo? All practice changes in this browser are erased and the sample garage is rebuilt.')) demoReset(); };
}
if (!window.__TTW_DEMO_HUB) { if (document.body) demoBanner(); else document.addEventListener('DOMContentLoaded', demoBanner); }
window.TTWDemo = { reset: demoReset, WB, BACK, dayStr, PINS: DEMO_PINS };
