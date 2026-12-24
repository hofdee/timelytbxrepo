// Rebuilds the training demo (web/demo/) from the REAL scripts and pages, so it never goes stale.
//   node demo-src/build-demo.js        (run from the repo root; rerun after changing scripts/ or web/)
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..'), out = path.join(root, 'web', 'demo');
const rd = p => fs.readFileSync(path.join(root, p), 'utf8');
fs.mkdirSync(out, { recursive: true });

const engine = '(function () {\n"use strict";\n' +
  'const SEED_TEMPLATE = ' + rd('demo-src/seed-template.json') + ';\n' +
  'const BACKEND_READ_SRC = ' + JSON.stringify(rd('scripts/read/apps_script_dashboard.gs')) + ';\n' +
  'const BACKEND_WRITE_SRC = ' + JSON.stringify(rd('scripts/write/apps_script_form.gs')) + ';\n' +
  ['part1-runtime.js', 'part2-seed.js', 'part3-boot.js'].map(f => rd('demo-src/' + f)).join('\n') + '\n})();\n';
fs.writeFileSync(path.join(out, 'demo-engine.js'), engine);

const pages = { 'form.html': 'web/index.html', 'dashboard.html': 'web/workshop_dashboard.html', 'finance.html': 'web/workshop_finance.html', 'hr.html': 'web/workshop_hr.html' };
Object.entries(pages).forEach(([name, src]) => {
  let h = rd(src);
  if (!/<head[^>]*>/i.test(h)) throw new Error('no <head> in ' + src);
  h = h.replace(/<head[^>]*>/i, m => m + '\n<meta name="demo-hub" content="index.html"><meta name="robots" content="noindex"><script src="demo-engine.js"></script>');
  h = h.replace(/<!--pwa-->[\s\S]*?<!--\/pwa-->\n?/g, '');   // the training demo is not an installable app
  h = h.replace(/<title>([^<]*)<\/title>/i, (m, t) => '<title>DEMO — ' + t + '</title>');
  fs.writeFileSync(path.join(out, name), h);
});
fs.copyFileSync(path.join(__dirname, 'hub.html'), path.join(out, 'index.html'));
console.log('demo built:', fs.readdirSync(out).join(', '));
