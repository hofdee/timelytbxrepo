/* TTW install helper: registers the offline service worker and offers "Install app".
   Android/desktop Chrome: shows an Install button. iPhone/iPad Safari: shows the Share → Add to Home Screen hint. */
(function () {
  var ok = location.protocol === 'https:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1';
  if (!ok || /^\/demo(\/|$)/.test(location.pathname)) return;
  if ('serviceWorker' in navigator) window.addEventListener('load', function () { navigator.serviceWorker.register('/sw.js').catch(function () {}); });

  var standalone = window.matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
  if (standalone) return;
  var KEY = 'ttw_pwa_dismissed';
  function dismissed() { try { var t = +localStorage.getItem(KEY) || 0; return Date.now() - t < 30 * 864e5; } catch (e) { return false; } }
  function remember() { try { localStorage.setItem(KEY, String(Date.now())); } catch (e) {} }
  function bar(html, onGo, goLabel) {
    if (dismissed() || document.getElementById('ttwPwaBar')) return;
    var st = document.createElement('style');
    st.textContent = '#ttwPwaBar{position:fixed;left:12px;right:12px;bottom:12px;max-width:420px;margin:0 auto;z-index:99999;background:#1a3c5e;color:#fff;border-radius:12px;padding:10px 12px;display:flex;gap:10px;align-items:center;font:13px/1.35 Roboto,Arial,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.3)}#ttwPwaBar button{border:0;border-radius:8px;padding:8px 12px;font:600 13px Roboto,Arial,sans-serif;cursor:pointer}#ttwPwaGo{background:#fff;color:#1a3c5e}#ttwPwaX{background:transparent;color:#fff;font-size:18px;padding:4px 8px!important}@media print{#ttwPwaBar{display:none}}';
    document.head.appendChild(st);
    var d = document.createElement('div'); d.id = 'ttwPwaBar';
    d.innerHTML = '<div style="flex:1">' + html + '</div>' + (onGo ? '<button id="ttwPwaGo">' + goLabel + '</button>' : '') + '<button id="ttwPwaX" aria-label="Dismiss">×</button>';
    document.body.appendChild(d);
    document.getElementById('ttwPwaX').onclick = function () { remember(); d.remove(); };
    if (onGo) document.getElementById('ttwPwaGo').onclick = function () { onGo(); d.remove(); };
  }
  var deferred = null;
  window.addEventListener('beforeinstallprompt', function (e) {
    e.preventDefault(); deferred = e;
    bar('Install this app on your phone for one-tap access, even with no signal.', function () { deferred.prompt(); deferred.userChoice.then(remember); }, 'Install');
  });
  window.addEventListener('appinstalled', function () { var b = document.getElementById('ttwPwaBar'); if (b) b.remove(); });
  var ua = navigator.userAgent, ios = /iPad|iPhone|iPod/.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  if (ios && /Safari/.test(ua) && !/CriOS|FxiOS|EdgiOS/.test(ua)) {
    window.addEventListener('load', function () { setTimeout(function () { bar('To install: tap <b>Share</b> <span style="font-size:15px">⎙</span> then <b>Add to Home Screen</b>.'); }, 2500); });
  }
})();
