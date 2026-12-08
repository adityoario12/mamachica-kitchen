"""Build the Vercel site (index.html) from apps-script/Index.html.

The page talks to the Apps Script web app over its JSON API (doPost {fn,args}), so the Google Sheet stays the data store.
The Apps Script URL lives in config.js.   Run:  python3 tools/build_web.py apps-script/Index.html index.html
"""
import sys

src = open(sys.argv[1]).read()
out = sys.argv[2]


def rep(old, new):
    global src
    if src.count(old) != 1:
        raise SystemExit('expected exactly one: ' + old[:70])
    src = src.replace(old, new)


rep('<title>MaMaChiCa Kitchen · Dashboard</title>',
    '<title>MaMaChiCa Kitchen · Dashboard</title>\n<meta name="robots" content="noindex,nofollow">')

SHIM = r'''<script src="config.js"></script>
<script>
/* Vercel/static host: google.script.run is replaced by a call to the Apps Script web app's JSON API. */
(function () {
  var API = String(window.MMC_API_URL || '').trim();
  var valid = /^https:\/\/script\.google\.com\/(a\/macros\/[^\/]+\/)?macros\/s\/[^\/]+\/exec$/.test(API) || /^https:\/\/script\.google\.com\/a\/macros\/[^\/]+\/s\/[^\/]+\/exec$/.test(API);
  function call(fn, args) {
    if (!valid) return Promise.reject(new Error('Dashboard not connected yet: put the Apps Script web app URL (ending in /exec) in config.js.'));
    var ctl = typeof AbortController === 'function' ? new AbortController() : null, t = ctl ? setTimeout(function () { ctl.abort(); }, 90000) : 0;
    return fetch(API, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ fn: fn, args: args }), signal: ctl ? ctl.signal : undefined })
      .then(null, function (e) { throw new Error(e && e.name === 'AbortError' ? 'The backend took too long to answer. Try again.' : 'Could not reach the backend. Check your internet connection, config.js, and that the Apps Script is deployed with access "Anyone". (' + String((e && e.message) || e) + ')'); })
      .then(function (r) { if (!r.ok) throw new Error('The backend answered HTTP ' + r.status + '. Check that the Apps Script is deployed with access "Anyone".'); return r.json(); })
      .then(function (d) { if (d.error) throw new Error(d.error); return d.result; })
      .then(function (v) { if (t) clearTimeout(t); return v; }, function (e) { if (t) clearTimeout(t); throw e; });
  }
  window.google = { script: { get run() {
    var ok = function () {}, no = function () {};
    var p = new Proxy({}, { get: function (_, k) {
      if (k === 'withSuccessHandler') return function (f) { ok = f; return p; };
      if (k === 'withFailureHandler') return function (f) { no = f; return p; };
      return function () { call(String(k), [].slice.call(arguments)).then(function (r) { ok(r); }, function (e) { no(e); }); };
    } });
    return p;
  } } };
  if (!valid) document.addEventListener('DOMContentLoaded', function () {
    var m = document.getElementById('lockMsg'); if (m) { m.hidden = false; m.textContent = 'Dashboard not connected yet: put the Apps Script web app URL (ending in /exec) in config.js.'; }
  });
})();
</script>
'''
rep('<script>\n/*JS*/', SHIM) if '<script>\n/*JS*/' in src else None
if 'window.MMC_API_URL' not in src:
    # the built Index.html has the page script inline: put the shim before the FIRST <script> in <body>
    i = src.index('<script>', src.index('<body>'))
    src = src[:i] + SHIM + src[i:]
open(out, 'w').write(src)
print('ok', len(src))
