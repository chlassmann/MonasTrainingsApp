'use strict';

const express = require('express');
const { createGasRuntime } = require('./gas-runtime');

const PORT = Number(process.env.PORT || 3000);
const HOST = '0.0.0.0';

const app = express();
app.use(express.json({ limit: '50mb' }));

const runtime = createGasRuntime();

const GAS_BRIDGE_SCRIPT = `
(function () {
  'use strict';
  function makeRunner(successHandler, failureHandler, userObject) {
    return new Proxy({}, {
      get(_target, prop) {
        if (prop === 'withSuccessHandler') {
          return function (fn) { return makeRunner(fn, failureHandler, userObject); };
        }
        if (prop === 'withFailureHandler') {
          return function (fn) { return makeRunner(successHandler, fn, userObject); };
        }
        if (prop === 'withUserObject') {
          return function (obj) { return makeRunner(successHandler, failureHandler, obj); };
        }
        if (typeof prop !== 'string') return undefined;
        return function () {
          var args = Array.prototype.slice.call(arguments);
          fetch('/api/gas/' + encodeURIComponent(prop), {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ args: args })
          })
            .then(function (resp) {
              return resp.json().then(function (payload) {
                if (!resp.ok || !payload.ok) {
                  throw new Error((payload && payload.error) || ('HTTP ' + resp.status));
                }
                return payload.result;
              });
            })
            .then(function (result) {
              if (typeof successHandler === 'function') successHandler(result, userObject);
            })
            .catch(function (err) {
              if (typeof failureHandler === 'function') {
                failureHandler(err instanceof Error ? err : new Error(String(err)), userObject);
              } else {
                console.error('[gas-bridge]', prop, err);
              }
            });
        };
      }
    });
  }

  window.google = window.google || {};
  window.google.script = window.google.script || {};
  window.google.script.run = makeRunner(null, null, undefined);

  /* Keep burger menu links inside the preview frame for same-origin routes */
  document.addEventListener('click', function (ev) {
    var link = ev.target && ev.target.closest ? ev.target.closest('#burgerMenu a') : null;
    if (!link) return;
    try {
      var targetUrl = new URL(link.href, window.location.href);
      if (targetUrl.origin === window.location.origin) {
        ev.preventDefault();
        window.location.href = targetUrl.pathname + targetUrl.search + targetUrl.hash;
      }
    } catch (_e) {}
  }, true);
})();
`;

app.get('/gas-bridge.js', (_req, res) => {
  res.type('application/javascript; charset=utf-8').send(GAS_BRIDGE_SCRIPT);
});

app.get('/health', (_req, res) => {
  res.json({ status: 'ok' });
});

app.post('/api/gas/:fn', (req, res) => {
  const fnName = req.params.fn;
  const args = Array.isArray(req.body && req.body.args) ? req.body.args : [];
  try {
    const result = runtime.invoke(fnName, args);
    res.json({ ok: true, result });
  } catch (err) {
    const message = err && err.message ? String(err.message) : String(err);
    console.error(`[GAS RPC Error] ${fnName}:`, message);
    res.status(400).json({ ok: false, error: message });
  }
});

app.get('/', (req, res) => {
  try {
    const e = { parameter: Object.assign({}, req.query) };
    const output = runtime.sandbox.doGet(e);
    if (output && typeof output.getMimeType === 'function' && output.getMimeType() === 'application/json') {
      return res.type('application/json; charset=utf-8').send(output.getContent());
    }
    let html = output && typeof output.getContent === 'function' ? output.getContent() : String(output || '');
    const title = output && typeof output.getTitle === 'function' ? output.getTitle() : "Mona's Trainingsplan";
    const metaDesc = 'Mona\'s Trainingsplan — Trainingstagebuch, Trainingshistorie und Coach-Verwaltung.';

    // Replace Apps Script's <base target="_top"> with _self so links stay inside preview iframe
    html = html.replace(/<base\s+target="_top"\s*>/i, '<base target="_self">');

    // Inject title, meta description, and the google.script.run bridge before </head>
    const headInjection = [
      `<title>${title}</title>`,
      `<meta name="description" content="${metaDesc}">`,
      `<meta property="og:title" content="${title}">`,
      `<meta property="og:description" content="${metaDesc}">`,
      `<script src="/gas-bridge.js"></script>`,
    ].join('');

    if (/<\/head>/i.test(html)) {
      html = html.replace(/<\/head>/i, headInjection + '</head>');
    } else {
      html = headInjection + html;
    }

    res.type('text/html; charset=utf-8').send(html);
  } catch (err) {
    console.error('[doGet Error]', err);
    res.status(500).type('text/plain').send('Server error: ' + (err && err.message || String(err)));
  }
});

app.listen(PORT, HOST, () => {
  console.log(`Mona's Trainingsplan dev server listening on http://${HOST}:${PORT}`);
});
