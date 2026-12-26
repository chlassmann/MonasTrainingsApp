const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawnSync } = require('node:child_process');

const root = path.join(__dirname, '..');
const guard = path.join(root, 'tools', 'minify_guard.js');

function fixture(t, files) {
  const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'minify-guard-'));
  t.after(() => fs.rmSync(directory, { recursive: true, force: true }));
  for (const [name, content] of Object.entries(files)) {
    const target = path.join(directory, name);
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.writeFileSync(target, content);
  }
  return directory;
}

function run(target, ...args) {
  return spawnSync(process.execPath, [guard, target, ...args], { encoding: 'utf8' });
}

test('guard accepts URLs, regex literals, division and block comments', t => {
  const directory = fixture(t, {
    'valid.html': String.raw`<script>
const url = 'https://example.test/a';
const pattern = /script\.google\.com\/macros\//;
const ratio = 10 / 2;
/* // ist ein Blockkommentar */
function keep() { return pattern.test(url) && ratio === 5; }
const arrow = value => value * 2;
</script>`
  });
  const result = run(directory);
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /MINIFY GUARD: 0 FAIL/);
});

test('guard rejects line comments and detects functions lost during minify', t => {
  const directory = fixture(t, {
    'bad.html': `<script>\nfunction keep() {}\n// comment\nfunction lost() {}\n</script>`
  });
  const result = run(directory);
  assert.equal(result.status, 1);
  assert.match(result.stderr, /Zeilenkommentar \/\//);
  assert.match(result.stderr, /verliert Funktionen: lost/);
});

test('guard rejects HTML comment markers in inline JavaScript', t => {
  const directory = fixture(t, {
    'marker.html': `<script>\nconst marker = '<!--';\n</script>`
  });
  const result = run(directory);
  assert.equal(result.status, 1);
  assert.match(result.stderr, /HTML-Kommentarmarker <!--/);
});

test('guard fix converts line comments and preserves functions', t => {
  const directory = fixture(t, {
    'fix.html': `<script>\nfunction keep() {}\n// comment\nfunction lost() {}\n</script>`
  });
  const target = path.join(directory, 'fix.html');
  const fixed = run(directory, '--fix');
  assert.equal(fixed.status, 0, fixed.stderr);
  assert.match(fixed.stdout, /FIXED 1 Zeilenkommentar/);
  const content = fs.readFileSync(target, 'utf8');
  assert.match(content, /\/\* comment \*\//);
  assert.doesNotMatch(content, /\/\/ comment/);
  assert.match(content, /function lost\(\)/);
  assert.equal(run(directory).status, 0);
});

test('guard strict checks JavaScript comments without flagging URL strings', t => {
  const directory = fixture(t, {
    'script.js': `const url = 'https://example.test';\nconst value = 1; // comment\n`
  });
  assert.equal(run(directory).status, 0);
  const strict = run(directory, '--strict');
  assert.equal(strict.status, 1);
  assert.match(strict.stderr, /--strict in JavaScript/);
  assert.equal(strict.stderr.includes('https://'), false);
});

test('guard minify simulation rejects newline-dependent syntax', t => {
  const directory = fixture(t, {
    'asi.html': `<script>\nconst first = 1\nconst second = 2\n</script>`
  });
  const result = run(directory);
  assert.equal(result.status, 1);
  assert.match(result.stderr, /Minify-Simulation parst nicht/);
});
