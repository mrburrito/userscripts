const assert = require('node:assert/strict');
const { spawnSync } = require('node:child_process');
const { copyFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } = require('node:fs');
const { tmpdir } = require('node:os');
const { join, resolve } = require('node:path');
const { test } = require('node:test');

const root = resolve(__dirname, '..');

function fixture(t) {
  const directory = mkdtempSync(join(tmpdir(), 'userscript-scaffold-'));
  t.after(() => rmSync(directory, { recursive: true, force: true }));
  cpSync(join(root, 'templates'), join(directory, 'templates'), { recursive: true });
  mkdirSync(join(directory, 'tools'));
  copyFileSync(join(root, 'tools', 'new-userscript.cjs'), join(directory, 'tools', 'new-userscript.cjs'));
  return {
    directory,
    run: (...args) => runGenerator(directory, args),
  };
}

function runGenerator(directory, args, nodeOptions = []) {
  return spawnSync(process.execPath, [...nodeOptions, join(directory, 'tools', 'new-userscript.cjs'), ...args], {
    cwd: tmpdir(),
    encoding: 'utf8',
  });
}

test('creates a standalone userscript and matching guide and test', t => {
  const { directory, run } = fixture(t);
  const result = run('sample-customization');
  assert.equal(result.status, 0, result.stderr);

  const scriptPath = 'userscripts/sample-customization.user.js';
  const script = readFileSync(join(directory, scriptPath), 'utf8');
  const guide = readFileSync(join(directory, 'docs/sample-customization.md'), 'utf8');
  const smokeTest = readFileSync(join(directory, 'tests/sample-customization/smoke.test.cjs'), 'utf8');
  assert.match(script, /@name\s+Sample Customization/);
  assert.match(script, /data-sample-customization/);
  assert.ok(guide.includes(`../${scriptPath}`));
  assert.ok(smokeTest.includes(`../../${scriptPath}`));
  assert.doesNotMatch(script + guide + smokeTest, /__SCRIPT_(NAME|SLUG)__/);
});

test('leaves existing files intact and creates no partial scaffold on conflicts', t => {
  const { directory, run } = fixture(t);
  mkdirSync(join(directory, 'docs'));
  writeFileSync(join(directory, 'docs/existing.md'), 'An existing guide.');
  const result = run('existing');
  assert.equal(result.status, 1);
  assert.match(result.stderr, /Already exists: docs\/existing\.md/);
  assert.equal(readFileSync(join(directory, 'docs/existing.md'), 'utf8'), 'An existing guide.');
  assert.equal(existsSync(join(directory, 'userscripts/existing.user.js')), false);
  assert.equal(existsSync(join(directory, 'tests/existing')), false);
});

test('rejects path separators and missing names', t => {
  const { directory, run } = fixture(t);
  assert.equal(run().status, 1);
  assert.equal(run('../outside').status, 1);
  assert.equal(existsSync(join(directory, 'userscripts')), false);
});

test('removes both complete and partially written files after a write failure', t => {
  const { directory, run } = fixture(t);
  const preload = join(directory, 'fail-write.cjs');
  writeFileSync(preload, `
    const fs = require('node:fs');
    const write = fs.writeFileSync;
    let writes = 0;
    fs.writeFileSync = (fd, content) => {
      if (++writes === 2) {
        write(fd, 'partial');
        throw new Error('Simulated write failure');
      }
      write(fd, content);
    };
  `);
  const result = runGenerator(directory, ['retryable'], ['--require', preload]);
  assert.equal(result.status, 1);
  assert.match(result.stderr, /Simulated write failure/);
  assert.equal(existsSync(join(directory, 'userscripts/retryable.user.js')), false);
  assert.equal(existsSync(join(directory, 'docs/retryable.md')), false);
  assert.equal(run('retryable').status, 0);
});
