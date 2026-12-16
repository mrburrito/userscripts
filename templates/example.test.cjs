const assert = require('node:assert/strict');
const { resolve } = require('node:path');
const { test } = require('node:test');
const { webkit } = require('playwright-core');

test('applies the customization to a sample page', async t => {
  const browser = await webkit.launch();
  t.after(() => browser.close());
  const page = await browser.newPage();
  await page.setContent('<!doctype html><h1>Example page</h1>');
  // Adjust the filename after copying this test to tests/<script-name>/.
  await page.addScriptTag({ path: resolve(__dirname, '../../scripts/my-customization.user.js') });
  assert.equal(await page.locator('html').getAttribute('data-example-customization'), 'active');
});
