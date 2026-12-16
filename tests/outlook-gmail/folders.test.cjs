const assert = require('node:assert/strict');
const { resolve } = require('node:path');
const { after, before, test } = require('node:test');
const { webkit } = require('playwright-core');

const script = resolve(__dirname, '../../userscripts/outlook-gmail.user.js');
const url = 'https://outlook.cloud.microsoft/mail/';
const storageKey = 'outlook-gmail.folder-visibility';
const parent = { id: 'parent', displayName: 'Projects', UnreadCount: 0 };
const unreadChild = { id: 'child', parentFolderId: 'parent', displayName: 'Beta', UnreadCount: 1 };
const readChild = { ...unreadChild, UnreadCount: 0 };
let browser;

before(async () => { browser = await webkit.launch(); });
after(async () => { await browser?.close(); });

function folder(id, name, level, unread, attributes = '') {
  return `<div id="${id}" role="treeitem" data-folder-id="${id}" aria-level="${level}"
    title="${name} - 1 item (${unread} unread)" ${attributes}><span>${name}</span></div>`;
}

async function openMailbox(t, { children = '', expanded = true, cache = null, choices = {} } = {}) {
  const page = await browser.newPage();
  t.after(() => page.close());
  page.setDefaultTimeout(5000);
  const html = `<!doctype html><aside aria-label="Navigation pane">
    <div role="tree" aria-label="example@example.test">
      ${folder('parent', 'Projects', 1, 0, `aria-expanded="${expanded}"`)}
      ${children}
      ${folder('archive', 'Archive', 1, 0)}
      ${folder('receipts', 'Receipts', 1, 0)}
    </div></aside>`;

  await page.route('**/*', route => route.request().url() === url
    ? route.fulfill({ contentType: 'text/html; charset=UTF-8', body: html })
    : route.abort());
  await page.goto(url);
  await page.evaluate(async ({ cache, choices, storageKey }) => {
    localStorage.setItem(storageKey, JSON.stringify(choices));
    const getAll = IDBObjectStore.prototype.getAll;
    const now = performance.now.bind(performance);
    const fixture = window.fixture = { readAttempts: 0, timeOffset: 0 };
    performance.now = () => now() + fixture.timeOffset;
    IDBObjectStore.prototype.getAll = function (...args) {
      if (this.name === 'folders') {
        fixture.readAttempts++;
        if (fixture.failCacheReads) throw new Error('Temporary folder cache read failure');
      }
      return getAll.apply(this, args);
    };
    fixture.writeCache = records => new Promise((resolve, reject) => {
      const open = indexedDB.open('owa-offline-data-automated-test');
      open.onupgradeneeded = () => open.result.createObjectStore('folders', { keyPath: 'id' });
      open.onerror = () => reject(open.error);
      open.onsuccess = () => {
        const db = open.result;
        const transaction = db.transaction('folders', 'readwrite');
        const store = transaction.objectStore('folders');
        store.clear();
        for (const record of records) store.put(record);
        transaction.oncomplete = () => { db.close(); resolve(); };
        transaction.onerror = () => { db.close(); reject(transaction.error); };
      };
    });
    if (cache) await fixture.writeCache(cache);

    // Provide only the native menu shell. The userscript installs and handles Visibility.
    document.addEventListener('contextmenu', event => {
      if (!event.target.closest('[role="treeitem"]')) return;
      event.preventDefault();
      document.querySelector('.fui-MenuList')?.remove();
      const menu = document.createElement('div');
      menu.className = 'fui-MenuList';
      menu.setAttribute('role', 'menu');
      menu.textContent = 'Create new subfolder';
      document.body.append(menu);
    });
  }, { cache, choices, storageKey });
  await page.addScriptTag({ path: script });
  if (cache) await page.waitForFunction(() => window.fixture.readAttempts >= 1);
  await flush(page);
  return page;
}

function flush(page) {
  return page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))));
}

async function collapse(page) {
  await page.evaluate(() => {
    document.querySelector('#parent').setAttribute('aria-expanded', 'false');
    document.querySelectorAll('[aria-level="2"]').forEach(row => row.remove());
  });
  await flush(page);
}

async function refreshCache(page) {
  const attempts = await page.evaluate(() => {
    const { readAttempts } = window.fixture;
    document.dispatchEvent(new Event('visibilitychange'));
    return readAttempts;
  });
  await page.waitForFunction(previous => window.fixture.readAttempts > previous, attempts);
  await flush(page);
}

async function openVisibilityMenu(page, id) {
  await page.locator('#' + id).click({ button: 'right' });
  await page.getByRole('menuitem', { name: 'Visibility', exact: true }).click();
}

async function chooseVisibility(page, id, choice) {
  await openVisibilityMenu(page, id);
  await page.getByRole('menuitemradio', { name: choice, exact: true }).click();
  await flush(page);
}

test('expires a stale sidebar count even if the cache returns the same count again', async t => {
  const page = await openMailbox(t, {
    children: folder('child', 'Beta', 2, 0),
    cache: [parent, unreadChild],
    choices: { 'id:parent': 'unread' },
  });
  await collapse(page);
  assert.equal(await page.locator('#parent').isHidden(), true);

  await page.evaluate(async ({ parent, readChild, unreadChild }) => {
    await window.fixture.writeCache([parent, readChild]);
    await window.fixture.writeCache([parent, unreadChild]);
  }, { parent, readChild, unreadChild });
  await refreshCache(page);
  assert.equal(await page.locator('#parent').isHidden(), true, 'allow the cache a short catch-up window');

  await page.evaluate(() => { window.fixture.timeOffset = 31_000; });
  await refreshCache(page);
  await page.locator('#parent [data-outlook-gmail-unread]').waitFor();
});

test('retains the last successful snapshot on read failure and accepts a successful empty snapshot', async t => {
  const page = await openMailbox(t, {
    expanded: false,
    cache: [parent, unreadChild],
    choices: { 'id:parent': 'unread' },
  });
  const label = page.locator('#parent [data-outlook-gmail-unread]');
  await label.waitFor();

  await page.evaluate(() => { window.fixture.failCacheReads = true; });
  await refreshCache(page);
  assert.equal(await label.isVisible(), true);

  await page.evaluate(async () => {
    window.fixture.failCacheReads = false;
    await window.fixture.writeCache([]);
  });
  await refreshCache(page);
  await page.locator('#parent').waitFor({ state: 'hidden' });
});

test('merges unsaved folder choices with external storage changes', async t => {
  const page = await openMailbox(t, {
    children: folder('child', 'Beta', 2, 0),
    choices: { 'id:child': 'hide' },
  });
  await page.evaluate(storageKey => {
    const setItem = Storage.prototype.setItem;
    window.fixture.writeExternalChoices = choices => setItem.call(localStorage, storageKey, JSON.stringify(choices));
    Storage.prototype.setItem = function (key, value) {
      if (key === storageKey) throw new DOMException('Storage full', 'QuotaExceededError');
      return setItem.call(this, key, value);
    };
  }, storageKey);

  await chooseVisibility(page, 'child', 'Use parent setting (Show)');
  await chooseVisibility(page, 'archive', 'Hide');
  await chooseVisibility(page, 'parent', 'Hide');
  await page.evaluate(storageKey => {
    window.fixture.writeExternalChoices({ 'id:child': 'show', 'id:archive': 'show', 'id:receipts': 'hide' });
    window.dispatchEvent(new StorageEvent('storage', { key: storageKey }));
  }, storageKey);
  await flush(page);
  assert.equal(await page.locator('#child').isHidden(), true, 'unsaved inheritance still overrides the old explicit Show');
  assert.equal(await page.locator('#archive').isHidden(), true, 'both unsaved Hide choices survive reloads');
  assert.equal(await page.locator('#parent').isHidden(), true);
  assert.equal(await page.locator('#receipts').isHidden(), true, 'the preference for another folder still applies');
});

test('reevaluates remembered children using current visibility choices', async t => {
  const page = await openMailbox(t, {
    children: folder('child', 'Beta', 2, 0),
    choices: { 'id:parent': 'hide', 'id:child': 'show' },
  });
  await collapse(page);
  assert.equal(await page.locator('#parent').isVisible(), true);

  await page.evaluate(storageKey => {
    localStorage.setItem(storageKey, JSON.stringify({ 'id:parent': 'hide', 'id:child': 'hide' }));
    window.dispatchEvent(new StorageEvent('storage', { key: storageKey }));
  }, storageKey);
  await page.locator('#parent').waitFor({ state: 'hidden' });
});

test('uses fresh counts for cached children and remembers unread children missing from a partial cache', async t => {
  const page = await openMailbox(t, {
    children: folder('child', 'Beta', 2, 0) + folder('uncached', 'Gamma', 2, 1),
    cache: [parent, readChild],
    choices: { 'id:parent': 'unread' },
  });
  await collapse(page);
  const label = page.locator('#parent [data-outlook-gmail-unread]');
  assert.equal(await label.isVisible(), true);

  await page.evaluate(async records => window.fixture.writeCache(records), [
    parent, readChild, { ...readChild, id: 'uncached', displayName: 'Gamma' },
  ]);
  await refreshCache(page);
  await page.locator('#parent').waitFor({ state: 'hidden' });
});

test('retains a legacy DOM ID preference on collapse and saves new choices under the cache identity', async t => {
  const page = await openMailbox(t, {
    children: folder('different-dom-id', 'Beta', 2, 0),
    cache: [parent, readChild],
    choices: { 'id:parent': 'hide', 'id:different-dom-id': 'show' },
  });
  await collapse(page);
  assert.equal(await page.locator('#parent').isVisible(), true, 'the legacy DOM key still applies');
  await page.evaluate(childMarkup => {
    document.querySelector('#parent').setAttribute('aria-expanded', 'true');
    document.querySelector('#parent').insertAdjacentHTML('afterend', childMarkup);
  }, folder('different-dom-id', 'Beta', 2, 0));
  await flush(page);
  await chooseVisibility(page, 'different-dom-id', 'Show');

  const saved = await page.evaluate(key => JSON.parse(localStorage.getItem(key)), storageKey);
  assert.equal(saved['id:child'], 'show');
  assert.equal(saved['id:different-dom-id'], undefined);
  await collapse(page);
  assert.equal(await page.locator('#parent').isVisible(), true);
  const coldPage = await openMailbox(t, { expanded: false, cache: [parent, readChild], choices: saved });
  await coldPage.locator('#parent').waitFor();
});

test('restores access when an already hidden row loses the expected count format', async t => {
  const page = await openMailbox(t, { choices: { 'id:archive': 'hide' } });
  const archive = page.locator('#archive');
  assert.equal(await archive.isHidden(), true);
  await archive.evaluate(row => { row.title = 'Archive'; });
  await archive.waitFor();
  assert.equal(await page.getByRole('button', { name: 'More' }).count(), 0);
});

test('resolves collapsed preferences by cache ID when Outlook omits the DOM ID and changes name casing', async t => {
  const reports = { ...readChild, displayName: 'reports' };
  const page = await openMailbox(t, {
    children: folder('child', 'Reports', 2, 0).replace('data-folder-id="child"', ''),
    cache: [parent, reports],
  });
  await chooseVisibility(page, 'child', 'Show');
  const saved = await page.evaluate(key => JSON.parse(localStorage.getItem(key)), storageKey);
  assert.equal(saved['id:child'], 'show');

  const coldPage = await openMailbox(t, {
    expanded: false,
    cache: [parent, reports],
    choices: { ...saved, 'id:parent': 'hide' },
  });
  await coldPage.locator('#parent').waitFor();
});

test('uses the current folder keys if the cache loads while the visibility menu is open', async t => {
  const page = await openMailbox(t, { cache: [], choices: { 'id:cached-archive': 'show' } });
  await openVisibilityMenu(page, 'archive');
  await page.evaluate(async () => window.fixture.writeCache([
    { id: 'cached-archive', displayName: 'Archive', UnreadCount: 0 },
  ]));
  await refreshCache(page);
  await page.getByRole('menuitemradio', { name: 'Show if Unread', exact: true }).click();
  await page.locator('#archive').waitFor({ state: 'hidden' });
  const saved = await page.evaluate(key => JSON.parse(localStorage.getItem(key)), storageKey);
  assert.equal(saved['id:cached-archive'], 'unread');
  assert.equal(saved['id:archive'], undefined);
});

test('does not transfer remembered children when a row without an ID is reused in another mailbox', async t => {
  const page = await openMailbox(t, { children: folder('child', 'Beta', 2, 1) });
  await page.evaluate(() => { document.querySelector('#parent').removeAttribute('data-folder-id'); });
  await flush(page);
  await collapse(page);
  assert.equal(await page.locator('#parent [data-outlook-gmail-unread]').isVisible(), true);

  await page.evaluate(() => {
    document.querySelector('[role="tree"]').setAttribute('aria-label', 'another@example.test');
  });
  await page.locator('#parent [data-outlook-gmail-unread]').waitFor({ state: 'detached' });
});
