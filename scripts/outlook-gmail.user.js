// ==UserScript==
// @name         Outlook Web Gmail tweaks
// @namespace    userscripts
// @version      0.4.0
// @description  Bold unread folders and simplify the message list in Outlook Web.
// @match        https://outlook.cloud.microsoft/mail/*
// @match        https://outlook.office.com/mail/*
// @match        https://outlook.office365.com/mail/*
// @match        https://outlook.live.com/mail/*
// @run-at       document-end
// @grant        none
// ==/UserScript==

(() => {
  'use strict';

  const navigationSelector = '[aria-label="Navigation pane"]';
  const folderSelector = '[data-folder-name], [data-folder-id], [role="treeitem"], [title*=" item"], [aria-label*=" item"]';
  const unreadAttribute = 'data-outlook-gmail-unread';
  const folderLabel = /^(.*?)\s+[-–—]\s+[\d,.\s]+ items?(?:\s*\(([\d,.\s]+) unread\))?\s*$/i;
  const lastChildUnread = new WeakMap();
  const cachedFolders = new Map();
  const cachedFoldersByName = new Map();
  const cachedParents = new Set();
  const observedUnread = new Map();

  const style = document.createElement('style');
  style.textContent = `
    [${unreadAttribute}] {
      font-weight: 700 !important;
    }

    .dark [${unreadAttribute}] {
      color: var(--themePrimary, var(--colorBrandForeground1, inherit)) !important;
    }

    [data-app-section="MessageList"] [role="option"][data-focusable-row] {
      border-bottom-color: color-mix(in srgb, currentColor 10%, transparent) !important;
    }

    [data-app-section="MessageList"]
    div:has(> button[aria-label="Sort message list by From" i]):has(> button[aria-label="Sort message list by Subject" i]):has(> button[aria-label="Sort message list by Received" i]) {
      display: none !important;
    }
  `;
  document.head.append(style);

  function readFolder(row) {
    const details = [row.getAttribute('aria-label'), row.getAttribute('title')]
      .map(value => value?.match(folderLabel)).find(Boolean);
    if (!details) return null;

    const name = details[1];
    const label = Array.from(row.querySelectorAll('span, [data-folder-label]'))
      .find(element => element.textContent.trim() === name && !element.closest('[aria-hidden="true"]')) || row;
    const level = Number(row.getAttribute('aria-level'));
    const position = label.getBoundingClientRect();
    const indent = getComputedStyle(label).direction === 'rtl' ? -position.right : position.left;
    const expansion = row.getAttribute('aria-expanded') ||
      row.querySelector(':scope > [aria-expanded], :scope > * > button[aria-expanded]')?.getAttribute('aria-expanded');

    return {
      row,
      label,
      name,
      identity: row.getAttribute('data-folder-id') || name,
      level,
      indent,
      laidOut: position.width > 0,
      expanded: expansion,
      unread: /[1-9]/.test(details[2] || ''),
      children: [],
    };
  }

  function matchCachedFolder(folder, parent, tree) {
    const id = folder.row.getAttribute('data-folder-id');
    if (cachedFolders.has(id)) return cachedFolders.get(id);

    const mailbox = tree.getAttribute('aria-label')?.toLowerCase();
    const matches = (cachedFoldersByName.get(folder.name.toLowerCase()) || []).filter(candidate =>
      (!parent?.cachedFolder || candidate.parentId === parent.cachedFolder.id) &&
      (!mailbox?.includes('@') || !candidate.mailbox || mailbox === candidate.mailbox)
    );
    if (matches.length === 1) return matches[0];
  }

  function updateFolders(navigation) {
    const folders = Array.from(navigation.querySelectorAll(folderSelector), readFolder).filter(Boolean);
    const rows = new Map(folders.map(folder => [folder.row, folder]));
    const ancestors = [];
    let tree;

    for (const folder of folders) {
      const currentTree = folder.row.closest('[role="tree"], [role="group"][aria-label]') || navigation;
      if (currentTree !== tree) ancestors.length = 0;
      tree = currentTree;

      let parentRow = folder.row.parentElement;
      while (parentRow && parentRow !== navigation && !rows.has(parentRow)) parentRow = parentRow.parentElement;
      let parent = rows.get(parentRow);
      while (!parent && ancestors.length) {
        const previous = ancestors.at(-1);
        // Some Outlook layouts present indented rows as siblings.
        const deeper = folder.level && previous.level ? folder.level > previous.level :
          folder.laidOut && previous.laidOut && folder.indent - previous.indent >= 8;
        if (deeper) {
          parent = previous;
        } else {
          ancestors.pop();
        }
      }
      parent?.children.push(folder);
      folder.cachedFolder = matchCachedFolder(folder, parent, tree);
      ancestors.push(folder);
    }

    // Keep newer sidebar counts after collapse until the cache catches up.
    for (const { cachedFolder, unread } of folders) {
      if (!cachedFolder) continue;
      if (unread === (cachedFolder.unreadCount > 0)) {
        observedUnread.delete(cachedFolder.id);
      } else {
        observedUnread.set(cachedFolder.id, { unread, cachedCount: cachedFolder.unreadCount });
      }
    }
    const cachedUnreadParents = new Set();
    for (const folder of cachedFolders.values()) {
      if (!(observedUnread.get(folder.id)?.unread ?? (folder.unreadCount > 0))) continue;
      let parentId = folder.parentId;
      while (parentId && !cachedUnreadParents.has(parentId)) {
        cachedUnreadParents.add(parentId);
        parentId = cachedFolders.get(parentId)?.parentId;
      }
    }

    const boldLabels = new Set();
    for (const folder of folders.reverse()) {
      const childUnread = folder.children.some(child => child.subtreeUnread);
      const previous = lastChildUnread.get(folder.row);
      const remembered = previous?.identity === folder.identity ? previous : null;
      const collapsed = folder.expanded === 'false' ||
        (!folder.expanded && remembered?.hasChildren && !folder.children.length);
      const cachedId = folder.cachedFolder?.id;
      const hiddenUnread = collapsed && !folder.children.length && (cachedParents.has(cachedId)
        ? cachedUnreadParents.has(cachedId)
        : remembered?.unread);

      if (!collapsed || folder.children.length) {
        lastChildUnread.set(folder.row, {
          identity: folder.identity,
          hasChildren: folder.children.length > 0,
          unread: childUnread,
        });
      }

      folder.subtreeUnread = folder.unread || childUnread || hiddenUnread;
      if (folder.unread || (collapsed && folder.subtreeUnread)) boldLabels.add(folder.label);
    }

    for (const label of navigation.querySelectorAll(`[${unreadAttribute}]`)) {
      if (!boldLabels.has(label)) label.removeAttribute(unreadAttribute);
    }
    for (const label of boldLabels) {
      if (!label.hasAttribute(unreadAttribute)) label.setAttribute(unreadAttribute, '');
    }
  }

  function readFolderDatabase(name) {
    return new Promise(resolve => {
      const opening = indexedDB.open(name);
      opening.onupgradeneeded = () => opening.transaction.abort();
      opening.onerror = () => resolve([]);
      opening.onsuccess = () => {
        const database = opening.result;
        try {
          if (!database.objectStoreNames.contains('folders')) {
            resolve([]);
            return;
          }
          const request = database.transaction('folders', 'readonly').objectStore('folders').getAll();
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => resolve([]);
        } catch {
          resolve([]);
        } finally {
          database.close();
        }
      };
    });
  }

  let refreshing = false;
  async function refreshFolderCache() {
    if (refreshing || document.hidden || !window.indexedDB?.databases) return;
    refreshing = true;
    try {
      // Outlook keeps its own folder inventory in IndexedDB, including hidden rows.
      const databases = await indexedDB.databases();
      const records = await Promise.all(databases
        .filter(({ name }) => name?.startsWith('owa-offline-data-'))
        .map(({ name }) => readFolderDatabase(name)));
      cachedFolders.clear();
      cachedFoldersByName.clear();
      cachedParents.clear();
      for (const record of records.flat()) {
        if (typeof record?.id !== 'string' || typeof record.displayName !== 'string') continue;
        const mailbox = record.mailboxInfo?.mailboxSmtpAddress;
        cachedFolders.set(record.id, {
          id: record.id,
          name: record.displayName.toLowerCase(),
          parentId: record.parentFolderId,
          mailbox: typeof mailbox === 'string' ? mailbox.toLowerCase() : undefined,
          unreadCount: Number.isFinite(record.UnreadCount) ? record.UnreadCount : 0,
        });
      }
      for (const folder of cachedFolders.values()) {
        if (!cachedFoldersByName.has(folder.name)) cachedFoldersByName.set(folder.name, []);
        cachedFoldersByName.get(folder.name).push(folder);
        if (folder.parentId) cachedParents.add(folder.parentId);
      }
      for (const [id, observation] of observedUnread) {
        if (cachedFolders.get(id)?.unreadCount !== observation.cachedCount) observedUnread.delete(id);
      }
      scheduleUpdate();
    } catch {
      // Keep DOM highlighting available if a browser or Outlook build has no usable cache.
    } finally {
      refreshing = false;
    }
  }

  let scheduled = false;

  function update() {
    scheduled = false;
    document.querySelectorAll(navigationSelector).forEach(updateFolders);
  }

  function scheduleUpdate() {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(update);
  }

  new MutationObserver(scheduleUpdate).observe(document.body, {
    subtree: true,
    childList: true,
    characterData: true,
    attributes: true,
    attributeFilter: ['title', 'aria-label', 'aria-expanded', 'aria-level', 'data-folder-id'],
  });
  update();
  refreshFolderCache();
  window.setInterval(refreshFolderCache, 15000);
  document.addEventListener('visibilitychange', refreshFolderCache);
})();
