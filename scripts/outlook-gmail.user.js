// ==UserScript==
// @name         Outlook Web Gmail tweaks
// @namespace    userscripts
// @version      0.5.1
// @description  Customize folder visibility and simplify the message list in Outlook Web.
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
  const hiddenAttribute = 'data-outlook-gmail-hidden-folder';
  const folderLabel = /^(.*?)\s+[-–—]\s+[\d,.\s]+ items?(?:\s*\(([\d,.\s]+) unread\))?\s*$/i;
  const visibilityStorageKey = 'outlook-gmail.folder-visibility';
  const visibilityChoices = new Map([['show', 'Show'], ['unread', 'Show if Unread'], ['hide', 'Hide']]);
  const folderKeys = new WeakMap();
  const folderPositions = new WeakMap();
  const folderControls = new WeakMap();
  const lastChildUnread = new WeakMap();
  const cachedFolders = new Map();
  const cachedFoldersByName = new Map();
  const cachedChildren = new Map();
  const observedUnread = new Map();
  let visibility = new Map();

  function readVisibility() {
    const saved = JSON.parse(localStorage.getItem(visibilityStorageKey) || '{}');
    return new Map(Object.entries(saved || {}).filter(([, value]) => visibilityChoices.has(value)));
  }

  try {
    visibility = readVisibility();
  } catch {
    // Folder visibility can still be adjusted for the current page.
  }

  function setFolderVisibility(key, choice) {
    try {
      visibility = readVisibility();
    } catch {
      // Use the most recent in-memory settings if storage is unavailable.
    }
    if (choice === 'inherit') visibility.delete(key);
    else visibility.set(key, choice);
    try {
      localStorage.setItem(visibilityStorageKey, JSON.stringify(Object.fromEntries(visibility)));
    } catch {
      // Keep the selection for the current page if saving fails.
    }
    scheduleUpdate();
  }

  const style = document.createElement('style');
  style.textContent = `
    [${unreadAttribute}] {
      font-weight: 700 !important;
    }

    .dark [${unreadAttribute}] {
      color: var(--themePrimary, var(--colorBrandForeground1, inherit)) !important;
    }

    [${hiddenAttribute}] {
      display: none !important;
    }

    .outlook-gmail-more, .outlook-gmail-visibility button {
      background: transparent;
      border: 0;
      border-radius: 4px;
      color: inherit;
      font: inherit;
      text-align: start;
      cursor: pointer;
    }

    .outlook-gmail-more {
      margin: 2px 8px;
      padding: 4px 12px;
    }

    .outlook-gmail-visibility button {
      display: block;
      min-height: 32px;
      padding: 4px 12px;
      width: 100%;
    }

    .outlook-gmail-more:hover, .outlook-gmail-visibility button:hover {
      background: var(--colorNeutralBackground1Hover, color-mix(in srgb, currentColor 10%, transparent));
    }

    .outlook-gmail-visibility > [role="menuitem"] {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }

    .outlook-gmail-visibility > [role="menuitem"]::after {
      content: '';
      width: 5px;
      height: 5px;
      border: solid currentColor;
      border-width: 1px 1px 0 0;
      transform: rotate(45deg);
    }

    .outlook-gmail-visibility > [role="menuitem"]:dir(rtl)::after {
      transform: rotate(-135deg);
    }

    .outlook-gmail-visibility-panel {
      position: fixed;
      inset: auto;
      z-index: 1000;
      box-sizing: border-box;
      min-width: min(160px, calc(100vw - 16px));
      max-width: calc(100vw - 16px);
      max-height: calc(100vh - 16px);
      overflow: auto;
      margin: 0;
      padding: 4px;
      border: 1px solid var(--colorNeutralStroke2, color-mix(in srgb, currentColor 16%, transparent));
      border-radius: var(--borderRadiusMedium, 4px);
      background: var(--colorNeutralBackground1, var(--neutralPrimarySurface, Canvas));
      box-shadow: var(--shadow16, 0 4px 16px rgb(0 0 0 / 22%));
      color: inherit;
      font: inherit;
    }

    .outlook-gmail-visibility-check {
      visibility: hidden;
      margin-inline-end: 8px;
    }

    .outlook-gmail-visibility [aria-checked="true"] .outlook-gmail-visibility-check {
      visibility: visible;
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
    if (position.width > 0) folderPositions.set(row, indent);
    const knownIndent = folderPositions.get(row);
    const expansion = row.getAttribute('aria-expanded') ||
      row.querySelector(':scope > [aria-expanded], :scope > * > button[aria-expanded]')?.getAttribute('aria-expanded');

    return {
      row,
      label,
      name,
      identity: row.getAttribute('data-folder-id') || name,
      level,
      indent: knownIndent,
      laidOut: knownIndent !== undefined,
      expanded: expansion,
      unread: /[1-9]/.test(details[2] || ''),
      children: [],
    };
  }

  function treeLabel(tree) {
    const labelId = tree.getAttribute('aria-labelledby')?.trim().split(/\s+/)[0];
    return tree.getAttribute('aria-label')?.trim() || document.getElementById(labelId)?.textContent.trim() || '';
  }

  function matchCachedFolder(folder, parent, tree) {
    const id = folder.row.getAttribute('data-folder-id');
    if (cachedFolders.has(id)) return cachedFolders.get(id);

    const scope = treeLabel(tree).toLowerCase();
    const mailbox = /^\S+@\S+$/.test(scope) ? scope : '';
    const matches = (cachedFoldersByName.get(folder.name.toLowerCase()) || []).filter(candidate =>
      (!parent?.cachedFolder || candidate.parentId === parent.cachedFolder.id) &&
      (!mailbox || !candidate.mailbox || mailbox === candidate.mailbox)
    );
    if (matches.length === 1) return matches[0];
  }

  function updateFolderVisibility(navigation, folders) {
    let controls = folderControls.get(navigation);
    let hasHiddenFolders = false;
    for (const folder of folders) {
      folder.visibleBranch = folder.matchesVisibility || Boolean(folder.parent?.visibleBranch);
      hasHiddenFolders ||= !folder.visibleBranch;
      folder.row.toggleAttribute(hiddenAttribute, !folder.visibleBranch && !controls?.shown);
    }

    if (!hasHiddenFolders) {
      controls?.button.remove();
      if (controls) controls.shown = false;
      return;
    }

    if (!controls) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'outlook-gmail-more';
      controls = { button, shown: false };
      folderControls.set(navigation, controls);
      button.addEventListener('click', () => {
        controls.shown = !controls.shown;
        scheduleUpdate();
      });
    }

    const { button, shown } = controls;
    const text = shown ? '▴ Less' : '▾ More';
    if (button.textContent !== text) button.textContent = text;
    if (button.getAttribute('aria-expanded') !== String(shown)) button.setAttribute('aria-expanded', String(shown));
    const last = folders.at(-1);
    let anchor = last.row;
    if (last.tree !== navigation) {
      while (anchor.parentElement !== last.tree) anchor = anchor.parentElement;
    } else if (anchor.parentElement.matches('[draggable]')) {
      anchor = anchor.parentElement;
    }
    for (let ancestor = anchor.parentElement; ancestor && ancestor !== navigation; ancestor = ancestor.parentElement) {
      if (ancestor.matches('[role="treeitem"]')) anchor = ancestor;
    }
    if (anchor.nextElementSibling !== button) anchor.after(button);
  }

  function shouldShow(choice, unread) {
    return choice === 'show' || (choice === 'unread' && unread);
  }

  function hasMatchingCachedOverride(folder, unreadParents) {
    if (!folder.cachedFolder) return false;
    const seen = new Set();
    const pending = [{ id: folder.cachedFolder.id, path: folder.path }];
    while (pending.length) {
      const { id, path } = pending.pop();
      if (seen.has(id)) continue;
      seen.add(id);
      for (const child of cachedChildren.get(id) || []) {
        const childPath = [...path, child.displayName];
        const childChoice = visibility.get(`id:${child.id}`) || visibility.get(JSON.stringify(childPath));
        const ownUnread = observedUnread.get(child.id)?.unread ?? (child.unreadCount > 0);
        if (shouldShow(childChoice, ownUnread || unreadParents.has(child.id))) return true;
        pending.push({ id: child.id, path: childPath });
      }
    }
    return false;
  }

  function updateFolders(navigation) {
    const folders = Array.from(navigation.querySelectorAll(folderSelector), readFolder).filter(Boolean);
    const rows = new Map(folders.map(folder => [folder.row, folder]));
    const ancestors = [];
    let tree;

    for (const folder of folders) {
      const section = folder.row.closest('[role="tree"], [role="group"]:is([aria-label], [aria-labelledby])');
      const currentTree = navigation.contains(section) ? section : navigation;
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
      folder.parent = parent;
      folder.tree = tree;
      folder.path = [...(parent?.path || [treeLabel(tree)]), folder.name];
      const id = folder.row.getAttribute('data-folder-id');
      folder.key = id ? `id:${id}` : JSON.stringify(folder.path);
      const inherited = parent?.visibility || 'show';
      folder.explicitVisibility = visibility.get(folder.key);
      folder.visibility = folder.explicitVisibility || inherited;
      folderKeys.set(folder.row, { key: folder.key, inherited: parent ? inherited : null });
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
    for (const folder of [...folders].reverse()) {
      const childUnread = folder.children.some(child => child.subtreeUnread);
      const previous = lastChildUnread.get(folder.row);
      const remembered = previous?.identity === folder.identity ? previous : null;
      const collapsed = folder.expanded === 'false' ||
        (!folder.expanded && remembered?.hasChildren && !folder.children.length);
      const cachedId = folder.cachedFolder?.id;
      const hiddenUnread = collapsed && !folder.children.length && (cachedChildren.has(cachedId)
        ? cachedUnreadParents.has(cachedId)
        : remembered?.unread);
      const childOverride = folder.children.some(child => child.matchesOverride) ||
        (collapsed && !folder.children.length && (cachedChildren.has(cachedId)
          ? hasMatchingCachedOverride(folder, cachedUnreadParents)
          : remembered?.childOverride));

      if (!collapsed || folder.children.length) {
        lastChildUnread.set(folder.row, {
          identity: folder.identity,
          hasChildren: folder.children.length > 0,
          unread: childUnread,
          childOverride,
        });
      }

      folder.subtreeUnread = folder.unread || childUnread || hiddenUnread;
      folder.matchesOverride = shouldShow(folder.explicitVisibility, folder.subtreeUnread) || childOverride;
      folder.matchesVisibility = shouldShow(folder.visibility, folder.subtreeUnread) || childOverride;
      if (folder.unread || (collapsed && folder.subtreeUnread)) boldLabels.add(folder.label);
    }

    for (const label of navigation.querySelectorAll(`[${unreadAttribute}]`)) {
      if (!boldLabels.has(label)) label.removeAttribute(unreadAttribute);
    }
    for (const label of boldLabels) {
      if (!label.hasAttribute(unreadAttribute)) label.setAttribute(unreadAttribute, '');
    }
    updateFolderVisibility(navigation, folders);
  }

  const outlookMenuSelector = '.fui-MenuList[role="menu"]';
  let pendingFolderMenu;

  function rememberFolderMenu(event) {
    let row = event.target.closest?.(folderSelector);
    while (row && !folderKeys.has(row)) row = row.parentElement?.closest(folderSelector);
    if (!row?.closest(navigationSelector)) return;
    pendingFolderMenu = {
      folder: folderKeys.get(row),
      existing: new Set([...document.querySelectorAll(outlookMenuSelector)].filter(menu => menu.getClientRects().length)),
      deadline: performance.now() + 2000,
    };
    scheduleUpdate();
  }

  function addVisibilitySubmenu(menu, { key, inherited }) {
    const group = document.createElement('div');
    group.className = 'outlook-gmail-visibility';
    group.setAttribute('role', 'presentation');
    const trigger = document.createElement('button');
    trigger.type = 'button';
    trigger.textContent = 'Visibility';
    trigger.setAttribute('role', 'menuitem');
    trigger.setAttribute('aria-label', 'Visibility');
    trigger.setAttribute('aria-haspopup', 'menu');
    trigger.setAttribute('aria-expanded', 'false');

    const submenu = document.createElement('div');
    submenu.className = 'outlook-gmail-visibility-panel';
    submenu.setAttribute('role', 'menu');
    submenu.setAttribute('aria-label', 'Visibility');
    submenu.setAttribute('popover', 'manual');
    submenu.hidden = true;
    let dismissTimer;
    const current = visibility.get(key) || (inherited ? 'inherit' : 'show');
    const choices = [...visibilityChoices];
    if (inherited) choices.push(['inherit', `Use parent setting (${visibilityChoices.get(inherited)})`]);
    const options = [];
    for (const [choice, label] of choices) {
      const option = document.createElement('button');
      option.type = 'button';
      option.textContent = label;
      const check = document.createElement('span');
      check.className = 'outlook-gmail-visibility-check';
      check.setAttribute('aria-hidden', 'true');
      check.textContent = '✓';
      option.prepend(check);
      option.setAttribute('role', 'menuitemradio');
      option.setAttribute('aria-checked', String(choice === current));
      option.addEventListener('click', event => {
        event.stopPropagation();
        setFolderVisibility(key, choice);
        for (const item of options) item.setAttribute('aria-checked', String(item === option));
        closeSubmenu();
        trigger.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true }));
      });
      options.push(option);
      submenu.append(option);
    }

    function closeSubmenu(restoreFocus = true) {
      clearTimeout(dismissTimer);
      if (submenu.hidden) return;
      submenu.hidePopover?.();
      submenu.hidden = true;
      trigger.setAttribute('aria-expanded', 'false');
      if (restoreFocus) trigger.focus();
    }

    function openSubmenu(moveFocus = true) {
      clearTimeout(dismissTimer);
      if (submenu.hidden) {
        submenu.hidden = false;
        submenu.showPopover?.();
        trigger.setAttribute('aria-expanded', 'true');

        const row = trigger.getBoundingClientRect();
        const parent = (menu.closest('.fui-MenuPopover') || menu).getBoundingClientRect();
        const { width, height } = submenu.getBoundingClientRect();
        const rtl = getComputedStyle(trigger).direction === 'rtl';
        const start = parent.left - width;
        const end = parent.right;
        const left = rtl ? (start >= 8 ? start : end) : (end + width <= innerWidth - 8 ? end : start);
        submenu.style.left = `${Math.max(8, Math.min(left, innerWidth - width - 8))}px`;
        submenu.style.top = `${Math.max(8, Math.min(row.top, innerHeight - height - 8))}px`;
      }
      if (moveFocus) options.find(option => option.getAttribute('aria-checked') === 'true')?.focus();
    }

    trigger.addEventListener('click', event => {
      event.stopPropagation();
      openSubmenu();
    });
    trigger.addEventListener('pointerenter', event => {
      if (event.pointerType === 'mouse') openSubmenu(false);
    });
    submenu.addEventListener('pointerenter', () => clearTimeout(dismissTimer));
    for (const item of [trigger, submenu]) {
      item.addEventListener('pointerleave', event => {
        if (event.pointerType !== 'mouse') return;
        clearTimeout(dismissTimer);
        dismissTimer = setTimeout(() => closeSubmenu(submenu.contains(document.activeElement)), 180);
      });
    }
    group.addEventListener('keydown', event => {
      const rtl = getComputedStyle(group).direction === 'rtl';
      const openKey = rtl ? 'ArrowLeft' : 'ArrowRight';
      const closeKey = rtl ? 'ArrowRight' : 'ArrowLeft';
      const index = options.indexOf(event.target);
      if (event.target === trigger && event.key === openKey) {
        openSubmenu();
      } else if (!submenu.hidden && (event.key === closeKey || event.key === 'Escape')) {
        closeSubmenu();
      } else if (index >= 0 && (event.key === 'ArrowUp' || event.key === 'ArrowDown')) {
        const step = event.key === 'ArrowDown' ? 1 : -1;
        options[(index + step + options.length) % options.length].focus();
      } else {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
    });

    group.append(trigger, submenu);
    const countItem = [...menu.querySelectorAll('[role="menuitem"], button, [aria-haspopup]')].find(item =>
      /^Change folder count\b/i.test((item.getAttribute('aria-label') || item.textContent).trim()));
    if (countItem) {
      let entry = countItem;
      while (entry.parentElement !== menu && !entry.parentElement.matches('[role="group"]')) {
        entry = entry.parentElement;
      }
      entry.after(group);
    } else {
      menu.append(group);
    }
  }

  function updateFolderMenu() {
    if (!pendingFolderMenu) return;
    if (performance.now() > pendingFolderMenu.deadline) {
      pendingFolderMenu = undefined;
      return;
    }
    const menu = [...document.querySelectorAll(outlookMenuSelector)].find(candidate =>
      !pendingFolderMenu.existing.has(candidate) && candidate.getClientRects().length &&
      /Create new subfolder|Mark all as read|Remove from Favorites/i.test(candidate.textContent));
    if (!menu) return;
    addVisibilitySubmenu(menu, pendingFolderMenu.folder);
    pendingFolderMenu = undefined;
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
      cachedChildren.clear();
      for (const record of records.flat()) {
        if (typeof record?.id !== 'string' || typeof record.displayName !== 'string') continue;
        const mailbox = record.mailboxInfo?.mailboxSmtpAddress;
        cachedFolders.set(record.id, {
          id: record.id,
          name: record.displayName.toLowerCase(),
          displayName: record.displayName,
          parentId: record.parentFolderId,
          mailbox: typeof mailbox === 'string' ? mailbox.toLowerCase() : undefined,
          unreadCount: Number.isFinite(record.UnreadCount) ? record.UnreadCount : 0,
        });
      }
      for (const folder of cachedFolders.values()) {
        if (!cachedFoldersByName.has(folder.name)) cachedFoldersByName.set(folder.name, []);
        cachedFoldersByName.get(folder.name).push(folder);
        if (folder.parentId) {
          if (!cachedChildren.has(folder.parentId)) cachedChildren.set(folder.parentId, []);
          cachedChildren.get(folder.parentId).push(folder);
        }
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
    updateFolderMenu();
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
  document.addEventListener('contextmenu', rememberFolderMenu, true);
  document.addEventListener('keydown', event => {
    if (event.key === 'ContextMenu' || (event.key === 'F10' && event.shiftKey)) rememberFolderMenu(event);
  }, true);
  window.addEventListener('storage', event => {
    if (event.key !== visibilityStorageKey && event.key !== null) return;
    try {
      visibility = readVisibility();
      scheduleUpdate();
    } catch {
      // Keep the current settings if another tab supplied invalid data.
    }
  });
  update();
  refreshFolderCache();
  window.setInterval(refreshFolderCache, 15000);
  document.addEventListener('visibilitychange', refreshFolderCache);
})();
