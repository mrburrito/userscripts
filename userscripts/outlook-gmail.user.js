// ==UserScript==
// @name         Outlook Web Gmail tweaks
// @namespace    userscripts
// @version      0.5.25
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
  const messageListSelector = '[data-app-section="MessageList"]';
  const darkMessageListAttribute = 'data-outlook-gmail-dark-message-list';
  const sortMenuSelector = '[role="menu"]:has([role="menuitemradio"][name="sortColumn"])';
  const columnHeadersStorageKey = 'outlook-gmail.show-column-headers';
  const showColumnHeadersAttribute = 'data-outlook-gmail-show-column-headers';
  const columnHeadersOption = 'data-outlook-gmail-column-headers-option';
  const messageRowSelector = `${messageListSelector} [role="option"][data-focusable-row]`;
  const messageStateAttribute = 'data-outlook-gmail-message-state';
  const unreadMessageSelector = `[${messageStateAttribute}="unread"]`;
  const readMessageSelector = `${messageRowSelector}[${messageStateAttribute}="read"]`;
  const messageStatusPrefix = /^(unread|read|external sender|collapsed|expanded|selected|flagged|pinned|has attachments|replied)(?:[\s,:;-]+|$)/i;
  const markAsRead = ':is(button, [role="button"]):is([aria-label="Mark as read" i], [title="Mark as read" i])';
  const markAsUnread = ':is(button, [role="button"]):is([aria-label="Mark as unread" i], [title="Mark as unread" i])';
  const messageControls = ':is(button, a, [role="button"], [role="link"], [role="checkbox"], .fui-Tag, .fui-Badge, .fui-Avatar, svg)';
  const inlineMessageText = 'span, b, bdi, em, mark, strong';
  const readHeadingAttribute = 'data-outlook-gmail-read-heading';
  const readPreviewAttribute = 'data-outlook-gmail-read-preview';
  const messageRowStyles = new WeakMap();
  const unreadPreviewSamples = new WeakMap();
  const messageRowRevisions = new WeakMap();
  const messagePresentationAttributes = new Set(['class', 'style', 'hidden', 'aria-hidden']);
  const folderSelector = '[data-folder-name], [data-folder-id], [role="treeitem"], [title*=" item"], [aria-label*=" item"]';
  const unreadAttribute = 'data-outlook-gmail-unread';
  const hiddenAttribute = 'data-outlook-gmail-hidden-folder';
  const rolloutRowSelector = '.outlook-gmail-rollout-row';
  const folderLabel = /^(.*?)\s+[-–—]\s+[\d,.\s]+ items?(?:\s*\(([\d,.\s]+) unread\))?\s*$/i;
  const visibilityStorageKey = 'outlook-gmail.folder-visibility';
  const visibilityChoices = new Map([['show', 'Show'], ['unread', 'Show if Unread'], ['hide', 'Hide']]);
  const folderKeys = new WeakMap();
  const folderPositions = new WeakMap();
  const folderControls = new WeakMap();
  const renderedBranches = new WeakMap();
  const cachedFolders = new Map();
  const cachedFoldersByName = new Map();
  const cachedChildren = new Map();
  const cachedMailboxes = new Set();
  const observedUnread = new Map();
  const pendingVisibility = new Map();
  const folderCacheInterval = 15000;
  const unreadObservationLifetime = 2 * folderCacheInterval;
  let visibility = new Map();

  function cleanTreeLabel(label) {
    return label.replace(/\p{Co}/gu, '').trim();
  }

  function normalizeVisibilityKey(key) {
    if (!key.startsWith('[') || !/\p{Co}/u.test(key)) return key;
    try {
      const path = JSON.parse(key);
      if (Array.isArray(path) && typeof path[0] === 'string') {
        path[0] = cleanTreeLabel(path[0]);
        return JSON.stringify(path);
      }
    } catch {
      // Ignore malformed paths in old preferences.
    }
    return key;
  }

  function savedChoice(entry) {
    return typeof entry === 'string' ? entry : entry?.choice;
  }

  function readVisibility() {
    const saved = JSON.parse(localStorage.getItem(visibilityStorageKey) || '{}');
    const entries = Object.entries(saved || {}).filter(([, entry]) => visibilityChoices.has(savedChoice(entry)));
    const merged = new Map(entries);
    for (const [key, entry] of entries) {
      const normalized = normalizeVisibilityKey(key);
      if (key === normalized) continue;
      if (!merged.has(normalized)) merged.set(normalized, entry);
      merged.delete(key);
    }
    for (const [key, entry] of pendingVisibility) {
      if (entry === null) merged.delete(key);
      else merged.set(key, entry);
    }
    return merged;
  }

  try {
    visibility = readVisibility();
  } catch {
    // Folder visibility can still be adjusted for the current page.
  }

  function setFolderVisibility({ keys }, choice) {
    try {
      visibility = readVisibility();
    } catch {
      // Use the most recent in-memory settings if storage is unavailable.
    }
    // Keep the cache ID connected to the DOM and path across loads that lack the cache match.
    const aliases = new Set(keys);
    for (const key of keys) {
      const savedAliases = visibility.get(key)?.aliases;
      if (!Array.isArray(savedAliases)) continue;
      for (const alias of savedAliases) {
        if (typeof alias === 'string') aliases.add(normalizeVisibilityKey(alias));
      }
    }
    const entry = choice === 'inherit' ? null : { choice, aliases: [...aliases] };
    for (const key of aliases) {
      pendingVisibility.set(key, entry);
      if (entry === null) visibility.delete(key);
      else visibility.set(key, entry);
    }
    try {
      localStorage.setItem(visibilityStorageKey, JSON.stringify(Object.fromEntries(visibility)));
      pendingVisibility.clear();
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

    .outlook-gmail-rollout .outlook-gmail-more, .outlook-gmail-visibility button {
      background: transparent;
      border: 0;
      border-radius: 4px;
      color: inherit;
      font: inherit;
      text-align: start;
      cursor: pointer;
    }

    .outlook-gmail-rollout {
      --outlook-gmail-label-start: 48px;
      margin-block: 4px;
      border-block-start: 1px solid var(--colorNeutralStroke2, color-mix(in srgb, currentColor 16%, transparent));
    }

    .outlook-gmail-rollout .outlook-gmail-more {
      display: grid;
      grid-template-columns: 24px minmax(0, 1fr);
      align-items: center;
      padding: 0 8px;
      padding-inline-start: calc(var(--outlook-gmail-label-start) - 24px);
      min-height: 32px;
      width: 100%;
    }

    .outlook-gmail-rollout-icon {
      justify-self: center;
      width: 7px;
      height: 7px;
      border: solid currentColor;
      border-width: 0 1.5px 1.5px 0;
      transform: rotate(45deg);
    }

    .outlook-gmail-more[aria-expanded="true"] .outlook-gmail-rollout-icon {
      transform: rotate(225deg);
    }

    .outlook-gmail-rollout-row {
      box-sizing: border-box;
      margin-inline-start: var(--outlook-gmail-folder-indent, 0px);
    }

    .outlook-gmail-visibility button {
      display: block;
      letter-spacing: inherit;
      min-height: 32px;
      padding: 4px 12px;
      width: 100%;
    }

    .outlook-gmail-rollout .outlook-gmail-more:hover, .outlook-gmail-visibility button:hover {
      background: var(--colorNeutralBackground1Hover, color-mix(in srgb, currentColor 10%, transparent));
    }

    .outlook-gmail-visibility > [role="menuitem"] {
      position: relative;
      padding-inline-start: var(--visibility-label-start, 34px);
      padding-inline-end: 30px;
    }

    .outlook-gmail-visibility-eye, .outlook-gmail-visibility-chevron {
      position: absolute;
      inset-block-start: 50%;
      display: grid;
      place-items: center;
      transform: translateY(-50%);
    }

    .outlook-gmail-visibility-eye {
      inset-inline-start: var(--visibility-icon-center, 16px);
      width: 20px;
      margin-inline-start: -10px;
    }

    .outlook-gmail-visibility-chevron {
      inset-inline-end: var(--visibility-chevron-center, 18px);
      width: 16px;
      margin-inline-end: -8px;
    }

    .outlook-gmail-visibility-eye::before, .outlook-gmail-visibility-eye::after {
      content: '';
      grid-area: 1 / 1;
      box-sizing: border-box;
      border: 1.25px solid currentColor;
    }

    .outlook-gmail-visibility-eye::before {
      width: 11px;
      height: 11px;
      border-radius: 70% 12%;
      transform: rotate(45deg);
    }

    .outlook-gmail-visibility-eye::after {
      width: 5px;
      height: 5px;
      border-radius: 50%;
    }

    .outlook-gmail-visibility-chevron:empty::after {
      content: '';
      width: 7px;
      height: 7px;
      border: solid currentColor;
      border-width: 1.25px 1.25px 0 0;
      transform: rotate(45deg);
    }

    .outlook-gmail-visibility-chevron:dir(rtl):empty::after {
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

    ${messageRowSelector} {
      border-bottom-color: color-mix(in srgb, currentColor 10%, transparent) !important;
    }

    @media (forced-colors: none) {
      ${messageListSelector} {
        --outlook-gmail-list-surface: #fff;
        --outlook-gmail-unread-surface: #f6f8fc;
        --outlook-gmail-hover-surface: #eef2f7;
        --outlook-gmail-list-accent: var(--themePrimary, var(--colorBrandForeground1, #0f6cbd));
        --outlook-gmail-read-heading-color: var(--outlook-gmail-unread-preview, #5f6368);
        --outlook-gmail-read-preview-color: color-mix(in srgb, var(--outlook-gmail-read-heading-color), var(--outlook-gmail-list-surface) 10%);
      }

      ${messageListSelector}[${darkMessageListAttribute}] {
        --outlook-gmail-list-surface: #151515;
        --outlook-gmail-unread-surface: #202020;
        --outlook-gmail-hover-surface: #262626;
        --outlook-gmail-read-heading-color: var(--outlook-gmail-unread-preview, #a6a6a6);
        --outlook-gmail-read-preview-color: color-mix(in srgb, var(--outlook-gmail-read-heading-color), var(--outlook-gmail-list-surface) 16%);
        --outlook-gmail-list-accent: var(--themePrimary, var(--colorBrandForeground1, #479ef5));
      }

      ${messageListSelector},
      ${messageListSelector} :is([role="complementary"], [role="listbox"]),
      ${messageRowSelector} {
        background-color: var(--outlook-gmail-list-surface) !important;
      }

      ${messageRowSelector}${unreadMessageSelector} {
        background-color: var(--outlook-gmail-unread-surface) !important;
      }

      ${messageRowSelector}:hover {
        background-color: var(--outlook-gmail-hover-surface) !important;
      }

      ${messageRowSelector}[aria-selected="true"] {
        background-color: color-mix(in srgb, var(--outlook-gmail-list-surface), var(--outlook-gmail-list-accent) 16%) !important;
      }

      ${readMessageSelector} [${readPreviewAttribute}],
      ${readMessageSelector} [${readPreviewAttribute}] :is(div, ${inlineMessageText}):not(time, time *, ${messageControls}, ${messageControls} *) {
        color: var(--outlook-gmail-read-preview-color) !important;
      }

      ${readMessageSelector} [${readHeadingAttribute}],
      ${readMessageSelector} [${readHeadingAttribute}] :is(div, ${inlineMessageText}):not(time, time *, ${messageControls}, ${messageControls} *) {
        color: var(--outlook-gmail-read-heading-color) !important;
        font-weight: 600 !important;
      }
    }

    :root:not([${showColumnHeadersAttribute}]) ${messageListSelector}
    div:has(> button[aria-label="Sort message list by From" i]):has(> button[aria-label="Sort message list by Subject" i]):has(> button[aria-label="Sort message list by Received" i]) {
      display: none !important;
    }

    [${columnHeadersOption}][aria-checked="false"] .fui-MenuItem__checkmark {
      visibility: hidden;
    }
  `;
  restoreColumnHeaders();
  document.head.append(style);

  function restoreColumnHeaders() {
    try {
      setColumnHeaders(localStorage.getItem(columnHeadersStorageKey) === 'true');
    } catch {
      // Keep the current preference if browser storage is unavailable.
    }
  }

  function setColumnHeaders(visible) {
    document.documentElement.toggleAttribute(showColumnHeadersAttribute, visible);
    for (const option of document.querySelectorAll(`[${columnHeadersOption}]`)) {
      option.setAttribute('aria-checked', String(visible));
    }
  }

  function updateSortMenu() {
    for (const menu of document.querySelectorAll(sortMenuSelector)) {
      if (menu.querySelector(`[${columnHeadersOption}]`)) continue;
      const groups = menu.querySelectorAll(':scope > .fui-MenuGroup');
      const lastGroup = [...groups].at(-1);
      const divider = menu.querySelector(':scope > .fui-MenuDivider');
      const headingTemplate = lastGroup?.querySelector(':scope > .fui-MenuGroupHeader');
      const template = menu.querySelector('[role="menuitemradio"][aria-checked="true"]');
      if (!divider || !headingTemplate || !template?.querySelector('.fui-MenuItem__content')) continue;

      const heading = headingTemplate.cloneNode(false);
      heading.id = `${headingTemplate.id}-outlook-gmail-show`;
      heading.textContent = 'Show';
      const section = document.createElement('div');
      section.className = lastGroup.className;
      section.setAttribute('role', 'group');
      section.setAttribute('aria-labelledby', heading.id);
      const option = template.cloneNode(true);
      option.removeAttribute('id');
      option.removeAttribute('name');
      option.removeAttribute('title');
      option.setAttribute('role', 'menuitemcheckbox');
      option.setAttribute(columnHeadersOption, '');
      option.setAttribute('aria-checked', String(document.documentElement.hasAttribute(showColumnHeadersAttribute)));
      option.querySelector('.fui-MenuItem__content').textContent = 'Column Headers';
      option.addEventListener('click', event => {
        event.stopPropagation();
        const visible = !document.documentElement.hasAttribute(showColumnHeadersAttribute);
        setColumnHeaders(visible);
        try {
          localStorage.setItem(columnHeadersStorageKey, String(visible));
        } catch {
          // The checkbox remains usable while the page is open.
        }
      });
      option.addEventListener('keydown', event => {
        if (event.key !== ' ' && event.key !== 'Enter') return;
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) option.click();
      });
      section.append(heading, option);
      lastGroup.after(divider.cloneNode(false), section);
    }
  }

  function messageDetails(label) {
    let name = label.trim().replace(/\s+/g, ' ');
    let state;
    let external = false;
    for (let match; (match = name.match(messageStatusPrefix));) {
      const status = match[1].toLowerCase();
      if (status === 'read' || status === 'unread') state ??= status;
      if (status === 'external sender') external = true;
      name = name.slice(match[0].length);
    }

    return { name, state: state ?? 'read', external };
  }

  function currentMessageState(row, fallback) {
    // The row's action describes the transition Outlook can make from its current state.
    const canMarkRead = Boolean(row.querySelector(markAsRead));
    const canMarkUnread = Boolean(row.querySelector(markAsUnread));
    if (canMarkRead !== canMarkUnread) return canMarkRead ? 'unread' : 'read';
    return fallback;
  }

  function messageText(row, { name, external }) {
    const parts = [];
    for (const element of row.querySelectorAll(`div, ${inlineMessageText}`)) {
      const previous = parts.at(-1);
      if (previous?.composite && previous.element.contains(element)) continue;
      if (element.closest(`${messageControls}, time`)) continue;
      const ownText = [...element.childNodes].filter(node => node.nodeType === Node.TEXT_NODE)
        .map(node => node.textContent).join('').trim().replace(/\s+/g, ' ');
      let text = ownText;
      if (element.childElementCount && (ownText || element.childElementCount > 1) &&
        element.matches(`div[title], ${inlineMessageText}`) &&
        !element.querySelector(`${messageControls}, time`)) {
        const renderedText = element.innerText.trim().replace(/\s+/g, ' ');
        if (renderedText && name.includes(renderedText) &&
          (element.matches(inlineMessageText) || renderedText === element.title.trim())) text = renderedText;
      }
      if (!text || /^(?:today|yesterday|(?:\S+\s+)?\d{1,2}:\d{2}(?:\s*[ap]m)?)$/i.test(text)) continue;
      if (element.getBoundingClientRect().height > 2 && getComputedStyle(element).visibility === 'visible') {
        parts.push({ element, text, composite: text !== ownText });
      }
    }

    if (external) {
      const badge = parts.findIndex(({ text }) => /^external(?: sender)?$/i.test(text));
      if (badge !== -1) {
        // Preserve a short subject such as "External" when it is the only matching text after the status.
        const preview = trailingMessagePreview(parts, name);
        const text = parts[badge].text.toLowerCase();
        if (!name.toLowerCase().includes(text) || parts.length > (preview ? 3 : 2)) parts.splice(badge, 1);
      }
    }
    return parts;
  }

  function trailingMessagePreview(parts, name) {
    const content = name.trim().replace(/\s+/g, ' ').replace(/\s+No conversations selected$/i, '');
    // The preview trails the sender, subject, and timestamp in Outlook's accessible row name.
    return parts.slice(2).findLast(({ text }) => content.endsWith(` ${text}`));
  }

  function isDarkMessageList(list) {
    const css = getComputedStyle(list);
    // Outlook may leave the .dark class on the page while applying its light palette.
    for (const token of ['--neutralPrimarySurface', '--colorNeutralBackground1']) {
      const color = css.getPropertyValue(token).trim();
      const hex = color.match(/^#([\da-f]{3}|[\da-f]{6})$/i)?.[1];
      const rgb = hex
        ? (hex.length === 3 ? [...hex].map(digit => digit.repeat(2)) : hex.match(/../g)).map(channel => parseInt(channel, 16))
        : color.match(/^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?=\s*[,/)])/i)?.slice(1).map(Number);
      if (!rgb) continue;
      const [red, green, blue] = rgb;
      return 0.2126 * red + 0.7152 * green + 0.0722 * blue < 128;
    }
    if (css.colorScheme === 'light' || css.colorScheme === 'dark') return css.colorScheme === 'dark';
    return Boolean(list.closest('.dark'));
  }

  function updateMessageListAppearance() {
    for (const list of document.querySelectorAll(messageListSelector)) {
      list.toggleAttribute(darkMessageListAttribute, isDarkMessageList(list));
      let sample = unreadPreviewSamples.get(list);
      if (!sample || !list.contains(sample.row) || !sample.row.contains(sample.element) ||
        sample.row.getAttribute('aria-label') !== sample.label ||
        messageRowRevisions.get(sample.row) !== sample.revision ||
        sample.row.getAttribute('aria-selected') === 'true') {
        sample = undefined;
        const rows = list.querySelectorAll(`[role="option"][data-focusable-row]${unreadMessageSelector}:not([aria-selected="true"])`);
        for (const row of [...rows].slice(0, 6)) {
          const label = row.getAttribute('aria-label');
          const details = messageDetails(label);
          const preview = trailingMessagePreview(messageText(row, details), details.name);
          if (!preview) continue;
          sample = { row, label, element: preview.element, revision: messageRowRevisions.get(row) };
          break;
        }
        unreadPreviewSamples.set(list, sample);
      }

      const color = sample ? getComputedStyle(sample.element).color : '';
      if (list.style.getPropertyValue('--outlook-gmail-unread-preview') !== color) {
        list.style.setProperty('--outlook-gmail-unread-preview', color);
      }
    }
  }

  function updateMessageRows() {
    for (const row of document.querySelectorAll(`${messageRowSelector}[aria-label], ${messageRowSelector}[${messageStateAttribute}]`)) {
      const label = row.getAttribute('aria-label');
      const revision = messageRowRevisions.get(row);
      const previous = messageRowStyles.get(row);
      if (previous && previous.label === label && previous.revision === revision &&
        (previous.state !== 'read' || previous.headings.length === 2) &&
        previous.headings.every(heading => row.contains(heading)) &&
        (!previous.preview || row.contains(previous.preview))) continue;

      for (const heading of previous?.headings || []) heading.removeAttribute(readHeadingAttribute);
      previous?.preview?.removeAttribute(readPreviewAttribute);
      const details = label ? messageDetails(label) : null;
      // Outlook can remove the row action when focus returns to the list.
      const fallback = previous?.label === label ? previous.state : details?.state;
      const state = details && currentMessageState(row, fallback);
      const { headings, preview } = state === 'read' ? findReadMessageFields(row, details) : { headings: [] };
      for (const heading of headings) heading.setAttribute(readHeadingAttribute, '');
      preview?.setAttribute(readPreviewAttribute, '');
      messageRowStyles.set(row, { label, revision, state, headings, preview });
      if (!state) row.removeAttribute(messageStateAttribute);
      else if (row.getAttribute(messageStateAttribute) !== state) row.setAttribute(messageStateAttribute, state);
    }
  }

  function findReadMessageFields(row, details) {
    const parts = messageText(row, details);
    const preview = trailingMessagePreview(parts, details.name);
    const fields = parts.filter(({ element }) => !preview?.element.contains(element));
    const name = preview ? details.name.slice(0, details.name.lastIndexOf(preview.text)) : details.name;
    const headings = [];
    let offset = 0;
    for (let field = 0; field < 2; field++) {
      const match = fields
        .filter(({ element }) => !headings.some(heading => heading.contains(element) || element.contains(heading)))
        .map(part => ({ ...part, index: name.indexOf(part.text, offset) }))
        .filter(({ index }) => index >= 0)
        .sort((left, right) => left.index - right.index || right.text.length - left.text.length)[0];
      if (!match) break;
      headings.push(match.element);
      // A repeated sender or one of its nested fragments cannot also claim the subject's slot.
      offset = match.index + match.text.length;
    }
    for (const { element } of fields) {
      if (headings.length === 2) break;
      if (!headings.some(heading => heading.contains(element) || element.contains(heading))) headings.push(element);
    }
    return { headings, preview: preview?.element };
  }

  function readFolder(row) {
    if (row.closest(rolloutRowSelector)) return null;
    const details = [row.getAttribute('aria-label'), row.getAttribute('title')]
      .map(value => value?.match(folderLabel)).find(Boolean);
    if (!details) {
      // A row Outlook no longer describes as a folder must remain reachable.
      row.removeAttribute(hiddenAttribute);
      folderKeys.delete(row);
      return null;
    }

    const name = details[1];
    const label = Array.from(row.querySelectorAll('span, [data-folder-label]'))
      .find(element => element.textContent.trim() === name && !element.closest('[aria-hidden="true"]')) || row;
    const level = Number(row.getAttribute('aria-level'));
    const position = label.getBoundingClientRect();
    if (position.width > 0) {
      const rtl = getComputedStyle(label).direction === 'rtl';
      const rowBounds = row.getBoundingClientRect();
      const navigationBounds = row.closest(navigationSelector).getBoundingClientRect();
      folderPositions.set(row, {
        indent: rtl ? -position.right : position.left,
        start: rtl ? navigationBounds.right - rowBounds.right : rowBounds.left - navigationBounds.left,
      });
    }
    const knownPosition = folderPositions.get(row);
    const expansion = row.getAttribute('aria-expanded') ||
      row.querySelector(':scope > [aria-expanded], :scope > * > button[aria-expanded]')?.getAttribute('aria-expanded');

    return {
      row,
      label,
      name,
      level,
      indent: knownPosition?.indent,
      start: knownPosition?.start,
      laidOut: Boolean(knownPosition),
      expanded: expansion,
      unread: /[1-9]/.test(details[2] || ''),
      children: [],
    };
  }

  function treeLabel(tree) {
    const explicit = tree.getAttribute('aria-label');
    if (explicit) return cleanTreeLabel(explicit);
    const labelId = tree.getAttribute('aria-labelledby')?.trim().split(/\s+/)[0];
    const label = labelId && document.getElementById(labelId);
    if (!label) return '';
    const walker = document.createTreeWalker(label, NodeFilter.SHOW_TEXT);
    let text = '';
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const decoration = node.parentElement?.closest('[aria-hidden="true"], button, [role="button"], svg, [data-fui-icon]');
      if (decoration && decoration !== label && label.contains(decoration)) continue;
      text += node.textContent;
    }
    return cleanTreeLabel(text);
  }

  function mailboxScope(tree) {
    const scope = treeLabel(tree).toLowerCase();
    return /^\S+@\S+$/.test(scope) ? scope : '';
  }

  function matchCachedFolder(folder, parent, tree, singleMailbox) {
    const id = folder.row.getAttribute('data-folder-id');
    if (cachedFolders.has(id)) return cachedFolders.get(id);

    const candidates = (cachedFoldersByName.get(folder.name.toLowerCase()) || []).filter(candidate =>
      !parent?.cachedFolder || candidate.parentId === parent.cachedFolder.id);
    const mailbox = mailboxScope(tree);
    const matches = candidates.filter(candidate => !mailbox || !candidate.mailbox || mailbox === candidate.mailbox);
    if (matches.length === 1) return matches[0];
    // The sidebar can use a sign-in address while the cache uses the mailbox's primary address.
    if (!matches.length && singleMailbox && candidates.length === 1) return candidates[0];
  }

  function updateFolderVisibility(navigation, folders) {
    let controls = folderControls.get(navigation);
    const hiddenFolders = [];
    for (const folder of folders) {
      folder.visibleBranch = folder.matchesVisibility || Boolean(folder.parent?.visibleBranch);
      folder.row.toggleAttribute(hiddenAttribute, !folder.visibleBranch);
      if (!folder.visibleBranch) hiddenFolders.push(folder);
    }

    if (!hiddenFolders.length) {
      controls?.section.remove();
      folderControls.delete(navigation);
      return;
    }

    if (!controls) {
      const button = document.createElement('button');
      button.type = 'button';
      button.className = 'outlook-gmail-more';
      const caret = document.createElement('span');
      caret.className = 'outlook-gmail-rollout-icon';
      caret.setAttribute('aria-hidden', 'true');
      const label = document.createElement('span');
      const list = document.createElement('div');
      list.setAttribute('role', 'group');
      list.setAttribute('aria-label', 'Hidden folders');
      const section = document.createElement('div');
      section.className = 'outlook-gmail-rollout';
      button.append(caret, label);
      section.append(button, list);
      controls = { button, label, list, section, shown: false, rows: new Map() };
      folderControls.set(navigation, controls);
      button.addEventListener('click', () => {
        controls.shown = !controls.shown;
        scheduleUpdate();
      });
    }

    const { button, label, list, section, shown } = controls;
    const text = shown ? 'Less' : 'More';
    if (label.textContent !== text) label.textContent = text;
    if (button.getAttribute('aria-expanded') !== String(shown)) button.setAttribute('aria-expanded', String(shown));
    list.hidden = !shown;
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
    if (anchor.nextElementSibling !== section) anchor.after(section);

    const sample = folders.find(folder => folder.visibleBranch && !folder.parent && folder.tree === last.tree);
    if (sample) {
      const bounds = section.getBoundingClientRect();
      const name = sample.label.getBoundingClientRect();
      const offset = getComputedStyle(section).direction === 'rtl' ? bounds.right - name.right : name.left - bounds.left;
      if (offset >= 24 && offset <= 100) section.style.setProperty('--outlook-gmail-label-start', `${offset}px`);
    }
    updateRolloutRows(controls, shown ? hiddenFolders : [], navigation);
  }

  function cloneRolloutRow(source) {
    // Keep Outlook's row mounted for React and reuse its complete visual tree below More.
    const clone = source.cloneNode(true);
    const controlSelector = 'button, [role="button"], a';
    const controls = [...clone.querySelectorAll(controlSelector)];
    clone.removeAttribute(hiddenAttribute);
    clone.removeAttribute('id');
    clone.removeAttribute('data-tabster');
    clone.removeAttribute('draggable');
    for (const element of clone.querySelectorAll('[id]')) element.removeAttribute('id');
    for (const nested of clone.querySelectorAll(folderSelector)) {
      if ([nested.getAttribute('aria-label'), nested.title].some(label => label && folderLabel.test(label))) nested.remove();
    }
    if (!clone.hasAttribute('role')) clone.setAttribute('role', 'treeitem');
    clone.tabIndex = 0;

    clone.addEventListener('click', event => {
      const control = event.target.closest(controlSelector);
      const index = controls.indexOf(control);
      event.preventDefault();
      event.stopPropagation();
      if (index === -1) source.click();
      else source.querySelectorAll(controlSelector)[index]?.click();
    });
    const openContextMenu = (x, y) => source.dispatchEvent(new MouseEvent('contextmenu', {
      bubbles: true, cancelable: true, button: 2, clientX: x, clientY: y,
    }));
    clone.addEventListener('contextmenu', event => {
      event.preventDefault();
      event.stopPropagation();
      openContextMenu(event.clientX, event.clientY);
    });
    clone.addEventListener('keydown', event => {
      if (event.key === 'ContextMenu' || (event.key === 'F10' && event.shiftKey)) {
        event.preventDefault();
        event.stopPropagation();
        const bounds = clone.getBoundingClientRect();
        openContextMenu(bounds.left, bounds.bottom);
      } else if (event.target === clone && (event.key === 'Enter' || event.key === ' ')) {
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) source.click();
      } else if (event.target === clone) {
        const rtl = getComputedStyle(clone).direction === 'rtl';
        const expansion = clone.getAttribute('aria-expanded');
        const shouldToggle = (expansion === 'false' && event.key === (rtl ? 'ArrowLeft' : 'ArrowRight')) ||
          (expansion === 'true' && event.key === (rtl ? 'ArrowRight' : 'ArrowLeft'));
        const toggle = shouldToggle && source.querySelector('button[aria-expanded], button[aria-label^="Expand" i], button[aria-label^="Collapse" i], button[aria-hidden="true"]');
        if (toggle) {
          event.preventDefault();
          event.stopPropagation();
          toggle.click();
        }
      }
    });
    return clone;
  }

  function updateRolloutRows({ rows, list }, folders, navigation) {
    const sources = new Set(folders.map(folder => folder.row));
    for (const [source, row] of rows) {
      if (sources.has(source)) continue;
      row.wrapper.remove();
      rows.delete(source);
    }

    if (!folders.length) return;
    const rtl = getComputedStyle(list).direction === 'rtl';
    const listBounds = list.getBoundingClientRect();
    const navigationBounds = navigation.getBoundingClientRect();
    const start = rtl ? navigationBounds.right - listBounds.right : listBounds.left - navigationBounds.left;
    let previous = null;
    for (const folder of folders) {
      let row = rows.get(folder.row);
      if (!row) {
        const wrapper = document.createElement('div');
        wrapper.className = 'outlook-gmail-rollout-row';
        row = { wrapper };
        rows.set(folder.row, row);
      }

      const indent = `${Math.max(0, (folder.start ?? start) - start)}px`;
      if (row.wrapper.style.getPropertyValue('--outlook-gmail-folder-indent') !== indent) {
        row.wrapper.style.setProperty('--outlook-gmail-folder-indent', indent);
      }
      const markup = folder.row.outerHTML;
      const focused = row.wrapper.contains(document.activeElement);
      if (row.markup !== markup) {
        row.markup = markup;
        row.wrapper.replaceChildren(cloneRolloutRow(folder.row));
      }
      const next = previous ? previous.nextElementSibling : list.firstElementChild;
      if (next !== row.wrapper) list.insertBefore(row.wrapper, next);
      if (focused && !row.wrapper.contains(document.activeElement)) row.wrapper.firstElementChild.focus({ preventScroll: true });
      previous = row.wrapper;
    }
  }

  function shouldShow(choice, unread) {
    return choice === 'show' || (choice === 'unread' && unread);
  }

  function visibilityChoice(keys) {
    return keys.map(key => savedChoice(visibility.get(key))).find(Boolean);
  }

  function collapsedChildren(cacheId, path, remembered, seen = new Set()) {
    if (cacheId && seen.has(cacheId)) return { unread: false, override: false };
    if (cacheId) seen.add(cacheId);
    const cached = cachedChildren.get(cacheId) || [];
    const unmatched = new Set(remembered);
    let unread = false;
    let override = false;
    for (const child of cached) {
      const previous = remembered.find(entry => entry.cacheId === child.id) ||
        remembered.find(entry => !entry.cacheId && entry.name.toLowerCase() === child.name &&
          cached.filter(candidate => candidate.name === child.name).length === 1);
      unmatched.delete(previous);
      const childPath = [...path, child.displayName];
      const descendants = collapsedChildren(child.id, childPath, previous?.children || [], seen);
      const ownUnread = observedUnread.get(child.id)?.unread ?? (child.unreadCount > 0);
      const childUnread = ownUnread || descendants.unread;
      const choice = visibilityChoice([...(previous?.keys || []), `id:${child.id}`, JSON.stringify(childPath)]);
      unread ||= childUnread;
      override ||= descendants.override || shouldShow(choice, childUnread);
    }
    for (const child of unmatched) {
      // Previously matched rows follow the cache when it removes or moves them.
      if (child.cacheId) continue;
      const descendants = collapsedChildren(undefined, [...path, child.name], child.children, seen);
      const childUnread = child.unread || descendants.unread;
      unread ||= childUnread;
      override ||= descendants.override || shouldShow(visibilityChoice(child.keys), childUnread);
    }
    return { unread, override };
  }

  function updateFolders(navigation) {
    const folders = Array.from(navigation.querySelectorAll(`${folderSelector}, [${hiddenAttribute}]`), readFolder).filter(Boolean);
    const mailboxes = new Set([navigation, ...navigation.querySelectorAll('[role="tree"], [role="group"]:is([aria-label], [aria-labelledby])')]
      .map(mailboxScope).filter(Boolean));
    const singleMailbox = mailboxes.size === 1 && cachedMailboxes.size === 1;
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
      folder.cachedFolder = matchCachedFolder(folder, parent, tree, singleMailbox);
      const domId = folder.row.getAttribute('data-folder-id');
      const pathKey = JSON.stringify(folder.path);
      const domKey = domId && `id:${domId}`;
      const cacheKey = folder.cachedFolder && `id:${folder.cachedFolder.id}`;
      folder.identity = domKey || pathKey;
      folder.keys = [...new Set([cacheKey, domKey, pathKey].filter(Boolean))];
      const inherited = parent?.visibility || 'show';
      folder.explicitVisibility = visibilityChoice(folder.keys);
      folder.visibility = folder.explicitVisibility || inherited;
      folderKeys.set(folder.row, { identity: folder.identity, keys: folder.keys, inherited: parent ? inherited : null });
      ancestors.push(folder);
    }

    // Keep newer sidebar counts after collapse until the cache catches up.
    for (const { cachedFolder, unread } of folders) {
      if (!cachedFolder) continue;
      if (unread === (cachedFolder.unreadCount > 0)) {
        observedUnread.delete(cachedFolder.id);
      } else {
        observedUnread.set(cachedFolder.id, {
          unread,
          cachedCount: cachedFolder.unreadCount,
          expiresAt: performance.now() + unreadObservationLifetime,
        });
      }
    }

    const boldLabels = new Set();
    for (const folder of [...folders].reverse()) {
      const previous = renderedBranches.get(folder.row);
      const remembered = previous?.identity === folder.identity ? previous.children : [];
      const collapsed = folder.expanded === 'false' ||
        (!folder.expanded && remembered.length > 0 && !folder.children.length);
      const cachedId = folder.cachedFolder?.id;
      const hidden = collapsed && !folder.children.length ? collapsedChildren(cachedId, folder.path, remembered) : null;
      const children = hidden ? remembered : folder.children.map(child => child.snapshot);
      if (!collapsed || folder.children.length) {
        renderedBranches.set(folder.row, { identity: folder.identity, children });
      }

      const childOverride = hidden?.override || folder.children.some(child => child.matchesOverride);
      folder.subtreeUnread = folder.unread || hidden?.unread || folder.children.some(child => child.subtreeUnread);
      folder.matchesOverride = shouldShow(folder.explicitVisibility, folder.subtreeUnread) || childOverride;
      folder.matchesVisibility = shouldShow(folder.visibility, folder.subtreeUnread) || childOverride;
      folder.snapshot = { name: folder.name, keys: folder.keys, cacheId: cachedId, unread: folder.unread, children };
      if (folder.unread || (collapsed && folder.subtreeUnread)) boldLabels.add(folder.label);
    }

    for (const label of navigation.querySelectorAll(`[${unreadAttribute}]`)) {
      if (!boldLabels.has(label) && !label.closest(rolloutRowSelector)) label.removeAttribute(unreadAttribute);
    }
    for (const label of boldLabels) {
      if (!label.hasAttribute(unreadAttribute)) label.setAttribute(unreadAttribute, '');
    }
    updateFolderVisibility(navigation, folders);
  }

  const outlookMenuSelector = '.fui-MenuList[role="menu"]';
  const visibilityChevrons = new WeakMap();
  let pendingFolderMenu;
  let activeFolderMenu;

  function placeVisibilitySubmenu(menu, group) {
    const itemSelector = '[role^="menuitem"], button, [aria-haspopup]';
    const elements = [...menu.querySelectorAll('*')];
    const findLabel = pattern => elements.findLast(element => {
      if (group.contains(element) || element.contains(group) || !element.getClientRects().length) return false;
      const label = element.getAttribute('aria-labelledby')?.split(/\s+/)
        .map(id => document.getElementById(id)?.textContent).join(' ');
      return [element.getAttribute('aria-label'), element.getAttribute('title'), label, element.textContent]
        .some(value => value && pattern.test(value));
    });
    const colorLabel = findLabel(/change\s*colou?r/i);
    const label = findLabel(/change\s*folder\s*count/i) || colorLabel;
    if (!label) {
      if (!menu.contains(group)) menu.append(group);
      return;
    }

    let entry = label.closest(itemSelector) || label;
    if (!menu.contains(entry) || entry === menu) entry = label;
    const nativeItem = entry;
    const nativeLabel = nativeItem.querySelector('.fui-MenuItem__content') || label;
    const appearance = getComputedStyle(nativeLabel);
    for (const property of ['color', 'font-family', 'font-size', 'font-weight', 'font-style', 'line-height', 'letter-spacing']) {
      group.style.setProperty(property, appearance.getPropertyValue(property));
    }
    while (entry.parentElement !== menu && !entry.parentElement.matches('[role="group"]') &&
      ![...entry.parentElement.children].some(sibling => sibling !== entry && sibling !== group &&
        (sibling.matches(itemSelector) || sibling.querySelector(itemSelector)))) {
      entry = entry.parentElement;
    }
    if (entry.nextElementSibling !== group) entry.after(group);
    alignVisibilityIcons(group, nativeLabel, nativeItem, colorLabel?.closest(itemSelector));
  }

  function renderedLabelBounds(label) {
    const walker = document.createTreeWalker(label, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const start = node.textContent.search(/\S/);
      if (start < 0) continue;
      range.setStart(node, start);
      range.setEnd(node, node.textContent.trimEnd().length);
      const bounds = range.getBoundingClientRect();
      if (bounds.width > 0) return bounds;
    }
    return label.getBoundingClientRect();
  }

  function renderedMenuChevron(item, rtl) {
    if (!item) return;
    const bounds = item.getBoundingClientRect();
    const slot = item.querySelector('.fui-MenuItem__submenuIndicator, .ms-ContextualMenu-submenuIcon');
    const icons = slot ? [slot, ...slot.querySelectorAll('svg')] : [...item.querySelectorAll('svg')];
    // Outlook builds can render the same chevron without Fluent's named slot.
    for (const svg of icons.reverse()) {
      if (!svg.matches('svg')) continue;
      const rect = svg.getBoundingClientRect();
      const endGap = rtl ? rect.left - bounds.left : bounds.right - rect.right;
      const { visibility, opacity } = getComputedStyle(svg);
      if (rect.width > 0 && rect.height > 0 && visibility === 'visible' && opacity !== '0' &&
        (slot || (endGap >= 0 && endGap <= 32 && rect.width <= 24))) {
        return { svg, rect };
      }
    }
  }

  function alignVisibilityIcons(group, label, item, colorItem) {
    const trigger = group.firstElementChild;
    const bounds = trigger.getBoundingClientRect();
    const rtl = getComputedStyle(trigger).direction === 'rtl';
    const text = renderedLabelBounds(label);
    const iconSelector = '.fui-MenuItem__icon, .ms-ContextualMenu-icon';
    const icon = (colorItem?.querySelector(iconSelector) || item.querySelector(iconSelector))?.getBoundingClientRect();
    const nativeChevron = renderedMenuChevron(colorItem, rtl) || renderedMenuChevron(item, rtl);
    const arrow = nativeChevron?.rect;

    const labelStart = rtl ? bounds.right - text.right : text.left - bounds.left;
    const iconCenter = icon && (rtl ? bounds.right - icon.right : icon.left - bounds.left) + icon.width / 2;
    const arrowCenter = arrow && (rtl ? arrow.left - bounds.left : bounds.right - arrow.right) + arrow.width / 2;
    if (labelStart >= 20) trigger.style.setProperty('--visibility-label-start', `${labelStart}px`);
    if (iconCenter >= 8) trigger.style.setProperty('--visibility-icon-center', `${iconCenter}px`);
    const chevron = trigger.querySelector('.outlook-gmail-visibility-chevron');
    if (!nativeChevron || arrowCenter < 5) return;
    if (visibilityChevrons.get(chevron) !== nativeChevron.svg) {
      const copy = nativeChevron.svg.cloneNode(true);
      copy.removeAttribute('id');
      for (const node of copy.querySelectorAll('[id]')) node.removeAttribute('id');
      chevron.replaceChildren(copy);
      visibilityChevrons.set(chevron, nativeChevron.svg);
    }
    const copy = chevron.firstElementChild;
    copy.style.margin = '0';
    copy.style.width = `${arrow.width}px`;
    copy.style.height = `${arrow.height}px`;
    trigger.style.setProperty('--visibility-chevron-center', `${arrowCenter}px`);
    // A native icon can carry transforms that shift its painted position in the new row.
    const rendered = copy.getBoundingClientRect();
    const shift = rendered.left + rendered.width / 2 - (arrow.left + arrow.width / 2);
    if (Math.abs(shift) > 0.25) {
      trigger.style.setProperty('--visibility-chevron-center', `${arrowCenter + (rtl ? -shift : shift)}px`);
    }
  }

  function rememberFolderMenu(event) {
    let row = event.target.closest?.(folderSelector);
    while (row && !folderKeys.has(row)) row = row.parentElement?.closest(folderSelector);
    if (!row?.closest(navigationSelector)) return;
    pendingFolderMenu = {
      row,
      identity: folderKeys.get(row).identity,
      existing: new Set([...document.querySelectorAll(outlookMenuSelector)].filter(menu => menu.getClientRects().length)),
      deadline: performance.now() + 2000,
    };
    scheduleUpdate();
  }

  function addVisibilitySubmenu(menu, row, identity) {
    const folder = folderKeys.get(row);
    if (!row.isConnected || folder?.identity !== identity) return;
    const { keys, inherited } = folder;
    const group = document.createElement('div');
    group.className = 'outlook-gmail-visibility';
    group.setAttribute('role', 'presentation');
    const trigger = document.createElement('button');
    trigger.type = 'button';
    trigger.textContent = 'Visibility';
    const eye = document.createElement('span');
    eye.className = 'outlook-gmail-visibility-eye';
    eye.setAttribute('aria-hidden', 'true');
    trigger.prepend(eye);
    const chevron = document.createElement('span');
    chevron.className = 'outlook-gmail-visibility-chevron';
    chevron.setAttribute('aria-hidden', 'true');
    trigger.append(chevron);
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
    const current = visibilityChoice(keys) || (inherited ? 'inherit' : 'show');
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
        const currentFolder = folderKeys.get(row);
        if (row.isConnected && currentFolder?.identity === identity) {
          setFolderVisibility(currentFolder, choice);
          for (const item of options) item.setAttribute('aria-checked', String(item === option));
        }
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
    placeVisibilitySubmenu(menu, group);
    activeFolderMenu = { menu, group };
  }

  function updateFolderMenu() {
    if (activeFolderMenu?.menu.isConnected) {
      placeVisibilitySubmenu(activeFolderMenu.menu, activeFolderMenu.group);
    } else {
      activeFolderMenu = undefined;
    }
    if (!pendingFolderMenu) return;
    if (performance.now() > pendingFolderMenu.deadline) {
      pendingFolderMenu = undefined;
      return;
    }
    const menu = [...document.querySelectorAll(outlookMenuSelector)].find(candidate =>
      !pendingFolderMenu.existing.has(candidate) && candidate.getClientRects().length &&
      /Create new subfolder|Mark all as read|Remove from Favorites/i.test(candidate.textContent));
    if (!menu) return;
    addVisibilitySubmenu(menu, pendingFolderMenu.row, pendingFolderMenu.identity);
    pendingFolderMenu = undefined;
  }

  function readFolderDatabase(name) {
    return new Promise((resolve, reject) => {
      const opening = indexedDB.open(name);
      opening.onupgradeneeded = () => opening.transaction.abort();
      opening.onerror = () => reject(opening.error);
      opening.onblocked = () => reject(new Error('Outlook folder database is blocked'));
      opening.onsuccess = () => {
        const database = opening.result;
        try {
          if (!database.objectStoreNames.contains('folders')) {
            resolve([]);
            return;
          }
          const request = database.transaction('folders', 'readonly').objectStore('folders').getAll();
          request.onsuccess = () => resolve(request.result);
          request.onerror = () => reject(request.error);
        } catch (error) {
          reject(error);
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
      cachedMailboxes.clear();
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
        if (folder.mailbox) cachedMailboxes.add(folder.mailbox);
        if (!cachedFoldersByName.has(folder.name)) cachedFoldersByName.set(folder.name, []);
        cachedFoldersByName.get(folder.name).push(folder);
        if (folder.parentId) {
          if (!cachedChildren.has(folder.parentId)) cachedChildren.set(folder.parentId, []);
          cachedChildren.get(folder.parentId).push(folder);
        }
      }
      const now = performance.now();
      for (const [id, observation] of observedUnread) {
        if (now >= observation.expiresAt || cachedFolders.get(id)?.unreadCount !== observation.cachedCount) {
          observedUnread.delete(id);
        }
      }
      scheduleUpdate();
    } catch {
      // A temporary database failure leaves the last successful snapshot available.
    } finally {
      refreshing = false;
    }
  }

  let scheduled = false;

  function update() {
    scheduled = false;
    document.querySelectorAll(navigationSelector).forEach(updateFolders);
    updateMessageRows();
    updateMessageListAppearance();
    updateSortMenu();
    updateFolderMenu();
  }

  function scheduleUpdate() {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(update);
  }

  function updateAfterMutations(mutations) {
    let needsUpdate = false;
    for (const mutation of mutations) {
      const element = mutation.target instanceof Element ? mutation.target : mutation.target.parentElement;
      const row = element?.closest(messageRowSelector);
      if (row) {
        // Outlook can change a subject's visibility after updating the row's accessible name.
        messageRowRevisions.set(row, (messageRowRevisions.get(row) || 0) + 1);
        needsUpdate = true;
      } else if (messagePresentationAttributes.has(mutation.attributeName)) {
        const navigation = element.closest(navigationSelector);
        if (navigation && folderControls.get(navigation)?.shown && !element.closest('.outlook-gmail-rollout')) needsUpdate = true;
        // Opening or closing a message can reveal existing rows by changing a list wrapper.
        for (const nestedRow of element.querySelectorAll(messageRowSelector)) {
          messageRowRevisions.set(nestedRow, (messageRowRevisions.get(nestedRow) || 0) + 1);
          needsUpdate = true;
        }
      } else {
        needsUpdate = true;
      }
    }
    if (needsUpdate) scheduleUpdate();
  }

  new MutationObserver(updateAfterMutations).observe(document.body, {
    subtree: true,
    childList: true,
    characterData: true,
    attributes: true,
    attributeFilter: ['title', 'aria-label', 'aria-expanded', 'aria-selected', 'aria-level', 'data-folder-id', ...messagePresentationAttributes],
  });
  const themeObserver = new MutationObserver(scheduleUpdate);
  for (const root of [document.documentElement, document.body]) {
    themeObserver.observe(root, { attributes: true, attributeFilter: ['class', 'style'] });
  }
  themeObserver.observe(document.head, { subtree: true, childList: true, characterData: true });
  document.addEventListener('contextmenu', rememberFolderMenu, true);
  document.addEventListener('keydown', event => {
    if (event.key === 'ContextMenu' || (event.key === 'F10' && event.shiftKey)) rememberFolderMenu(event);
  }, true);
  window.addEventListener('storage', event => {
    if (event.key === columnHeadersStorageKey || event.key === null) restoreColumnHeaders();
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
  window.setInterval(refreshFolderCache, folderCacheInterval);
  document.addEventListener('visibilitychange', refreshFolderCache);
})();
