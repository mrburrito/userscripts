// ==UserScript==
// @name         Outlook Web Gmail tweaks
// @namespace    userscripts
// @version      0.1.0
// @description  Bold unread folders and keep Outlook message surfaces light.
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
  const folderSelector = '[data-folder-name], [data-folder-id], [role="treeitem"], [title*=" items"], [aria-label*=" items"]';
  const unreadAttribute = 'data-outlook-gmail-unread';
  const folderLabel = /^(.*?)\s+[-–—]\s+[\d,.\s]+ items?(?:\s*\(([\d,.\s]+) unread\))?\s*$/i;
  const lastChildUnread = new WeakMap();

  const style = document.createElement('style');
  style.textContent = `
    [${unreadAttribute}] {
      font-weight: 700 !important;
    }

    .dark [${unreadAttribute}] {
      color: #c7e5a2 !important;
    }

    #ReadingPaneContainerId,
    [data-app-section="ReadingPane"],
    :is([contenteditable="true"], textarea)[aria-label="Message body" i],
    [contenteditable="true"][role="textbox"][aria-multiline="true"] {
      color-scheme: light !important;
      background-color: #fff !important;
      color: #202124 !important;
      --neutralPrimary: #202124 !important;
      --neutralSecondary: #5f6368 !important;
      --neutralPrimarySurface: #fff !important;
      --neutralSecondarySurface: #f8f9fa !important;
      --white: #fff !important;
      --colorNeutralBackground1: #fff !important;
      --colorNeutralBackground2: #f8f9fa !important;
      --colorNeutralForeground1: #202124 !important;
      --colorNeutralForeground2: #5f6368 !important;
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
      identity: row.getAttribute('data-folder-id') || name,
      level,
      indent,
      laidOut: position.width > 0,
      expanded: expansion,
      unread: /[1-9]/.test(details[2] || ''),
      children: [],
    };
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
      ancestors.push(folder);
    }

    const boldLabels = new Set();
    for (const folder of folders.reverse()) {
      const childUnread = folder.children.some(child => child.subtreeUnread);
      const previous = lastChildUnread.get(folder.row);
      const remembered = previous?.identity === folder.identity ? previous : null;
      const collapsed = folder.expanded === 'false' ||
        (!folder.expanded && remembered?.hasChildren && !folder.children.length);
      const hiddenUnread = collapsed && !folder.children.length && remembered?.unread;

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

  // Use Outlook's light rendering when offered so its dark-mode conversion
  // does not rewrite the sender's message colors against the light surface.
  const lightsOnSelector = [
    'button[aria-label="Turn on the lights" i]',
    'button[title="Turn on the lights" i]',
    'button[aria-label="Switch to light background" i]',
    'button[title="Switch to light background" i]',
  ].join(', ');
  let attemptedButtons = new Set();
  let scheduled = false;

  function update() {
    scheduled = false;
    document.querySelectorAll(navigationSelector).forEach(updateFolders);

    const buttons = new Set(Array.from(document.querySelectorAll(lightsOnSelector))
      .filter(button => !button.disabled && button.getAttribute('aria-disabled') !== 'true'));
    for (const button of buttons) {
      if (!attemptedButtons.has(button)) button.click();
    }
    attemptedButtons = buttons;
  }

  new MutationObserver(() => {
    if (scheduled) return;
    scheduled = true;
    requestAnimationFrame(update);
  }).observe(document.body, {
    subtree: true,
    childList: true,
    characterData: true,
    attributes: true,
    attributeFilter: ['title', 'aria-label', 'aria-expanded', 'aria-level', 'data-folder-id', 'aria-disabled', 'disabled'],
  });
  update();
})();
