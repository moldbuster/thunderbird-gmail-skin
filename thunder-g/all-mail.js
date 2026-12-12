/* Unified Gmail-style "All Mail" virtual folder and sidebar integration. */
function isGmailAllMailFolder(server, folder, flags = {}) {
  if (!folder) return false;
  if (flags.AllMail && (folder.flags & flags.AllMail)) return true;
  const isGmail = Boolean(
    server?.isGMailServer || /(?:^|\.)(?:gmail|googlemail)\.com$/i.test(server?.hostName || '')
  );
  if (!isGmail) return false;
  const underGmailRoot = /\/(?:\[Gmail\]|\[Google Mail\]|%5BGmail%5D|%5BGoogle%20Mail%5D)\//i.test(folder.URI || '') ||
    /^(?:\[Gmail\]|\[Google Mail\])$/i.test(folder.parent?.name || '');
  if (!underGmailRoot) return false;
  return Boolean(
    folder.isSpecialFolder?.(flags.Archive || 0, false) ||
    /^(?:all mail|tutti i messaggi|alle nachrichten|todos|tous les messages)$/i.test(folder.name || '')
  );
}

function collectFolderDescendants(root) {
  if (!root) return [];
  if (root.descendants) return Array.from(root.descendants);
  const result = [], seen = new Set();
  function visit(parent) {
    for (const child of parent.subFolders || []) {
      if (!child || seen.has(child)) continue;
      seen.add(child);
      result.push(child);
      visit(child);
    }
  }
  visit(root);
  return result;
}

function allMailScopeFolders(mail, smartMailbox, flags = {}) {
  const excludedFlags =
    (flags.SentMail || 0) |
    (flags.Junk || 0) |
    (flags.Trash || 0) |
    (flags.Drafts || 0) |
    (flags.Templates || 0) |
    (flags.Queue || 0);
  const smartRoot = smartMailbox?.rootFolder;
  const folders = [];
  for (const server of mail?.accounts?.allServers || []) {
    if (!server?.rootFolder || server.hidden || server.rootFolder === smartRoot) continue;
    if (server.type && !['imap', 'pop3', 'none'].includes(server.type)) continue;
    for (const folder of collectFolderDescendants(server.rootFolder)) {
      if (!folder || folder.isServer) continue;
      if ((folder.flags || 0) & (flags.Virtual || 0)) continue;
      if (flags.ImapNoselect && ((folder.flags || 0) & flags.ImapNoselect)) continue;
      if (excludedFlags && folder.isSpecialFolder?.(excludedFlags, true)) continue;
      if (folder.name === 'Thunder-G Snoozed') continue;
      if (isGmailAllMailFolder(server, folder, flags)) continue;
      folders.push(folder);
    }
  }
  return folders;
}

function createUnifiedAllMailFolder(mail, helper, smartMailbox, flags) {
  let folder = null, scope = null, updating = false;
  return function ensure() {
    if (updating) return folder;
    updating = true;
    try {
      const folders = allMailScopeFolders(mail, smartMailbox, flags);
      const uris = folders.map(item => item.URI).sort().join('|');
      if (!folder) {
        const root = smartMailbox.rootFolder;
        if (root.containsChildNamed('All Mail')) {
          folder = root.getChildNamed('All Mail');
          if (!(folder.flags & flags.Virtual)) throw new Error('The unified All Mail folder name is already in use.');
        } else {
          folder = helper.createNewVirtualFolder('All Mail', root, folders, 'ALL', false).virtualFolder;
          scope = uris;
        }
      }
      if (scope !== uris) {
        const wrapped = helper.wrapVirtualFolder(folder);
        const current = (wrapped.searchFolderURIs || '').split('|').filter(Boolean).sort().join('|');
        if (current !== uris) {
          wrapped.searchFolders = folders;
          wrapped.onlineSearch = false;
          mail.accounts.saveVirtualFolders();
        }
        scope = uris;
      }
      return folder;
    } finally {
      updating = false;
    }
  };
}

function createAllMailService(mail = globalThis.MailServices, helper = null, smartMailbox = null, flags = null) {
  let provider = null, timer = null, closed = false, unifiedURI = null;
  const listeners = new Set();
  function resolveDeps() {
    helper ||= ChromeUtils.importESModule('resource:///modules/VirtualFolderWrapper.sys.mjs').VirtualFolderHelper;
    smartMailbox ||= ChromeUtils.importESModule('resource:///modules/SmartMailboxUtils.sys.mjs').SmartMailboxUtils.getSmartMailbox();
    flags ||= Ci.nsMsgFolderFlags;
  }
  function unifiedFolder() {
    if (closed) return null;
    if (!provider) {
      resolveDeps();
      provider = createUnifiedAllMailFolder(mail, helper, smartMailbox, flags);
    }
    const folder = provider();
    unifiedURI = folder?.URI || unifiedURI;
    return folder;
  }
  function notify() {
    for (const listener of listeners) {
      try { listener(); } catch (error) { console.error('Thunder-G All Mail listener:', error); }
    }
  }
  function scheduleRefresh() {
    if (closed) return;
    if (timer !== null) clearTimeout(timer);
    timer = setTimeout(() => {
      timer = null;
      if (closed) return;
      try { unifiedFolder(); } catch (error) { console.error('Thunder-G All Mail refresh:', error); }
      notify();
    }, 250);
  }
  const folderListener = {
    folderAdded: scheduleRefresh,
    folderDeleted: scheduleRefresh,
    folderRenamed: scheduleRefresh,
    folderMoveCopyCompleted: scheduleRefresh,
  };
  const mfnFlags = typeof Ci !== 'undefined' && Ci.nsIMsgFolderNotificationService
    ? (Ci.nsIMsgFolderNotificationService.folderAdded |
       Ci.nsIMsgFolderNotificationService.folderDeleted |
       Ci.nsIMsgFolderNotificationService.folderRenamed |
       Ci.nsIMsgFolderNotificationService.folderMoveCopyCompleted)
    : 0;
  if (mfnFlags && mail?.mfn?.addListener) mail.mfn.addListener(folderListener, mfnFlags);
  return {
    unifiedFolder,
    isAllMailFolder(folder) {
      return Boolean(folder && unifiedURI && folder.URI === unifiedURI);
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    close() {
      if (closed) return;
      closed = true;
      if (timer !== null) clearTimeout(timer);
      timer = null;
      if (mfnFlags && mail?.mfn?.removeListener) mail.mfn.removeListener(folderListener);
      listeners.clear();
    },
  };
}

function installAllMailFolderMode(win, service, mail = globalThis.MailServices, prefs = globalThis.Services?.prefs) {
  const doc = win.document, pane = win.folderPane, tree = doc.getElementById('folderTree');
  const menu = doc.getElementById('folderModesContextMenuPopup');
  if (win.gViewWrapper?.isSynthetic || !pane?._modes || !tree || !menu) return { close() {} };
  const name = 'gmAllMail', pref = 'extensions.thunderg.allMail.folderMode';
  let closed = false, updating = false, unified = null, unifiedRow = null;

  function anchorAfterNode(target, smart) {
    const children = [...target.children];
    const draftsURI = smart._folderTypes?.find(type => type.type === 'drafts')?.folderURI;
    if (draftsURI) {
      const idx = children.findIndex(row => row.uri === draftsURI);
      if (idx >= 0) return children[idx + 1] || null;
    }
    const snoozedIdx = children.findIndex(row => row.classList?.contains('gm-unified-snoozed-row'));
    if (snoozedIdx >= 0) return children[snoozedIdx + 1] || null;
    const inboxURI = smart._folderTypes?.find(type => type.type === 'inbox')?.folderURI;
    if (inboxURI) {
      const idx = children.findIndex(row => row.uri === inboxURI);
      if (idx >= 0) return children[idx + 1] || null;
    }
    return undefined;
  }

  function anchorAfterAllNode(target, mailServices) {
    const children = [...target.children];
    const draftsIdx = children.findIndex(row => {
      const folder = row._folder || mailServices?.folderLookup?.getFolderForURL?.(row.uri);
      return Boolean(folder?.isSpecialFolder?.(typeof Ci !== 'undefined' ? Ci.nsMsgFolderFlags?.Drafts || 0x0400 : 0x0400, false)) ||
        /\/drafts$/i.test(row.uri || '');
    });
    if (draftsIdx >= 0) return children[draftsIdx + 1] || null;
    const inboxIdx = children.findIndex(row => {
      const folder = row._folder || mailServices?.folderLookup?.getFolderForURL?.(row.uri);
      return Boolean(folder?.isSpecialFolder?.(typeof Ci !== 'undefined' ? Ci.nsMsgFolderFlags?.Inbox || 0x1000 : 0x1000, false)) ||
        /\/inbox$/i.test(row.uri || '');
    });
    if (inboxIdx >= 0) return children[inboxIdx + 1] || null;
    return undefined;
  }

  function placeUnifiedRow() {
    if (closed) return;
    const smart = pane._modes.smart;
    const all = pane._modes.all;
    const smartIntegrated = !!(mode.active && smart?.active && smart.containerList);
    const singleAccountRow = !smartIntegrated && mode.active && all?.active && all.containerList?.children?.length === 1
      ? all.containerList.children[0]
      : null;
    const allAccountList = singleAccountRow?.childList || singleAccountRow?.querySelector?.('ul') || null;
    const allIntegrated = !!(singleAccountRow && allAccountList);
    const integrated = smartIntegrated || allIntegrated;
    mode.container?.toggleAttribute('data-gm-all-mail-integrated', integrated);
    if (!mode.active || !unified) {
      unifiedRow?.remove();
      unifiedRow = null;
      return;
    }
    if (allIntegrated && singleAccountRow.classList?.contains('collapsed')) {
      singleAccountRow.classList.remove('collapsed');
    }
    const target = smartIntegrated ? smart.containerList : allIntegrated ? allAccountList : mode.containerList;
    const destinationMode = smartIntegrated ? 'smart' : allIntegrated ? 'all' : name;
    if (!unifiedRow || unifiedRow.parentNode !== target || unifiedRow.modeName !== destinationMode || unifiedRow.uri !== unified.URI) {
      unifiedRow?.remove();
      unifiedRow = pane._createFolderRow(destinationMode, unified, 'folder');
      unifiedRow.name = gmText('All Mail');
      unifiedRow.classList?.add('gm-unified-all-mail-row');
      target.append(unifiedRow);
      unifiedRow.updateUnreadMessageCount = () => { if (unifiedRow.unreadCount !== 0) unifiedRow.unreadCount = 0; };
      unifiedRow.updateTotalMessageCount = () => { if (unifiedRow.totalCount !== 0) unifiedRow.totalCount = 0; };
    }
    if (unifiedRow.unreadCount !== 0) unifiedRow.unreadCount = 0;
    if (unifiedRow.totalCount !== 0) unifiedRow.totalCount = 0;
    if (integrated) {
      const next = smartIntegrated ? anchorAfterNode(target, smart) : anchorAfterAllNode(target, mail);
      if (next !== undefined && next !== unifiedRow) {
        if (next && unifiedRow.nextElementSibling !== next) target.insertBefore(unifiedRow, next);
        else if (!next && target.lastElementChild !== unifiedRow) target.append(unifiedRow);
      }
    }
    if (mode.containerHeader) mode.containerHeader.hidden = true;
  }

  const mode = {
    name,
    active: false,
    canBeCompact: false,
    init() {
      const heading = this.containerHeader.querySelector('.mode-name');
      heading.removeAttribute('data-l10n-id');
      heading.removeAttribute('data-l10n-args');
      heading.textContent = gmText('All Mail');
      this.containerHeader.hidden = true;
      unified = service.unifiedFolder();
    },
    addFolder() { refresh(); },
    removeFolder() { refresh(); },
    changeAccountOrder() { refresh(); },
  };
  pane._modes[name] = mode;

  const item = doc.createXULElement('menuitem');
  item.id = 'gm-all-mail-folder-mode';
  for (const [key, value] of Object.entries({
    class: 'folder-pane-mode',
    value: name,
    type: 'checkbox',
    closemenu: 'none',
    label: gmText('All Mail'),
  })) item.setAttribute(key, value);
  menu.insertBefore(item, doc.getElementById('separatorAfterFolderModes'));

  const style = doc.createElement('style');
  style.textContent = `
    #folderTree > [data-mode="gmAllMail"][data-gm-all-mail-integrated],#folderTree [data-mode="gmAllMail"] > .mode-container{display:none!important}
    #folderTree [data-mode="all"]:has(> ul > li:only-child) > .mode-container,#folderTree [data-mode="all"] > ul > li:only-child > .container{display:none!important}
    #folderTree [data-mode="all"] > ul > li:only-child > ul{padding-inline-start:0!important;margin-inline-start:0!important}
    #folderTree [data-mode="all"] > ul > li:only-child > ul > li{--depth:0!important}
    #folderTree [data-mode="gmAllMail"],#folderTree .gm-unified-all-mail-row{--gm-all-mail-icon-color:var(--layout-color,CanvasText);--gm-all-mail-icon:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24'%3E%3Cpath fill='black' d='M18.84 7H20a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2v-1h2v1h14V9h-1.16V7zM16 3H4a2 2 0 0 0-2 2v10a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V5a2 2 0 0 0-2-2zm0 2v.5L10 9.25 4 5.5V5h12zm0 10H4V7.85l6 3.75 6-3.75V15z'/%3E%3C/svg%3E")}
    #folderTree [data-mode="gmAllMail"] .mode-name::before{content:"";display:inline-block;width:16px;height:16px;margin-inline-end:8px;vertical-align:-3px;background:var(--gm-all-mail-icon-color);mask:var(--gm-all-mail-icon) center/contain no-repeat}
    #folderTree [data-mode="gmAllMail"] .icon,#folderTree .gm-unified-all-mail-row .icon{content:none!important;fill:var(--gm-all-mail-icon-color)!important;stroke:var(--gm-all-mail-icon-color)!important;--icon-color:var(--gm-all-mail-icon-color)!important;color:var(--gm-all-mail-icon-color)!important;background:var(--gm-all-mail-icon-color)!important;mask:var(--gm-all-mail-icon) center/contain no-repeat!important}
  `;
  doc.head.append(style);

  function refresh() {
    if (closed || updating) return;
    updating = true;
    try {
      if (mode.active) unified = service.unifiedFolder();
      placeUnifiedRow();
    } catch (error) {
      console.error('Thunder-G unified All Mail:', error);
    } finally {
      updating = false;
    }
  }

  function command(event) {
    pane.toggleFolderMode(event);
    prefs?.setBoolPref(pref, pane.activeModes.includes(name));
    pane.updateContextCheckedFolderMode();
    refresh();
  }

  item.addEventListener('command', command);
  const unsubscribe = service.subscribe(refresh);
  const observer = win.MutationObserver ? new win.MutationObserver(records => {
    const smartList = pane._modes.smart?.containerList;
    const allList = pane._modes.all?.containerList;
    const allAccountList = allList?.children?.length === 1
      ? (allList.children[0]?.childList || allList.children[0]?.querySelector?.('ul'))
      : null;
    if (!records?.length || records.some(record =>
      record.target === tree || record.target === smartList || record.target === allList ||
      record.target === allAccountList || record.target === mode.containerList)) {
      placeUnifiedRow();
    }
  }) : null;
  observer?.observe(tree, { childList: true, subtree: true });
  if (prefs?.getBoolPref(pref, true) !== false) pane.activeModes = [name, ...pane.activeModes.filter(value => value !== name)];
  pane.updateContextCheckedFolderMode();
  refresh();

  return {
    close() {
      closed = true;
      observer?.disconnect();
      unifiedRow?.remove();
      unifiedRow = null;
      unsubscribe();
      item.removeEventListener('command', command);
      item.remove();
      style.remove();
      if (mode.active) pane.activeModes = pane.activeModes.filter(value => value !== name);
      delete pane._modes[name];
    },
  };
}
