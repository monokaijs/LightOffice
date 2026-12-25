// Loaded only by the main-frame entry that WorkOS selects for this file type.
(() => {
  const formats = { quire: 'docx', ledger: 'xlsx', lectern: 'pptx' };
  const kind = document.documentElement.dataset.app;
  const format = formats[kind];
  let attach;
  const ready = new Promise(resolve => { attach = resolve; });
  let savedRevision = 0;
  let exportedRevision;
  let opened = false;
  let activeHooks;

  function fileAction(action) {
    const save = action === 'save';
    const handler = window.webkit?.messageHandlers?.[save ? 'officeSave' : 'officeFile'];
    if (handler) handler.postMessage(save ? null : action);
    else if (window.parent !== window) window.parent.postMessage(save
      ? { type: 'workoffice-save', name: null }
      : { type: 'workoffice-file-action', action }, location.origin);
  }

  window.WorkOSOffice = { attach(hooks) {
    activeHooks = hooks;
    const actions = { new: 'new', newBook: 'new', newBlank: 'new', open: 'open',
      close: 'close', exitApp: 'close', save: 'save', saveAs: 'copy' };
    for (const [command, action] of Object.entries(actions)) {
      if (L.ui.cmds[command]) L.ui.cmds[command].run = () => fileAction(action);
    }
    hooks.autosave = () => false;
    attach(hooks);
  } };

  window.addEventListener('keydown', event => {
    if (!event.ctrlKey && !event.metaKey) return;
    const action = { s: event.shiftKey ? 'copy' : 'save', n: 'new', o: 'open', w: 'close' }[event.key.toLowerCase()];
    if (action) {
      event.preventDefault();
      event.stopImmediatePropagation();
      fileAction(action);
    }
  }, true);

  window.openOfficeDocument = async (ext, target, bytes) => {
    if (target !== format || ![format, format.slice(0, -1)].includes(ext)) throw new Error('Incorrect editor for this format.');
    if (opened) throw new Error('Open another document in a new editor window.');
    const hooks = await ready;
    if (bytes !== null) {
      const before = hooks.current();
      const file = new File([L.decodeSnapshot(bytes)], 'Document.' + ext);
      await hooks.open(file, {});
      if (hooks.current() === before) throw new Error('The editor could not read this file.');
    }
    savedRevision = VO.changeCount(hooks.current());
    opened = true;
  };

  function commitInput() {
    if (kind === 'ledger' && L.editor.active && !L.editor.commit()) throw new Error('Finish the cell edit before saving.');
    if (kind === 'lectern') {
      if (L.te.active()) L.te.sync();
      if (L.panes.left.tab === 'outline') L.panes.left.commitOutline();
    } else if (kind === 'quire') L.ui.hooks.commitEdit();
  }

  window.officeHasEdits = async () => {
    const hooks = await ready;
    commitInput();
    return VO.changeCount(hooks.current()) !== savedRevision;
  };

  window.saveOfficeDocument = async (copy = false) => {
    const hooks = await ready;
    if (!opened) throw new Error('Open a document before saving.');
    commitInput();
    const doc = hooks.current();
    const revision = VO.changeCount(doc);
    const blob = await hooks.snapshot(doc);
    if (!copy && L.opc.noticeLosses(doc.wb || doc, blob.dropped).length) {
      throw new Error('This file has features that cannot be preserved. Use Save a Copy.');
    }
    const bytes = new Uint8Array(await blob.arrayBuffer());
    if (bytes.toBase64) {
      const encoded = bytes.toBase64();
      exportedRevision = revision;
      return encoded;
    }
    const chunks = [];
    for (let i = 0; i < bytes.length; i += 24576) chunks.push(btoa(String.fromCharCode(...bytes.subarray(i, i + 24576))));
    exportedRevision = revision;
    return chunks.join('');
  };

  // The native host calls this only after its coordinated file write succeeds.
  window.officeDidSave = () => {
    if (exportedRevision !== undefined) savedRevision = exportedRevision;
    window.dispatchEvent(new Event('lightoffice:file-state'));
  };

  function ribbonTabs() {
    return [...document.querySelectorAll('.rb-tabs [role="tab"]:not([data-tab="file"])')];
  }

  window.selectOfficeTab = name => {
    const tab = ribbonTabs().find(item => item.textContent === name);
    if (tab) tab.click();
    return Boolean(tab);
  };

  window.connectOfficeHeader = () => {
    const handler = window.webkit?.messageHandlers?.officeRibbon;
    if (!handler || !ribbonTabs().length) return false;
    let lastState = '';
    const publish = () => {
      const tabs = ribbonTabs();
      const selected = tabs.find(tab => tab.classList.contains('on'));
      if (!selected) return;
      const state = { tabs: tabs.map(tab => tab.textContent), selected: selected.textContent,
        dirty: VO.changeCount(activeHooks.current()) !== savedRevision,
        undo: L.ui.enabled('undo'), redo: L.ui.enabled('redo') };
      const signature = JSON.stringify(state);
      if (signature === lastState) return;
      handler.postMessage(state);
      lastState = signature;
      document.documentElement.classList.add('workos-header');
    };
    publish();
    window.addEventListener('lightoffice:file-state', publish);
    new MutationObserver(publish).observe(document.querySelector('.rb-bar'), {
      subtree: true, childList: true, attributes: true, attributeFilter: ['class', 'disabled'],
    });
    return true;
  };
  window.runOfficeTool = async (command, visible) => {
    await ready;
    if (command === 'tools') {
      const ribbon = document.querySelector('.ribbon');
      if (ribbon) ribbon.hidden = !visible;
      return;
    }
    const id = { Undo: 'undo', Redo: 'redo', Bold: 'bold', Italic: 'italic', slide: 'newSlide', textBox: 'textBox' }[command];
    if (!id || !L.ui.cmds[id]) throw new Error('Unsupported editor command.');
    return L.ui.exec(id);
  };
})();
