import { stageApps } from './stage-apps.mjs';
import { createHash } from 'node:crypto';
import { cp, mkdir, readdir, readFile, writeFile } from 'node:fs/promises';
import { join, relative, sep } from 'node:path';

const output = 'dist';
const upstream = 'vendor/vibeoffice/public';
const names = { quire: 'Docs', ledger: 'Sheets', lectern: 'Slides' };
const excluded = new Set([
  'manifest.webmanifest', 'index.html', 'start.js', 'sw.js', 'robots.txt', 'sitemap.xml', 'lite.html', 'lite.js', 'updater', 'icons',
  join('common', 'scout'), ...Object.keys(names).map(app => join(app, 'preview.jpg')),
]);

function replaceOnce(source, from, to) {
  const first = source.indexOf(from);
  if (first < 0 || source.indexOf(from, first + from.length) >= 0) {
    throw new Error(`Expected precisely one upstream match for ${from.slice(0, 90)}`);
  }
  return source.slice(0, first) + to + source.slice(first + from.length);
}

async function edit(path, transform) {
  const location = join(output, path);
  const source = (await readFile(location, 'utf8')).replaceAll('\r\n', '\n');
  await writeFile(location, transform(source));
}

function removeSection(source, from, to) {
  const start = source.indexOf(from);
  const end = source.indexOf(to, start + from.length);
  if (start < 0 || end < 0) throw new Error(`Cannot find upstream section ${from.trim()}`);
  return source.slice(0, start) + source.slice(end);
}

for (const name of await readdir(upstream)) {
  await cp(join(upstream, name), join(output, name), {
    recursive: true,
    filter: path => !excluded.has(relative(upstream, path)),
  });
}
for (const name of ['editor.css', 'editor.js', 'local-file.js', 'mark.png']) {
  await cp(join('integration', name), join(output, name));
}
await cp('vendor/vibeoffice/LICENSE', join(output, 'VIBEOFFICE-LICENSE.txt'));
const shellLicenses = await Promise.all(['preact', 'lucide-preact'].map(async name =>
  `${name}\n${await readFile(join('node_modules', name, 'LICENSE'), 'utf8')}`));
await writeFile(join(output, 'SHELL-LICENSES.txt'), shellLicenses.join('\n\n'));
await edit('oss-licenses.html', source => source
  .replace('<link rel="icon" href="icons/icon.svg" type="image/svg+xml">', '<link rel="icon" href="mark.png" type="image/png">')
  .replace('<img src="icons/icon.svg" alt="">', '<img src="mark.png" alt="">')
  .replace(/<body[^>]*>/, tag => tag + `
<p>LightOffice includes modified VibeOffice editors. <a href="VIBEOFFICE-LICENSE.txt">VibeOffice license</a> · <a href="SHELL-LICENSES.txt">LightOffice workspace dependencies</a></p>`));

const locales = join('common', 'i18n');
const english = JSON.parse(await readFile(join(output, locales, 'en.json'), 'utf8'));
const assistantStrings = new Set();
for (const [key, entry] of Object.entries(english)) {
  const remaining = entry.where?.filter(location => !location.startsWith('common/scout/'));
  if (!remaining || remaining.length === entry.where.length) continue;
  if (remaining.length) entry.where = remaining;
  else {
    assistantStrings.add(key);
    delete english[key];
  }
}
await writeFile(join(output, locales, 'en.json'), JSON.stringify(english, null, 1) + '\n');
for (const name of await readdir(join(output, locales))) {
  if (name === 'en.json' || !name.endsWith('.json')) continue;
  await edit(join(locales, name), source => {
    const catalog = JSON.parse(source);
    for (const key of assistantStrings) delete catalog[key];
    return JSON.stringify(catalog, null, 1) + '\n';
  });
}

await edit('common/look.js', source => replaceOnce(source,
  "VO.settings.get('vibeoffice.look') || 'classic'", "VO.settings.get('lightoffice.look') || 'paper2016'")
  .replaceAll('vibeoffice.look', 'lightoffice.look'));
await edit('common/suite.js', source => {
  source = removeSection(source, '  /* ------------------------------------------------------------ service worker */',
    '  /* ------------------------------------------------------------ IndexedDB */');
  source = removeSection(source, '  /* ------------------------------------------------------------ updates */',
    '  /* ------------------------------------------------------------ open source licenses */');
  source = removeSection(source, '  /** a version\'s date as a number', '  const BASE =');
  source = removeSection(source, '    /** whether this edition looks for its updates', '    /** the lite edition');
  return source
    .replace("new URL(app + '/', BASE)", "new URL(VO.APPS[app].name.toLowerCase() + '/', BASE)")
    .replace("name: 'Quire'", "name: 'Docs'").replace("name: 'Ledger'", "name: 'Sheets'").replace("name: 'Lectern'", "name: 'Slides'")
    .replace("q.has('new') ? { new: true } : null", "appPage ? { new: true } : null")
    .replace("location.href = BASE;", "location.href = VO.url(document.documentElement.dataset.app) + 'files.html';")
    .replace("if (!native) VO.recent.refresh();", "if (window.WorkOSOffice) { window.WorkOSOffice.attach(hooks); return; }\n    if (!native) VO.recent.refresh();")
    .replaceAll('vibeoffice.look', 'lightoffice.look')
    .replaceAll("'vibeoffice'", "'lightoffice'")
    .replace("const storedLook = () => VO.settings.get(LOOK) || 'classic';", "const storedLook = () => VO.settings.get(LOOK) || 'paper2016';")
    .replace('VO.handoff = async (file) => {', 'VO.handoff = async (file, handle) => {')
    .replace("    await tx('handoff', 'readwrite', (s) => {\n      s.put({ id, name: file.name, file, time: Date.now() });", `    const stored = await packRecord({ id, name: file.name, file, handle, time: Date.now() });
    await tx('handoff', 'readwrite', (s) => {
      s.put(stored);`)
    .replace('if (rec && rec.file) await current.hooks.open(asFile(rec.file, rec.name), {});', `if (rec && rec.file) {
          const file = asFile(unpackBlob(rec.file), rec.name);
          if (rec.handle && window.LightOfficeFiles) LightOfficeFiles.associate(file, rec.handle);
          await current.hooks.open(file, {});
        }`)
    .replace('VO.opened = (file, doc) => {', 'VO.opened = (file, doc) => {\n    window.LightOfficeFiles?.bind(file, doc);')
    .replace('t.onerror = t.onabort = () => reject(t.error);', "t.onerror = t.onabort = event => reject(t.error || event.target.error || new Error('Local storage transaction failed.'));")
    .replace("    get: (key) => tx('recent', 'readonly', (s) => s.get(key)),", `    async get(key) {
      const record = await tx('recent', 'readonly', s => s.get(key));
      if (!record) return record;
      record.file = unpackBlob(record.file);
      record.thumb = unpackBlob(record.thumb);
      if (record.draft) record.draft.file = unpackBlob(record.draft.file);
      return record;
    },`)
    .replace('if (!native) return e.thumb || null;', 'if (!native) return unpackBlob(e.thumb) || null;')
    .replace("      await tx('recent', 'readwrite', (s) => s.put({ key, app, name, size: blob.size, time: Date.now(), file: blob, thumb: old ? old.thumb : null, draft: keepDraft && old ? old.draft || null : null }));",
      "      await putRecent({ key, app, name, size: blob.size, time: Date.now(), file: blob, thumb: old ? old.thumb : null, draft: keepDraft && old ? old.draft || null : null });")
    .replaceAll("await tx('recent', 'readwrite', (s) => s.put(e));", 'await putRecent(e);')
    .replace('  const chan = !native', `  // Some WebKit hosts support IndexedDB but cannot store Blob/File values.
  let blobSupport;
  function canStoreBlobs() {
    blobSupport ??= tx('recent', 'readwrite', store => {
      const key = '~lightoffice-blob-probe';
      store.put({ key, file: new Blob(['x']) });
      return store.delete(key);
    }).then(() => true, () => false);
    return blobSupport;
  }
  async function packRecord(record) {
    if (await canStoreBlobs()) return record;
    const pack = async value => value instanceof Blob
      ? { bytes: await value.arrayBuffer(), type: value.type, filename: value.name, modified: value.lastModified }
      : value;
    const [file, thumb, draft] = await Promise.all([pack(record.file), pack(record.thumb), pack(record.draft?.file)]);
    return { ...record, file, thumb, draft: record.draft && { ...record.draft, file: draft } };
  }
  function unpackBlob(value) {
    if (!(value?.bytes instanceof ArrayBuffer)) return value;
    return value.filename
      ? new File([value.bytes], value.filename, { type: value.type, lastModified: value.modified })
      : new Blob([value.bytes], { type: value.type });
  }
  async function putRecent(record) {
    const packed = await packRecord(record);
    await tx('recent', 'readwrite', store => store.put(packed));
  }
  const chan = !native`)
    .replace("    if (!H.current || H.current() === doc) thumbLater(key);", `    if (revision === VO.changeCount(doc) && (!H.isDirty || H.isDirty(doc))) signalFileState(doc, 'draft');
    if (!H.current || H.current() === doc) thumbLater(key);`)
    .replace('    const t0 = performance.now();\n    let blob = null;', '    const revision = VO.changeCount(doc);\n    const t0 = performance.now();\n    let blob = null;')
    .replace('if (!blob || (H.isDirty && !H.isDirty(doc))) return;', 'if (!blob || revision !== VO.changeCount(doc) || (H.isDirty && !H.isDirty(doc))) return;')
    .replace('if (doc) changes.set(doc, (changes.get(doc) || 0) + 1);', `if (doc) {
      changes.set(doc, (changes.get(doc) || 0) + 1);
      if (window.WorkOSOffice) window.dispatchEvent(new Event('lightoffice:file-state'));
      else signalFileState(doc, 'dirty');
    }`)
    .replace('VO.saved = (name, blob, doc) => {', `VO.saved = (name, blob, doc) => {
    const revision = VO.changeCount(doc);
    const reportSaved = () => {
      if (doc && revision === VO.changeCount(doc) && !current?.hooks.isDirty?.(doc)) signalFileState(doc, 'saved');
    };`)
    .replace('if (native) { thumbLater(); return; }   // the native side cleared the draft as it wrote the file',
      'if (native) { reportSaved(); thumbLater(); return; }   // the native side cleared the draft as it wrote the file')
    .replace(`      thumbLater(key);
    }, (e) => console.warn('recent files:', e));
  };
  const changes = new WeakMap();`, `      thumbLater(key);
    }, (e) => console.warn('recent files:', e)).finally(reportSaved);
  };
  const changes = new WeakMap();`)
    .replace("if (file.voDraft) { bind(doc, file.voDraft); return; }", `if (file.voDraft) {
      bind(doc, file.voDraft);
      signalFileState(doc, 'recovered');
      return;
    }`)
    .replace('  const changes = new WeakMap();', `  const fileStates = new WeakMap();
  VO.fileState = () => fileStates.get(current?.hooks.current?.());
  function signalFileState(doc, state) {
    if (doc && fileStates.get(doc) !== state) {
      fileStates.set(doc, state);
      if (current?.hooks.current?.() === doc) window.dispatchEvent(new Event('lightoffice:file-state'));
    }
  }
  const changes = new WeakMap();`);
});

await edit('common/core.js', source => {
  source = removeSection(source, '  /** Offer a generated file to the user as a download.', '  L.saveFile =');
  source = replaceOnce(source, '  L.saveFile =', "  /** Download the file in the browser or export it through the desktop provider. */\n  L.saveFile =");
  source = source.replace(/^[ \t]*.*new CustomEvent\('vo-saved',.*\n/gm, '');
  return replaceOnce(source,
    '    write(blob, how, { type, name }) {',
    `    write(blob, how, { type, name }) {
      if (typeof how === 'object' && how?.handle) return LightOfficeFiles.write(blob, how, name);`);
});
await edit('common/search.js', source => replaceOnce(source,
  'the box of the layout in use, or null (the assistant points at it)', 'the box of the layout in use, or null'));

await edit('common/ui.js', source => {
  source = removeSection(source, '  /* what the user is doing, for whoever follows along', '  ui.cmds =');
  source = source.replace(/^.*tell\('vo-(command|message|busy)',.*\n/gm, '');
  source = replaceOnce(source, 'ui.compatibility = async function (doc, entries) {', 'ui.compatibility = async function (doc, entries, localFile) {');
  source = replaceOnce(source, "h('div', { text: 'Click Continue to save anyway, or Cancel to go back to your document without saving.' }));",
    `h('div', { text: localFile ? 'Save a copy to keep the original file on disk.' : 'Click Continue to save anyway, or Cancel to go back to your document without saving.' }));`);
  return replaceOnce(source, "buttons: [{ label: '&Continue', primary: true }, { label: 'Cancel', cancel: true }] }).done;",
    "buttons: [{ label: localFile ? '&Save a Copy' : '&Continue', primary: true }, { label: 'Cancel', cancel: true }] }).done;");
});

for (const [app, name] of Object.entries(names)) {
  const chrome = `<link rel="stylesheet" href="../editor.css">
<script src="../local-file.js"></script>
<script src="../editor.js" defer></script>
`;
  await edit(`${app}/index.html`, html => {
    const prepared = html
      .replace(/data-app-name="[^"]+"/, 'data-app-name="' + name + '"')
      .replace('../manifest.webmanifest', './manifest.webmanifest')
      .replace(/^.*(?:href|src)="\.\.\/common\/scout\/[^"]+".*\n/gm, '')
      .replace('<link rel="icon" href="../icons/icon.svg" type="image/svg+xml">', '<link rel="icon" href="../icons/' + name.toLowerCase() + '.svg" type="image/svg+xml">')
      .replace(/connect-src [^;]+;/, "connect-src 'self' data: blob:;")
      .replace(/<title>[^<]+<\/title>/, `<title>${name} · LightOffice</title>`)
      .replace(/content="#2a64c8"/, 'content="#182235"');
    return prepared.includes('</head>')
      ? replaceOnce(prepared, '</head>', chrome + '</head>')
      : replaceOnce(prepared, '<div id="app"', chrome + '</head>\n<body>\n<div id="app"');
  });
  const saves = {
    quire: ["return A.exportAs(A.fileType || 'docx', A.fileName, L.file.native() ? 'save' : undefined);",
      `const original = doc();
    const target = L.file.native() ? 'save' : await LightOfficeFiles.target(original);
    if (doc() !== original) return 'declined';
    return A.exportAs(A.fileType || 'docx', A.fileName, target);`],
    ledger: ["return A.saveAs(b.type, b.name, L.file.native() ? 'save' : undefined);",
      `const target = L.file.native() ? 'save' : await LightOfficeFiles.target(b);
    if (book() !== b) return false;
    return A.saveAs(b.type, b.name, target);`],
    lectern: ["return A.exportAs(A.fileType || 'pptx', A.fileName, L.file.native() ? 'save' : undefined);",
      `const original = L.pres;
    const target = L.file.native() ? 'save' : await LightOfficeFiles.target(original);
    if (L.pres !== original) return 'declined';
    return A.exportAs(A.fileType || 'pptx', A.fileName, target);`],
  };
  const model = { quire: 'd', ledger: 'w', lectern: 'L.pres' }[app];
  const filename = app === 'ledger' ? 'name' : '`${name}.${ext}`';
  await edit(`${app}/js/app.js`, source => {
    const originalName = app[0].toUpperCase() + app.slice(1);
    source = source.replace(/if \(window\.VO(?: && L\.icons\.app)?\) VO\.setIcon\(L\.icons\.app\(32\)\);/, '')
      .replace(' - ' + originalName + '`', ' - ' + name + '`')
      .replace("+ 'Ledger';", "+ 'Sheets';");
    source = replaceOnce(source, ...saves[app]).replace('taskOpen: true,', 'taskOpen: false,');
    source = replaceOnce(source, "'help', 'showAssistant', '-',", "'help', '-',");
    source = replaceOnce(source, `await ui.compatibility(${model}, blob.dropped)`, `await ui.compatibility(${model}, blob.dropped, !!how?.handle)`);
    const marker = app === 'ledger' ? '      const written = how ?' : '      const w = how ?';
    source = replaceOnce(source, marker, `      if (how?.handle && losses.length) {
        await LightOfficeFiles.copy(blob, ${filename});
        return ${app === 'ledger' ? 'false' : "'declined'"};
      }
${marker}`);
    if (app !== 'lectern') return source;
    source = replaceOnce(source, `    const pres = L.pres, before = window.VO ? VO.changeCount(pres) : 0;
    if (L.panes.left.tab === 'outline') L.panes.left.commitOutline();`, `    if (L.panes.left.tab === 'outline') L.panes.left.commitOutline();
    const pres = L.pres, before = window.VO ? VO.changeCount(pres) : 0;`);
    return replaceOnce(source,
      "L.bus.on('slide-modified', (i) => { if (E.view === 'master') { L.panes.left.render(); return; } thumbSoon(i); if (window.VO) VO.changed(L.pres);",
      "L.bus.on('slide-modified', (i, paintOnly) => { if (E.view === 'master') { L.panes.left.render(); return; } thumbSoon(i); if (window.VO && !paintOnly) VO.changed(L.pres);");
  });
}

await edit('ledger/js/calc.js', source => {
  source = replaceOnce(source, `      const queue = [];
      const push = (n) => { if (seen.has(n)) return; seen.add(n); dirty.push(n); queue.push(n); };`,
  '      const push = (n) => { if (seen.has(n)) return; seen.add(n); dirty.push(n); };');
  return replaceOnce(source, '      while (queue.length) {\n        const n = queue.shift();',
    '      for (let head = 0; head < dirty.length; head++) {\n        const n = dirty[head];');
});

await edit('quire/js/layout.js', source => {
  source = replaceOnce(source, 'LY.paginate = function (fromPage, fieldPass = 0) {', 'LY.paginate = function (fromPage, fieldPass = 0, labels) {');
  source = replaceOnce(source, '    LY.labels = D.computeLists(d);\n    LY.computeNotes();\n    LY.openMap = computeOpenComments(d.main);\n    const ctx = LY.ctx({ story: d.main });',
    '    LY.labels = labels ?? D.computeLists(d);\n    LY.computeNotes();\n    LY.openMap = computeOpenComments(d.main);\n    const ctx = LY.ctx({ story: d.main });');
  source = replaceOnce(source, '    LY.paginate(fromPage);\n    LY.resyncOK = null;', '    LY.paginate(fromPage, 0, newLabels);\n    LY.resyncOK = null;');
  return replaceOnce(source, `    const target = blocks[startBi];
    let fromPage = 0;
    for (let k = LY.pages.length - 1; k >= 0; k--) {
      const ps = LY.pages[k].start;
      if (!ps) continue;
      const bi = blocks.indexOf(ps.block);`, `    const target = blocks[startBi];
    // Page starts retain block identity. Index the blocks once when a long backward scan is likely.
    const blockIndex = LY.pages.length > 32 && startBi < blocks.length * .8
      ? new Map(blocks.map((block, index) => [block, index])) : null;
    let fromPage = 0;
    for (let k = LY.pages.length - 1; k >= 0; k--) {
      const ps = LY.pages[k].start;
      if (!ps) continue;
      const bi = blockIndex ? (blockIndex.get(ps.block) ?? -1) : blocks.indexOf(ps.block);`);
});

await edit('lectern/js/editor.js', source => replaceOnce(source,
  "  E.touched = L.debounce(() => { L.bus.emit('slide-modified', E.idx); }, 120);",
  `  const touchPaint = L.debounce((index) => L.bus.emit('slide-modified', index, true), 120);
  E.touched = () => {
    if (window.VO) VO.changed(L.pres);
    touchPaint(E.idx);
  };`));

await edit('lectern/js/panes.js', source => {
  source = replaceOnce(source, '  function renderThumbs() {', `  let thumbObserver;
  const thumbPaint = new WeakMap();
  function watchThumbnails(box) {
    thumbObserver?.disconnect();
    if (!window.IntersectionObserver) {
      box.querySelectorAll('.th-frame').forEach(frame => thumbPaint.get(frame)?.());
      return;
    }
    thumbObserver = new IntersectionObserver(entries => {
      for (const { target, isIntersecting } of entries) {
        if (isIntersecting) thumbPaint.get(target)?.();
        else if (!target.closest('.cur')) target.replaceChildren();
      }
    }, { root: LP.body, rootMargin: '180px 0px' });
    box.querySelectorAll('.th-frame').forEach(frame => thumbObserver.observe(frame));
  }
  function renderThumbs() {`);
  source = replaceOnce(source, '    LP.list = box;\n    scrollCur();', '    LP.list = box;\n    watchThumbnails(box);\n    scrollCur();');
  source = replaceOnce(source, '    if (!LP.body) return;\n    if (E().view', '    if (!LP.body) return;\n    thumbObserver?.disconnect();\n    if (E().view');
  source = replaceOnce(source, '    frame.appendChild(L.render.thumb(L.pres, s, w, { index: i }));', `    frame.style.width = (Math.round(w) + 2) + 'px';
    frame.style.height = (Math.round(w * L.pres.H / L.pres.W) + 2) + 'px';
    thumbPaint.set(frame, (target = frame) => {
      if (!target.firstChild) target.appendChild(L.render.thumb(L.pres, s, w, { index: i }));
    });
    if (i === E().idx) thumbPaint.get(frame)();`);
  source = replaceOnce(source, "    old.querySelector('.th-frame').replaceChildren(...fresh.querySelector('.th-frame').childNodes);", `    const frame = old.querySelector('.th-frame');
    const replacement = fresh.querySelector('.th-frame');
    const painted = !!frame.firstChild;
    const paint = thumbPaint.get(replacement);
    // Keep the target element so the observer and in-progress pointer input stay attached.
    thumbPaint.set(frame, () => paint(frame));
    frame.replaceChildren(...replacement.childNodes);
    if (painted) paint(frame);`);
  return source.replaceAll("s.notes = NP.ed.innerText.replace(/\\n$/, '');", "s.notes = NP.ed.innerText.replace(/\\n$/, '');\n      if (window.VO) VO.changed(L.pres);");
});

async function files(directory) {
  const entries = await readdir(directory, { withFileTypes: true });
  return (await Promise.all(entries.map(entry => {
    const path = join(directory, entry.name);
    return entry.isDirectory() ? files(path) : path;
  }))).flat();
}
await edit('lectern/js/diagram.js', source => replaceOnce(source, '  const C = (id, def) => ui.cmd(id, def);',
  '  if (!ui) return; // Rendering diagrams in the read-only preview.\n  const C = (id, def) => ui.cmd(id, def);'));
await stageApps(output, upstream, names);
const paths = (await files(output)).sort();
const worker = await readFile('integration/sw.js', 'utf8');
const hash = createHash('sha256').update(worker);
for (const path of paths) hash.update(path).update(await readFile(path));
const manifest = paths.map(path => relative(output, path).split(sep).map(encodeURIComponent).join('/'));
await writeFile(join(output, 'sw.js'), worker
  .replace('__BUILD_ID__', hash.digest('hex').slice(0, 16))
  .replace('__OFFLINE_FILES__', JSON.stringify(manifest)));
console.log(`Staged three editors and ${manifest.length} offline assets.`);
