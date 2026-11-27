(() => {
  const main = document.querySelector('main');
  const status = document.querySelector('[role=status]');
  const picker = document.querySelector('#picker input');
  const phone = new URLSearchParams(location.search).has('phone');
  document.querySelector('header').hidden = phone;
  if (phone) status.textContent = 'Opening preview…';
  let resize;
  let loading = false;
  window.addEventListener('keydown', event => {
    // Some browsers map Backspace on a non-editable surface to Back.
    if (event.key === 'Backspace' || ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's')) {
      event.preventDefault();
    }
  });
  for (const type of ['dragover', 'drop']) window.addEventListener(type, event => {
    if (event.dataTransfer?.types.includes('Files') && event.target !== picker) event.preventDefault();
  });

  // Only project static display nodes into the preview. Discard event listeners, interactive
  // objects and external links, including those originating in imported document markup.
  function display(node) {
    const copy = node.cloneNode(true);
    copy.querySelectorAll('script,style,link,iframe,object,embed,form,input,button,textarea,select,audio,video').forEach(el => el.remove());
    for (const el of copy.querySelectorAll('*')) {
      for (const attr of [...el.attributes]) {
        if (/^on/i.test(attr.name) || ['contenteditable', 'tabindex', 'autofocus', 'draggable'].includes(attr.name)) el.removeAttribute(attr.name);
      }
      if (el.localName === 'a') {
        for (const attr of ['href', 'xlink:href']) if (!el.getAttribute(attr)?.startsWith('#')) el.removeAttribute(attr);
      }
    }
    return copy;
  }
  function article(html) {
    const body = new DOMParser().parseFromString(html, 'text/html').body;
    const page = document.createElement('article');
    page.append(...display(body).childNodes);
    return page;
  }
  async function docs(bytes, name) {
    const { doc } = await L.docx.read(bytes, { name });
    L.D.doc = doc;
    L.layout.computeNotes();
    return article(await (await L.htmlio.webPage(doc, name)).text());
  }
  async function sheets(bytes) {
    const book = await L.xlsxRead.read(bytes);
    const sheets = book.sheets.filter(sheet => sheet.state === 'visible');
    if (!sheets.length || sheets.some(s => s.kind === 'chartsheet' || (phone && s.drawings.length) || s.maxC > 255 || s.maxR > 65535 ||
      (s.maxR + 1) * (s.maxC + 1) > 150000)) throw new Error('This workbook needs the system preview.');
    const section = document.createElement('section');
    const select = document.createElement('select');
    select.setAttribute('aria-label', 'Worksheet');
    sheets.forEach((sheet, index) => select.add(new Option(sheet.name, String(index))));
    const table = document.createElement('div');
    const draw = () => table.replaceChildren(article(L.csv.htmlSheet(book, sheets[select.selectedIndex])));
    section.append(select, table);
    select.addEventListener('change', draw);
    draw();
    return section;
  }
  async function slides(bytes, name) {
    const pres = await L.pptx.read(bytes, { name });
    const pages = document.createElement('section');
    for (const [index, slide] of pres.slides.entries()) {
      const figure = document.createElement('figure');
      const label = document.createElement('figcaption');
      label.textContent = 'Slide ' + (index + 1);
      const frame = document.createElement('div');
      frame.className = 'slide-frame';
      frame.style.aspectRatio = pres.W + ' / ' + pres.H;
      frame.append(display(L.render.slide(pres, slide, { mode: 'thumb', index })));
      figure.append(label, frame);
      pages.append(figure);
    }
    resize = new ResizeObserver(() => {
      for (const frame of pages.querySelectorAll('.slide-frame')) {
        frame.firstElementChild.style.transform = 'scale(' + frame.clientWidth / pres.W + ')';
      }
    });
    resize.observe(pages);
    return pages;
  }
  const render = { quire: docs, ledger: sheets, lectern: slides }[document.documentElement.dataset.app];
  async function open(bytes, name) {
    if (loading) throw new Error('A preview is still opening.');
    loading = true;
    picker.disabled = true;
    resize?.disconnect();
    main.replaceChildren();
    L.media.clear();
    document.getElementById('filename').textContent = name;
    status.hidden = false;
    status.textContent = 'Opening preview…';
    try {
      main.append(await render(bytes, name));
      status.hidden = true;
    } catch (error) {
      status.textContent = error.message || 'This file could not be previewed.';
      throw error;
    } finally {
      loading = false;
      picker.disabled = false;
    }
  }
  window.openOfficePreview = (name, encoded) => open(Uint8Array.from(atob(encoded), c => c.charCodeAt(0)).buffer, name);
  picker.addEventListener('change', async () => {
    const file = picker.files[0];
    picker.value = '';
    if (!file) return;
    try { await open(await file.arrayBuffer(), file.name); }
    catch (error) { status.hidden = false; status.textContent = error.message; }
  });
})();
