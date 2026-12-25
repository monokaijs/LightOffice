(() => {
  const app = document.getElementById('app');
  const kind = document.documentElement.dataset.app;
  const name = document.documentElement.dataset.appName;
  if (!app || !name) return;
  const header = document.createElement('header');
  header.className = 'lo-header';
  const brand = document.createElement(window.WorkOSOffice ? 'span' : 'a');
  brand.className = 'lo-home';
  if (!window.WorkOSOffice) {
    brand.href = './files.html';
    brand.setAttribute('aria-label', name + ' files');
    navigator.serviceWorker?.register('../sw.js', { updateViaCache: 'none' }).catch(() => {});
    window.launchQueue?.setConsumer(async ({ files }) => {
      const handle = files?.[0];
      if (handle) await VO.handoff(await handle.getFile(), handle);
    });
  }
  const icon = new Image(28, 28);
  icon.src = '../icons/' + name.toLowerCase() + '.svg';
  icon.alt = '';
  const caption = document.createElement('span');
  caption.className = 'lo-kind';
  caption.textContent = name;
  brand.append(icon, caption);
  header.innerHTML = '<span class="lo-name"></span><span class="lo-state" role="status">Local file</span>';
  header.prepend(brand);
  app.prepend(header);

  const label = header.querySelector('.lo-name');
  const state = header.querySelector('.lo-state');
  const stateLabels = {
    dirty: 'Unsaved changes',
    draft: 'Recovery draft stored',
    recovered: 'Recovery draft opened',
    saved: 'File saved',
  };
  function updateState() {
    const mode = window.VO.fileState() || '';
    if (state.dataset.state === mode) return;
    state.textContent = stateLabels[mode] || 'Local file';
    state.dataset.state = mode;
  }
  const updateTitle = () => {
    const title = document.title.replace(new RegExp(` - ${name}$`), '');
    if (title === name || title === `${name} · LightOffice`) return;
    if (label.textContent !== title) {
      label.textContent = title;
      label.title = title;
    }
    updateState();
  };
  new MutationObserver(updateTitle).observe(document.querySelector('title'), {
    childList: true, subtree: true,
  });
  updateTitle();

  window.addEventListener('lightoffice:file-state', updateState);

  const zoom = {
    quire: {
      surface: '#scroller',
      read: () => L.layout.zoom * 100,
      write: percent => L.app.zoomTo(String(percent), { focus: false }),
    },
    ledger: {
      surface: '#gridwrap',
      read: () => L.grid.sheet()?.view.zoom || 100,
      write: percent => L.grid.setZoom(percent),
    },
    lectern: {
      surface: '.ed-scroll',
      read: () => L.ed.zoomPct(),
      write: percent => L.ed.setZoom(Math.min(4, Math.max(.1, percent / 100))),
    },
  }[kind];
  if (window.WorkOSOffice) {
    // Pinch deltas can arrive faster than a paint, and smaller than one percent.
    // Keep the fractional target and make the first response immediate.
    let target, frame;
    function applyZoom() {
      const percent = Math.round(target);
      if (percent !== Math.round(zoom.read())) zoom.write(percent);
      frame = null;
    }
    window.workosZoomOfficeContent = (x, y, factor, begin, smart) => {
      // Slides mounts its editing surface after this script runs.
      if (!document.elementFromPoint(x, y)?.closest(zoom.surface) || !Number.isFinite(factor) || factor <= 0) return;
      if (begin || target == null || smart) target = zoom.read();
      target = smart ? (target > 100 ? 100 : 150) : Math.max(10, Math.min(400, target * factor));
      if (begin || smart) {
        if (frame != null) cancelAnimationFrame(frame);
        applyZoom();
      } else if (frame == null) frame = requestAnimationFrame(applyZoom);
    };
  }
  const surface = app.querySelector(zoom.surface);
  if (!surface) return;
  surface.classList.add('lo-pinch');
  let pinch = null;
  const distance = touches => Math.hypot(touches[0].clientX - touches[1].clientX, touches[0].clientY - touches[1].clientY);
  surface.addEventListener('touchstart', event => {
    if (event.touches.length !== 2) return;
    pinch = { start: distance(event.touches), end: null, zoom: zoom.read() };
    if (event.cancelable) event.preventDefault();
  }, { passive: false });
  surface.addEventListener('touchmove', event => {
    if (!pinch || event.touches.length !== 2) return;
    if (event.cancelable) event.preventDefault();
    pinch.end = distance(event.touches);
  }, { passive: false });
  surface.addEventListener('touchend', event => {
    if (!pinch || event.touches.length >= 2) return;
    const { start, end, zoom: initialZoom } = pinch;
    pinch = null;
    if (end && start > 0 && Math.abs(end - start) >= 8) zoom.write(Math.round(initialZoom * end / start));
  });
  surface.addEventListener('touchcancel', () => { pinch = null; });
})();
