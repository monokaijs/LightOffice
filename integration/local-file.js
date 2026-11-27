/* Browser handles stay attached to the specific model that opened the file. */
(() => {
  const pending = new WeakMap();
  const files = new WeakMap();
  const office = /\.(doc[xm]|dot[xm]|xls[xm]|xlt[xm]|ppt[xm]|pps[xm]|pot[xm])$/i;

  function unchanged(a, b) {
    return a.lastModified === b.lastModified && a.size === b.size;
  }

  window.LightOfficeFiles = {
    associate(file, handle) {
      if (office.test(file.name)) pending.set(file, handle);
    },
    bind(file, model) {
      const handle = pending.get(file);
      if (handle && model) files.set(model, { handle, opened: file, queue: Promise.resolve() });
    },
    async target(model) {
      const target = files.get(model);
      if (!target) return undefined;
      try {
        if (await target.handle.requestPermission({ mode: 'readwrite' }) === 'granted') return target;
      } catch { /* use the browser's download path */ }
      return undefined;
    },
    async write(blob, target, name) {
      if (name.toLowerCase() !== target.handle.name.toLowerCase()) {
        return { result: await L.saveFile(name, blob) };
      }
      const save = target.queue.then(async () => {
        const latest = await target.handle.getFile();
        if (!unchanged(latest, target.opened)) throw new Error('This file changed on disk. Use File → Save As to keep your edits in a copy.');
        const writer = await target.handle.createWritable({ mode: 'exclusive' });
        try {
          if (!unchanged(await target.handle.getFile(), latest)) throw new Error('This file changed on disk. Use File → Save As to keep your edits in a copy.');
          await writer.write(blob);
          if (!unchanged(await target.handle.getFile(), latest)) throw new Error('This file changed on disk. Use File → Save As to keep your edits in a copy.');
          await writer.close();
          target.opened = await target.handle.getFile();
        } catch (error) {
          await writer.abort().catch(() => {});
          throw error;
        }
        return { result: 'saved', name: target.handle.name, bound: true };
      });
      target.queue = save.catch(() => {});
      return save;
    },
    async copy(blob, name) {
      const copyName = name.replace(/\.[^.]+$/, extension => ' (copy)' + extension);
      if (await L.saveFile(copyName, blob) === 'saved') L.ui.toast('Saved a copy. The original file is unchanged.');
    },
  };
})();
