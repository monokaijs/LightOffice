import { createServer } from 'node:http';
import { createReadStream } from 'node:fs';
import { mkdir, stat } from 'node:fs/promises';
import { basename, extname, resolve, sep } from 'node:path';
import { PNG } from 'pngjs';
import { editMarker, scratchCell } from './corpus.mjs';

const editors = {
  lightoffice: { docx: 'docs', xlsx: 'sheets', pptx: 'slides' },
  vibeoffice: { docx: 'quire', xlsx: 'ledger', pptx: 'lectern' },
};
const surfaces = { docx: '.pg', xlsx: '#gridwrap', pptx: '#editorwrap .sl' };
const mime = {
  '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json',
  '.webmanifest': 'application/manifest+json', '.png': 'image/png', '.jpg': 'image/jpeg',
  '.gif': 'image/gif', '.svg': 'image/svg+xml', '.woff2': 'font/woff2',
};

export async function serve(directory) {
  const root = resolve(directory) + sep;
  const server = createServer(async (request, response) => {
    try {
      let path = decodeURIComponent(new URL(request.url, 'http://localhost').pathname);
      if (path.endsWith('/')) path += 'index.html';
      const file = resolve(directory, '.' + path);
      if (!file.startsWith(root)) throw new Error('Outside test site');
      const metadata = await stat(file);
      if (!metadata.isFile()) throw new Error('Not a file');
      response.writeHead(200, {
        'Content-Type': mime[extname(file)] || 'application/octet-stream',
        'Content-Length': metadata.size,
        'Cache-Control': 'no-store',
      });
      createReadStream(file).on('error', () => response.destroy()).pipe(response);
    } catch {
      response.writeHead(404).end();
    }
  });
  await new Promise((ready, fail) => server.once('error', fail).listen(0, '127.0.0.1', ready));
  return {
    url: `http://127.0.0.1:${server.address().port}/`,
    close: () => new Promise(resolve => server.close(resolve)),
  };
}

async function openFile(page, url, file, ext, engine) {
  const editor = editors[engine][ext];
  const workspace = engine === 'lightoffice' ? new URL(editor + '/files.html', url).href : url;
  await page.goto(workspace, { waitUntil: 'load' });
  const start = performance.now();
  await page.locator('input[type=file]').first().setInputFiles(file);
  await page.waitForURL(candidate => candidate.pathname === '/' + editor + '/');
  await page.waitForFunction(name => document.title.includes(name), basename(file, '.' + ext));
  await page.locator(surfaces[ext]).first().waitFor();
  return Math.round(performance.now() - start);
}

async function edit(page, ext) {
  if (ext === 'docx') {
    await page.locator('.pg-body .p').first().click();
    await page.keyboard.press('Control+End');
    await page.keyboard.press('Enter');
    await page.keyboard.type(editMarker);
  } else if (ext === 'xlsx') {
    const worksheet = await page.evaluate(() => {
      if (L.grid.sheet().kind !== 'chartsheet') return null;
      return L.grid.wb.sheets.find(sheet => sheet.kind !== 'chartsheet' && sheet.state === 'visible')?.name;
    });
    if (worksheet === undefined) throw new Error('No visible worksheet accepts formulas');
    if (worksheet) await page.getByRole('tablist', { name: 'Sheets' }).getByRole('tab', { name: worksheet, exact: true }).click();
    const name = page.getByRole('textbox', { name: 'Name Box' });
    await name.fill(scratchCell);
    await name.press('Enter');
    const formula = page.getByRole('textbox', { name: 'Formula Bar' });
    await formula.fill('=SUM(19,23)');
    await formula.press('Enter');
  } else {
    const notes = page.getByRole('textbox', { name: 'Speaker notes' });
    const content = await notes.innerText();
    await notes.fill(content ? content + '\n' + editMarker : editMarker);
    await page.getByRole('tab', { name: 'Home', exact: true }).click();
  }
}

async function save(page, output) {
  const dialogs = [];
  const download = page.waitForEvent('download', { timeout: 20_000 });
  const checker = page.getByRole('dialog', { name: 'Compatibility Checker' });
  const shown = checker.waitFor({ timeout: 20_000 }).then(() => 'checker');
  // Both listeners are installed before Save because small files can export immediately.
  const first = Promise.race([download.then(() => 'download'), shown]);
  first.catch(() => {});
  await page.getByRole('toolbar', { name: 'Quick Access Toolbar' }).getByRole('button', { name: 'Save', exact: true }).click();
  if (await first === 'checker') {
    dialogs.push(...await checker.locator('li').allTextContents());
    await checker.getByRole('button', { name: 'Continue', exact: true }).click();
  }
  await (await download).saveAs(output);
  return dialogs;
}

async function capture(page, ext, path) {
  await page.evaluate(async () => {
    const selection = getSelection();
    selection?.removeAllRanges();
    document.activeElement?.blur();
    await document.fonts.ready;
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
  });
  return page.locator(surfaces[ext]).first().screenshot({ path, animations: 'disabled', caret: 'hide' });
}

function compareImages(beforeBytes, afterBytes) {
  const before = PNG.sync.read(beforeBytes);
  const after = PNG.sync.read(afterBytes);
  if (before.width !== after.width || before.height !== after.height) {
    return { beforeSize: [before.width, before.height], afterSize: [after.width, after.height] };
  }
  let changed = 0;
  for (let index = 0; index < before.data.length; index += 4) {
    const red = Math.abs(before.data[index] - after.data[index]);
    const green = Math.abs(before.data[index + 1] - after.data[index + 1]);
    const blue = Math.abs(before.data[index + 2] - after.data[index + 2]);
    if (Math.max(red, green, blue) >= 16) changed++;
  }
  return { pixelChangePercent: 100 * changed / (before.width * before.height) };
}

export async function runCase(browser, url, fixture, input, directory, engine, mode) {
  const output = resolve(directory, `${engine}-${mode}.${fixture.ext}`);
  const result = { key: `${fixture.id}/${engine}/${mode}`, engine, mode, input, output, errors: [] };
  const context = await browser.newContext({ viewport: { width: 1440, height: 1050 }, serviceWorkers: 'block' });
  await context.route('**/*', route => {
    const requested = route.request().url();
    return requested.startsWith(url) || !/^https?:/.test(requested) ? route.continue() : route.abort();
  });
  await context.addInitScript(() => {
    localStorage.setItem('vibeoffice.look', 'paper2016');
    localStorage.setItem('lightoffice.look', 'paper2016');
  });
  const page = await context.newPage();
  page.setDefaultTimeout(12_000);
  page.on('pageerror', error => result.errors.push(error.message));
  try {
    await mkdir(directory, { recursive: true });
    result.openMs = await openFile(page, url, input, fixture.ext, engine);
    let image;
    if (mode === 'unedited') {
      try { image = await capture(page, fixture.ext, resolve(directory, `${engine}-before.png`)); }
      catch (error) { result.visualError = error.message; }
    } else await edit(page, fixture.ext);
    result.warnings = await save(page, output);
    result.saved = true;
    try {
      await openFile(page, url, output, fixture.ext, engine);
      result.reopened = true;
      if (image) {
        const after = await capture(page, fixture.ext, resolve(directory, `${engine}-after.png`));
        result.visual = compareImages(image, after);
      }
    } catch (error) {
      if (result.reopened) result.visualError = error.message;
      else result.errors.push(`Reopen: ${error.message}`);
    }
  } catch (error) {
    result.errors.push(error.message);
  } finally {
    await context.close();
  }
  return result;
}
