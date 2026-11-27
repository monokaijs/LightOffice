import { expect, test } from '@playwright/test';

for (const [app, ext] of [['Docs', 'docx'], ['Sheets', 'xlsx'], ['Slides', 'pptx']]) {
  const slug = app.toLowerCase();
  test(`${app} launches independently and connects its ribbon and file to WorkOS`, async ({ page }) => {
    await page.goto('/' + slug + '/');
    await expect(page.locator('.lo-kind')).toHaveText(app);
    await expect(page).toHaveTitle(new RegExp(' - ' + app + '$'));
    const manifest = await page.evaluate(async () => (await fetch(document.querySelector('link[rel=manifest]').href)).json());
    expect(manifest.name).toBe(app);
    const manifestURL = new URL('manifest.webmanifest', page.url());
    expect(new URL(manifest.id ?? manifest.start_url, manifestURL).pathname).toBe('/' + slug + '/');
    expect(Object.values(manifest.file_handlers[0].accept).flat()).toContain('.' + ext);
    await page.addInitScript(() => {
      window.messages = [];
      const record = name => ({ postMessage: value => window.messages.push({ name, value }) });
      window.webkit = { messageHandlers: { officeRibbon: record('ribbon'), officeSave: record('save'), officeFile: record('file') } };
    });
    const url = '/' + slug + '/workos.html';
    await page.goto(url);
    await page.evaluate(ext => window.openOfficeDocument(ext, ext, null), ext);
    expect(await page.evaluate(() => window.connectOfficeHeader())).toBe(true);
    await expect(page.locator('.lo-header')).toBeHidden();
    await expect(page.locator('.rb-bar')).toBeHidden();
    await expect(page.locator('.rb-panel')).toBeVisible();
    await page.evaluate(() => window.selectOfficeTab('Insert'));
    await expect.poll(() => page.evaluate(() => messages.filter(m => m.name === 'ribbon').at(-1).value.selected)).toBe('Insert');
    await page.evaluate(() => window.selectOfficeTab('Home'));
    expect(await page.evaluate(() => window.officeHasEdits())).toBe(false);
    if (ext === 'docx') {
      await page.locator('.pg-body .p').first().click();
      await page.keyboard.type('Host round trip');
    } else if (ext === 'xlsx') {
      const field = page.getByRole('textbox', { name: 'Formula Bar' });
      await field.fill('=2+3');
      await field.press('Enter');
    } else {
      await page.getByRole('textbox', { name: 'Speaker notes' }).fill('Host round trip');
    }
    expect(await page.evaluate(() => window.officeHasEdits())).toBe(true);
    await expect.poll(() => page.evaluate(() => messages.filter(m => m.name === 'ribbon').at(-1).value.dirty)).toBe(true);
    await page.keyboard.press('Control+s');
    await page.evaluate(() => L.ui.exec('saveAs'));
    expect(await page.evaluate(() => messages.filter(m => m.name !== 'ribbon'))).toEqual([
      { name: 'save', value: null }, { name: 'file', value: 'copy' },
    ]);
    const bytes = await page.evaluate(() => window.saveOfficeDocument());
    expect(Buffer.from(bytes, 'base64').subarray(0, 2).toString()).toBe('PK');
    expect(await page.evaluate(() => window.officeHasEdits())).toBe(true);
    await page.evaluate(() => window.officeDidSave());
    expect(await page.evaluate(() => window.officeHasEdits())).toBe(false);
    await expect.poll(() => page.evaluate(() => messages.filter(m => m.name === 'ribbon').at(-1).value.dirty)).toBe(false);
    await page.reload();
    await page.evaluate(([ext, bytes]) => window.openOfficeDocument(ext, ext, bytes), [ext, bytes]);
    if (ext === 'docx') await expect(page.locator('.pg-body')).toContainText('Host round trip');
    if (ext === 'pptx') await expect(page.getByRole('textbox', { name: 'Speaker notes' })).toContainText('Host round trip');
    if (ext === 'xlsx') {
      const box = page.getByRole('textbox', { name: 'Name Box' });
      await box.fill('A1');
      await box.press('Enter');
      await expect(page.getByRole('textbox', { name: 'Formula Bar' })).toHaveValue('=2+3');
    }
    const reader = await page.context().newPage();
    const scriptErrors = [];
    reader.on('pageerror', error => scriptErrors.push(error.message));
    await reader.setViewportSize({ width: 390, height: 844 });
    await reader.goto('/' + slug + '/preview.html?phone');
    await reader.evaluate(([ext, bytes]) => window.openOfficePreview('Example.' + ext, bytes), [ext, bytes]);
    const content = reader.locator('main');
    if (ext === 'docx') await expect(content).toContainText('Host round trip');
    if (ext === 'xlsx') await expect(content.locator('td').first()).toHaveText('5');
    if (ext === 'pptx') await expect(content.locator('figure .sl').first()).toBeVisible();
    await expect(reader.locator('header')).toBeHidden();
    await expect(content.locator('[contenteditable], textarea, input')).toHaveCount(0);
    const snapshot = await content.innerHTML();
    await content.click();
    await reader.keyboard.type('Accidental edit');
    await reader.keyboard.press('Backspace');
    await reader.keyboard.press('Control+s');
    await expect(reader).toHaveURL(new RegExp('/' + slug + '/preview\\.html\\?phone$'));
    expect(await content.innerHTML()).toBe(snapshot);
    expect(await reader.evaluate(() => [typeof window.saveOfficeDocument, typeof window.runOfficeTool, typeof L.app])).toEqual(['undefined', 'undefined', 'undefined']);
    expect(await reader.evaluate(() => Boolean(window.webkit?.messageHandlers?.officeSave))).toBe(false);
    expect(scriptErrors).toEqual([]);
  });
}
