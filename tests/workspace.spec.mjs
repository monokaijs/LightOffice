import { expect, test } from '@playwright/test';
import { mkdir, readFile } from 'node:fs/promises';
import { resolve } from 'node:path';

const cases = [
  {
    label: 'Blank document', name: 'Round-trip document', extension: 'docx', workspace: '/docs/files.html',
    async edit(page) {
      await page.locator('.pg-body .p').first().click();
      await page.keyboard.type('LightOffice round-trip document');
    },
    async check(page) {
      await expect(page.locator('.pg-body')).toContainText('LightOffice round-trip document');
    },
  },
  {
    label: 'Blank workbook', name: 'Round-trip workbook', extension: 'xlsx', workspace: '/sheets/files.html',
    async edit(page) {
      await page.getByRole('textbox', { name: 'Formula Bar' }).fill('=2+3');
      await page.getByRole('textbox', { name: 'Formula Bar' }).press('Enter');
    },
    async check(page) {
      const name = page.getByRole('textbox', { name: 'Name Box' });
      await name.fill('A1');
      await name.press('Enter');
      await expect(page.getByRole('textbox', { name: 'Formula Bar' })).toHaveValue('=2+3');
    },
  },
  {
    label: 'Blank presentation', name: 'Round-trip presentation', extension: 'pptx', workspace: '/slides/files.html',
    async edit(page) {
      await page.locator('.shp.ph-empty').filter({ hasText: 'Click to add title' }).click();
      await page.keyboard.type('LightOffice round-trip presentation');
      await page.keyboard.press('Escape');
      await page.locator('.notes-in').fill('Presenter notes survive the round trip.');
      await page.getByRole('tab', { name: 'Home', exact: true }).click();
    },
    async check(page) {
      await expect(page.getByText('LightOffice round-trip presentation', { exact: true }).last()).toBeVisible();
      await expect(page.locator('.notes-in')).toContainText('Presenter notes survive the round trip.');
    },
  },
];

for (const scenario of cases) {
  test(`edits and reopens ${scenario.extension.toUpperCase()} through the workspace`, async ({ page, browserName }, testInfo) => {
    const errors = [];
    const assistantRequests = [];
    page.on('pageerror', error => errors.push(error.message));
    page.on('request', request => { if (request.url().includes('/common/scout/')) assistantRequests.push(request.url()); });
    await page.addInitScript(() => localStorage.setItem('vibeoffice.assistant', '{"on":true}'));
    await page.goto(scenario.workspace);
    await page.getByRole('link', { name: scenario.label, exact: false }).click();
    await expect(page.getByRole('tab', { name: 'Home', exact: true })).toBeVisible();
    expect(await page.evaluate(() => Boolean(window.L.assistant || window.L.ui.cmds.showAssistant))).toBe(false);
    expect(assistantRequests).toEqual([]);
    await scenario.edit(page);
    await page.getByRole('toolbar', { name: 'Quick Access Toolbar' }).getByRole('button', { name: 'Save', exact: true }).click();
    const dialog = page.getByRole('dialog', { name: 'Save As' });
    await dialog.getByRole('textbox').first().fill(scenario.name);
    const downloaded = page.waitForEvent('download');
    await dialog.getByRole('button', { name: 'Save', exact: true }).click();
    const download = await downloaded;
    expect(download.suggestedFilename()).toBe(`${scenario.name}.${scenario.extension}`);
    const directory = process.env.LIGHTOFFICE_FIXTURES;
    if (directory) await mkdir(directory, { recursive: true });
    const filename = directory ? resolve(directory, download.suggestedFilename()) : testInfo.outputPath(download.suggestedFilename());
    await download.saveAs(filename);
    await expect(page.locator('.lo-state')).toHaveText('File saved');
    await page.locator('a.lo-home').click();
    await expect(page.getByRole('link', { name: scenario.name, exact: false })).toBeVisible();
    await page.locator('input[type=file]').setInputFiles(filename);
    await expect(page.locator('.lo-name')).toContainText(scenario.name);
    await scenario.check(page);
    if (scenario.extension === 'docx' && browserName === 'chromium') {
      await page.locator('a.lo-home').click();
      const bytes = [...await readFile(filename)];
      await page.evaluate(async bytes => {
        const directory = await navigator.storage.getDirectory();
        const handle = await directory.getFileHandle('Write-back check.docx', { create: true });
        const stream = await handle.createWritable();
        await stream.write(new Uint8Array(bytes));
        await stream.close();
        window.showOpenFilePicker = async () => [handle];
      }, bytes);
      await page.getByRole('button', { name: 'Open file', exact: true }).click();
      await expect(page.locator('.lo-name')).toContainText('Write-back check');
      await page.locator('.pg-body .p').first().click();
      await page.keyboard.press('End');
      await page.keyboard.type(' Written in place.');
      await page.getByRole('toolbar', { name: 'Quick Access Toolbar' }).getByRole('button', { name: 'Save', exact: true }).click();
      await expect(page.locator('.lo-state')).toHaveText('File saved');
      await expect.poll(() => page.evaluate(async () => {
        const root = await navigator.storage.getDirectory();
        const file = await (await root.getFileHandle('Write-back check.docx')).getFile();
        return file.size;
      })).not.toBe(bytes.length);
    }
    expect(errors).toEqual([]);
  });
}

test('installs an offline pack and opens all three editors disconnected', async ({ page, context }) => {
  await page.goto(cases[0].workspace);
  await page.getByRole('button', { name: 'Make available offline' }).click();
  await expect(page.getByRole('button', { name: 'Ready offline' })).toBeVisible({ timeout: 30_000 });
  await context.setOffline(true);
  await page.reload();
  await expect(page.getByRole('button', { name: 'Ready offline' })).toBeVisible();
  for (const scenario of cases) {
    await page.goto(scenario.workspace);
    await page.getByRole('link', { name: scenario.label, exact: false }).click();
    await expect(page.getByRole('tab', { name: 'Home', exact: true })).toBeVisible();
    await page.locator('a.lo-home').click();
  }
});

test.describe('tablet layout', () => {
  test.use({ viewport: { width: 820, height: 1180 }, hasTouch: true });
  test('uses the touch ribbon and zooms the document canvas with a pinch', async ({ page, browserName }) => {
    test.skip(browserName !== 'chromium', 'Synthetic touch events are covered on Chromium.');
    await page.goto('/docs/?new');
    await expect(page.getByRole('tab', { name: 'Home', exact: true })).toBeVisible();
    await page.locator('#scroller').evaluate(surface => {
      const point = (identifier, clientX) => new Touch({ identifier, target: surface, clientX, clientY: 300 });
      const send = (type, touches) => surface.dispatchEvent(new TouchEvent(type, { touches, cancelable: true }));
      send('touchstart', [point(1, 200), point(2, 300)]);
      send('touchmove', [point(1, 190), point(2, 310)]);
      send('touchend', []);
    });
    await expect(page.getByRole('slider', { name: 'Zoom' })).toHaveAttribute('aria-valuenow', '120');
  });
});

test('recovers a local document draft after navigating away', async ({ page }) => {
  await page.goto('/docs/?new');
  await page.clock.install();
  await page.locator('.pg-body .p').first().click();
  await page.keyboard.type('Recovered locally');
  await page.clock.fastForward(16_000);
  await expect(page.locator('.lo-state')).toHaveText('Recovery draft stored');
  page.on('dialog', dialog => dialog.accept());
  await page.locator('a.lo-home').click();
  await page.getByRole('link', { name: /Recovery draft/ }).click();
  await expect(page.locator('.pg-body')).toContainText('Recovered locally');
  await expect(page.locator('.lo-state')).toHaveText('Recovery draft opened');
});
