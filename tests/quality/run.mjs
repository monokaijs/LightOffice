import { execFile, spawn } from 'node:child_process';
import { mkdir, mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { parseArgs, promisify } from 'node:util';
import { chromium } from 'playwright';
import { runCase, serve } from './browser.mjs';
import { corpus, editMarker, scratchCell, upstreamRevision } from './corpus.mjs';
import { html, markdown, signals, summary } from './report.mjs';

const exec = promisify(execFile);
const { values } = parseArgs({
  options: { schema: { type: 'boolean' }, office: { type: 'boolean' }, strict: { type: 'boolean' }, only: { type: 'string' } },
});
const selected = values.only ? corpus.filter(fixture => fixture.id.startsWith(values.only)) : corpus;
if (!selected.length) throw new Error(`No fixtures match ${values.only}`);

const output = resolve('quality-results');
const cache = resolve(output, 'corpus');
await mkdir(cache, { recursive: true });
const directory = await mkdtemp(resolve(output, 'run-'));
const report = { upstreamRevision, browser: '', officeStatus: 'skipped', schemaStatus: 'skipped', cases: [] };

async function getOriginal(fixture) {
  const cached = resolve(cache, `${fixture.id}.${fixture.ext}`);
  let bytes;
  try { bytes = await readFile(cached); }
  catch (error) {
    if (error.code !== 'ENOENT') throw error;
    const response = await fetch(fixture.url, { signal: AbortSignal.timeout(30_000) });
    if (!response.ok) throw new Error(`${fixture.id}: GitHub returned ${response.status}`);
    bytes = Buffer.from(await response.arrayBuffer());
    if (bytes.subarray(0, 4).toString('hex') !== '504b0304') throw new Error(`${fixture.id}: invalid package header`);
    await writeFile(cached, bytes);
  }
  const input = resolve(directory, `${fixture.id}.${fixture.ext}`);
  await writeFile(input, bytes);
  return { ...fixture, input, results: [] };
}

async function checkOutputs(jobs) {
  const input = resolve(directory, 'inspection-jobs.json');
  await writeFile(input, JSON.stringify({ marker: editMarker, scratchCell, jobs }));
  const python = process.env.LIGHTOFFICE_PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
  const { stdout } = await exec(python, ['tests/quality/inspect.py', input], { maxBuffer: 16 * 1024 * 1024 });
  const packages = JSON.parse(stdout);
  for (const job of jobs) job.package = packages[job.key];
}

function run(command, args, timeout) {
  return new Promise((done, fail) => {
    const child = spawn(command, args, { stdio: 'inherit', windowsHide: true, timeout });
    child.on('error', fail);
    child.on('exit', code => code === 0 ? done() : fail(new Error(`${command} exited ${code}`)));
  });
}

const data = await Promise.all(selected.map(getOriginal));
const servers = {};
let browser;
try {
  servers.lightoffice = await serve('dist');
  servers.vibeoffice = await serve('vendor/vibeoffice/public');
  browser = await chromium.launch({ channel: process.env.LIGHTOFFICE_BROWSER || 'chrome' });
  report.browser = browser.version();
  for (const fixture of data) {
    const fixtureDir = resolve(directory, fixture.id);
    for (const [engine, server] of Object.entries(servers)) {
      for (const mode of ['unedited', 'edit']) {
        const result = await runCase(browser, server.url, fixture, fixture.input, fixtureDir, engine, mode);
        fixture.results.push(result);
        console.log(`${result.key} · ${result.reopened ? 'reopened' : result.errors[0]?.split('\n')[0] || 'failed'}`);
      }
    }
    report.cases.push(fixture);
  }
} finally {
  await browser?.close();
  await Promise.all(Object.values(servers).map(server => server.close()));
}

const jobs = report.cases.flatMap(item => item.results).filter(job => job.saved);
await checkOutputs(jobs);
const paths = resolve(directory, 'office-paths.json');
await writeFile(paths, JSON.stringify([...new Set(jobs.flatMap(job => [job.input, job.output]))]));
if (values.schema || values.office) {
  try {
    const schemaPath = resolve(directory, 'schema.json');
    const artifacts = resolve(output, 'dotnet');
    await run('dotnet', ['build', 'tests/quality/OfficeSchema.csproj', '--artifacts-path', artifacts, '--nologo'], 120_000);
    await run('dotnet', [resolve(artifacts, 'bin/OfficeSchema/debug/OfficeSchema.dll'), paths, schemaPath], 120_000);
    const schema = JSON.parse(await readFile(schemaPath, 'utf8'));
    for (const job of jobs) {
      const original = schema[job.input];
      const diagnostics = schema[job.output];
      const previous = new Map();
      for (const error of original?.errors || []) {
        const key = JSON.stringify(error);
        previous.set(key, (previous.get(key) || 0) + 1);
      }
      job.newSchemaErrors = diagnostics?.error ? [{ error: diagnostics.error }]
        : diagnostics?.errors?.filter(error => {
          const key = JSON.stringify(error);
          const count = previous.get(key) || 0;
          if (!count) return true;
          previous.set(key, count - 1);
          return false;
        });
    }
    report.schemaStatus = 'completed';
  } catch (error) { report.schemaStatus = `failed (${error.message})`; }
}
if (values.office) {
  try {
    if (process.platform !== 'win32') throw new Error('Desktop validation needs Windows and Microsoft Office');
    const officePath = resolve(directory, 'office.json');
    await run('powershell.exe', ['-NoProfile', '-File', 'tests/quality/office.ps1', paths, officePath], 180_000);
    const results = JSON.parse(await readFile(officePath, 'utf8'));
    for (const job of jobs) {
      job.office = results[job.output];
      job.reference = results[job.input];
    }
    report.officeStatus = 'completed';
  } catch (error) { report.officeStatus = `failed (${error.message})`; }
}

await Promise.all([
  writeFile(resolve(directory, 'report.json'), JSON.stringify(report, null, 2)),
  writeFile(resolve(directory, 'summary.md'), markdown(report)),
  writeFile(resolve(directory, 'report.html'), html(report, directory)),
]);
console.table(summary(report.cases));
console.log(`Quality report: ${resolve(directory, 'report.html')}`);
if (values.strict && (report.schemaStatus.startsWith('failed') || report.officeStatus.startsWith('failed') ||
    report.cases.some(item => item.results.some(result => result.engine === 'lightoffice' && signals(result).length)))) {
  process.exitCode = 1;
}
