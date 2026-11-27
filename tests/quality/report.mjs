import { relative } from 'node:path';

const asset = (root, path) => relative(root, path).split(/[\\/]/).map(encodeURIComponent).join('/');
const safe = value => String(value).replace(/[&<>"']/g, character =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[character]);

export function signals(result) {
  const data = result.package || {};
  const issues = [];
  if (!result.saved || !result.reopened) issues.push('browser round trip');
  if (data.error) issues.push('package inspection failed');
  if (data.editVerified === false) issues.push('edit missing or incorrect');
  for (const [label, count] of [
    ['reduced feature counts', Object.keys(data.featureDecreases || {}).length],
    ['removed speaker-note placeholders', Object.keys(data.missingNotesPlaceholders || {}).length],
    ['changed text stories', data.changedStories?.length],
    ['changed existing cells', data.changedExistingCells],
    ['unexpected new cells', data.unexpectedNewCells?.length],
    ['missing feature parts', data.missingProtectedParts?.length],
    ['changed binary payloads', data.changedMediaPayloads],
    ['new broken relationships', data.newDanglingRelationships?.length],
    ['new schema diagnostics', result.newSchemaErrors?.length],
  ]) if (count) issues.push(`${label} (${count})`);
  if (result.warnings?.length) issues.push(`compatibility warnings (${result.warnings.length})`);
  if (result.office?.opened === false) issues.push('desktop Office open failed');
  if (result.office?.opened && result.reference?.opened && result.office.units !== result.reference.units && result.mode === 'unedited') {
    issues.push(`desktop Office count ${result.reference.units} → ${result.office.units}`);
  }
  return issues;
}

export function summary(cases) {
  const results = cases.flatMap(item => item.results);
  const edited = results.filter(result => result.mode === 'edit');
  return [{
    editor: 'LightOffice',
    runs: results.length,
    reopened: results.filter(result => result.reopened).length,
    editVerified: edited.filter(result => result.package?.editVerified).length,
    edits: edited.length,
    flagged: results.filter(result => signals(result).length).length,
    withWarnings: results.filter(result => result.warnings?.length).length,
    nativeOpened: results.filter(result => result.office?.opened).length,
    newSchema: results.filter(result => result.newSchemaErrors?.length).length,
  }];
}

function table(cases) {
  return summary(cases).map(row => [
    row.editor,
    `${row.reopened}/${row.runs}`, `${row.editVerified}/${row.edits}`,
    row.flagged, row.withWarnings, row.nativeOpened, row.newSchema,
  ]);
}

export function markdown(report) {
  const header = ['Editor', 'Browser reopened', 'Edits verified', 'Flagged runs', 'Warned runs', 'Office opened', 'New schema diagnostics'];
  return [
    '# LightOffice round-trip quality',
    '',
    `Browser ${report.browser}. ${report.cases.length} fixtures, each saved unedited and with a controlled edit.`,
    `Desktop Office ${report.officeStatus}. Open XML SDK ${report.schemaStatus}.`,
    '',
    '| ' + header.join(' | ') + ' |',
    '| ' + header.map(() => '---').join(' | ') + ' |',
    ...table(report.cases).map(row => '| ' + row.join(' | ') + ' |'),
    '',
    'A flagged run needs review. XML structure changes and missing part names can be harmless if content is represented another way.',
    'Visual previews compare the first content surface before and after the unedited save.',
    '',
    '## Findings by fixture',
    '',
    ...report.cases.flatMap(item => [
      `### ${item.id}`,
      item.features,
      '',
      ...item.results.map(result => {
        const flags = signals(result).join(', ') || 'no structural or save flags';
        const visual = result.visual?.pixelChangePercent;
        const preview = visual == null ? '' : ` · ${visual.toFixed(2)}% of preview pixels changed`;
        return `- ${result.mode} · ${flags}${preview}`;
      }),
      '',
    ]),
  ].join('\n');
}

export function html(report, directory) {
  const rows = table(report.cases).map(row => '<tr>' + row.map(cell => `<td>${safe(cell)}</td>`).join('') + '</tr>').join('');
  const cases = report.cases.map(item => `<section>
    <h2>${safe(item.id)}</h2><p>${safe(item.features)} · <a href="${asset(directory, item.input)}">Original file</a></p>
    ${item.results.map(result => {
      const flags = signals(result);
      const preview = result.visual?.pixelChangePercent;
      const before = asset(directory, result.output.replace(/[\\/][^\\/]+$/, '') + `/${result.engine}-before.png`);
      const after = before.replace('-before.png', '-after.png');
      const detail = {
        openMs: result.openMs, warnings: result.warnings, browserErrors: result.errors,
        package: result.package, visual: result.visual, visualError: result.visualError,
        newSchemaErrors: result.newSchemaErrors, office: result.office, originalOffice: result.reference,
      };
      return `<article>
        <h3>${safe(result.mode)}</h3>
        <p>${safe(flags.join(', ') || 'No structural or save flags')}${result.saved ? ` · <a href="${asset(directory, result.output)}">Saved file</a>` : ''}</p>
        ${result.visual ? `<div class="visual">
          <figure><figcaption>Before save</figcaption><a href="${before}"><img loading="lazy" src="${before}" alt="Original in ${safe(result.engine)}"></a></figure>
          <figure><figcaption>After reopening${preview == null ? ' · dimensions changed' : ` · ${preview.toFixed(2)}% changed pixels`}</figcaption><a href="${after}"><img loading="lazy" src="${after}" alt="Saved copy reopened in ${safe(result.engine)}"></a></figure>
        </div>` : ''}
        <details><summary>Result details</summary><pre>${safe(JSON.stringify(detail, null, 2))}</pre></details>
      </article>`;
    }).join('')}
  </section>`).join('');
  return `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width">
  <title>LightOffice round-trip quality</title>
  <style>
    body {max-width:1100px;margin:40px auto;padding:0 16px;color:#192338;background:#f5f7fb;font:16px/1.5 system-ui,sans-serif}
    section {margin:24px 0;padding:16px 20px;background:#fff;border:1px solid #d5ddeb;border-radius:10px}
    h3 {margin-bottom:0} article {border-top:1px solid #d5ddeb;padding-bottom:10px}
    table {border-collapse:collapse;width:100%;background:#fff} th,td {text-align:left;border:1px solid #d5ddeb;padding:8px}
    .visual {display:grid;grid-template-columns:repeat(auto-fit,minmax(min(280px,100%),1fr));gap:12px}
    figure {margin:0 0 12px} img {max-width:100%;max-height:420px;object-fit:contain;border:1px solid #d5ddeb}
    pre {overflow:auto;background:#eef2f8;padding:12px} a {color:#2052b0} summary {cursor:pointer}
  </style><main>
  <h1>LightOffice round-trip quality</h1>
  <p>${report.cases.length} fixtures · Chromium ${safe(report.browser)} · Open XML SDK ${safe(report.schemaStatus)} · desktop Office ${safe(report.officeStatus)}</p>
  <p>Browser previews compare the visible page, grid, or slide before and after the unedited save.
    Pixel differences are informational. They can reflect animation, selection, or rendering. Desktop Office checks cover opening and pagination or item counts.</p>
  <table><thead><tr><th>Editor</th><th>Browser reopened</th><th>Edits verified</th><th>Flagged runs</th><th>Warned runs</th><th>Office opened</th><th>New schema diagnostics</th></tr></thead><tbody>${rows}</tbody></table>
  <p><a href="report.json">Raw results</a> · <a href="summary.md">Markdown summary</a></p>
  ${cases}</main></html>`;
}
