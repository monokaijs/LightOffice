import { writeFile } from 'node:fs/promises';
import { join } from 'node:path';

// Use the same import order as the editor, loading only its readers, models and renderers.
const shared = new Set('lang core i18n locales xml opc opc-order zip sha crypto presets geometry metafile numfmt charts chart-read chart-draw dml smartart'.split(' '));
const modules = {
  quire: 'dmodel omml render portions layout preserve preserve-drawing docx-read htmlio',
  ledger: 'xml formula model calc fn-core fn-lookup fn-stat fn-fin fn-eng xchart pivots threads objects slicers extensions tables styles cf preserve xlsx-read csv',
  lectern: 'model render diagram smartart-io preserve comments frames designs properties pptx-read',
};

export async function stagePreview(dir, editor, engine, name, ext) {
  const appModules = new Set(modules[engine].split(' '));
  const scripts = [...editor.matchAll(/<script src="\.\.\/(common|\w+\/js)\/([\w-]+)\.js"><\/script>/g)]
    .filter(([, group, module]) => group === 'common' ? shared.has(module) : appModules.has(module))
    .map(([tag]) => tag).join('\n');
  let slideStyles = '';
  if (engine === 'lectern') {
    const match = editor.match(/\/\* ---------- slide rendering ---------- \*\/([\s\S]*?)\/\* ---------- other views/);
    if (!match) throw new Error('Slide rendering styles are missing');
    slideStyles = '<style>' + match[1] + '</style>';
  }
  await writeFile(join(dir, 'preview.html'), `<!doctype html>
<html lang="en" data-app="${engine}" data-app-name="${name}">
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'self'; style-src 'self' 'unsafe-inline'; font-src 'self' data:; img-src 'self' data: blob:; connect-src 'self' blob:; object-src 'none'; base-uri 'none'; form-action 'none'">
<title>${name} preview</title><link rel="icon" href="../icons/${name.toLowerCase()}.svg"><link rel="stylesheet" href="../fonts/fonts.css">
${slideStyles}<link rel="stylesheet" href="../preview.css"></head>
<body><header><img src="../icons/${name.toLowerCase()}.svg" width="28" height="28" alt=""><strong id="filename">${name}</strong><span>View only</span>
<label id="picker">Open file<input type="file" accept="${ext}" aria-label="Open file to preview"></label></header>
<p role="status">Choose a file to preview.</p><main></main>
${scripts}
<script src="../preview.js"></script></body></html>\n`);
}
