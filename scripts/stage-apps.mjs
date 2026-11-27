import { cp, mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { stagePreview } from './stage-preview.mjs';

export async function stageApps(output, upstream, names) {
  const workspace = await readFile(join(output, 'index.html'), 'utf8');
  const sourceManifest = JSON.parse(await readFile(join(upstream, 'manifest.webmanifest'), 'utf8'));
  await cp('integration/icons', join(output, 'icons'), { recursive: true });
  await cp('integration/workos.js', join(output, 'workos.js'));
  for (const file of ['preview.js', 'preview.css']) await cp(join('integration', file), join(output, file));
  await cp('integration/redirect.js', join(output, 'redirect.js'));
  const redirect = (target, script) => `<!doctype html><html lang="en" data-target="${target}"><meta charset="utf-8"><title>Opening editor</title><script src="${script}" defer></script><a href="${target}">Open editor</a></html>\n`;
  await writeFile(join(output, 'index.html'), redirect('docs/', './redirect.js'));

  for (const [engine, name] of Object.entries(names)) {
    const slug = name.toLowerCase();
    const dir = join(output, slug);
    const ext = { quire: '.docx', ledger: '.xlsx', lectern: '.pptx' }[engine];
    const handler = sourceManifest.file_handlers.find(({ accept }) => Object.values(accept).flat().includes(ext));
    // The default install identity is the start URL, including the deployment prefix.
    const manifest = {
      name, short_name: name, scope: './', start_url: './', display: 'standalone',
      theme_color: '#182235', background_color: '#ffffff', categories: ['productivity'],
      file_handlers: [{ ...handler, action: './files.html' }],
      launch_handler: { client_mode: 'navigate-new' },
      icons: [192, 512].map(size => ({ src: `../icons/${slug}-${size}.png`, sizes: `${size}x${size}`, type: 'image/png' })),
    };
    await mkdir(dir, { recursive: true });
    await writeFile(join(dir, 'manifest.webmanifest'), JSON.stringify(manifest, null, 2) + '\n');
    const links = `<link rel="apple-touch-icon" href="../icons/${slug}-192.png">`;
    const engineIndex = join(output, engine, 'index.html');
    const editor = (await readFile(engineIndex, 'utf8'))
      .replaceAll('src="js/', `src="../${engine}/js/`)
      .replace('</head>', links + '</head>');
    await writeFile(join(dir, 'index.html'), editor);
    await stagePreview(dir, editor, engine, name, ext);
    await writeFile(join(dir, 'workos.html'), editor.replace('<head>', '<head><script src="../workos.js"></script>'));
    await writeFile(engineIndex, redirect(`../${slug}/`, '../redirect.js'));
    await writeFile(join(dir, 'files.html'), workspace
      .replace('<html ', `<html data-editor="${engine}" `)
      .replace(/<title>[^<]*<\/title>/, `<title>${name} files</title>`)
      .replaceAll('"./assets/', '"../assets/')
      .replace('</head>', links + `<link rel="manifest" href="./manifest.webmanifest"><link rel="icon" href="../icons/${slug}.svg">
        <script src="../common/look.js"></script><script src="../common/lang.js"></script><script src="../common/suite.js"></script></head>`));
  }
}
