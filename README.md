# LightOffice

LightOffice ships three local-first apps. **Docs** opens at `/docs/`, **Sheets** at `/sheets/`, and **Slides** at `/slides/`. Each opens directly into its editor and has its own WorkOffice icon, install identity, templates, and recent files. Select the app name in the editor to open its files page. The root URL opens Docs.

The files page also offers view-only previews for DOCX, XLSX, and PPTX. The WorkOS package includes separate entry points for the previews.

## Run locally

Use Node.js 22.12 or later.

```sh
npm ci
npm run dev
```

Open an app at the URL printed by Vite. On its files page, pick **Make available offline** to download the editors, fonts, and templates. Once it reports **Ready offline**, all three apps work disconnected. Drop a file onto its app’s files page or choose **Open file**. Where the picker supports writable file handles, **Save** can write back to supported Office files. **Save As** downloads a copy. Browser recovery drafts are separate from the original files.

`npm run build` builds the static site into `dist/`. Serve that directory over HTTPS for use beyond localhost.

## WorkOS releases

WorkOS owns update checks, downloads, file access, and installation. The compatible host reads stable GitHub Releases from `monokaijs/LightOffice`. Each release publishes two assets.

- `lightoffice.json` declares the version, bridge version, editor and preview entry points, ZIP filename, byte count, and SHA-256.
- `LightOffice-v1.zip` contains the static editors and an internal copy of the version and entry points under `site/lightoffice.json`.

Run `npm run pack:workos` with Python 3.9+ to build both assets in `release/`. When you push a version tag, the release workflow tests the apps and publishes both assets with the tag’s version. WorkOS checks the manifest against GitHub’s release metadata and verifies the downloaded archive before activating it. Installed editors can reopen offline.

The WorkOS desktop window owns the file menu, file name, ribbon tabs, and unsaved indicator. The editor sends tab and undo/redo changes to the native header and keeps the formatting controls immediately below it. The native file writer acknowledges a save after the write succeeds.

## Compatibility

| Format | Editable workflows | Preservation and testing |
| --- | --- | --- |
| DOCX | Paginated text, styles, tables, images, headers and footers, comments, and tracked changes | Verified text editing and saving in desktop Word. Imported layout and advanced markup require checks against representative files. |
| XLSX | Cells and formulas, multiple sheets, names, sorting and filtering, validation, charts, and pivot tables | Verified formula text and calculated values in desktop Excel. Formula and pivot refresh compatibility varies with the workbook. |
| PPTX | Slides, layouts, text, shapes, images, charts, notes, transitions, and slideshow playback | Verified slide text and speaker notes in desktop PowerPoint. Effects and media playback depend on the deck and browser. |

The editors preserve Office package content when saving in the original format. Content that cannot be represented exactly can trigger the compatibility checker before saving. A known loss on an in-place save offers a separate copy. Macro-enabled formats can carry existing VBA projects through a save. VBA execution, Power Query refresh, and advanced Office automation are outside this version’s supported workflows.

## Verify

```sh
npm run check
npm run build
npm test
```

The browser suite covers editing, saving, reopening, and previewing each format, offline launch, and draft recovery. Chrome and Edge also exercise a writable handle backed by origin-private storage and a simulated tablet pinch. Use `LIGHTOFFICE_BROWSER` to select `chrome`, `msedge`, `firefox`, or `webkit`. Install Firefox and WebKit with `npx playwright install firefox webkit`.

### Complex file quality

```sh
npm run test:quality
node tests/quality/run.mjs --schema
node tests/quality/run.mjs --office
```

The quality suite downloads and caches 12 pinned files from the public Open XML SDK test corpus. Each file goes through an unedited save and a controlled edit in LightOffice. The HTML report links to the original and saved files and includes before-and-after browser previews and checks for text, formulas and cached results, feature markup, binary payloads, and relationships. [Open XML SDK test corpus](https://github.com/dotnet/Open-XML-SDK/tree/431ab05cf160248cc3885a4a766026d4f8243792/test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/v2FxTestFiles)

The default run needs Python 3 and Chrome, or Edge with `LIGHTOFFICE_BROWSER=msedge`. The optional `--schema` needs .NET 8 and compares Open XML SDK diagnostics with the original file. On Windows with desktop Office installed, `--office` also opens the files read-only and reports page, sheet, or slide counts. Run these options after building `dist/`. Add `--only word`, `--only excel`, `--only slides`, or a fixture ID to narrow the run. Add `--strict` to exit with an error on any quality flag.

Every run produces a new folder under `quality-results/` with `report.html`, `summary.md`, and machine-readable results. Structural and preview differences are review signals. The suite checks whether desktop Office can open the files and counts their pages, sheets, or slides.

### Performance benchmarks

With the preview running on port 4173, run `npm run benchmark`. It measures document relayout, formula invalidation, and slide thumbnail rendering against the original editor modules.

## Source layout

- `src/` contains the TypeScript and Preact workspace.
- `integration/` contains the editor styling, local file integration, and offline service worker.
- `vendor/office-editors/` contains the Apache-2.0 editor code, including layout, calculation, rendering, and Office file components. The build applies the integration and performance changes in `dist/`. [Editor attribution](vendor/office-editors/NOTICE.txt)
