const revision = '431ab05cf160248cc3885a4a766026d4f8243792';
const root = 'test/DocumentFormat.OpenXml.Tests.Assets/assets/TestDataStorage/v2FxTestFiles';
export const corpus = [
  ['word-tables', 'wordprocessing/complexDocx/complex tables.docx', 'Merged and nested tables'],
  ['word-revisions', 'wordprocessing/revision/revision.docx', 'Tracked insertions and deletions'],
  ['word-notes', 'wordprocessing/footnote & endnote/ftEdNote.docx', 'Footnotes and endnotes'],
  ['word-comments', 'wordprocessing/comment/Comments with table.docx', 'Comments with table content'],
  ['excel-table', 'spreadsheet/table.xlsx', 'Table, styles, and formulas'],
  ['excel-formatting', 'spreadsheet/CF.xlsx', 'Conditional formatting'],
  ['excel-pivot', 'spreadsheet/Pivot.xlsx', 'Pivot table, cache, and multiple sheets'],
  ['excel-chart', 'spreadsheet/ChartSheet.xlsx', 'Chart sheet and workbook relationships'],
  ['slides-smartart', 'presentation/SmartArt_OrgChart1+Animation (Fly In, by level one by one).pptx', 'SmartArt and animation timeline'],
  ['slides-chart', 'presentation/Chart_2D+Animation (Fly In, by element in category).pptx', 'Animated chart and embedded workbook'],
  ['slides-table', 'presentation/Table_Large.pptx', 'Large formatted table and slide master'],
  ['slides-media', 'presentation/Image_AnimatedGIF.pptx', 'Embedded animated GIF and slide layout'],
].map(([id, source, features]) => {
  const ext = source.split('.').at(-1);
  const path = `${root}/${source}`.split('/').map(encodeURIComponent).join('/');
  return { id, ext, features, url: `https://raw.githubusercontent.com/dotnet/Open-XML-SDK/${revision}/${path}` };
});

export const upstreamRevision = '6657e9b79c3befb830607f000f2793a589d56572';
export const editMarker = 'LightOffice quality check 247';
export const scratchCell = 'ZZ900';
