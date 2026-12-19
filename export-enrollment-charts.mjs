import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';

const workbookPath = new URL('outputs/initial/MoroccanEducation.xlsx', import.meta.url);
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(workbookPath)));
const outputDirectory = new URL('outputs/charts/2000-2025/', import.meta.url);
const sheets = [
  ['Schools 2000–25', 'school-enrollment.png'],
  ['Universities 2000–25', 'public-university-enrollment.png'],
  ['Public universities', 'public-university-enrollment-and-entrants.png'],
  ['Higher education 2004–25', 'higher-education-benchmarks.png'],
  ['Doctorate 2000–18', 'historical-doctoral-enrollment.png'],
  ['Master and doctorate 2018–25', 'master-and-doctorate-enrollment.png'],
  ['Licence diploma 2023–25', 'licence-diploma-enrollment.png'],
];

await fs.mkdir(outputDirectory, { recursive: true });
for (const [sheetName, filename] of sheets) {
  assert.equal(workbook.worksheets.getItem(sheetName).charts.items.length, 1, sheetName);
  const chart = await workbook.render({ sheetName, range: 'G7:N24', scale: 1.5, format: 'png', headers: false });
  await fs.writeFile(new URL(filename, outputDirectory), new Uint8Array(await chart.arrayBuffer()));
}

console.log(`Exported ${sheets.length} enrollment charts.`);
