import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';
import { comparisonExport, comparisonRange, longRunExports, longRunRange } from './long-run-enrollment.mjs';
import { reformChartExport, reformChartRange } from './reform-change-chart.mjs';
import { progressionExports, progressionChartRange } from './secondary-progression.mjs';
import { flowReformExports, flowReformRange } from './secondary-reform-comparisons.mjs';
import { secondaryRankingExports, secondaryRankingRange } from './secondary-reform-rankings.mjs';
import { covidSensitivityExports, covidSensitivityRange } from './secondary-reform-covid-sensitivity.mjs';
import { roadmapFollowupExports, roadmapFollowupRange } from './roadmap-grade-followup.mjs';
import { cycleRankingExports, cycleRankingRange } from './roadmap-cycle-rankings.mjs';
import {
  roadmapCommonCovidExports, roadmapCommonWindowExports, roadmapRankComparisonExports, roadmapRankComparisonRange,
} from './roadmap-rank-comparison.mjs';

const workbookPath = new URL('outputs/initial/MoroccanEducation.xlsx', import.meta.url);
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(workbookPath)));
const sheets = [
  ['Schools 2000–25', 'school-enrollment.png'],
  ['Universities 2000–25', 'public-university-enrollment.png'],
  ['Public universities', 'public-university-enrollment-and-entrants.png'],
  ['Higher education 2004–25', 'higher-education-benchmarks.png'],
  ['Doctorate 2000–18', 'historical-doctoral-enrollment.png'],
  ['Master and doctorate 2018–25', 'master-and-doctorate-enrollment.png'],
  ['Licence diploma 2023–25', 'licence-diploma-enrollment.png'],
];

async function exportCharts(directory, charts, range, scale) {
  const outputDirectory = new URL(`outputs/charts/${directory}/`, import.meta.url);
  await fs.mkdir(outputDirectory, { recursive: true });
  for (const [sheetName, filename] of charts) {
    assert.equal(workbook.worksheets.getItem(sheetName).charts.items.length, 1, sheetName);
    const chart = await workbook.render({ sheetName, range, scale, format: 'png', headers: false });
    await fs.writeFile(new URL(filename, outputDirectory), new Uint8Array(await chart.arrayBuffer()));
  }
}

await exportCharts('2000-2025', sheets, 'G7:N24', 1.5);
await exportCharts('1912-2025', longRunExports, longRunRange, 1.25);
await exportCharts('1912-2025', [comparisonExport], comparisonRange, 1.25);
await exportCharts('1912-2025', [reformChartExport], reformChartRange, 1.25);
await exportCharts('secondary-progression', progressionExports, progressionChartRange, 1.25);
await exportCharts('secondary-progression', flowReformExports, flowReformRange, 1.25);
await exportCharts('secondary-progression', secondaryRankingExports, secondaryRankingRange, 1.25);
await exportCharts('secondary-progression', covidSensitivityExports, covidSensitivityRange, 1.25);
await exportCharts('secondary-progression', roadmapFollowupExports, roadmapFollowupRange, 1.25);
await exportCharts('secondary-progression', cycleRankingExports, cycleRankingRange, 1.25);
await exportCharts('secondary-progression', roadmapRankComparisonExports, roadmapRankComparisonRange, 1.25);
await exportCharts('secondary-progression', roadmapCommonWindowExports, roadmapRankComparisonRange, 1.25);
await exportCharts('secondary-progression', roadmapCommonCovidExports, roadmapRankComparisonRange, 1.25);
console.log(`Exported ${sheets.length + longRunExports.length + progressionExports.length + flowReformExports.length + secondaryRankingExports.length + covidSensitivityExports.length + roadmapFollowupExports.length + cycleRankingExports.length + roadmapRankComparisonExports.length + roadmapCommonWindowExports.length + roadmapCommonCovidExports.length + 2} education charts.`);
