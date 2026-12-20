import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { FileBlob, SpreadsheetFile, Workbook } from '@oai/artifact-tool';
import { addLongRunCharts } from './long-run-enrollment.mjs';
import {
  prepareReformComparisons, reformComparisonSheet, renderReformComparisonNotes,
  verifyReformComparisons, writeReformComparisons,
} from './reform-comparisons.mjs';
import { reformChartExport, writeReformChangeChart } from './reform-change-chart.mjs';
import { addProgressionChart, hasProgressionChart } from './secondary-progression.mjs';
import {
  flowComparisonSheet, flowCoverageSheet, flowReformExports, prepareSecondaryReformComparisons,
  verifySecondaryReformComparisons, writeSecondaryReformComparisons,
} from './secondary-reform-comparisons.mjs';
import {
  roadmapRankingCheckSheet, secondaryRankingExports, secondaryRankingSheet, verifyRoadmapRankingCheck,
  verifySecondaryRankings, writeRoadmapRankingCheck, writeSecondaryRankings,
} from './secondary-reform-rankings.mjs';
import {
  covidSensitivityExports, covidSensitivitySheet, verifyCovidSensitivity, writeCovidSensitivity,
} from './secondary-reform-covid-sensitivity.mjs';
import { roadmapFollowupExports, verifyRoadmapFollowup, writeRoadmapFollowup } from './roadmap-grade-followup.mjs';
import { cycleRankingExports, cycleRankingSheet, verifyCycleRankings, writeCycleRankings } from './roadmap-cycle-rankings.mjs';
import {
  roadmapCommonCovidExports, roadmapCommonCovidSheet, verifyRoadmapCommonCovid, writeRoadmapCommonCovid,
  roadmapCommonWindowExports, roadmapCommonWindowSheet, verifyRoadmapCommonWindow, writeRoadmapCommonWindow,
  roadmapRankComparisonExports, roadmapRankComparisonSheet, verifyRoadmapRankComparison, writeRoadmapRankComparison,
} from './roadmap-rank-comparison.mjs';

const readJson = async (path) => JSON.parse(await fs.readFile(new URL(path, import.meta.url), 'utf8'));
const [initialDatasets, protectorateDatasets, independenceDatasets, reformDatasets, modernDatasets, progressionDatasets, dropoutDatasets, flowDatasets, roadmapDatasets, ministryCycleDatasets, sources, timeline] = await Promise.all([
  readJson('data/raw/observations.json'), readJson('data/raw/protectorate-enrollment.json'),
  readJson('data/raw/independence-enrollment.json'), readJson('data/raw/enrollment-1980-2000.json'),
  readJson('data/raw/enrollment-2000-2025.json'),
  readJson('data/raw/secondary-progression.json'),
  readJson('data/raw/secondary-dropout-repetition.json'),
  readJson('data/raw/dropout-reform-benchmarks.json'),
  readJson('data/raw/roadmap-grade-followup.json'),
  readJson('data/raw/ministry-secondary-cycle-flows.json'),
  readJson('data/sources.json'), readJson('context/timeline.json'),
]);
const enrollmentDatasets = [initialDatasets[0], ...protectorateDatasets, ...independenceDatasets, ...reformDatasets, ...modernDatasets, ...initialDatasets.slice(1)];
const datasets = [...enrollmentDatasets, ...progressionDatasets, ...dropoutDatasets, ...flowDatasets, ...roadmapDatasets, ...ministryCycleDatasets];
const workbook = Workbook.create({ defaultFont: 'Helvetica Neue' });
const font = 'Helvetica Neue';
const ink = '#173443';
const teal = '#00695F';
const palette = [teal, '#BB503B', '#356F9D'];
const fill = '#E6F1EF';
const overview = workbook.worksheets.add('Overview');
const longRunCharts = addLongRunCharts(workbook, datasets);
const reformSheet = workbook.worksheets.add(reformComparisonSheet);
const reformChartSheet = workbook.worksheets.add(reformChartExport[0]);
const history = workbook.worksheets.add('Timeline');
const flowSheetNames = [roadmapCommonCovidSheet, ...roadmapCommonCovidExports.map(([name]) => name),
  roadmapCommonWindowSheet, ...roadmapCommonWindowExports.map(([name]) => name),
  roadmapRankComparisonSheet, ...roadmapRankComparisonExports.map(([name]) => name),
  cycleRankingSheet, ...cycleRankingExports.map(([name]) => name), roadmapRankingCheckSheet,
  ...roadmapFollowupExports.map(([name]) => name), secondaryRankingSheet, ...secondaryRankingExports.map(([name]) => name),
  covidSensitivitySheet, ...covidSensitivityExports.map(([name]) => name),
  flowComparisonSheet, flowCoverageSheet, ...flowReformExports.map(([name]) => name)];
flowSheetNames.forEach(name => workbook.worksheets.add(name));
const sheets = new Map([...progressionDatasets, ...dropoutDatasets, ...flowDatasets, ...roadmapDatasets, ...ministryCycleDatasets, ...enrollmentDatasets].map((dataset) => [dataset.id, workbook.worksheets.add(dataset.tab)]));
const observations = workbook.worksheets.add('Observations');
const register = workbook.worksheets.add('Sources');

function write(sheet, row, column, values) {
  sheet.getRangeByIndexes(row - 1, column - 1, values.length, values[0].length).values = values;
}

function columns(sheet, widths) {
  widths.forEach((width, index) => { sheet.getCell(0, index).format.columnWidth = width; });
}

function title(sheet, heading, right) {
  sheet.showGridLines = false;
  sheet.getRange('A1').format.columnWidth = 2;
  write(sheet, 2, 1, [['x', heading]]);
  write(sheet, 3, 2, [[sheet.name]]);
  sheet.getRange('A2').format.font.color = '#94ABA6';
  sheet.getRange('B2').format.font = { name: font, size: 14, bold: true, color: ink };
  sheet.getRange('B2').format.rowHeight = 24;
  sheet.getRange(`B2:${right}2`).format.borders = { bottom: { style: 'thin', color: '#A4C1BA' } };
}

function header(sheet, row, column, labels) {
  write(sheet, row, column, [labels]);
  const range = sheet.getRangeByIndexes(row - 1, column - 1, 1, labels.length);
  range.format = { fill, font: { name: font, bold: true, color: ink, size: 10 }, rowHeight: 24, verticalAlignment: 'center' };
}

columns(overview, [2, 32, 27, 30, 28, 25]);
title(overview, 'Education in Morocco since 1912', 'F');
overview.tabColor = teal;
write(overview, 4, 2, [['Open Enrollment comparison to see all levels, reform dates and missing years.']]);
write(overview, 5, 2, [['See Secondary transition, dropout and repetition, and the Bac tabs for progression.']]);
write(overview, 6, 2, [['Open Reform change chart for filtered rankings, or Reform comparisons for all rates and flags.']]);
overview.getRange('B5').format.font = { bold: true, color: teal, size: 12 };
header(overview, 7, 2, ['Worksheet', 'First observation', 'Last observation', 'Measure', 'Observations']);
write(overview, 8, 2, datasets.map(({ tab, rows, unit }) => [tab, rows[0][0], rows.at(-1)[0], unit,
  rows.flatMap(row => row.slice(1)).filter(value => value !== null).length]));
const overviewNotes = datasets.length + 9;
write(overview, overviewNotes, 2, [['Read the Timeline for selected policy and institutional changes.'], ['See Sources for links to the publications and their coverage notes.'], ['Published time series cover selected periods. The historical record has gaps.'], ['Open Secondary reform rankings to compare annualized dropout and repetition changes within each source series.'], ['Open COVID ranking sensitivity to see whether the rankings hold without the 2019–20 endpoint.']]);
overview.getRange(`B${overviewNotes}:B${overviewNotes + 4}`).format.rowHeight = 19;
write(overview, overviewNotes + 5, 2, [['Open Roadmap ranking check to see which observations after 2022–23 can extend the reform rankings.']]);
write(overview, overviewNotes + 6, 2, [['Open Roadmap cycle rankings for the comparable lower- and upper-secondary rates through 2023–24.']]);
write(overview, overviewNotes + 7, 2, [['Open Roadmap cycle vs grade for a side-by-side comparison of the two Roadmap rankings.']]);
write(overview, overviewNotes + 8, 2, [['Open Roadmap common school years for a test using the same grade and cycle windows.']]);
write(overview, overviewNotes + 9, 2, [['Open Roadmap common-year COVID test to see ranks after dropping or replacing the 2019–20 endpoint.']]);

columns(history, [2, 12, 38, 94, 24]);
title(history, 'Education milestones since 1912', 'E');
header(history, 5, 2, ['Year', 'Milestone', 'Context', 'Source ID']);
write(history, 6, 2, timeline);
history.getRange(`C6:D${5 + timeline.length}`).format.wrapText = true;
history.getRange(`B6:E${5 + timeline.length}`).format.rowHeight = 36;

const records = [];
const keys = new Set();
const progressionCharts = new Map();
for (const dataset of datasets) {
  const { id, title: heading, unit, note, series, rows, source, yearAxis } = dataset;
  const sheet = sheets.get(id);
  const numericPeriods = typeof rows[0][0] === 'number';
  const isYear = numericPeriods || Boolean(yearAxis);
  const start = 8;
  const end = start + rows.length - 1;
  const lastColumn = String.fromCharCode(66 + series.length);
  const sourceIds = Array.isArray(source) ? source : rows.map(() => source);
  assert.equal(sourceIds.length, rows.length, id);
  rows.forEach(([period, ...values], idx) => {
    assert.equal(values.length, series.length, id);
    assert.ok(sources[sourceIds[idx]], id);
    values.forEach((value, col) => {
      if (value === null) return;
      const key = JSON.stringify([id, period, series[col][0]]);
      assert.ok(!keys.has(key), key);
      assert.ok(Number.isFinite(value) && value >= 0, key);
      keys.add(key);
      const [indicator, sourceLabel, sourceId = sourceIds[idx]] = series[col];
      assert.ok(sources[sourceId], id);
      records.push([id, period, indicator, sourceLabel, value, unit, sourceId]);
    });
  });
  if (hasProgressionChart(id)) {
    progressionCharts.set(id, addProgressionChart(sheet, dataset));
    continue;
  }
  columns(sheet, [2, 16, 23, 36, 22, 4, 13, 13, 13, 13, 13, 13, 13]);
  if ((rows.length === 1 || dataset.tableOnly) && series.length > 3) {
    series.forEach(([label], index) => { sheet.getCell(0, index + 2).format.columnWidth = Math.max(17, Math.min(34, label.length + 2)); });
  }
  title(sheet, heading, 'M');
  const sheetSources = new Set([...sourceIds, ...series.flatMap(entry => entry.slice(2))]);
  write(sheet, 5, 2, [[note], [`Sources: ${[...sheetSources].join(', ')}. See the Sources worksheet.`]]);
  sheet.getRange('B5:B6').format.font = { name: font, size: 10, italic: true, color: '#425766' };
  header(sheet, 7, 2, ['Period', ...series.map(([label]) => label)]);
  write(sheet, start, 2, rows);
  sheet.getRange(`C${start}:${lastColumn}${end}`).setNumberFormat(unit === '%' ? `0.${'0'.repeat(dataset.decimals ?? 1)}"%"` : '#,##0');
  if (rows.length < 2 || dataset.tableOnly) continue;
  const axisColumn = yearAxis && !numericPeriods ? 'P' : 'B';
  if (axisColumn === 'P') {
    header(sheet, 7, 16, ['Start year']);
    sheet.getRange(`P${start}:P${end}`).formulas = rows.map((_, index) => [`=VALUE(LEFT(B${start + index},4))`]);
  }
  const chart = sheet.charts.add(isYear ? 'scatter' : 'line', axisColumn === 'P' ? {} : sheet.getRange(`B7:${lastColumn}${end}`));
  if (axisColumn === 'P') {
    const chartSource = (column, first, last) => `'${sheet.name}'!$${column}$${first}:$${column}$${last}`;
    series.forEach(([label], index) => {
      const isReported = row => row[index + 1] !== null;
      const first = start + rows.findIndex(isReported);
      const last = start + rows.findLastIndex(isReported);
      assert.ok(first >= start && last >= first, id);
      const item = chart.series.add(label);
      item.formula = chartSource(String.fromCharCode(67 + index), first, last);
      item.xValuesSource = chartSource(axisColumn, first, last);
    });
  }
  chart.displayBlanksAs = 'gap';
  chart.title = `${heading} (${unit === '%' ? '%' : unit.toLowerCase()})`;
  chart.setPosition('G7', 'N24');
  chart.hasLegend = series.length > 1;
  chart.apply({ titleTextStyle: { fontSize: 12, typeface: font } });
  chart.legend = { position: 'top', textStyle: { typeface: font } };
  const axisText = { typeface: font, fontSize: 10 };
  const [min, max, majorUnit] = yearAxis ?? [1970, 2010, 10];
  chart.xAxis = isYear
    ? { min, max, majorUnit, numberFormatCode: '0', numberFormatSourceLinked: false, majorGridlines: null, minorGridlines: null, textStyle: axisText }
    : { axisType: 'textAxis', majorGridlines: null, minorGridlines: null, textStyle: axisText, ...(rows.length > 18 ? { tickLabelInterval: 3 } : {}) };
  chart.yAxis = {
    min: 0, numberFormatCode: unit === '%' ? '0"%"' : '#,##0', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#E3E9E8', width: 1 }, textStyle: axisText,
  };
  assert.equal(chart.series.items.length, series.length, id);
  chart.series.items.forEach((item, index) => {
    item.fill = palette[index];
    item.line = { fill: palette[index], style: 'solid', width: 2 };
    chart.applySeriesStyle(index, { marker: { symbol: index === 1 ? 'diamond' : 'circle', size: 5, fill: palette[index] } });
    assert.ok(item.formula && (isYear ? item.xValuesSource : item.categoryFormula), id);
  });
}

const fieldNames = ['Series ID', 'Period', 'Indicator', 'Source label', 'Value', 'Unit', 'Source ID'];
columns(observations, [25, 16, 36, 42, 16, 15, 23]);
header(observations, 1, 1, fieldNames);
write(observations, 2, 1, records);
observations.tables.add(`A1:G${records.length + 1}`, true, 'EducationObservations').showFilterButton = true;
observations.freezePanes.freezeRows(1);

columns(register, [2, 25, 63, 70, 82]);
title(register, 'Source register', 'E');
header(register, 5, 2, ['Source ID', 'Publication', 'URL', 'Coverage and locator']);
const sourceRows = Object.entries(sources).map(([id, fields]) => [id, ...fields]);
write(register, 6, 2, sourceRows);
register.getRange(`C6:E${5 + sourceRows.length}`).format.wrapText = true;
register.getRange(`B6:E${5 + sourceRows.length}`).format.rowHeight = 54;
register.freezePanes.freezeRows(5);

const reformComparisons = prepareReformComparisons(datasets, sources);
const comparisonRows = writeReformComparisons(reformSheet, reformComparisons);
const { seriesCount, pointCount, rankedCount, unmeasuredCount } = writeReformChangeChart(reformChartSheet, reformComparisons);
const flowRows = prepareSecondaryReformComparisons(datasets);
const flowCharts = writeSecondaryReformComparisons(workbook, flowRows);
const secondaryRankings = writeSecondaryRankings(workbook, flowRows);
const covidSensitivity = writeCovidSensitivity(workbook, secondaryRankings,
  prepareSecondaryReformComparisons(datasets, { laterFrameworkEndpoint: true }));
const roadmapFollowup = writeRoadmapFollowup(workbook, datasets);
const roadmapRankingCheck = writeRoadmapRankingCheck(workbook, secondaryRankings, roadmapFollowup);
const cycleRankings = writeCycleRankings(workbook, datasets);
const roadmapRankComparison = writeRoadmapRankComparison(workbook, cycleRankings, secondaryRankings, roadmapRankingCheck);
const roadmapCommonWindow = writeRoadmapCommonWindow(workbook, roadmapRankComparison, datasets);
const roadmapCommonCovid = writeRoadmapCommonCovid(workbook, roadmapCommonWindow, covidSensitivity, datasets);
const csv = (value) => typeof value === 'number' ? String(value) : `"${String(value).replaceAll('"', '""')}"`;
await fs.writeFile(new URL('data/observations.csv', import.meta.url), [fieldNames, ...records].map(row => row.map(csv).join(',')).join('\n') + '\n');
const outputDirectory = new URL('outputs/initial/', import.meta.url);
await fs.mkdir(outputDirectory, { recursive: true });
const outputPath = new URL('MoroccanEducation.xlsx', outputDirectory);
workbook.recalculate();
const file = await SpreadsheetFile.exportXlsx(workbook);
await file.save(fileURLToPath(outputPath));
const reopened = await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(outputPath)));
assert.equal(reopened.worksheets.items.length, 6 + datasets.length + longRunCharts.length + flowSheetNames.length);
verifyReformComparisons(reopened.worksheets.getItem(reformComparisonSheet), comparisonRows);
verifySecondaryReformComparisons(reopened, flowRows, flowCharts);
verifySecondaryRankings(reopened, secondaryRankings);
verifyCovidSensitivity(reopened, covidSensitivity);
verifyRoadmapFollowup(reopened, roadmapFollowup);
verifyRoadmapRankingCheck(reopened, roadmapRankingCheck);
verifyCycleRankings(reopened, cycleRankings);
verifyRoadmapRankComparison(reopened, roadmapRankComparison);
verifyRoadmapCommonWindow(reopened, roadmapCommonWindow);
verifyRoadmapCommonCovid(reopened, roadmapCommonCovid);
assert.equal(pointCount, comparisonRows.length);
assert.equal(rankedCount, comparisonRows.filter(row => row.flag === 'Comparable').length);
assert.equal(unmeasuredCount, comparisonRows.filter(row => row.change === null).length);
const reformChart = reopened.worksheets.getItem(reformChartExport[0]).charts.items[0];
assert.equal(reformChart.series.items.length, seriesCount);
assert.equal(reformChart.series.items.at(-1).dataLabelOverrides.items.length, reformComparisons.length);
assert.ok(reformChart.series.items.every(series => series.xValuesSource && series.formula));
for (const { name, pointRows, chartSeries, gapRows, gapStartRow, reformLabels } of longRunCharts) {
  const sheet = reopened.worksheets.getItem(name);
  assert.deepEqual(sheet.getRangeByIndexes(40, 43, pointRows.length, 7).values, pointRows, name);
  assert.equal(sheet.charts.items.length, 1, name);
  assert.equal(sheet.charts.items[0].series.items.length, chartSeries, name);
  assert.ok(sheet.charts.items[0].series.items.every(item => item.xValuesSource && item.formula), name);
  if (gapRows) {
    assert.equal(sheet.charts.items[0].yAxis.logBase, 10, name);
    assert.deepEqual(sheet.getRangeByIndexes(gapStartRow - 1, 1, gapRows.length, 1).values.flat(), gapRows, name);
    const markers = sheet.charts.items[0].series.items.at(-1);
    assert.equal(markers.name, 'Reform dates', name);
    assert.deepEqual(markers.dataLabelOverrides.items.map(item => item.text), reformLabels, name);
  }
}
for (const { id, tab, rows, series, tableOnly } of datasets) {
  const sheet = reopened.worksheets.getItem(tab);
  const progression = progressionCharts.get(id);
  if (progression) {
    const { dataStart, table, seriesCount } = progression;
    assert.deepEqual(sheet.getRangeByIndexes(dataStart - 1, 1, table.length, table[0].length).values, table, tab);
    assert.equal(sheet.charts.items.length, 1, tab);
    assert.equal(sheet.charts.items[0].series.items.length, seriesCount, tab);
    assert.ok(sheet.charts.items[0].series.items.every(item => (item.xValuesSource || item.categoryFormula) && item.formula), tab);
    continue;
  }
  assert.deepEqual(sheet.getRangeByIndexes(7, 1, rows.length, series.length + 1).values, rows, tab);
  assert.equal(sheet.charts.items.length, rows.length > 1 && !tableOnly ? 1 : 0, tab);
}
assert.equal(reopened.worksheets.getItem('Observations').getUsedRange(true).values.length, records.length + 1);
await fs.writeFile(new URL('context/reform-comparisons-1912-2025.md', import.meta.url), renderReformComparisonNotes(reformComparisons));
if (process.env.MOROCCAN_EDUCATION_PREVIEW) {
  const preview = await reopened.render({ sheetName: reformComparisonSheet, range: 'A1:S13', scale: 1, format: 'png', headers: false });
  await fs.writeFile(`${process.env.MOROCCAN_EDUCATION_PREVIEW}/Reform comparisons.png`, new Uint8Array(await preview.arrayBuffer()));
  for (const name of ['Schools 2000–25', 'Universities 2000–25', 'Doctorate 2000–18', 'Master and doctorate 2018–25']) {
    const periodPreview = await reopened.render({ sheetName: name, range: 'A1:N24', scale: 1, format: 'png' });
    await fs.writeFile(`${process.env.MOROCCAN_EDUCATION_PREVIEW}/${name}.png`, new Uint8Array(await periodPreview.arrayBuffer()));
  }
}
console.log(`Verified ${records.length} observations across ${datasets.length} data worksheets and ${comparisonRows.length} reform comparisons.`);
