import assert from 'node:assert/strict';
import { secondaryRankingSheet } from './secondary-reform-rankings.mjs';

export const covidSensitivitySheet = 'COVID ranking sensitivity';
export const covidSensitivityExports = [
  ['COVID dropout sensitivity', 'dropout-ranking-covid-sensitivity.png'],
  ['COVID repetition sensitivity', 'repetition-ranking-covid-sensitivity.png'],
];
export const covidSensitivityRange = 'A1:Q40';

const firstRow = 9;
const outcomes = ['Dropout', 'Repetition'];
const text = { font: { name: 'Helvetica Neue', size: 10, color: '#425766' }, rowHeight: 20 };
const ink = '#173443';
const heading = { ...text, font: { ...text.font, size: 19, bold: true, color: ink }, rowHeight: 30 };
const header = { ...text, fill: '#E6F1EF', font: { ...text.font, bold: true, color: ink }, rowHeight: 24 };
const cell = (sheet, address) => "'" + sheet + "'!" + address;

function line(sheet, row, content, style = text, lastColumn = 'P') {
  const range = sheet.getRange('B' + row + ':' + lastColumn + row);
  range.merge();
  range.format = style;
  sheet.getRange('B' + row).values = [[content]];
}

function prepareSensitivity(rankings, alternative) {
  return rankings.ranked.filter(group => group.cohort.short === 'Ministry').map((group, index) => {
    const original = group.rows.find(row => row.year === 2019);
    const roadmap = group.rows.find(row => row.year === 2022);
    const later = alternative.find(row => row.year === 2019 && row.outcome === group.outcome &&
      row.level === group.level && row.group === group.group && row.scope === original.scope);
    assert.ok(later && later.annual !== null);
    assert.deepEqual(later.points.map(point => point.source), original.points.map(point => point.source));
    assert.equal(later.points[0].cell, original.points[0].cell);
    assert.equal(later.periods[1], roadmap.periods[0]);
    assert.equal(later.years, 3);
    const laterRank = 1 + Number(roadmap.annual < later.annual);
    const roadmapRank = 1 + Number(later.annual < roadmap.annual);
    return { outcome: group.outcome, level: group.level, group: group.group, row: firstRow + index, original, later,
      roadmap, laterRank, roadmapRank, result: laterRank === original.rank && roadmapRank === roadmap.rank ? 'Unchanged' :
        laterRank === roadmapRank ? 'Tie' : 'Reversed' };
  });
}

function writeTable(sheet, rows) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 15, 16, 12, 19, 18, 16, 16, 35, 17, 17, 12, 22, 15, 14, 15, 25].forEach((width, index) => {
    sheet.getCell(0, index).format.columnWidth = width;
  });
  line(sheet, 2, 'Secondary reform rankings without the 2019–20 endpoint', heading, 'Q');
  line(sheet, 3, 'Original Framework Law window   2018–19 to 2019–20. Roadmap window   2021–22 to 2022–23 in both comparisons.', text, 'Q');
  line(sheet, 4, 'Strict exclusion drops the Framework Law window. The Roadmap is the only remaining reform in the Ministry grade series.', text, 'Q');
  line(sheet, 5, 'Later endpoint uses 2018–19 to 2021–22, omits the 2019–20 and 2020–21 observations, and still spans the pandemic.', text, 'Q');
  line(sheet, 6, 'The later window ends at the Roadmap baseline. Rank 1 is the lowest annualized change within each grade, outcome and group.', text, 'Q');
  const labels = ['Outcome', 'Grade', 'Group', 'Law original pp/yr', 'Roadmap pp/yr', 'Law original rank', 'Strict rank',
    'Strict exclusion flag', 'Law 2018–19 %', 'Law 2021–22 %', 'Years', 'Law later pp/yr', 'Law later rank',
    'Roadmap later rank', 'Rank order', 'Source ID'];
  sheet.getRange('B8:Q8').values = [labels];
  sheet.getRange('B8:Q8').format = { ...header, rowHeight: 35, wrapText: true };
  rows.forEach(({ outcome, level, group, row, original, later, roadmap }) => {
    sheet.getRange('B' + row + ':Q' + row).values = [[outcome, level, group, null, null, null, null,
      'Gap · only one eligible reform', null, null, later.years, null, null, null, null, later.points[0].source]];
    const formulas = {
      E: '=' + cell(secondaryRankingSheet, 'I' + original.rankRow),
      F: '=' + cell(secondaryRankingSheet, 'I' + roadmap.rankRow),
      G: '=' + cell(secondaryRankingSheet, 'J' + original.rankRow),
      J: '=' + later.points[0].cell,
      K: '=' + later.points[1].cell,
      M: '=ROUND(K' + row + '-J' + row + ',2)/L' + row,
      N: '=1+COUNTIF(F' + row + ',"<"&M' + row + ')',
      O: '=1+COUNTIF(M' + row + ',"<"&F' + row + ')',
      P: '=IF(N' + row + '=O' + row + ',"Tie",IF(N' + row + '=G' + row + ',"Unchanged","Reversed"))',
    };
    Object.entries(formulas).forEach(([column, formula]) => { sheet.getRange(column + row).formulas = [[formula]]; });
  });
  const end = rows.at(-1).row;
  for (const col of ['E', 'F', 'J', 'K', 'M']) sheet.getRange(col + firstRow + ':' + col + end).setNumberFormat('0.00');
  sheet.getRange('H' + firstRow + ':I' + end).format.fill = '#EDF0F1';
  sheet.getRange('M' + firstRow + ':P' + end).format.fill = '#E6F1EF';
  rows.filter(row => row.result === 'Reversed').forEach(({ row }) => { sheet.getRange('P' + row).format.fill = '#FAEACB'; });
  line(sheet, end + 2, 'The Charter and Emergency Programme atlas rankings are unchanged. The 2015 Vision still lacks a matched ranking peer or a grade repetition pair.', text, 'Q');
  line(sheet, end + 3, 'National grade pairs by urban or rural area are missing. See Secondary reform coverage for all 13 reform markers.', text, 'Q');
  sheet.freezePanes.freezeRows(8);
}

function writeChart(sheet, outcome, rows) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 14;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  line(sheet, 2, outcome + ' rankings with and without the 2019–20 endpoint', heading);
  line(sheet, 3, 'Percentage-point change per school year · Lower change ranks first · Ministry grade tables');
  line(sheet, 4, 'Original Law window   2018–19 → 2019–20       Later Law window   2018–19 → 2021–22       Roadmap   2021–22 → 2022–23');
  const chart = sheet.charts.add('bar', {});
  chart.setPosition('B6', 'Q34');
  chart.barOptions.direction = 'column';
  chart.barOptions.grouping = 'clustered';
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  const axisText = { typeface: text.font.name, fontSize: 11 };
  chart.legend = { position: 'top', textStyle: axisText };
  chart.xAxis = { axisType: 'textAxis', tickLabelPosition: 'low', textStyle: axisText };
  const [min, max, majorUnit] = outcome === 'Dropout' ? [-5, 2, 1] : [-20, 5, 5];
  chart.yAxis = { min, max, majorUnit, textStyle: axisText, numberFormatCode: '0" pp/yr"', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#DFE7E7', width: 1 } };

  const start = 43;
  const entries = rows.flatMap(row => [
    { row, window: 'Original', lawCol: 'E', lawChange: row.original.annual, lawRank: row.original.rank, roadmapRank: row.roadmap.rank },
    { row, window: 'Later', lawCol: 'M', lawChange: row.later.annual, lawRank: row.laterRank, roadmapRank: row.roadmapRank },
  ]);
  const end = start + entries.length - 1;
  sheet.getRange('B' + start + ':B' + end).values = entries.map(({ row, window }) =>
    [(row.level === 'Grade 9' ? 'G9' : 'Bac 2') + ' ' + row.group.toLowerCase() + ' · ' + window]);

  for (const [index, label, color, column] of [
    [0, '2019 Framework Law', '#B64A35', 'C'],
    [1, '2022 Roadmap', '#087867', 'D'],
  ]) {
    const series = chart.series.add(label);
    series.categoryFormula = cell(sheet.name, '$B$' + start + ':$B$' + end);
    series.formula = cell(sheet.name, '$' + column + '$' + start + ':$' + column + '$' + end);
    series.fill = color;
    entries.forEach((entry, i) => {
      const sourceColumn = index === 0 ? entry.lawCol : 'F';
      sheet.getRange(column + (start + i)).formulas = [['=' + cell(covidSensitivitySheet, sourceColumn + entry.row.row)]];
      const rankLabel = series.dataLabelOverrides.add(i);
      rankLabel.text = '#' + (index === 0 ? entry.lawRank : entry.roadmapRank);
      rankLabel.textStyle.bold = true;
      rankLabel.textStyle.fontSize = 9;
      rankLabel.textStyle.color = ink;
    });
  }
  line(sheet, 35, 'Strict exclusion   Removing the original Law window leaves only the Roadmap in this source series. Relative ranks are unavailable.', header);
  line(sheet, 36, 'The later Law window omits the 2019–20 and 2020–21 observations. The three-year interval still spans the pandemic.');
  line(sheet, 37, 'Historical atlas ranks are unchanged. The Strategic Vision remains unranked in its separate grade series.');
  line(sheet, 38, 'National grade pairs by urban or rural area are missing. See Secondary reform coverage for gaps at all 13 markers.');
  return { start, entries };
}

export function writeCovidSensitivity(workbook, rankings, alternative) {
  const rows = prepareSensitivity(rankings, alternative);
  writeTable(workbook.worksheets.getItem(covidSensitivitySheet), rows);
  const charts = covidSensitivityExports.map(([name], index) => {
    const outcome = outcomes[index];
    return writeChart(workbook.worksheets.getItem(name), outcome, rows.filter(row => row.outcome === outcome));
  });
  return { rows, charts };
}

export function verifyCovidSensitivity(workbook, { rows, charts }) {
  const sheet = workbook.worksheets.getItem(covidSensitivitySheet);
  rows.forEach(({ row, later, laterRank, roadmapRank, result }) => {
    assert.equal(sheet.getRange('H' + row).values[0][0], null);
    assert.equal(sheet.getRange('I' + row).values[0][0], 'Gap · only one eligible reform');
    assert.ok(Math.abs(sheet.getRange('M' + row).values[0][0] - later.annual) < 1e-10);
    assert.deepEqual(sheet.getRange('N' + row + ':P' + row).values[0], [laterRank, roadmapRank, result]);
  });
  covidSensitivityExports.forEach(([name], index) => {
    const sheet = workbook.worksheets.getItem(name);
    const { start, entries } = charts[index];
    assert.equal(sheet.charts.items.length, 1);
    assert.equal(sheet.charts.items[0].series.items.length, 2);
    const values = sheet.getRangeByIndexes(start - 1, 2, entries.length, 2).values;
    entries.forEach((entry, i) => {
      assert.ok(Math.abs(values[i][0] - entry.lawChange) < 1e-10);
      assert.ok(Math.abs(values[i][1] - entry.row.roadmap.annual) < 1e-10);
    });
  });
}
