import assert from 'node:assert/strict';
import { reforms } from './long-run-enrollment.mjs';
import { annualizedChangeColumn, firstComparisonRow, rankingLevels, reformComparisonSheet } from './reform-comparisons.mjs';

export const reformChartExport = ['Reform change chart', 'enrollment-changes-by-reform.png'];
export const reformChartRange = 'A1:Q60';

const ink = '#173443';
const font = 'Helvetica Neue';
const unrankedMarkers = [
  ['Qualified', 'diamond', '#829197'],
  ['Coverage break', 'x', '#9B432C'],
  ['Data gap', 'square', '#546871'],
];

function chartReference(sheet, column, length) {
  const address = sheet.getRangeByIndexes(2, column, length, 1).address.split('!').at(-1);
  return `'${sheet.name}'!${address.replace(/([A-Z]+)(\d+)/g, (_, col, row) => `$${col}$${row}`)}`;
}

function addSeries(sheet, chart, label, points, marker) {
  const index = chart.series.items.length;
  const col = 18 + index * 2;
  sheet.getRangeByIndexes(1, col, 1, 2).values = [['Reform position', label]];
  sheet.getRangeByIndexes(2, col, points.length, 2).values =
    points.map(({ x, value }) => [x, value]);
  points.forEach(({ annualized, row }, i) => {
    if (annualized != null) {
      sheet.getCell(2 + i, col + 1).formulas = [[`='${reformComparisonSheet}'!${annualizedChangeColumn}${row}`]];
    }
  });
  const item = chart.series.add(label);
  item.xValuesSource = chartReference(sheet, col, points.length);
  item.formula = chartReference(sheet, col + 1, points.length);
  item.fill = marker.fill;
  chart.applySeriesStyle(index, { marker });
  return item;
}

function cellLine(sheet, row, left, right, message, style) {
  const range = sheet.getRange(`${left}${row}:${right}${row}`);
  range.merge();
  range.format = { verticalAlignment: 'center', ...style };
  sheet.getRange(`${left}${row}`).values = [[message]];
}

export function writeReformChangeChart(sheet, comparisons) {
  const text = { font: { name: font, size: 10, color: '#425766' }, rowHeight: 19 };
  const header = { fill: '#E6F1EF', font: { name: font, size: 11, bold: true, color: ink }, rowHeight: 23 };
  const line = (row, message, style = text) => cellLine(sheet, row, 'B', 'P', message, style);
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 12;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  line(2, 'Annualized enrollment rankings around 13 reforms in Morocco',
    { font: { name: font, size: 19, bold: true, color: ink }, rowHeight: 29 });
  line(3, 'Percent change per year. Numbered circles rank the Comparable rows within each education level.');
  line(4, '● Ranked     ◆ Qualified and excluded     × Coverage break     ■ Data gap');
  line(5, 'The band below −5% lists unranked rows. The symbols in that band flag status only.');

  const legend = [['B', 'D'], ['E', 'H'], ['I', 'L'], ['M', 'P']];
  const rankedLevels = rankingLevels.filter(([level]) =>
    comparisons.some(({ rows }) => rows.some(row => row.rankLevel === level && row.filteredRank)));
  rankedLevels.forEach(([label, color], index) => {
    const [left, right] = legend[index % 4];
    cellLine(sheet, 6 + Math.floor(index / 4), left, right, `●  ${label}`,
      { ...text, font: { ...text.font, bold: true, color } });
  });

  const chart = sheet.charts.add('scatter', {});
  chart.setPosition('B9', 'Q35');
  chart.hasLegend = false;
  chart.displayBlanksAs = 'gap';
  const axisText = { typeface: font, fontSize: 10 };
  chart.xAxis = { min: 0.5, max: 13.5, majorUnit: 1, tickLabelPosition: 'none',
    majorGridlines: { fill: '#EFF2F3', width: 1 }, minorGridlines: null, textStyle: axisText };
  chart.yAxis = { min: -0.125, max: 0.225, majorUnit: 0.025, numberFormatCode: '[<-0.051]"";[<0]"-"0.0%;0.0%', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#E5EAEA', width: 1 }, minorGridlines: null, textStyle: axisText };

  const points = [];
  let tableRow = firstComparisonRow;
  comparisons.forEach(({ label, rows }, group) => {
    const rankedCount = rows.filter(({ filteredRank }) => filteredRank).length;
    let rankedIndex = 0;
    let unrankedIndex = 0;
    rows.forEach(({ flag, annualized, rankLevel, previousRank, filteredRank }) => {
      const ranked = Boolean(filteredRank);
      const index = ranked ? rankedIndex++ : unrankedIndex++;
      const count = ranked ? rankedCount : rows.length - rankedCount;
      const x = group + 1 + (index - (count - 1) / 2) * 0.15;
      assert.ok(!ranked || (annualized >= -0.05 && annualized <= 0.225), rankLevel);
      points.push({ x, value: ranked ? null : -0.075, annualized: ranked ? annualized : null,
        flag, rankLevel, previousRank, filteredRank, label, row: tableRow++ });
    });
  });

  rankedLevels.forEach(([label, color]) => {
    const selected = points.filter(point => point.filteredRank && point.rankLevel === label);
    const series = addSeries(sheet, chart, label, selected, { symbol: 'circle', size: 6, fill: color });
    selected.forEach(({ filteredRank }, index) => {
      const item = series.dataLabelOverrides.add(index);
      item.text = `#${filteredRank}`;
      item.textStyle.fontSize = 9;
      item.textStyle.bold = true;
      item.textStyle.color = color;
    });
  });
  unrankedMarkers.forEach(([flag, symbol, color]) => {
    const selected = points.filter(point => point.flag === flag);
    addSeries(sheet, chart, flag, selected, { symbol, size: 6, fill: color });
  });
  const dates = addSeries(sheet, chart, 'Reform dates',
    comparisons.map((_, index) => ({ x: index + 1, value: -0.116 })),
    { symbol: 'circle', size: 2, fill: '#FFFFFF' });
  reforms.forEach(({ label }, index) => {
    const item = dates.dataLabelOverrides.add(index);
    item.text = label;
    item.textStyle.bold = true;
    item.textStyle.fontSize = 10;
    item.textStyle.color = ink;
  });

  line(36, 'Reforms in chart order', header);
  reforms.forEach(({ label, name }, index) => {
    const ranges = [['B', 'F'], ['G', 'K'], ['L', 'P']];
    const [left, right] = ranges[Math.floor(index / 5)];
    const row = index % 5;
    cellLine(sheet, 37 + row, left, right, `${label}  ${name}`,
      { ...text, fill: row % 2 === 0 ? '#F2F6F5' : '#FFFFFF' });
  });

  line(43, 'Changes left uncalculated', header);
  const blocking = [
    ['1957', 'Coverage break', 'The Northern zone moved into the ministry counts for primary and secondary.'],
    ['1990–91', 'Coverage break', 'Grade 6 moved to primary. The qualified grades 1–9 rate stays in the workbook table.'],
    ['1997', 'Data gap', 'No nearby prereform doctoral-only count.'],
    ['2003', 'Data gap / coverage break', 'Licence and Master counts are missing around the launch. Doctoral counts have a gap and unmatched coverage.'],
  ];
  const blocked = points.filter(({ flag }) => flag === 'Coverage break' || flag === 'Data gap');
  assert.deepEqual([...new Set(blocked.map(({ label }) => label))], blocking.map(([label]) => label));
  blocking.forEach(([label, flag, reason], index) => {
    line(44 + index, `${label}  |  ${flag}  |  ${reason}`,
      { ...text, fill: index % 2 === 0 ? '#F2F6F5' : '#FFFFFF' });
  });
  line(49, 'Previous rank → filtered rank within each level', header);
  rankedLevels.forEach(([level], index) => {
    const ranks = points.filter(point => point.filteredRank && point.rankLevel === level)
      .sort((a, b) => a.filteredRank - b.filteredRank);
    const summary = ranks.map(({ label, annualized, previousRank, filteredRank }) => {
      const rate = `${annualized > 0 ? '+' : ''}${(annualized * 100).toFixed(1)}%/yr`;
      return `${label} ${rate} (#${previousRank} → #${filteredRank})`;
    }).join('     ');
    line(50 + index, `${level}  |  ${summary}`, { ...text, fill: index % 2 === 0 ? '#F2F6F5' : '#FFFFFF' });
  });
  line(56, 'Basic education, Licence, Master and doctorate have no row eligible for this ranking.');
  line(57, 'Previous ranks include Qualified rows. See Reform comparisons for counts, dates, source IDs and flags.');
  return { seriesCount: chart.series.items.length, pointCount: points.length, rankedCount: points.filter(p => p.filteredRank).length, unmeasuredCount: blocked.length };
}
