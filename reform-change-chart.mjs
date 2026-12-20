import assert from 'node:assert/strict';
import { reforms } from './long-run-enrollment.mjs';
import { annualizedChangeColumn, firstComparisonRow, reformComparisonSheet } from './reform-comparisons.mjs';

export const reformChartExport = ['Reform change chart', 'enrollment-changes-by-reform.png'];
export const reformChartRange = 'A1:Q52';

const ink = '#173443';
const font = 'Helvetica Neue';
const categories = [
  ['Primary', '#00695F', /primary/i],
  ['Basic (grades 1–9)', '#596D19', /basic education/i],
  ['Secondary (combined)', '#7C695A', /secondary \(combined\)/i],
  ['Lower secondary / upper basic', '#265B9D', /lower secondary|upper basic/i],
  ['Upper secondary', '#AE481B', /upper secondary/i],
  ['University', '#71438C', /university/i],
  ['Master', '#147F9C', /master/i],
  ['Doctorate', '#A82D64', /doctor/i],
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
  line(2, 'Annualized enrollment changes around 13 reforms in Morocco',
    { font: { name: font, size: 19, bold: true, color: ink }, rowHeight: 29 });
  line(3, 'Compound annual change from the selected baseline · (After ÷ before)^(1 ÷ years) − 1');
  line(4, '● Comparable     ◆ Qualified by coverage, timing or sources     × Coverage break     ■ Data gap');
  line(5, 'The markers in the band below −5% flag comparisons with unavailable changes. Points are spaced slightly within each reform.');

  const legend = [['B', 'D'], ['E', 'H'], ['I', 'L'], ['M', 'P']];
  categories.forEach(([label, color], index) => {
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
  const unmeasured = [];
  let tableRow = firstComparisonRow;
  comparisons.forEach(({ label, rows }, group) => {
    rows.filter(row => row.annualized === null).forEach(({ level, flag }) => unmeasured.push({ label, level, flag }));
    let measuredIndex = 0;
    let unmeasuredIndex = 0;
    const measuredCount = rows.filter(({ annualized }) => annualized !== null).length;
    const unmeasuredCount = rows.length - measuredCount;
    rows.forEach(({ level, flag, annualized }) => {
      const isMeasured = annualized !== null;
      const index = isMeasured ? measuredIndex++ : unmeasuredIndex++;
      const count = isMeasured ? measuredCount : unmeasuredCount;
      const x = group + 1 + (index - (count - 1) / 2) * 0.12;
      const key = isMeasured ? categories.find(([, , pattern]) => pattern.test(level))?.[0] : flag;
      assert.ok(key, level);
      assert.ok(!isMeasured || (annualized >= -0.05 && annualized <= 0.225), level);
      points.push({ x, value: isMeasured ? null : -0.075, annualized, key, flag, row: tableRow++ });
    });
  });

  categories.forEach(([label, color]) => {
    const selected = points.filter(({ key }) => key === label);
    for (const [flag, symbol] of [['Comparable', 'circle'], ['Qualified', 'diamond']]) {
      const group = selected.filter(point => point.flag === flag);
      if (group.length) addSeries(sheet, chart, `${label} (${flag.toLowerCase()})`, group, { symbol, size: 6, fill: color });
    }
  });
  addSeries(sheet, chart, 'Coverage break', points.filter(p => p.key === 'Coverage break'),
    { symbol: 'x', size: 7, fill: '#9B432C' });
  addSeries(sheet, chart, 'Data gap', points.filter(p => p.key === 'Data gap'),
    { symbol: 'square', size: 6, fill: '#7A878C' });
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
    ['1990–91', 'Coverage break', 'Grade 6 moved to primary. The grades 1–9 total is shown separately as qualified.'],
    ['1997', 'Data gap', 'No nearby prereform doctoral-only count.'],
    ['2003', 'Data gap / coverage break', 'Licence and Master counts are missing around the launch. Doctoral counts have a gap and unmatched coverage.'],
  ];
  assert.deepEqual([...new Set(unmeasured.map(({ label }) => label))], blocking.map(([label]) => label));
  blocking.forEach(([label, flag, reason], index) => {
    line(44 + index, `${label}  |  ${flag}  |  ${reason}`,
      { ...text, fill: index % 2 === 0 ? '#F2F6F5' : '#FFFFFF' });
  });
  line(49, 'The two 2008 doctorate points annualize one- and two-year follow-ups. The plotted rates are descriptive.');
  line(50, 'See Reform comparisons for counts, source IDs and the exact periods used.');
  return { seriesCount: chart.series.items.length, pointCount: points.length, unmeasuredCount: unmeasured.length };
}
