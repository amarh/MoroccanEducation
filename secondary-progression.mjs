import assert from 'node:assert/strict';
import { plotYear } from './long-run-enrollment.mjs';

const specs = new Map([
  ['secondary-transition', ['lower-to-upper-secondary.png', 2010, [1, 0, 4, 3, 8],
    'Rates by sex and urban or rural setting · HCP table 3.32']],
  ['upper-secondary-net', ['upper-secondary-access.png', 2010, [1, 0, 4, 3, 8],
    'Net enrollment by sex and urban or rural setting · HCP table 3.39']],
  ['secondary-completion', ['secondary-completion.png', 2010, [1, 0, 4, 3],
    'Cumulative national completion indicators by sex · HCP table 3.7']],
  ['secondary-modeled-path', ['modeled-pathway-to-baccalaureate.png', 2000, [0, 1, 2],
    'Modeled outcomes per 100 entrants to public primary · CSEFRS table 18']],
  ['baccalaureate-hcp-rates', ['baccalaureate-pass-rates-by-sex.png', 2010, [1, 0, 2],
    'Pass rates among exam candidates, all branches · HCP table 3.43']],
  ['baccalaureate-final-recent', ['baccalaureate-by-candidate-status.png', 2024, [0, 1],
    'Both ordinary and resit sessions, nationally · Education ministry communiqué']],
  ['secondary-dropout-national', ['dropout-by-cycle-and-sex.png', 2010, [1, 0, 4, 3],
    'National lower- and upper-secondary rates · HCP table 3.10', 20]],
  ['secondary-repetition-national', ['repetition-by-cycle-and-sex.png', 2010, [1, 0, 4, 3],
    'National lower- and upper-secondary rates · HCP table 3.9', 35]],
  ['secondary-dropout-grade', ['dropout-by-grade.png', 2017, [2, 5, 8, 11, 14, 17],
    'National rates by grade · Education ministry flow tables', 20]],
  ['secondary-repetition-grade', ['repetition-by-grade.png', 2017, [2, 5, 8, 11, 14, 17],
    'National rates by grade · Education ministry flow tables', 40]],
  ['dropout-milieu-2018', ['dropout-by-sex-and-setting-2018.png', null, [0, 1, 2, 3, 4, 5],
    'Public schools · CSEFRS territorial dropout atlas', 30]],
  ['repetition-milieu-2012', ['repetition-by-setting-2012.png', null, [0, 1],
    'Public schools · UNICEF and INE national out-of-school report, table 2.13', 40]],
]);
const colors = ['#255A91', '#0E7082', '#B0472E', '#9E365C', '#42555B', '#765298'];
const symbols = ['circle', 'diamond', 'triangle', 'square', 'circle', 'diamond'];
const font = 'Helvetica Neue';
const ink = '#173443';
export const progressionChartRange = 'A1:Q39';

export const progressionExports = [
  ['Secondary transition', 'secondary-transition'],
  ['Upper secondary access', 'upper-secondary-net'],
  ['Secondary completion', 'secondary-completion'],
  ['Modeled pathway to bac', 'secondary-modeled-path'],
  ['Bac pass rates by sex', 'baccalaureate-hcp-rates'],
  ['Bac by candidate status', 'baccalaureate-final-recent'],
  ['Secondary dropout by cycle', 'secondary-dropout-national'],
  ['Secondary repeat by cycle', 'secondary-repetition-national'],
  ['Dropout by secondary grade', 'secondary-dropout-grade'],
  ['Repetition by secondary grade', 'secondary-repetition-grade'],
  ['2018 dropout by setting', 'dropout-milieu-2018'],
  ['2012 repetition by setting', 'repetition-milieu-2012'],
].map(([tab, id]) => [tab, specs.get(id)[0]]);

function setRow(sheet, row, message, options) {
  const range = sheet.getRange(`B${row}:P${row}`);
  range.merge();
  sheet.getRange(`B${row}`).values = [[message]];
  range.format = { ...options, verticalAlignment: 'center' };
}

function formatYears(years) {
  const ranges = [];
  for (const year of years) {
    if (ranges.at(-1)?.[1] === year - 1) ranges.at(-1)[1] = year;
    else ranges.push([year, year]);
  }
  return ranges.map(([first, last]) => first === last ? String(first) : `${first}–${last}`).join(', ');
}

export function addProgressionChart(sheet, dataset) {
  const [filename, firstYear, indices, subtitle, yMax = 100] = specs.get(dataset.id);
  assert.ok(progressionExports.some(([tab, file]) => tab === sheet.name && file === filename));
  const byYear = firstYear !== null;
  const lastYear = 2025;
  const years = byYear ? Array.from({ length: lastYear - firstYear + 1 }, (_, index) => firstYear + index) : [];
  const observations = new Map(dataset.rows.map(([period, ...values]) => [byYear ? plotYear(period) : period, [period, ...values]]));
  assert.equal(observations.size, dataset.rows.length);
  if (byYear) assert.ok([...observations.keys()].every(year => years.includes(year)));
  const gaps = years.filter(year => !observations.has(year));
  const revised = dataset.revised ?? [];
  assert.ok(revised.every(year => observations.has(year)));
  const text = { font: { name: font, color: '#425766', size: 10 }, rowHeight: 18 };
  const header = { fill: '#E6F1EF', font: { name: font, color: ink, bold: true, size: 10 }, rowHeight: 28, wrapText: true };
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 12;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  setRow(sheet, 2, dataset.title, { font: { name: font, color: ink, size: 19, bold: true }, rowHeight: 29 });
  setRow(sheet, 3, subtitle, { ...text, rowHeight: 20 });
  setRow(sheet, 4, dataset.note, text);
  setRow(sheet, 5, byYear ? 'School years are shown by ending year. Points show reported values.' :
    'Rates are from one historical benchmark. Blank cells in the table indicate gaps.', text);
  const gapNote = byYear ? (gaps.length ? `Years with no reported value in this series   ${formatYears(gaps)}` :
    'Both years in this ministry comparison have reported values.') :
    (dataset.rows.some(row => row.includes(null)) ? 'Missing bars indicate unavailable groups. The blank bac-year-2 category marks a coverage gap.' :
      'The benchmark has both urban and rural totals for each grade. Rates by sex are unavailable in this table.');
  setRow(sheet, 36, gapNote, { ...text, fill: '#E9EEEF' });
  if (revised.length) setRow(sheet, 37, `The source flags these years as revised   ${formatYears(revised)}`, text);
  const sources = new Set([dataset.source, ...dataset.series.flatMap(series => series.slice(2))]);
  const sourceNote = sources.size === 1 ? 'the publication and table' : 'the publications and tables';
  setRow(sheet, 38, `Source   ${[...sources].join(', ')} · See the Sources worksheet for ${sourceNote}.`, text);

  const dataStart = 42;
  const table = byYear ? years.map(year => {
    const observed = observations.get(year);
    if (!observed) return [year, null, ...dataset.series.map(() => null), 'Gap'];
    const status = observed.includes(null) ? 'Partial gap' : (revised.includes(year) ? 'Revised' : 'Reported');
    return [year, ...observed, status];
  }) : dataset.rows.map(row => [...row, row.slice(1).every(value => value === null) ? 'Gap' : (row.includes(null) ? 'Partial gap' : 'Reported')]);
  const labels = [...(byYear ? ['Year ending', 'Source period'] : ['Stage']), ...dataset.series.map(([label]) => label), 'Status'];
  if (!byYear) sheet.getRange('B:B').format.columnWidth = 21;
  const headerRange = sheet.getRangeByIndexes(dataStart - 2, 1, 1, labels.length);
  headerRange.values = [labels];
  headerRange.format = header;
  sheet.getRangeByIndexes(dataStart - 1, 1, table.length, labels.length).values = table;
  sheet.getRangeByIndexes(dataStart - 1, byYear ? 3 : 2, table.length, dataset.series.length).setNumberFormat('0.0"%"');

  const chart = sheet.charts.add(byYear ? 'scatter' : 'bar', {});
  chart.setPosition('B7', 'Q35');
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  chart.legend = { position: 'top', textStyle: { typeface: font, fontSize: 10 } };
  const axisText = { typeface: font, fontSize: 10 };
  chart.xAxis = byYear ? { min: firstYear - 1, max: 2026, majorUnit: firstYear >= 2017 ? 1 : (firstYear === 2000 ? 3 : 2),
    numberFormatCode: '0', numberFormatSourceLinked: false, majorGridlines: { fill: '#EDF2F3', width: 1 }, textStyle: axisText } :
    { axisType: 'textAxis', majorGridlines: null, textStyle: axisText };
  chart.yAxis = { min: 0, max: yMax, majorUnit: yMax === 100 ? 10 : 5, numberFormatCode: '0"%"', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#DFE7E7', width: 1 }, textStyle: axisText };
  if (!byYear) {
    chart.barOptions.direction = 'column';
    chart.barOptions.grouping = 'clustered';
    indices.forEach((col, index) => {
      const item = chart.series.add(dataset.series[col][0]);
      const valueColumn = String.fromCharCode(67 + col);
      const end = dataStart + table.length - 1;
      item.categoryFormula = `'${sheet.name}'!$B$${dataStart}:$B$${end}`;
      item.formula = `'${sheet.name}'!$${valueColumn}$${dataStart}:$${valueColumn}$${end}`;
      item.fill = colors[index];
    });
    return { table, dataStart, seriesCount: indices.length };
  }
  const add = (label, entries, index, color, symbol, size) => {
    const column = 17 + index * 2;
    sheet.getRangeByIndexes(1, column, 1, 2).values = [['Year', label]];
    const points = sheet.getRangeByIndexes(2, column, entries.length, 2);
    points.formulas = entries;
    const reference = offset => sheet.getRangeByIndexes(2, column + offset, entries.length, 1).address.split('!').at(-1);
    const item = chart.series.add(label);
    item.xValuesSource = `'${sheet.name}'!${reference(0)}`;
    item.formula = `'${sheet.name}'!${reference(1)}`;
    item.fill = color;
    chart.applySeriesStyle(index, { marker: { symbol, size, fill: color } });
  };
  indices.forEach((col, index) => {
    const entries = table.flatMap(([year, , ...values], row) => values[col] === null ? [] :
      [[`=B${dataStart + row}`, `=${String.fromCharCode(68 + col)}${dataStart + row}`]]);
    add(dataset.series[col][0], entries, index, colors[index], symbols[index], 7);
  });
  // These zero-height markers indicate unavailable years. The observation table leaves those cells blank.
  if (gaps.length) add('Missing year (baseline marker)', gaps.map(year => [`=${year}`, '=0']), indices.length, '#9AA6AB', 'circle', 4);
  return { table, dataStart, seriesCount: indices.length + Number(gaps.length > 0) };
}

export const hasProgressionChart = id => specs.has(id);
