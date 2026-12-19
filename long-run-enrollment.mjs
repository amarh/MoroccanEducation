import assert from 'node:assert/strict';

const select = (dataset, columns, options = {}) => ({ dataset, columns: [columns].flat(), ...options });
const schools = (index) => [
  ['Public, 1980s', select('reform-public-schools-1980s', index)],
  ['Public, 1990–91 (rounded)', select('reform-public-schools-1990s', index, { through: 1991 })],
  ['Public + private, since 1991–92', select('reform-all-schools-1990s', index), select('modern-schools-annual', index)],
];

const charts = [
  {
    sheet: 'Long run - Early schools', file: 'early-school-enrollment.png',
    title: 'Selected school enrollment in the Protectorate', endYear: 1956,
    notes: ['The 1912–13 bulletin covers the schools named in its report. Grade coverage is unspecified.',
      'The 1916 primary school survey covers the French zone and reports Tangier separately.'],
    series: [
      ['1912–13 bulletin schools', select('protectorate', [0, 1])],
      ['French zone primary, 1916', select('protectorate_1916', [0, 1, 2])],
      ['Tangier primary, 1916', select('protectorate_tangier_1916', [0, 1, 2, 3])],
      ['French zone, Muslim primary', select('protectorate_french_primary', 1), select('protectorate_french_end', 0)],
      ['Spanish zone, Muslim public primary', select('protectorate_spanish_moroccan', 0)],
    ],
  },
  {
    sheet: 'Long run - Primary', file: 'primary-enrollment.png', title: 'Primary school enrollment',
    notes: ['Protectorate counts cover selected school networks. The Spanish public series changes coverage during 1940–41 to 1944–45.',
      'The early public series fills years before the published all-sector totals. Primary adds grade 6 in 1990–91.'],
    series: [
      ['French zone, Muslim schools', select('protectorate_1916', 1), select('protectorate_french_primary', 1), select('protectorate_french_end', 0)],
      ['Spanish zone, Muslim public', select('protectorate_spanish_moroccan', 0)],
      ['Spanish public, excluding Tangier', select('protectorate_spanish_primary', 0)],
      ['Spanish public, including Tangier', select('protectorate_spanish_primary', 1)],
      ['1955 southern zone, rural + ten cities', select('protectorate_rural_1955', [0, 1])],
      ['1956–57 Muslim primary census', select('independence-school-census', 0, { through: 1957 })],
      ['Early public schools', select('independence-early-public-school', 0, { through: 1962 })],
      ['Early public + private', select('independence-yearbook-school', 0), select('independence-primary-1973-80', 2)],
      ...schools(0),
    ],
  },
  {
    sheet: 'Long run - Secondary total', file: 'secondary-enrollment.png', title: 'Secondary school enrollment, both cycles',
    notes: ['Early records cover selected school networks or census populations. The early public series includes some technical and teacher training.',
      'Selected 1980s totals cover grades 6–12. From 1990–91 the total covers grades 7–12 after grade 6 moved to primary.'],
    series: [
      ['French zone, European + Muslim schools', select('protectorate_french_secondary', [0, 1]), select('protectorate_french_end', [2, 3])],
      ['Spanish public + private', select('protectorate_spanish_secondary', [0, 1])],
      ['1956–57 Muslim secondary census', select('independence-school-census', 1, { through: 1957 })],
      ['Early public schools', select('independence-early-public-school', 1, { through: 1962 })],
      ['Early public + private', select('independence-yearbook-school', 1), select('independence-secondary-1977-80', 2)],
      ['Public + private, early 1980s', select('reform-secondary-sector-1980s', 2)],
      ['Public, late 1980s', select('reform-public-schools-1980s', [1, 2], { from: 1986 })],
      ['Public, 1990–91 (rounded)', select('reform-public-schools-1990s', [1, 2], { through: 1991 })],
      ['Public + private, since 1991–92', select('reform-all-schools-1990s', [1, 2]), select('modern-schools-annual', [1, 2])],
    ],
  },
  {
    sheet: 'Long run - Lower secondary', file: 'lower-secondary-enrollment.png', title: 'Lower secondary and predecessor cycles',
    notes: ['The 1978–80 points are public first-cycle counts. The 1980s series includes grades 6–9.',
      'Grade 6 moved to primary in 1990–91. Subsequent lower-secondary figures cover grades 7–9.'],
    series: [['Public first cycle', select('independence-secondary-cycles', 0)], ...schools(1)],
  },
  {
    sheet: 'Long run - Upper secondary', file: 'upper-secondary-enrollment.png', title: 'Upper secondary and predecessor cycles',
    notes: ['The 1978–80 points are public second-cycle counts. The 1980s series covers grades 10–12.',
      'Public and private school totals by cycle are available annually from 1991–92.'],
    series: [['Public second cycle', select('independence-secondary-cycles', 1)], ...schools(2)],
  },
  {
    sheet: 'Long run - University', file: 'university-enrollment.png', title: 'University enrollment',
    notes: ['The early ministry benchmarks are intermittent. The 1979–80 census point sums the six listed universities.',
      'Annual university registers begin in 1980–81. From 2000–01 the ministry series explicitly covers public universities.'],
    series: [
      ['Ministry benchmarks', select('independence-university-benchmarks', 0, { through: 1971 })],
      ['Six listed universities', select('independence-university-1979-80', [0, 1, 2, 3, 4, 5])],
      ['Annual university registers', select('reform-university-1980s', 0), select('reform-university-1988-93', 0), select('reform-higher-1990s', 0)],
      ['Public universities, since 2000–01', select('modern-university-annual', 0)],
    ],
  },
  {
    sheet: 'Long run - Doctorate', file: 'doctoral-enrollment.png', title: 'Doctoral enrollment',
    notes: ['Early registrations cover six listed institutions. Reform-era snapshots sum the new Doctorat and Doctorat d’État.',
      'The two 2001 points come from different sources. Historical totals include medical fields and legacy tracks as reported.'],
    series: [
      ['Six listed institutions', select('independence-doctorate', 0)],
      ['Two doctoral tracks', select('reform-doctoral-tracks', [0, 1])],
      ['Historical doctoral series', select('modern-doctorate-historical', 0)],
      ['Public university Doctorat cycle', select('modern-postgraduate-cycles', 1)],
    ],
  },
];

export const longRunExports = charts.map(({ sheet, file }) => [sheet, file]);
export const longRunRange = 'A1:Q38';

const firstYear = 1912;
const lastYear = 2025;
const font = 'Helvetica Neue';
const palette = ['#00695F', '#B64934', '#345C9C', '#775296', '#635348', '#9A6200', '#216A7F', '#903C66', '#595F26', '#846439', '#372A6E'];
const symbols = ['circle', 'diamond', 'triangle', 'square', 'square', 'circle', 'diamond', 'triangle', 'square', 'triangle', 'square'];

function plotYear(period) {
  const schoolYear = /^(\d{4})–(\d{2}|\d{4})$/.exec(String(period));
  if (schoolYear) {
    const end = Number(schoolYear[1]) + 1;
    assert.ok(String(end).endsWith(schoolYear[2]), period);
    return end;
  }
  const calendarYear = /^(?:Dec )?(\d{4})$/.exec(String(period));
  assert.ok(calendarYear, period);
  return Number(calendarYear[1]);
}

function selectedPoints(name, selections, datasets) {
  const points = new Map();
  for (const { dataset, columns, from = firstYear, through = lastYear } of selections) {
    const data = datasets.get(dataset);
    assert.ok(data && columns.every(index => data.series[index]), dataset);
    for (const [index, [period, ...values]] of data.rows.entries()) {
      const year = plotYear(period);
      if (year < from || year > through || columns.some(column => values[column] === null)) continue;
      assert.ok(year >= firstYear && year <= lastYear && !points.has(year), `${name}, ${year}`);
      const factor = data.unit === 'Thousands of students' ? 1000 : 1;
      const value = columns.reduce((total, column) => total + values[column] * factor, 0);
      const defaultSource = Array.isArray(data.source) ? data.source[index] : data.source;
      const sources = [...new Set(columns.map(column => data.series[column][2] ?? defaultSource))].join(', ');
      const indicators = columns.map(column => data.series[column][0]).join(' + ');
      assert.ok(Number.isSafeInteger(value) && value > 0, dataset);
      points.set(year, { year, value, period, dataset, indicators, sources });
    }
  }
  assert.ok(points.size, name);
  return [...points.values()].sort((a, b) => a.year - b.year);
}

function formatGaps(gaps) {
  const runs = [];
  for (const year of gaps) {
    if (runs.at(-1)?.[1] === year - 1) runs.at(-1)[1] = year;
    else runs.push([year, year]);
  }
  return runs.map(([first, last]) => first === last ? String(first) : `${first}–${last}`).join(', ');
}

function write(sheet, row, column, values) {
  sheet.getRangeByIndexes(row - 1, column - 1, values.length, values[0].length).values = values;
}

function mergedText(sheet, row, message, style) {
  const range = sheet.getRange(`B${row}:P${row}`);
  range.merge();
  write(sheet, row, 2, [[message]]);
  range.format = { ...style, verticalAlignment: 'center' };
}

export function addLongRunCharts(workbook, sourceDatasets) {
  const datasets = new Map(sourceDatasets.map(dataset => [dataset.id, dataset]));
  return charts.map(({ sheet: name, title, notes, series, endYear = lastYear }) => {
    const sheet = workbook.worksheets.add(name);
    sheet.showGridLines = false;
    sheet.tabColor = '#00695F';
    sheet.getRange('A:A').format.columnWidth = 2;
    sheet.getRange('B:P').format.columnWidth = 12;
    sheet.getRange('Q:Q').format.columnWidth = 2;
    const traces = series.map(([label, ...selections]) => ({ label, points: selectedPoints(label, selections, datasets) }));
    const reported = new Set(traces.flatMap(({ points }) => points.map(point => point.year)));
    assert.ok(Math.max(...reported) <= endYear, name);
    const years = Array.from({ length: endYear - firstYear + 1 }, (_, index) => firstYear + index);
    const gaps = years.filter(year => !reported.has(year));
    mergedText(sheet, 2, `${title}, ${firstYear}–${endYear}`, { font: { name: font, size: 19, bold: true, color: '#173443' }, rowHeight: 29 });
    mergedText(sheet, 3, 'Morocco  |  Students enrolled  |  School years are plotted at their ending year.', { font: { name: font, size: 11, color: '#425766' }, rowHeight: 21 });
    mergedText(sheet, 4, notes[0], { font: { name: font, size: 10, color: '#425766' }, rowHeight: 17 });
    mergedText(sheet, 5, notes[1], { font: { name: font, size: 10, color: '#425766' }, rowHeight: 17 });
    mergedText(sheet, 36, `Years with no plotted count  ${formatGaps(gaps)}`, { fill: '#E9EEEF', font: { name: font, size: 10, bold: true, color: '#334951' }, rowHeight: 21 });
    mergedText(sheet, 37, 'Grey baseline marks indicate missing years only. Colored marks show enrollment for the named group.', { font: { name: font, size: 10, color: '#425766' }, rowHeight: 19 });

    const chart = sheet.charts.add('scatter', {});
    chart.setPosition('B7', 'Q35');
    chart.displayBlanksAs = 'gap';
    chart.hasLegend = true;
    chart.legend = { position: 'top', textStyle: { typeface: font, fontSize: 10 } };
    const axisText = { typeface: font, fontSize: 10 };
    chart.xAxis = { min: 1910, max: endYear === lastYear ? 2030 : 1960, majorUnit: endYear === lastYear ? 10 : 5,
      numberFormatCode: '0', numberFormatSourceLinked: false,
      majorGridlines: { fill: '#EFF2F3', width: 1 }, minorGridlines: null, textStyle: axisText };
    chart.yAxis = { min: 0, numberFormatCode: '#,##0', numberFormatSourceLinked: false,
      majorGridlines: { fill: '#DFE7E7', width: 1 }, textStyle: axisText };

    const gapTrace = { label: 'No plotted count', points: gaps.map(year => ({ year, value: 0 })) };
    [...traces, gapTrace].forEach(({ label, points }, index) => {
      const column = 18 + index * 2;
      write(sheet, 2, column, [['Year', label]]);
      write(sheet, 3, column, points.map(({ year, value }) => [year, value]));
      const source = offset => {
        const range = sheet.getRangeByIndexes(2, column + offset - 1, points.length, 1);
        const address = range.address.split('!').at(-1).replace(/([A-Z]+)(\d+)/g, (_, col, row) => `$${col}$${row}`);
        return `'${name}'!${address}`;
      };
      const item = chart.series.add(label);
      item.xValuesSource = source(0);
      item.formula = source(1);
      const isGap = index === traces.length;
      const color = isGap ? '#9AA6AB' : palette[index];
      item.fill = color;
      chart.applySeriesStyle(index, { marker: { symbol: isGap ? 'circle' : symbols[index], size: isGap ? 3 : 5, fill: color } });
    });

    const pointRows = traces.flatMap(({ label, points }) => points.map(point => [point.year, point.period, point.value, label, point.dataset, point.indicators, point.sources]));
    pointRows.sort((a, b) => a[0] - b[0]);
    const headings = ['Plot year', 'Source period', 'Students', 'Chart series', 'Dataset ID', 'Reported indicator(s)', 'Source ID(s)'];
    mergedText(sheet, 40, 'Chart observations and source IDs are listed to the right, starting at AR40.',
      { font: { name: font, size: 11, color: '#425766' }, rowHeight: 22 });
    for (const [index, width] of [14, 16, 13, 38, 39, 51, 29].entries()) {
      sheet.getCell(0, 43 + index).format.columnWidth = width;
    }
    write(sheet, 40, 44, [headings, ...pointRows]);
    sheet.getRange('AR40:AX40').format = { fill: '#E6F1EF', font: { name: font, bold: true, color: '#173443' }, rowHeight: 22 };
    sheet.getRange(`AT41:AT${40 + pointRows.length}`).setNumberFormat('#,##0');
    return { name, pointRows, chartSeries: traces.length + 1 };
  });
}
