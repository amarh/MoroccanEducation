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
export const comparisonExport = ['Enrollment comparison', 'enrollment-all-levels.png'];
export const comparisonRange = 'A1:Q56';

const firstYear = 1912;
const lastYear = 2025;
const font = 'Helvetica Neue';
export const reforms = [
  { year: 1957, label: '1957', name: 'Royal Commission on education' },
  { year: 1963, label: '1963', name: 'Compulsory schooling introduced' },
  { year: 1985, label: '1985', name: 'Nine-year basic education reform' },
  { year: 1991, label: '1990–91', name: 'Grade 6 moves to primary' },
  { year: 1997, label: '1997', name: 'Doctoral training restructured' },
  { year: 1999, label: '1999', name: 'National Charter for Education and Training', lowerMarker: true },
  { year: 2000, label: '2000', name: 'Higher education Law 01-00' },
  { year: 2003, label: '2003', name: 'Licence–Master–Doctorat reform', lowerMarker: true },
  { year: 2008, label: '2008', name: 'Doctoral study centres (CEDoc)' },
  { year: 2009, label: '2009', name: 'Education Emergency Programme begins', lowerMarker: true },
  { year: 2015, label: '2015', name: 'Strategic Vision 2015–2030' },
  { year: 2019, label: '2019', name: 'Framework Law 51-17', lowerMarker: true },
  { year: 2022, label: '2022', name: 'Education Roadmap 2022–2026' },
];
const palette = ['#00695F', '#B64934', '#345C9C', '#775296', '#635348', '#9A6200', '#216A7F', '#903C66', '#595F26', '#846439', '#372A6E'];
const symbols = ['circle', 'diamond', 'triangle', 'square', 'square', 'circle', 'diamond', 'triangle', 'square', 'triangle', 'square'];

export function plotYear(period) {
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

function addScatterSeries(sheet, chart, index, { label, points }, color, symbol, size) {
  const column = 18 + index * 2;
  write(sheet, 2, column, [['Year', label]]);
  write(sheet, 3, column, points.map(({ year, value }) => [year, value]));
  const source = offset => {
    const range = sheet.getRangeByIndexes(2, column + offset - 1, points.length, 1);
    const address = range.address.split('!').at(-1).replace(/([A-Z]+)(\d+)/g, (_, col, row) => `$${col}$${row}`);
    return `'${sheet.name}'!${address}`;
  };
  const item = chart.series.add(label);
  item.xValuesSource = source(0);
  item.formula = source(1);
  item.fill = color;
  chart.applySeriesStyle(index, { marker: { symbol, size, fill: color } });
  return item;
}

function writePointSources(sheet, traces, noteRow) {
  const pointRows = traces.flatMap(({ label, points }) => points.map(point => [
    point.year, point.period, point.value, label, point.dataset, point.indicators, point.sources,
  ]));
  pointRows.sort((a, b) => a[0] - b[0]);
  const headings = ['Plot year', 'Source period', 'Students', 'Chart series', 'Dataset ID', 'Reported indicator(s)', 'Source ID(s)'];
  mergedText(sheet, noteRow, 'Chart observations and source IDs are listed to the right, starting at AR40.',
    { font: { name: font, size: 11, color: '#425766' }, rowHeight: 22 });
  for (const [index, width] of [14, 16, 13, 38, 39, 51, 29].entries()) {
    sheet.getCell(0, 43 + index).format.columnWidth = width;
  }
  write(sheet, 40, 44, [headings, ...pointRows]);
  sheet.getRange('AR40:AX40').format = { fill: '#E6F1EF', font: { name: font, bold: true, color: '#173443' }, rowHeight: 22 };
  sheet.getRange(`AT41:AT${40 + pointRows.length}`).setNumberFormat('#,##0');
  return pointRows;
}

function createChartSheet(workbook, name) {
  const sheet = workbook.worksheets.add(name);
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 12;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  return sheet;
}

function addReformMarkers(sheet, chart, seriesIndex, text) {
  const color = '#394E58';
  const series = addScatterSeries(sheet, chart, seriesIndex, {
    label: 'Reform dates',
    // The vertical offsets keep nearby date labels readable.
    points: reforms.map(({ year, lowerMarker }) => ({ year, value: lowerMarker ? 5300000 : 8400000 })),
  }, color, 'diamond', 4);
  mergedText(sheet, 36, 'Reforms marked on the chart',
    { fill: '#E6F1EF', font: { name: font, size: 11, bold: true, color: '#173443' }, rowHeight: 23 });
  reforms.forEach(({ label, name }, index) => {
    const markerLabel = series.dataLabelOverrides.add(index);
    markerLabel.text = label;
    markerLabel.textStyle.fontSize = 10;
    markerLabel.textStyle.bold = true;
    markerLabel.textStyle.color = color;
    const firstColumn = 1 + Math.floor(index / 5) * 5;
    const keyRow = index % 5;
    const row = 37 + keyRow;
    const keyCell = sheet.getRangeByIndexes(row - 1, firstColumn, 1, 5);
    keyCell.merge();
    write(sheet, row, firstColumn + 1, [[`${label}  ${name}`]]);
    keyCell.format = { ...text, fill: keyRow % 2 === 0 ? '#F1F5F5' : '#FFFFFF', verticalAlignment: 'center' };
  });
  return reforms.map(({ label }) => label);
}

function addComparisonChart(workbook, datasets) {
  const name = comparisonExport[0];
  const sheet = createChartSheet(workbook, name);
  const seriesFor = level => charts.find(({ sheet }) => sheet === `Long run - ${level}`).series;
  const primary = seriesFor('Primary');
  const definitions = [
    ['Early schools (level unspecified)', '#64747C', 'square', seriesFor('Early schools').slice(0, 1)],
    ['Primary (selected networks)', '#548F82', 'triangle', primary.slice(0, 6)],
    ['Primary', '#006050', 'circle', primary.slice(6)],
    ['Secondary (combined through 1978)', '#7C695A', 'diamond', seriesFor('Secondary total').slice(0, 5)
      .map(([label, ...inputs]) => [label, ...inputs.map(input => ({ ...input, through: Math.min(input.through ?? 1978, 1978) }))])],
    ['Lower secondary', '#265B9D', 'circle', seriesFor('Lower secondary')],
    ['Upper secondary', '#AE481B', 'square', seriesFor('Upper secondary')],
    ['University total', '#71438C', 'diamond', seriesFor('University')],
    ['Licence diploma', '#596D19', 'triangle', [['Licence diploma', select('modern-licence', 0)]]],
    ['Master', '#147F9C', 'diamond', [['Master cycle', select('modern-postgraduate-cycles', 0)]]],
    ['Doctorate', '#A82D64', 'circle', seriesFor('Doctorate')],
  ];
  const traces = definitions.map(([label, color, symbol, inputs]) => ({
    label, color, symbol,
    points: inputs.flatMap(([scope, ...selections]) => selectedPoints(scope, selections, datasets))
      .sort((a, b) => a.year - b.year),
  }));
  const text = { font: { name: font, size: 10, color: '#425766' }, rowHeight: 18 };
  mergedText(sheet, 2, 'Morocco enrollment by education level, 1912–2025',
    { font: { name: font, size: 19, bold: true, color: '#173443' }, rowHeight: 29 });
  mergedText(sheet, 3, 'Students enrolled · Logarithmic scale (each step is 10×) · School years appear at their ending year.', text);
  mergedText(sheet, 4, 'The early points cover selected schools. The primary chart series from 1958 combines public and later all-sector records.', text);
  mergedText(sheet, 5, 'University totals overlap with degree counts. School cycle boundaries changed in 1990–91, when grade 6 moved to primary.', text);
  mergedText(sheet, 6, 'Slate diamonds mark reform dates. Their height is for label spacing.', text);

  const chart = sheet.charts.add('scatter', {});
  chart.setPosition('B7', 'Q35');
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  chart.legend = { position: 'top', textStyle: { typeface: font, fontSize: 10 } };
  const axisText = { typeface: font, fontSize: 10 };
  chart.xAxis = { min: 1910, max: 2030, majorUnit: 10, numberFormatCode: '0', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#EFF2F3', width: 1 }, minorGridlines: null, textStyle: axisText };
  chart.yAxis = { logBase: 10, min: 1000, max: 10000000, numberFormatCode: '#,##0', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#DFE7E7', width: 1 }, textStyle: axisText };
  traces.forEach((trace, index) => {
    assert.ok(trace.points.every(({ value }) => value >= 1000 && value <= 10000000), trace.label);
    addScatterSeries(sheet, chart, index, trace, trace.color, trace.symbol, index === 1 ? 4 : 5);
  });
  const reformLabels = addReformMarkers(sheet, chart, traces.length, text);

  mergedText(sheet, 43, 'Data gaps by level • years with no plotted count',
    { fill: '#E6F1EF', font: { name: font, size: 11, bold: true, color: '#173443' }, rowHeight: 23 });
  const coverage = [
    ['Primary (any plotted scope)', [1, 2]], ['Secondary (combined through 1978)', [3], 1978],
    ['Lower secondary', [4]], ['Upper secondary', [5]], ['University total', [6]],
    ['Licence diploma', [7]], ['Master', [8]], ['Doctorate', [9]],
  ];
  const gapRows = coverage.map(([label, indices, endYear = lastYear]) => {
    const reported = new Set(indices.flatMap(index => traces[index].points.map(({ year }) => year)));
    const years = Array.from({ length: endYear - firstYear + 1 }, (_, index) => firstYear + index);
    return `${label}  |  ${formatGaps(years.filter(year => !reported.has(year)))}`;
  });
  const gapStartRow = 44;
  gapRows.forEach((message, index) => mergedText(sheet, gapStartRow + index, message,
    { ...text, fill: index % 2 === 0 ? '#F1F5F5' : '#FFFFFF' }));
  mergedText(sheet, 53, 'Combined secondary is shown through 1978. The later plots distinguish lower and upper secondary.', text);
  mergedText(sheet, 54, 'The 1912–13 bulletin points cover schools of unspecified level and sit outside the level coverage rows.', text);
  const pointRows = writePointSources(sheet, traces, 57);
  return { name, pointRows, chartSeries: traces.length + 1, gapRows, gapStartRow, reformLabels };
}

export function addLongRunCharts(workbook, sourceDatasets) {
  const datasets = new Map(sourceDatasets.map(dataset => [dataset.id, dataset]));
  const comparison = addComparisonChart(workbook, datasets);
  const longRuns = charts.map(({ sheet: name, title, notes, series, endYear = lastYear }) => {
    const sheet = createChartSheet(workbook, name);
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
    [...traces, gapTrace].forEach((trace, index) => {
      const isGap = index === traces.length;
      addScatterSeries(sheet, chart, index, trace, isGap ? '#9AA6AB' : palette[index], isGap ? 'circle' : symbols[index], isGap ? 3 : 5);
    });

    const pointRows = writePointSources(sheet, traces, 40);
    return { name, pointRows, chartSeries: traces.length + 1 };
  });
  return [comparison, ...longRuns];
}
