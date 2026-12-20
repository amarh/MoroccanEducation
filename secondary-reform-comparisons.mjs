import assert from 'node:assert/strict';
import { plotYear, reforms } from './long-run-enrollment.mjs';

export const flowComparisonSheet = 'Secondary reform comparisons';
export const flowCoverageSheet = 'Secondary reform coverage';
export const flowReformExports = [
  ['Grade dropout around reforms', 'dropout-before-after-reforms.png'],
  ['Grade repeat around reforms', 'repetition-before-after-reforms.png'],
  ['Oriental dropout around 2022', 'oriental-dropout-before-after-roadmap.png'],
];
export const flowReformRange = 'A1:Q39';

const grades = ['Grade 9', 'Bac year 2'];
const cycles = ['Lower secondary', 'Upper secondary'];
const outcomes = ['Dropout', 'Repetition'];
const sexGroups = ['Boys', 'Girls', 'Total'];
const settingGroups = ['Urban', 'Rural', 'Total'];
const relevantYears = [1999, 2009, 2015, 2019, 2022];
const shortLabels = ['1999 Charter', '2009 Emergency', '2015 Vision', '2019 Law', '2022 Roadmap'];
const windowNotes = {
  1999: 'Public schools. Atlas years as printed. The baseline is at the start of rollout.',
  2009: 'Baseline precedes the programme and the after year is its final year.',
  2015: 'Public school Massar series. Baseline is the year of adoption.',
  2019: 'After year overlaps COVID-19 disruption. Grade 9 repetition rebounded to 32.7% in 2020–21.',
  2022: 'After year measures early rollout only. Later grade rates are missing from this series.',
};
const coverage = {
  1999: ['2000 → 2001 (atlas)', 'Public total', 'Public total', 'Gap', 'Gap', 'The atlas comparison starts in the rollout year.'],
  2009: ['2008–09 → 2011–12', 'Total and sex', 'Total and sex', 'Both outcomes', 'Gap', '2012 public repetition by setting is a single benchmark.'],
  2015: ['2015 → 2018', 'Public total', 'Gap', 'Cycles only', 'Gap', '2018 public dropout by setting is a single benchmark. HCP cycle rates have a separate window.'],
  2019: ['2018–19 → 2019–20', 'Total and sex', 'Total and sex', 'Both outcomes', 'Gap', 'After year overlaps COVID-19 disruption.'],
  2022: ['2021–22 → 2022–23', 'Total and sex', 'Total and sex', 'Both outcomes', 'Oriental cycle dropout', 'Early rollout. Oriental figures have no sex split.'],
};
const earlierGap = 'No matched grade-level dropout or repetition series located around this date.';
const higherEdGap = 'Higher education reform. No secondary-grade comparison assigned to this marker.';
const ink = '#173443';
const textColor = '#425766';
const font = 'Helvetica Neue';
const getRow = (sheet, row, column, width) => sheet.getRangeByIndexes(row - 1, column - 1, 1, width);
const ref = (tab, cell) => "'" + tab.replaceAll("'", "''") + "'!" + cell;
const letter = index => String.fromCharCode(65 + index);

export function prepareSecondaryReformComparisons(datasets, { laterFrameworkEndpoint = false } = {}) {
  const byId = new Map(datasets.map(dataset => [dataset.id, dataset]));
  const rows = [];
  function add(year, outcome, level, group, scope, datasetId, col, periods, note, flag = 'Matched series') {
    const dataset = byId.get(datasetId);
    const points = periods.map(period => {
      const index = dataset.rows.findIndex(row => row[0] === period);
      assert.ok(index >= 0, datasetId + ' / ' + period);
      const rate = dataset.rows[index][col + 1];
      assert.ok(Number.isFinite(rate) && rate >= 0 && rate <= 100);
      const rowNumber = dataset.tableOnly ? 8 + index : 42 + plotYear(period) - plotYear(dataset.rows[0][0]);
      return { rate, cell: ref(dataset.tab, '$' + letter((dataset.tableOnly ? 2 : 3) + col) + '$' + rowNumber),
        source: dataset.series[col][2] ?? (Array.isArray(dataset.source) ? dataset.source[index] : dataset.source) };
    });
    rows.push({ year, outcome, level, group, scope, periods, points, note, flag,
      delta: Number((points[1].rate - points[0].rate).toFixed(2)) });
  }
  for (const [oi, outcome] of outcomes.entries()) {
    for (const [gi, grade] of grades.entries()) {
      add(1999, outcome, grade, 'Total', 'National grades', 'charter-grade-flows', oi * 2 + gi,
        [2000, 2001], windowNotes[1999], 'Rollout baseline');
      add(2009, outcome, grade, 'Total', 'Public grades', 'charter-grade-flows', oi * 2 + gi,
        [2008, 2011], 'Public-school grade totals using the atlas years as printed.', 'Matched series');
      for (const [si, group] of sexGroups.entries()) {
        add(2009, outcome, grade, group, 'National grades', 'emergency-grade-flows', 6 * oi + 3 * gi + si,
          ['2008–09', '2011–12'], windowNotes[2009]);
        for (const [year, periods, flag] of [
          [2019, laterFrameworkEndpoint ? ['2018–19', '2021–22'] : ['2018–19', '2019–20'],
            laterFrameworkEndpoint ? 'Interval spans COVID-19' : 'COVID-19 overlap'],
          [2022, ['2021–22', '2022–23'], 'Early rollout'],
        ]) {
          add(year, outcome, grade, group, 'National grades', oi ? 'secondary-repetition-grade' : 'secondary-dropout-grade',
            (gi ? 15 : 6) + si, periods, year === 2019 && laterFrameworkEndpoint ?
              'Later endpoint from the same series. The interval spans COVID-19 and ends at the Roadmap baseline.' :
              windowNotes[year], flag);
        }
      }
      if (oi === 0) {
        add(2015, outcome, grade, 'Total', 'National grades', 'vision-grade-dropout', gi, [2015, 2018],
          windowNotes[2015], 'Adoption-year baseline');
      } else {
        rows.push({ year: 2015, outcome, level: grade, group: 'Total', scope: 'National grades',
          periods: [2015, 2018], points: [], delta: null, flag: 'Gap',
          note: 'No matched grade repetition baseline and endpoint located. See separate HCP cycle rows.' });
      }
    }
    for (const [ci, cycle] of cycles.entries()) {
      for (const [si, group] of sexGroups.entries()) {
        add(2015, outcome, cycle, group, 'National cycles', oi ? 'secondary-repetition-national' : 'secondary-dropout-national',
          3 * ci + si, ['2014–15', '2017–18'], 'Separate HCP cycle series. The after observation is marked revised.', 'Revised endpoint');
      }
      if (oi === 0) {
        for (const [si, group] of settingGroups.entries()) {
          add(2022, outcome, cycle, group, 'Oriental cycles', 'oriental-cycle-dropout', 3 * ci + si,
            ['2021–22', '2022–23'], ci === 0 ? 'Oriental AREF rates by urban or rural residence.' :
              'Oriental AREF rates by urban or rural area. The tables say milieu.', 'Early rollout');
        }
      }
    }
  }
  for (const row of rows) {
    const [before, after] = row.periods.map(plotYear);
    row.years = after - before;
    assert.ok(row.years > 0, row.periods.join(' → '));
    row.annual = row.delta === null ? null : row.delta / row.years;
  }
  return rows.sort((a, b) => a.year - b.year || a.scope.localeCompare(b.scope) ||
    outcomes.indexOf(a.outcome) - outcomes.indexOf(b.outcome) || a.level.localeCompare(b.level));
}

function formatSheet(sheet, widths, heading, subheading) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  widths.forEach((width, index) => { sheet.getCell(0, index).format.columnWidth = width; });
  sheet.getRange('B2').values = [[heading]];
  sheet.getRange('B2').format = { font: { name: font, size: 19, bold: true, color: ink }, rowHeight: 30 };
  sheet.getRange('B3').values = [[subheading]];
  sheet.getRange('B3').format = { font: { name: font, size: 10, color: textColor }, rowHeight: 20 };
}

function header(sheet, row, labels) {
  const range = getRow(sheet, row, 2, labels.length);
  range.values = [labels];
  range.format = { fill: '#E6F1EF', font: { name: font, size: 10, bold: true, color: ink },
    rowHeight: 24, verticalAlignment: 'center', wrapText: true };
}

function writeCoverage(sheet) {
  formatSheet(sheet, [2, 11, 41, 24, 20, 19, 18, 22, 72], 'Data coverage for all 13 reform markers',
    'Sex and urban or rural reporting vary by source. See the table notes for geographic definitions.');
  header(sheet, 5, ['Marker', 'Reform', 'Grade window', 'Grade dropout', 'Grade repetition', 'Grade sex split', 'Urban / rural pair', 'Limits']);
  const entries = reforms.map(({ year, label, name }) => [label, name, ...(coverage[year] ??
    ['Gap', 'Gap', 'Gap', 'Gap', 'Gap', year < 1997 ? earlierGap : higherEdGap])]);
  const grid = sheet.getRangeByIndexes(5, 1, entries.length, 8);
  grid.values = entries;
  grid.format.wrapText = true;
  grid.format.rowHeight = 34;
  entries.forEach((entry, index) => entry.forEach((value, column) => {
    if (value === 'Gap') sheet.getCell(5 + index, 1 + column).format.fill = '#EDF0F1';
  }));
  sheet.getRange('B20').values = [['Urban and rural rates for girls and boys are unavailable as matched before-and-after grade pairs.']];
  sheet.getRange('B21').values = [['The Oriental setting comparison is for dropout at cycle level. No matched setting pair was located for repetition.']];
  sheet.freezePanes.freezeRows(5);
}

function writeChart(sheet, chartIndex, rows) {
  const oriental = chartIndex === 2;
  const outcome = outcomes[oriental ? 0 : chartIndex];
  const levels = oriental ? cycles : grades;
  const groups = oriental ? settingGroups.slice(0, 2) : ['Total', 'Girls', 'Boys'];
  const levelsAndGroups = levels.flatMap(level => groups.map(group => [level, group]));
  const labels = oriental ? levels : shortLabels.map((label, index) => {
    const years = rows.find(row => row.year === relevantYears[index] && row.scope === 'National grades').years;
    return label + ' (' + years + ' yr)';
  });
  const chartNote = oriental
    ? '2021–22 to 2022–23 · Percentage-point change per school year · HCP regional yearbooks'
    : 'National grade rates · Percentage-point change per school year · Window length in parentheses';
  formatSheet(sheet, [2, ...Array(15).fill(13), 2],
    oriental ? 'Annualized dropout change in Oriental during early Roadmap rollout' :
      'Annualized ' + outcome.toLowerCase() + ' change in grade 9 and bac year 2',
    chartNote);
  const notes = oriental ? [
    'The yearbooks give urban and rural rates for each whole cycle. Grade-level and sex breakdowns are missing.',
    'Lower secondary specifies residence. The upper-secondary tables give only the urban and rural labels.',
    'These are regional rates during early rollout. The comparison covers dropout only.',
    'Sources   HCP-ORIENTAL-2022 and HCP-ORIENTAL-2023',
  ] : [
    chartIndex === 1 ? 'Blank bars mark gaps. Grade repetition is missing for 2015. Sex splits are also missing for 1999.' :
      'Blank bars mark gaps. Grade dropout by sex is missing for 1999 and 2015.',
    'No matched national grade pairs by urban or rural setting. The 2019 endpoint overlaps COVID-19 and 2022 measures early rollout.',
    'Grade comparison unavailable   1957, 1963, 1985, 1990–91, 1997, 2000, 2003 and 2008.',
    'See Secondary reform coverage for the reasons and Secondary reform comparisons for rates, windows and source IDs.',
  ];
  notes.forEach((note, index) => {
    const range = sheet.getRange('B' + (35 + index) + ':P' + (35 + index));
    range.merge();
    range.values = [[note]];
    range.format = { font: { name: font, size: 10, color: textColor }, rowHeight: 19,
      ...(index === 0 ? { fill: '#EDF0F1' } : {}) };
  });
  const series = oriental ? groups.map(group => [null, group]) : levelsAndGroups;
  const dataStart = 42;
  header(sheet, dataStart - 1, [oriental ? 'Cycle' : 'Reform', ...series.map(([level, group]) => level ? level + ' · ' + group : group)]);
  const values = labels.map((label, index) => {
    sheet.getCell(dataStart + index - 1, 1).values = [[label]];
    return series.map(([level, group], col) => {
      const match = rows.findIndex(row => row.scope === (oriental ? 'Oriental cycles' : 'National grades') &&
        row.year === (oriental ? 2022 : relevantYears[index]) && row.level === (level ?? label) &&
        row.group === group && row.outcome === outcome && row.annual !== null);
      if (match < 0) return null;
      sheet.getCell(dataStart + index - 1, col + 2).formulas = [['=' + ref(flowComparisonSheet, '$M$' + (match + 7))]];
      return rows[match].annual;
    });
  });
  const dataEnd = dataStart + labels.length - 1;
  const chart = sheet.charts.add('bar', {});
  chart.setPosition('B5', 'Q34');
  chart.barOptions.direction = 'column';
  chart.barOptions.grouping = 'clustered';
  chart.barOptions.gapWidth = 65;
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  chart.legend = { position: 'top', textStyle: { typeface: font, fontSize: 11 } };
  chart.xAxis = { axisType: 'textAxis', tickLabelPosition: 'low', majorGridlines: null,
    textStyle: { typeface: font, fontSize: 10 } };
  const [min, max, majorUnit] = oriental ? [-1.5, 0.5, 0.5] : chartIndex === 0 ? [-5, 2, 1] : [-20, 5, 5];
  chart.yAxis = { min, max, majorUnit,
    numberFormatCode: oriental ? '0.0" pp/yr"' : '0" pp/yr"', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#DFE7E7', width: 1 }, textStyle: { typeface: font, fontSize: 10 } };
  const colors = oriental ? ['#255A91', '#B0472E'] : ['#12566D', '#24819C', '#64A7B9', '#9A412D', '#C56945', '#E4A166'];
  series.forEach(([level, group], index) => {
    const item = chart.series.add(level ? level + ' · ' + group : group);
    const column = letter(2 + index);
    item.categoryFormula = ref(sheet.name, '$B$' + dataStart + ':$B$' + dataEnd);
    item.formula = ref(sheet.name, '$' + column + '$' + dataStart + ':$' + column + '$' + dataEnd);
    item.fill = colors[index];
  });
  return values;
}

export function writeSecondaryReformComparisons(workbook, rows) {
  const sheet = workbook.worksheets.getItem(flowComparisonSheet);
  formatSheet(sheet, [2, 12, 20, 14, 22, 12, 14, 12, 14, 12, 13, 11, 17, 25, 67, 44],
    'Annualized dropout and repetition changes around reforms',
    'Annualized change equals the after rate minus the before rate, divided by the elapsed school years.');
  sheet.getRange('B4').values = [['See Secondary reform coverage for unmeasured markers. Blank change cells indicate missing comparisons.']];
  header(sheet, 6, ['Reform', 'Scope', 'Outcome', 'Grade or cycle', 'Group', 'Before', 'Before %', 'After', 'After %',
    'Change pp', 'Years', 'Change pp / year', 'Flag', 'Coverage or timing note', 'Source IDs']);
  const grid = sheet.getRangeByIndexes(6, 1, rows.length, 15);
  grid.values = rows.map(row => [row.year, row.scope, row.outcome, row.level, row.group, row.periods[0], null,
    row.periods[1], null, null, null, null, row.flag, row.note,
    [...new Set(row.points.map(point => point.source))].join(' / ') || null]);
  grid.format.rowHeight = 31;
  grid.format.verticalAlignment = 'center';
  sheet.getRange('O7:O' + (rows.length + 6)).format.wrapText = true;
  const annualColumn = sheet.getRange('M7:M' + (rows.length + 6));
  annualColumn.setNumberFormat('0.00');
  annualColumn.format.fill = '#E6F1EF';
  rows.forEach((row, index) => {
    const n = index + 7;
    // Both period labels use the same convention, so their first four digits give the elapsed years.
    sheet.getRange('L' + n).formulas = [['=VALUE(LEFT(I' + n + ',4))-VALUE(LEFT(G' + n + ',4))']];
    if (row.delta !== null) {
      for (const [column, formula] of [['H', '=' + row.points[0].cell], ['J', '=' + row.points[1].cell],
        ['K', '=ROUND(J' + n + '-H' + n + ',2)']]) {
        sheet.getRange(column + n).formulas = [[formula]];
        sheet.getRange(column + n).setNumberFormat(row.scope === 'Oriental cycles' ? '0.00' : '0.0');
      }
      sheet.getRange('M' + n).formulas = [['=K' + n + '/L' + n]];
    }
    if (row.flag !== 'Matched series') sheet.getRange('N' + n).format.fill = row.flag === 'Gap' ? '#EDF0F1' : '#FAEACB';
  });
  sheet.freezePanes.freezeRows(6);
  writeCoverage(workbook.worksheets.getItem(flowCoverageSheet));
  return flowReformExports.map(([name], index) => writeChart(workbook.worksheets.getItem(name), index, rows));
}

export function verifySecondaryReformComparisons(workbook, rows, chartValues) {
  const sheet = workbook.worksheets.getItem(flowComparisonSheet);
  function verifyValue(actual, expected, location) {
    if (expected === null) assert.equal(actual, null, location);
    else assert.ok(typeof actual === 'number' && Math.abs(actual - expected) < 1e-10, location);
  }
  rows.forEach(({ points, delta, years, annual, flag }, index) => {
    const n = index + 7;
    for (const [column, expected] of [
      ['H', points[0]?.rate ?? null], ['J', points[1]?.rate ?? null], ['K', delta], ['L', years], ['M', annual],
    ]) {
      verifyValue(sheet.getRange(column + n).values[0][0], expected, column + n);
    }
    assert.equal(sheet.getRange('N' + n).values[0][0], flag);
  });
  assert.equal(workbook.worksheets.getItem(flowCoverageSheet).getRange('B6:B18').values.length, reforms.length);
  flowReformExports.forEach(([name], index) => {
    const chartSheet = workbook.worksheets.getItem(name);
    assert.equal(chartSheet.charts.items.length, 1);
    assert.equal(chartSheet.charts.items[0].displayBlanksAs, 'gap');
    const expected = chartValues[index];
    const actual = chartSheet.getRangeByIndexes(41, 2, expected.length, expected[0].length).values;
    expected.forEach((row, r) => row.forEach((value, c) => verifyValue(actual[r][c], value, name + ' ' + r + ',' + c)));
  });
}
