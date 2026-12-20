import assert from 'node:assert/strict';
import { plotYear } from './long-run-enrollment.mjs';

export const roadmapFollowupExports = [
  ['Roadmap grade dropout', 'roadmap-grade-dropout-follow-up.png'],
  ['Roadmap public repeaters', 'roadmap-public-repeaters-follow-up.png'],
];
export const roadmapFollowupRange = 'A1:Q39';

const groups = ['Total', 'Girls', 'Boys'];
const gradeLabels = ['Grade 9', 'Bac year 2'];
const text = { font: { name: 'Helvetica Neue', size: 10, color: '#425766' }, rowHeight: 19 };
const ink = '#173443';
const header = { ...text, fill: '#E6F1EF', font: { ...text.font, bold: true, color: ink }, rowHeight: 25, wrapText: true };
const col = index => String.fromCharCode(65 + index);
const reference = (name, address) => "'" + name + "'!" + address;

function line(sheet, row, content, style = text) {
  const range = sheet.getRange('B' + row + ':P' + row);
  range.merge();
  range.format = style;
  sheet.getRange('B' + row).values = [[content]];
}

function table(sheet, start, labels, rows) {
  const heading = sheet.getRangeByIndexes(start - 2, 1, 1, labels.length);
  heading.values = [labels];
  heading.format = header;
  rows.forEach(({ label, formulas, status }, index) => {
    const n = start + index;
    sheet.getRange('B' + n).values = [[label]];
    formulas.forEach((formula, i) => {
      if (formula) sheet.getCell(n - 1, i + 2).formulas = [['=' + formula]];
    });
    const coverage = sheet.getCell(n - 1, labels.length);
    coverage.values = [[status]];
    if (status.includes('Gap')) coverage.format.fill = '#EDF0F1';
  });
  sheet.getRangeByIndexes(start - 1, 2, rows.length, labels.length - 2).setNumberFormat('0.0"%"');
}

function rateEntries(dataset, year, indices) {
  const sourceRow = dataset.rows.findIndex(row => row[0] === year);
  const sheetRow = dataset.tableOnly ? 8 + sourceRow : 42 + plotYear(year) - plotYear(dataset.rows[0][0]);
  assert.ok(sourceRow >= 0, year);
  return indices.map(index => index === null ? null : {
    rate: dataset.rows[sourceRow][index + 1],
    formula: reference(dataset.tab, col((dataset.tableOnly ? 2 : 3) + index) + sheetRow),
  });
}

function showDropout(ministry, council) {
  const records = [
    ...['2021–22', '2022–23'].map(year => ({ label: year + ' · Ministry',
      entries: rateEntries(ministry, year, [8, 7, 6, 17, 16, 15]), status: 'Reported' })),
    { label: '2023–24 · Ministry', entries: Array(6).fill(null), status: 'Gap' },
    { label: '2024–25 · Ministry', entries: Array(6).fill(null), status: 'Gap' },
    { label: '2025–26 · Ministry', entries: Array(6).fill(null), status: 'Gap' },
    { label: '2024 · Council', entries: rateEntries(council, 2024, [0, null, null, 1, null, null]), status: 'Gap by sex' },
  ];
  return records;
}

function repeaterEntries(dataset, rowIndex, setting) {
  const row = dataset.rows[rowIndex];
  const n = rowIndex + 8;
  function counts(offset) {
    return row.slice(1 + offset, 5 + offset).map((value, i) => ({
      value, formula: reference(dataset.tab, col(2 + i + offset) + n),
    }));
  }
  function difference(a, b) {
    assert.ok(a.value >= b.value);
    return { value: a.value - b.value, formula: '(' + a.formula + '-' + b.formula + ')' };
  }
  const grade9 = counts(0);
  const rural = counts(8);
  const inputs = setting === 'National' ? [grade9, counts(4)] :
    [setting === 'Rural' ? rural : grade9.map((count, i) => difference(count, rural[i]))];
  return inputs.flatMap(([total, repeats, girls, girlsRepeat]) =>
    [[total, repeats], [girls, girlsRepeat], [difference(total, girls), difference(repeats, girlsRepeat)]]
      .map(([enrolled, repeating]) => {
        assert.ok(enrolled.value > 0 && repeating.value <= enrolled.value);
        return { rate: 100 * repeating.value / enrolled.value, formula: '100*' + repeating.formula + '/' + enrolled.formula };
      }),
  );
}

function draw(sheet, index, records) {
  const dropout = index === 0;
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 14;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  line(sheet, 2, dropout ? 'Dropout after the Roadmap rollout in grade 9 and bac year 2' :
    'Public-school repeater shares in grade 9 and bac year 2', {
    ...text, font: { ...text.font, size: 19, bold: true, color: ink }, rowHeight: 30,
  });
  line(sheet, 3, dropout ? 'Percent · Ministry grade series and separate CSEFRS benchmark' :
    'Percent of pupils enrolled in each grade who were classified as repeaters · HCP yearbooks');
  const notes = dropout ? [
    'Blank bars mark missing Ministry grade rates or missing sex breakdowns in the Council benchmark.',
    'The Council labels its benchmark 2024. It is shown separately because alignment with the Ministry school-year series is unverified.',
    'Whole-cycle sex rates are available on Secondary dropout by cycle. They do not identify grade 9 or bac year 2.',
    'Sources   MEN2024-LOWER-FLOW, MEN2024-UPPER-FLOW and CSE2026-END-GRADE-DROPOUT.',
  ] : [
    'The shares use repeaters and enrollment from the same year. The earlier Ministry grade repetition flow uses a different measure.',
    'Grade 9 urban and rural detail appears below. The bac year 2 tables have no comparable setting breakdown.',
    'The 2025–26 rates are missing from the matched yearbook extract.',
    'Sources   HCP yearbooks for 2023, 2024 and 2025, chapter 11. Boys are calculated as total minus girls.',
  ];
  notes.forEach((note, i) => line(sheet, 35 + i, note, i === 0 ? { ...text, fill: '#EDF0F1' } : text));

  const labels = gradeLabels.flatMap(grade => groups.map(group => grade + ' · ' + group));
  const start = 42;
  const end = start + records.length - 1;
  table(sheet, start, ['Period', ...labels, 'Coverage'], records.map(({ label, entries, status }) =>
    ({ label, formulas: entries.map(entry => entry?.formula ?? null), status })));
  sheet.getRange('B:B').format.columnWidth = 22;
  sheet.getRange('I:I').format.columnWidth = 17;

  const chart = sheet.charts.add('bar', {});
  chart.setPosition('B5', 'Q34');
  chart.barOptions.direction = 'column';
  chart.barOptions.grouping = 'clustered';
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  const axisText = { typeface: text.font.name, fontSize: 11 };
  chart.legend = { position: 'top', textStyle: axisText };
  chart.xAxis = { axisType: 'textAxis', tickLabelPosition: 'low', textStyle: axisText, majorGridlines: null };
  chart.yAxis = { min: 0, max: dropout ? 16 : 35, majorUnit: dropout ? 2 : 5, textStyle: axisText,
    numberFormatCode: '0"%"', numberFormatSourceLinked: false, majorGridlines: { fill: '#DFE7E7', width: 1 } };
  const colors = ['#12566D', '#24819C', '#64A7B9', '#9A412D', '#C56945', '#E4A166'];
  labels.forEach((name, i) => {
    const series = chart.series.add(name);
    const column = col(i + 2);
    series.categoryFormula = reference(sheet.name, '$B$' + start + ':$B$' + end);
    series.formula = reference(sheet.name, '$' + column + '$' + start + ':$' + column + '$' + end);
    series.fill = colors[i];
  });
  return { start, records };
}

export function writeRoadmapFollowup(workbook, datasets) {
  const byId = new Map(datasets.map(dataset => [dataset.id, dataset]));
  const council = byId.get('recent-cse-dropout-grades');
  const counts = byId.get('recent-hcp-repeaters');
  const [dropoutSheet, repetitionSheet] = roadmapFollowupExports.map(([name]) => workbook.worksheets.getItem(name));
  const dropout = draw(dropoutSheet, 0, showDropout(byId.get('secondary-dropout-grade'), council));
  const repetition = draw(repetitionSheet, 1, [
    ...counts.rows.map(([label], i) => ({ label, entries: repeaterEntries(counts, i, 'National'), status: 'Public only' })),
    { label: '2025–26', entries: Array(6).fill(null), status: 'Gap' },
  ]);
  const settingStart = 50;
  const settingRecords = counts.rows.flatMap(([year], i) => ['Urban', 'Rural'].map(setting => ({
    label: year + ' · ' + setting, entries: repeaterEntries(counts, i, setting), status: 'Public only',
  })));
  line(repetitionSheet, 48, 'Grade 9 public repeater shares by school setting', header);
  table(repetitionSheet, settingStart, ['School year and setting', ...groups, 'Coverage'],
    settingRecords.map(({ label, entries, status }) => ({ label, formulas: entries.map(entry => entry.formula), status })));
  line(repetitionSheet, 57, 'Urban counts are national minus rural. The HCP bac year 2 repeater table does not break out settings.');
  return [dropout, repetition, { start: settingStart, records: settingRecords }];
}

export function verifyRoadmapFollowup(workbook, tables) {
  tables.forEach(({ start, records }, index) => {
    const sheet = workbook.worksheets.getItem(roadmapFollowupExports[Math.min(index, 1)][0]);
    assert.equal(sheet.charts.items.length, 1);
    records.forEach(({ entries }, r) => entries.forEach((entry, c) => {
      const actual = sheet.getCell(start - 1 + r, 2 + c).values[0][0];
      if (!entry) assert.equal(actual, null);
      else assert.ok(typeof actual === 'number' && Math.abs(actual - entry.rate) < 1e-9);
    }));
  });
}
