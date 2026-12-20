import assert from 'node:assert/strict';
import { plotYear, reforms } from './long-run-enrollment.mjs';

const census = 'independence-school-census';
const earlyPublic = 'independence-early-public-school';
const schools80 = 'reform-public-schools-1980s';
const schools90 = 'reform-public-schools-1990s';
const schoolTotals90 = 'reform-all-schools-1990s';
const schoolTotals = 'modern-schools-annual';
const university90 = 'reform-higher-1990s';
const university = 'modern-university-annual';
const doctoralTracks = 'reform-doctoral-tracks';
const doctoralHistory = 'modern-doctorate-historical';
const postgraduate = 'modern-postgraduate-cycles';
const schoolLevels = ['Primary', 'Lower secondary', 'Upper secondary'];
export const rankingLevels = [
  ['Primary', '#00695F', /primary/i],
  ['Basic (grades 1–9)', '#596D19', /basic education/i],
  ['Secondary (combined)', '#7C695A', /secondary \(combined\)/i],
  ['Lower secondary / upper basic', '#265B9D', /lower secondary|upper basic/i],
  ['Upper secondary', '#AE481B', /upper secondary/i],
  ['University', '#71438C', /university/i],
  ['Master', '#147F9C', /master/i],
  ['Doctorate', '#A82D64', /doctor/i],
];

const obs = (dataset, period, indicators) => ({ dataset, period, indicators: [indicators].flat() });
const pair = (level, dataset, before, after, indicators, note, flag = 'Comparable') => [
  level, obs(dataset, before, indicators), obs(dataset, after, indicators), flag, note,
];
const schools = (before, after, note, fromDataset = schoolTotals, flag = 'Comparable') =>
  schoolLevels.map((level, col) => [
    level, obs(fromDataset, before, col), obs(schoolTotals, after, col), flag, note,
  ]);

const selections = new Map([
  [1957, [
    ...['Muslim general primary (census)', 'Muslim secondary (census)'].map((level, col) =>
      pair(level, census, '1956–57', '1957–58', col,
        'November 1956 listed the former Northern zone separately. November 1957 included it in the service counts. Transfers to French mission schools also changed coverage.', 'Coverage break')),
  ]],
  [1963, [
    pair('Public primary', earlyPublic, '1962–63', '1963–64', 0, 'Same public series. The comparison describes the first academic year starting in 1963.'),
    pair('Public secondary (combined)', earlyPublic, '1962–63', '1963–64', 1, 'Same public series, including technical schools and primary teacher training.'),
  ]],
  [1985, [
    pair('Public primary (grades 1–5)', schools80, '1984–85', '1985–86', 0, 'Same grades and source in the first school year starting in 1985.'),
    pair('Public upper basic (grades 6–9)', schools80, '1984–85', '1985–86', 1, 'Same grades and source. This was the cycle targeted for additional capacity.'),
    pair('Public upper secondary (grades 10–12)', schools80, '1984–85', '1985–86', 2, 'Same grades and source.'),
  ]],
  [1991, [
    ['Public primary', obs(schools80, '1989–90', 0), obs(schools90, '1990–91', 0), 'Coverage break', 'Primary changes from grades 1–5 to grades 1–6. The 1990–91 source is rounded to thousands.'],
    ['Public upper basic / lower secondary', obs(schools80, '1989–90', 1), obs(schools90, '1990–91', 1), 'Coverage break', 'Grades 6–9 change to grades 7–9. The 1990–91 source is rounded to thousands.'],
    ['Public basic education (grades 1–9)', obs(schools80, '1989–90', [0, 1]), obs(schools90, '1990–91', [0, 1]), 'Qualified', 'Sum of primary and upper basic or lower secondary. The combined grade span stays fixed, with a source change and rounded 1990–91 inputs.'],
  ]],
  [1997, [
    ['Doctorat + Doctorat d’État', null, obs(doctoralTracks, '1998–99', [0, 1]), 'Data gap', 'No doctoral-only prereform count close to 1997. Earlier third-cycle totals include non-doctoral diplomas.'],
    pair('University total (context)', university90, '1996–97', '1997–98', 0, 'Same ministry series. University-wide enrollment covers all cycles.'),
  ]],
  [1999, [
    ...schools('1999–2000', '2000–01', 'First school year of implementation compared with the preceding school year. National public and private scope continues across publications.', schoolTotals90, 'Qualified'),
  ]],
  [2000, [
    ['University total', obs(university90, '1999–2000', 0), obs(university, '2000–01', 0), 'Qualified', 'The May 2000 law falls near the end of the baseline school year. The source changes to an explicitly public-university series.'],
    pair('Doctorat + Doctorat d’État', doctoralTracks, '1998–99', '2000–01', [0, 1], 'Two snapshots from the same table and doctoral tracks. The intervening 1999–2000 count is unavailable in this series.', 'Qualified'),
  ]],
  [2003, [
    pair('Public university total', university, '2002–03', '2003–04', 0, 'Same public university series at the start of LMD. Programme-level effects require cycle-specific data.'),
    ['Licence and Master', null, null, 'Data gap', 'Comparable cycle enrollment is unavailable around the launch. The graph has modern Master counts from 2018–19 and Licence diploma counts from 2023–24.'],
    ['Doctorate', obs(doctoralHistory, 2001, 0), obs(doctoralHistory, 2006, 0), 'Coverage break', 'Nearest historical points span missing years 2002–2005 and come from sources whose coverage cannot be matched. Legacy tracks remain in the later count.'],
  ]],
  [2008, [
    pair('Doctoral enrollment', doctoralHistory, 2008, 2009, 0, 'Historical totals for 2007–08 and 2008–09 around the launch of the doctoral centres. The series includes legacy tracks and medical fields.', 'Qualified'),
    pair('Doctoral enrollment (two years into rollout)', doctoralHistory, 2008, 2010, 0, 'Same baseline and historical series, through 2009–10. The increase spans two years.', 'Qualified'),
  ]],
  [2009, [
    ...schools('2008–09', '2011–12', 'The baseline precedes the Emergency Programme. The endpoint is the final school year of the 2009–2012 programme.'),
  ]],
  [2015, [
    ...schools('2014–15', '2015–16', 'First school year starting after the Vision was issued. The series uses different HCP editions for the two years.', schoolTotals, 'Qualified'),
    pair('Public university total', university, '2014–15', '2015–16', 0, 'Public university totals continue across the CNRST-hosted series and the ministry series.', 'Qualified'),
    pair('Doctoral enrollment', doctoralHistory, 2015, 2016, 0, 'Same historical series. Figures include medical fields and legacy tracks as reported.', 'Qualified'),
  ]],
  [2019, [
    ...schools('2018–19', '2019–20', 'First school year after the August law. The two counts come from different HCP editions. The later school year includes the onset of COVID-19.', schoolTotals, 'Qualified'),
    pair('Public university total', university, '2018–19', '2019–20', 0, 'Same ministry series. The later school year includes the onset of COVID-19.', 'Qualified'),
    pair('Master cycle', postgraduate, '2018–19', '2019–20', 0, 'Same ministry cycle series. The later school year includes the onset of COVID-19.', 'Qualified'),
    pair('Doctorat cycle', postgraduate, '2018–19', '2019–20', 1, 'Same ministry cycle series. The later school year includes the onset of COVID-19.', 'Qualified'),
  ]],
  [2022, [
    ...schools('2021–22', '2024–25', 'Pre-roadmap baseline and latest year in the study, during rollout. The baseline and endpoint come from different HCP editions.', schoolTotals, 'Qualified'),
    pair('Public university total (context)', university, '2021–22', '2024–25', 0, 'Context for the same period. This school roadmap targets pre-university education. University sources differ by endpoint.', 'Qualified'),
  ]],
]);

const method = [
  'The windows use school years around each reform or programme. Multi-year programmes use a later implementation year when indicated.',
  'Annualized change = (after ÷ before)^(1 ÷ years) − 1. Years are measured between school-year ends or the reported year-end dates.',
  'Ranks compare annualized rates within each level. Previous rank includes Qualified rows. Filtered rank uses Comparable rows only.',
  'Coverage break or Data gap leaves both changes blank. Annualization compares growth over time. Coverage and timing caveats still apply.',
];

export const reformComparisonSheet = 'Reform comparisons';
export const firstComparisonRow = 9;
export const annualizedChangeColumn = 'L';
const firstRow = firstComparisonRow;

function readObservation(input, datasets, sources) {
  if (!input) return null;
  const { dataset, period, indicators } = input;
  const data = datasets.get(dataset);
  assert.ok(data, dataset);
  const index = data.rows.findIndex(row => row[0] === period);
  assert.ok(index >= 0, `${dataset}, ${period}`);
  const factor = data.unit === 'Thousands of students' ? 1000 : 1;
  const sourceId = Array.isArray(data.source) ? data.source[index] : data.source;
  const ids = [...new Set(indicators.map(col => data.series[col][2] ?? sourceId))];
  ids.forEach(id => assert.ok(sources[id], id));
  const values = indicators.map(col => data.rows[index][col + 1]);
  assert.ok(values.every(value => Number.isFinite(value) && value > 0), dataset);
  const cellRefs = indicators.map(col => `'${data.tab.replaceAll("'", "''")}'!${String.fromCharCode(67 + col)}${8 + index}`);
  const sum = cellRefs.length === 1 ? cellRefs[0] : `SUM(${cellRefs.join(',')})`;
  return {
    period: typeof period === 'number' ? `${period} (year-end)` : period,
    year: plotYear(period),
    total: values.reduce((total, value) => total + value * factor, 0),
    rounded: factor !== 1,
    formula: `=${sum}${factor === 1 ? '' : `*${factor}`}`,
    ids: ids.join(', '),
  };
}

export function prepareReformComparisons(sourceDatasets, sources) {
  const datasets = new Map(sourceDatasets.map(data => [data.id, data]));
  assert.deepEqual([...selections.keys()], reforms.map(({ year }) => year));
  const comparisons = reforms.map(({ year, label, name }) => ({
    label, name,
    rows: selections.get(year).map(([level, previous, following, flag, note]) => {
      const before = readObservation(previous, datasets, sources);
      const after = readObservation(following, datasets, sources);
      const calculate = flag === 'Comparable' || flag === 'Qualified';
      assert.equal(Boolean(before && after), flag !== 'Data gap', level);
      const years = before && after ? after.year - before.year : null;
      assert.ok(years === null || years > 0, level);
      const change = calculate ? after.total - before.total : null;
      const percent = calculate ? change / before.total : null;
      const annualized = calculate ? (after.total / before.total) ** (1 / years) - 1 : null;
      const rankLevel = rankingLevels.find(([, , pattern]) => pattern.test(level))?.[0] ?? 'Licence and Master';
      return { level, before, after, years, flag, note, change, percent, annualized, rankLevel };
    }),
  }));
  const measured = comparisons.flatMap(({ rows }) => rows.filter(row => row.annualized !== null));
  const rank = (row, peers) => 1 + peers.filter(peer => peer.rankLevel === row.rankLevel && peer.annualized > row.annualized).length;
  const eligible = measured.filter(row => row.flag === 'Comparable');
  for (const row of measured) {
    row.previousRank = rank(row, measured);
    if (row.flag === 'Comparable') row.filteredRank = rank(row, eligible);
  }
  return comparisons;
}

export function writeReformComparisons(sheet, comparisons) {
  const font = { name: 'Helvetica Neue', size: 10, color: '#173443' };
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 11, 28, 31, 15, 13, 15, 13, 13, 13, 9, 14, 18, 52, 25, 25, 27, 15, 15].forEach((width, index) => {
    sheet.getCell(0, index).format.columnWidth = width;
  });
  const banner = (row, message, style) => {
    const range = sheet.getRange(`B${row}:L${row}`);
    range.merge();
    sheet.getCell(row - 1, 1).values = [[message]];
    range.format = { ...style, verticalAlignment: 'center' };
  };
  banner(2, 'Enrollment before and after major reforms', { font: { ...font, size: 18, bold: true }, rowHeight: 30 });
  banner(3, 'Morocco · The 13 reforms marked on the 1912–2025 comparison graph', { font: { ...font, size: 11 }, rowHeight: 23 });
  method.forEach((message, index) => banner(index + 4, message, { font, rowHeight: 19 }));
  const headers = ['Reform date', 'Reform', 'Enrollment measure', 'Before period', 'Before', 'After period', 'After', 'Change', 'Total change %', 'Years', 'Annualized %', 'Comparability', 'Coverage and timing notes', 'Before source ID(s)', 'After source ID(s)', 'Ranking level', 'Previous rank', 'Filtered rank'];
  const heading = sheet.getRangeByIndexes(firstRow - 2, 1, 1, headers.length);
  heading.values = [headers];
  heading.format = { fill: '#E6F1EF', font: { ...font, bold: true }, rowHeight: 26, verticalAlignment: 'center' };
  const rows = comparisons.flatMap(({ label, name, rows }) => rows.map(row => ({ label, name, ...row })));
  const end = firstRow + rows.length - 1;
  rows.forEach(({ label, name, level, before, after, years, flag, note, change, rankLevel }, index) => {
    const row = firstRow + index;
    const range = sheet.getRangeByIndexes(row - 1, 1, 1, headers.length);
    range.values = [[label, name, level, before?.period ?? 'Unavailable', null, after?.period ?? 'Unavailable', null, null, null, years, null, flag, note, before?.ids ?? null, after?.ids ?? null, rankLevel, null, null]];
    range.format = { font, fill: index % 2 === 0 ? '#F2F6F5' : '#FFFFFF', wrapText: true, verticalAlignment: 'center', rowHeight: 54 };
    if (before) sheet.getRange(`F${row}`).formulas = [[before.formula]];
    if (after) sheet.getRange(`H${row}`).formulas = [[after.formula]];
    if (change !== null) {
      sheet.getRange(`I${row}:J${row}`).formulas = [[`=H${row}-F${row}`, `=I${row}/F${row}`]];
      sheet.getRange(`${annualizedChangeColumn}${row}`).formulas = [[`=(H${row}/F${row})^(1/K${row})-1`]];
      const peers = `$Q$${firstRow}:$Q$${end},Q${row},$L$${firstRow}:$L$${end},">"&L${row},$M$${firstRow}:$M$${end}`;
      sheet.getRange(`R${row}`).formulas = [[`=1+COUNTIFS(${peers},"Comparable")+COUNTIFS(${peers},"Qualified")`]];
      if (flag === 'Comparable') sheet.getRange(`S${row}`).formulas = [[`=1+COUNTIFS(${peers},"Comparable")`]];
    }
    if (flag !== 'Comparable') sheet.getRange(`M${row}`).format.fill = flag === 'Qualified' ? '#F5EDD5' : '#F4DCD5';
  });
  for (const col of ['F', 'H', 'I']) sheet.getRange(`${col}${firstRow}:${col}${end}`).setNumberFormat('#,##0');
  for (const col of ['B', 'E', 'G', 'K', 'M', 'R', 'S']) sheet.getRange(`${col}${firstRow}:${col}${end}`).format.horizontalAlignment = 'center';
  rows.forEach(({ before, after, change }, index) => {
    const row = firstRow + index;
    if (before?.rounded) sheet.getRange(`F${row}`).setNumberFormat('"≈"#,##0');
    if (after?.rounded) sheet.getRange(`H${row}`).setNumberFormat('"≈"#,##0');
    if (change !== null && (before?.rounded || after?.rounded)) {
      sheet.getRange(`I${row}`).setNumberFormat('"≈"0,"k"');
    }
  });
  sheet.getRange(`J${firstRow}:J${end}`).setNumberFormat('+0.0%;-0.0%;0.0%');
  sheet.getRange(`${annualizedChangeColumn}${firstRow}:${annualizedChangeColumn}${end}`).setNumberFormat('+0.0%;-0.0%;0.0%');
  sheet.freezePanes.freezeRows(firstRow - 1);
  return rows;
}

export function verifyReformComparisons(sheet, rows) {
  const values = sheet.getRangeByIndexes(firstRow - 1, 5, rows.length, 8).values;
  const ranks = sheet.getRangeByIndexes(firstRow - 1, 17, rows.length, 2).values;
  rows.forEach(({ before, after, years, change, percent, annualized, flag, previousRank, filteredRank }, index) => {
    const [actualBefore, , actualAfter, actualChange, actualPercent, actualYears, actualAnnualized, actualFlag] = values[index];
    assert.deepEqual([actualBefore, actualAfter, actualYears, actualChange, actualFlag], [before?.total ?? null, after?.total ?? null, years, change, flag]);
    assert.ok(percent === null ? actualPercent === null : Math.abs(actualPercent - percent) < 1e-12);
    assert.ok(annualized === null ? actualAnnualized === null : Math.abs(actualAnnualized - annualized) < 1e-12);
    assert.deepEqual(ranks[index], [previousRank ?? null, filteredRank ?? null]);
  });
}

export function renderReformComparisonNotes(comparisons) {
  const count = new Intl.NumberFormat('en-US');
  const displayPercent = value => value === null ? '—' : `${value > 0 ? '+' : ''}${(value * 100).toFixed(1)}%`;
  const describe = point => point ? `${point.period} · ${point.rounded ? '≈' : ''}${count.format(point.total)} · ${point.ids}` : 'Unavailable';
  const changeText = row => {
    if (row.change === null) return '—';
    const rounded = row.before.rounded || row.after.rounded;
    const shown = rounded ? Math.round(row.change / 1000) * 1000 : row.change;
    return `${rounded ? '≈' : ''}${shown > 0 ? '+' : ''}${count.format(shown)} (${displayPercent(row.percent)})`;
  };
  const markdown = comparisons.map(({ label, name, rows }) => [
    `## ${label} · ${name}`, '',
    '| Enrollment measure | Before · count · source ID | After · count · source ID | Years | Total change | Annualized change | Previous rank | Filtered rank | Comparability and limits |',
    '| --- | --- | --- | ---: | ---: | ---: | ---: | ---: | --- |',
    ...rows.map(row => `| ${row.level} | ${describe(row.before)} | ${describe(row.after)} | ${row.years ?? '—'} | ${changeText(row)} | ${displayPercent(row.annualized)} | ${row.previousRank ?? '—'} | ${row.filteredRank ?? '—'} | **${row.flag}.** ${row.note} |`),
  ].join('\n'));
  return [
    '# Enrollment before and after major reforms', '',
    'These comparisons cover the 13 reforms marked on the [1912–2025 enrollment graph](../outputs/charts/1912-2025/enrollment-all-levels.png). The [Excel workbook](../outputs/initial/MoroccanEducation.xlsx) has linked observations and calculated changes on the **Reform comparisons** worksheet.', '',
    'The [reform change graph](../outputs/charts/1912-2025/enrollment-changes-by-reform.png) plots the Comparable rows and marks the Qualified, Coverage break and Data gap rows outside the percentage scale. The editable chart is on the **Reform change chart** worksheet. The [ranked results](reform-change-analysis.md) show how the order changes within each level.', '',
    ...method.flatMap(message => [message, '']),
    'The [source register](../data/sources.json) resolves the source IDs. The [enrollment analysis](enrollment-analysis-1912-2025.md) documents the policy dates. The [comparison builder](../reform-comparisons.mjs) records the selected series and periods.', '',
    markdown.join('\n\n'), '',
  ].join('\n');
}
