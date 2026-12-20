import assert from 'node:assert/strict';
import { cycleRankingSheet } from './roadmap-cycle-rankings.mjs';
import { roadmapRankingCheckSheet, secondaryRankingSheet } from './secondary-reform-rankings.mjs';
import { covidSensitivitySheet } from './secondary-reform-covid-sensitivity.mjs';
import { plotYear } from './long-run-enrollment.mjs';

export const roadmapRankComparisonSheet = 'Roadmap cycle vs grade';
export const roadmapRankComparisonExports = [
  ['Roadmap dropout cycle vs grade', 'roadmap-dropout-cycle-vs-grade.png'],
  ['Roadmap repeat cycle vs grade', 'roadmap-repetition-cycle-vs-grade.png'],
];
export const roadmapRankComparisonRange = 'A1:Q40';
export const roadmapCommonWindowSheet = 'Roadmap common school years';
export const roadmapCommonWindowExports = [
  ['Roadmap matched years dropout', 'roadmap-dropout-common-years.png'],
  ['Roadmap matched years repeat', 'roadmap-repetition-common-years.png'],
];
export const roadmapCommonCovidSheet = 'Roadmap common-year COVID test';
export const roadmapCommonCovidExports = [
  ['Roadmap matched COVID dropout', 'roadmap-dropout-common-years-covid.png'],
  ['Roadmap matched COVID repeat', 'roadmap-repetition-common-years-covid.png'],
];

const outcomes = ['Dropout', 'Repetition'];
const gradeByCycle = new Map([['Lower secondary', 'Grade 9'], ['Upper secondary', 'Bac year 2']]);
const firstRow = 10;
const text = { font: { name: 'Helvetica Neue', size: 10, color: '#425766' }, rowHeight: 20 };
const ink = '#173443';
const heading = { ...text, font: { ...text.font, size: 19, bold: true, color: ink }, rowHeight: 30 };
const header = { ...text, fill: '#E6F1EF', font: { ...text.font, bold: true, color: ink }, rowHeight: 24 };
const ref = (sheet, address) => "'" + sheet + "'!" + address;

function line(sheet, row, message, style = text, end = 'P') {
  const range = sheet.getRange('B' + row + ':' + end + row);
  range.merge();
  range.format = style;
  sheet.getRange('B' + row).values = [[message]];
}

function prepareComparison({ comparisons }, { ranked }, gradeChecks) {
  return comparisons.map(({ outcome, cycle, group, ranked: cycleRows, gaps }, index) => {
    const grade = gradeByCycle.get(cycle);
    const gradeGroup = ranked.find(entry => entry.cohort.short === 'Ministry' && entry.outcome === outcome &&
      entry.level === grade && entry.group === group);
    assert.ok(gradeGroup);
    const gradeRoadmap = gradeGroup.rows.find(row => row.year === 2022);
    const gradeLaw = gradeGroup.rows.find(row => row.year === 2019);
    const cycleRoadmap = cycleRows.find(row => row.reform === '2022 Roadmap');
    const cycleLaw = cycleRows.find(row => row.before === gradeLaw.periods[0] && row.after === gradeLaw.periods[1]);
    const gradeCheck = gradeChecks.find(check => check.roadmap.rankRow === gradeRoadmap.rankRow);
    assert.ok(cycleRoadmap && cycleLaw && gradeCheck);
    const cycleTie = cycleRows.filter(row => row.rank === cycleRoadmap.rank).length > 1;
    const versusLaw = cycleRoadmap.annual === cycleLaw.annual ? 'Tied 1 of 2' :
      cycleRoadmap.annual < cycleLaw.annual ? '1 of 2' : '2 of 2';
    return { row: firstRow + index, outcome, cycle, grade, group, gradeRoadmap, gradeLaw, gradePeers: gradeGroup.rows.length,
      cycleRoadmap, cyclePeers: cycleRows.length, cycleTie, cycleLaw, versusLaw, gradeCheck, gaps };
  });
}

function writeTable(sheet, rows) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 15, 19, 15, 11, 17, 13, 17, 13, 17, 21, 23, 26, 26].forEach((width, i) => {
    sheet.getCell(0, i).format.columnWidth = width;
  });
  line(sheet, 2, 'How the Roadmap cycle and grade rankings compare', heading, 'N');
  line(sheet, 3, 'Grade ranks use Ministry rates for 2021–22 to 2022–23. Cycle ranks use HCP 2026 rates for 2022–23 to 2023–24.', text, 'N');
  line(sheet, 4, 'Grade ranks compare the Roadmap with the Framework Law. Cycle ranks also include the Strategic Vision.', text, 'N');
  line(sheet, 5, 'Cycle vs Law uses the same two reforms as the grade ranking. Both Law windows end in 2019–20, which overlaps COVID-19.', text, 'N');
  line(sheet, 6, 'Rank 1 is the lowest annualized change. The two scopes use different periods and populations, so there is no combined rank.', text, 'N');
  line(sheet, 7, 'The grade series has no comparable later endpoint. The HCP cycle rates omit the 2021–22 baseline and 2024–25 endpoint.', text, 'N');
  sheet.getRange('B9:N9').values = [['Outcome', 'Cycle', 'Grade', 'Group', 'Grade pp/year', 'Grade rank of 2',
    'Cycle pp/year', 'Cycle rank of 3', 'Rank difference', 'Cycle vs Law only', 'Grade later endpoint',
    'Cycle pre-rollout', 'Cycle 2024–25']];
  sheet.getRange('B9:N9').format = { ...header, wrapText: true, rowHeight: 33 };
  rows.forEach(({ row, outcome, cycle, grade, group, gradeRoadmap, cycleRoadmap, cycleLaw, gradeCheck, gaps }) => {
    sheet.getRange('B' + row + ':N' + row).values = [[outcome, cycle, grade, group, null, null, null, null,
      null, null, null, gaps[0].flag, gaps[1].flag]];
    const cycleLawRate = ref(cycleRankingSheet, 'K' + cycleLaw.row);
    const formulas = {
      F: '=' + ref(secondaryRankingSheet, 'I' + gradeRoadmap.rankRow),
      G: '=' + ref(secondaryRankingSheet, 'J' + gradeRoadmap.rankRow),
      H: '=' + ref(cycleRankingSheet, 'K' + cycleRoadmap.row),
      I: '=' + ref(cycleRankingSheet, 'L' + cycleRoadmap.row),
      J: '=IF(I' + row + '<G' + row + ',"Cycle ranks higher",IF(I' + row + '=G' + row + ',"Same rank","Grade ranks higher"))',
      K: '=IF(H' + row + '=' + cycleLawRate + ',"Tied 1 of 2",IF(H' + row + '<' + cycleLawRate + ',"1 of 2","2 of 2"))',
      L: '=' + ref(roadmapRankingCheckSheet, 'K' + gradeCheck.row),
    };
    Object.entries(formulas).forEach(([column, formula]) => { sheet.getRange(column + row).formulas = [[formula]]; });
  });
  const end = rows.at(-1).row;
  for (const column of ['F', 'H']) sheet.getRange(column + firstRow + ':' + column + end).setNumberFormat('0.00');
  sheet.getRange('J' + firstRow + ':N' + end).format.wrapText = true;
  sheet.getRange('L' + firstRow + ':N' + end).format.fill = '#EDF0F1';
  sheet.getRange('B' + firstRow + ':N' + end).format.rowHeight = 30;
  line(sheet, end + 2, 'Dropout by sex is missing from the later Council grade benchmark. Later HCP public repeater shares use a different measure from grade flows.', text, 'N');
  line(sheet, end + 3, 'The national ranking series have no matched urban or rural breakdown. The existing source sheets retain their original coverage and COVID flags.', text, 'N');
  sheet.freezePanes.freezeRows(9);
}

function writeChart(sheet, outcome, rows, mode = 'different') {
  const commonWindow = mode !== 'different';
  const covidTest = mode === 'covid';
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 13;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  line(sheet, 2, covidTest ? 'Roadmap ' + outcome.toLowerCase() + ' ranks after replacing the COVID endpoint' :
    'Roadmap ' + outcome.toLowerCase() + ' rankings by grade and cycle' + (commonWindow ? ' in the same years' : ''), heading);
  line(sheet, 3, covidTest ? 'Bars show Roadmap change in percentage points per year. Labels show original → later rank.' :
    'Percentage-point change per school year · Grade 9 and bac year 2 vs their corresponding secondary cycles');
  line(sheet, 4, commonWindow ? 'Both scopes   2021–22 → 2022–23 · Ministry Massar flow tables · Ranked against the Framework Law' :
    'Grade   2021–22 → 2022–23 · 2 reforms      Cycle   2022–23 → 2023–24 · 3 reforms');

  const chart = sheet.charts.add('bar', {});
  chart.setPosition('B6', 'Q34');
  chart.barOptions.direction = 'column';
  chart.barOptions.grouping = 'clustered';
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  const axisText = { typeface: text.font.name, fontSize: 11 };
  chart.legend = { position: 'top', textStyle: axisText };
  chart.xAxis = { axisType: 'textAxis', tickLabelPosition: 'low', textStyle: axisText, majorGridlines: null };
  const [min, max] = outcome === 'Dropout' ? [-3.5, 2.5] : [-8, 6];
  chart.yAxis = { min, max, majorUnit: outcome === 'Dropout' ? 0.5 : 2,
    textStyle: axisText, numberFormatCode: outcome === 'Dropout' ? '0.0" pp/yr"' : '0" pp/yr"', numberFormatSourceLinked: false,
    majorGridlines: { fill: '#DFE7E7', width: 1 } };
  const start = 43;
  const end = start + rows.length - 1;
  sheet.getRange('B' + start + ':B' + end).values = rows.map(({ cycle, group }) => [cycle + ' · ' + group]);
  for (const [column, dataColumn, label, color] of [
    ['C', 'F', 'Grade · Ministry', '#356F9D'],
    ['D', 'H', commonWindow ? 'Cycle · Ministry' : 'Cycle · HCP 2026', '#087867'],
  ]) {
    const series = chart.series.add(label);
    series.categoryFormula = ref(sheet.name, '$B$' + start + ':$B$' + end);
    series.formula = ref(sheet.name, '$' + column + '$' + start + ':$' + column + '$' + end);
    series.fill = color;
    rows.forEach((row, i) => {
      const table = covidTest ? roadmapCommonCovidSheet : commonWindow ? roadmapCommonWindowSheet : roadmapRankComparisonSheet;
      sheet.getRange(column + (start + i)).formulas = [['=' + ref(table, dataColumn + row.row)]];
      const grade = column === 'C';
      const rank = grade ? row.gradeRoadmap.rank : row.cycleRoadmap.rank;
      const peers = grade ? row.gradePeers : row.cyclePeers;
      const rankLabel = series.dataLabelOverrides.add(i);
      rankLabel.text = covidTest ? '#' + rank + ' → #' + (grade ? row.laterGradeRank : row.laterCycleRank) :
        '#' + rank + ' of ' + peers + (!grade && row.cycleTie ? ' (tie)' : '');
      rankLabel.textStyle.color = ink;
      rankLabel.textStyle.bold = true;
      rankLabel.textStyle.fontSize = 10;
    });
  }
  if (covidTest) {
    line(sheet, 35, 'Strict exclusion   Removing the Law leaves only the Roadmap at both scopes. There is no relative rank.', header);
    line(sheet, 36, 'Later Law endpoint   2018–19 → 2021–22 for both scopes. The three-year window still spans the pandemic.');
    line(sheet, 37, 'The Law endpoint is also the Roadmap baseline. There is no comparable grade endpoint for 2023–24.');
    line(sheet, 38, 'No national urban–rural ranking pairs. See Roadmap common-year COVID test for both benchmarks and gap flags.');
  } else if (commonWindow) {
    line(sheet, 35, 'Gaps   No comparable grade endpoint for a shared 2022–23 to 2023–24 test. The HCP 2026 series omits 2021–22.', header);
    line(sheet, 36, 'The aligned test uses the Ministry’s published cycle totals and grade rates. The HCP 2026 later window is separate.');
    line(sheet, 37, 'The Framework Law comparison runs from 2018–19 to 2019–20 and overlaps COVID-19.');
    line(sheet, 38, 'No national urban–rural ranking pairs. See Roadmap common school years for the full comparison.');
  } else {
    line(sheet, 35, 'Gaps   No comparable later grade endpoint. The cycle series omits the 2021–22 baseline and 2024–25 endpoint.', header);
    line(sheet, 36, 'Grade ranks use the Framework Law as the benchmark. Cycle ranks include both the Law and the Strategic Vision.');
    line(sheet, 37, 'Both Law comparisons overlap COVID-19. The workbook gives the cycle rank against the Law alone.');
    line(sheet, 38, 'No national urban–rural ranking pairs. See Roadmap cycle vs grade for the sex breakdowns and eligibility flags.');
  }
  return { start, rows };
}

export function writeRoadmapRankComparison(workbook, cycleRankings, gradeRankings, gradeChecks) {
  const rows = prepareComparison(cycleRankings, gradeRankings, gradeChecks);
  writeTable(workbook.worksheets.getItem(roadmapRankComparisonSheet), rows);
  const charts = roadmapRankComparisonExports.map(([name], i) =>
    writeChart(workbook.worksheets.getItem(name), outcomes[i], rows.filter(row => row.outcome === outcomes[i])));
  return { rows, charts };
}

export function verifyRoadmapRankComparison(workbook, { rows, charts }) {
  const sheet = workbook.worksheets.getItem(roadmapRankComparisonSheet);
  function verifyRate(actual, expected) {
    assert.ok(typeof actual === 'number' && Math.abs(actual - expected) < 1e-10);
  }
  rows.forEach(({ row, gradeRoadmap, cycleRoadmap, versusLaw, gradeCheck, gaps }) => {
    const [gradeRate, gradeRank, cycleRate, cycleRank, , cycleVsLaw, gradeFlag, beforeFlag, afterFlag] =
      sheet.getRange('F' + row + ':N' + row).values[0];
    verifyRate(gradeRate, gradeRoadmap.annual);
    verifyRate(cycleRate, cycleRoadmap.annual);
    assert.deepEqual([gradeRank, cycleRank, cycleVsLaw, gradeFlag, beforeFlag, afterFlag],
      [gradeRoadmap.rank, cycleRoadmap.rank, versusLaw, gradeCheck.flag, ...gaps.map(gap => gap.flag)]);
  });
  verifyCharts(workbook, roadmapRankComparisonExports, charts, verifyRate);
}

function verifyCharts(workbook, exports, charts, verifyRate) {
  exports.forEach(([name], i) => {
    const sheet = workbook.worksheets.getItem(name);
    const { start, rows: plotted } = charts[i];
    assert.equal(sheet.charts.items.length, 1);
    assert.equal(sheet.charts.items[0].series.items.length, 2);
    plotted.forEach(({ gradeRoadmap, cycleRoadmap }, j) => {
      verifyRate(sheet.getCell(start - 1 + j, 2).values[0][0], gradeRoadmap.annual);
      verifyRate(sheet.getCell(start - 1 + j, 3).values[0][0], cycleRoadmap.annual);
    });
  });
}

function ministryCyclePoint(datasets, { outcome, grade, group }, period) {
  const ids = ['ministry-cycle-dropout', 'ministry-cycle-repetition'];
  const source = datasets.find(dataset => dataset.id === ids[outcomes.indexOf(outcome)]);
  const colIndex = (grade === 'Grade 9' ? 0 : 3) + ['Boys', 'Girls', 'Total'].indexOf(group);
  const i = source.rows.findIndex(row => row[0] === period);
  assert.ok(i >= 0 && Number.isFinite(source.rows[i][colIndex + 1]), period);
  return { rate: source.rows[i][colIndex + 1], ref: ref(source.tab, String.fromCharCode(67 + colIndex) + (8 + i)) };
}

export function writeRoadmapCommonWindow(workbook, { rows: original }, datasets) {
  const sheet = workbook.worksheets.getItem(roadmapCommonWindowSheet);
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 15, 19, 15, 11, 17, 13, 17, 13, 18, 18, 18, 16, 16, 16, 16, 25, 26].forEach((width, i) => {
    sheet.getCell(0, i).format.columnWidth = width;
  });
  line(sheet, 2, 'Roadmap grade and cycle rankings in common school years', heading, 'R');
  line(sheet, 3, 'Both scopes use 2021–22 to 2022–23 for the Roadmap and 2018–19 to 2019–20 for the Framework Law.', text, 'R');
  line(sheet, 4, 'The same Ministry Massar tables report the grade rates and the cycle totals. Rank 1 is the lowest annualized change.', text, 'R');
  line(sheet, 5, 'The earlier cycle ranking used HCP 2026 for 2022–23 to 2023–24. Its Law-only rank appears here as a separate check.', text, 'R');
  line(sheet, 6, 'Later comparable grade rates are missing. The HCP 2026 cycle series omits 2021–22 and 2024–25.', text, 'R');
  line(sheet, 7, 'The Law endpoint overlaps COVID-19. Matched urban and rural ranking pairs are missing.', text, 'R');
  sheet.getRange('B9:R9').values = [['Outcome', 'Cycle', 'Grade', 'Group', 'Grade pp/year', 'Grade rank of 2',
    'Cycle pp/year', 'Cycle rank of 2', 'Later HCP cycle vs Law', 'Grade Law pp/year', 'Cycle Law pp/year',
    'Cycle 2021–22 %', 'Cycle 2022–23 %', 'Cycle 2018–19 %', 'Cycle 2019–20 %', 'Later grade gap', '2026 cycle baseline gap']];
  sheet.getRange('B9:R9').format = { ...header, wrapText: true, rowHeight: 35 };

  const rows = original.map(entry => {
    const { row, outcome, cycle, grade, group, gradeRoadmap, gradeCheck, gaps } = entry;
    assert.deepEqual(gradeRoadmap.periods, ['2021–22', '2022–23']);
    assert.deepEqual(entry.gradeLaw.periods, ['2018–19', '2019–20']);
    const rate = period => ministryCyclePoint(datasets, entry, period);
    const [from, to] = gradeRoadmap.periods.map(rate);
    const [lawFrom, lawTo] = [entry.cycleLaw.before, entry.cycleLaw.after].map(rate);
    const annual = Number((to.rate - from.rate).toFixed(2));
    const lawAnnual = Number((lawTo.rate - lawFrom.rate).toFixed(2));
    const cycleRank = 1 + Number(lawAnnual < annual);
    sheet.getRange('B' + row + ':R' + row).values = [[outcome, cycle, grade, group, null, null, null, null, null,
      null, null, null, null, null, null, null, gaps[0].flag]];
    const formulas = {
      F: '=' + ref(secondaryRankingSheet, 'I' + gradeRoadmap.rankRow),
      G: '=' + ref(secondaryRankingSheet, 'J' + gradeRoadmap.rankRow),
      H: '=ROUND(N' + row + '-M' + row + ',2)',
      I: '=1+COUNTIF(L' + row + ',"<"&H' + row + ')',
      J: '=' + ref(roadmapRankComparisonSheet, 'K' + row),
      K: '=' + ref(secondaryRankingSheet, 'I' + entry.gradeLaw.rankRow),
      L: '=ROUND(P' + row + '-O' + row + ',2)',
      M: '=' + from.ref, N: '=' + to.ref, O: '=' + lawFrom.ref, P: '=' + lawTo.ref,
      Q: '=' + ref(roadmapRankingCheckSheet, 'K' + gradeCheck.row),
    };
    Object.entries(formulas).forEach(([col, formula]) => { sheet.getRange(col + row).formulas = [[formula]]; });
    return { ...entry, cycleRoadmap: { annual, rank: cycleRank }, cyclePeers: 2, cycleTie: annual === lawAnnual, lawAnnual };
  });
  const end = rows.at(-1).row;
  for (const column of ['F', 'H', 'K', 'L']) sheet.getRange(column + firstRow + ':' + column + end).setNumberFormat('0.00');
  sheet.getRange('M' + firstRow + ':P' + end).setNumberFormat('0.0');
  sheet.getRange('Q' + firstRow + ':R' + end).format.fill = '#EDF0F1';
  sheet.getRange('B' + firstRow + ':R' + end).format.rowHeight = 26;
  line(sheet, end + 2, 'Sources   MEN2024-LOWER-FLOW and MEN2024-UPPER-FLOW. See the original comparison for the HCP 2026 rankings and flags.', text, 'R');
  sheet.freezePanes.freezeRows(9);
  const charts = roadmapCommonWindowExports.map(([name], i) =>
    writeChart(workbook.worksheets.getItem(name), outcomes[i], rows.filter(row => row.outcome === outcomes[i]), 'common'));
  return { rows, charts };
}

export function verifyRoadmapCommonWindow(workbook, { rows, charts }) {
  const sheet = workbook.worksheets.getItem(roadmapCommonWindowSheet);
  function verifyRate(actual, expected) {
    assert.ok(typeof actual === 'number' && Math.abs(actual - expected) < 1e-10);
  }
  rows.forEach(({ row, gradeRoadmap, gradeLaw, cycleRoadmap, versusLaw, lawAnnual, gradeCheck, gaps }) => {
    const [gradeRate, gradeRank, cycleRate, cycleRank, laterRank, gradeBenchmark, cycleBenchmark] =
      sheet.getRange('F' + row + ':L' + row).values[0];
    verifyRate(gradeRate, gradeRoadmap.annual);
    verifyRate(cycleRate, cycleRoadmap.annual);
    verifyRate(gradeBenchmark, gradeLaw.annual);
    verifyRate(cycleBenchmark, lawAnnual);
    assert.deepEqual([gradeRank, cycleRank, laterRank], [gradeRoadmap.rank, cycleRoadmap.rank, versusLaw]);
    assert.deepEqual(sheet.getRange('Q' + row + ':R' + row).values[0], [gradeCheck.flag, gaps[0].flag]);
  });
  verifyCharts(workbook, roadmapCommonWindowExports, charts, verifyRate);
}

export function writeRoadmapCommonCovid(workbook, { rows: commonRows }, gradeSensitivity, datasets) {
  const sheet = workbook.worksheets.getItem(roadmapCommonCovidSheet);
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 15, 19, 15, 11, 18, 13, 18, 13, 18, 18, 14, 14, 13, 29, 16, 16, 22, 26].forEach((width, i) => {
    sheet.getCell(0, i).format.columnWidth = width;
  });
  line(sheet, 2, 'Common-year Roadmap rankings without the 2019–20 endpoint', heading, 'S');
  line(sheet, 3, 'Roadmap   2021–22 to 2022–23 at both scopes. Original Law window   2018–19 to 2019–20 at both scopes.', text, 'S');
  line(sheet, 4, 'Strict exclusion removes the Law window. The Roadmap is the only reform left, so the strict ranks are blank.', text, 'S');
  line(sheet, 5, 'Later Law endpoint   2018–19 to 2021–22. The three-year interval still spans the pandemic and ends at the Roadmap baseline.', text, 'S');
  line(sheet, 6, 'Both scopes use the same Ministry Massar tables. Rank 1 is the lowest change in percentage points per year.', text, 'S');
  line(sheet, 7, 'A comparable 2023–24 grade endpoint is missing. The separate HCP 2026 cycle series omits 2021–22.', text, 'S');
  sheet.getRange('B9:S9').values = [['Outcome', 'Cycle', 'Grade', 'Group', 'Roadmap grade pp/yr', 'Grade original rank',
    'Roadmap cycle pp/yr', 'Cycle original rank', 'Law later grade pp/yr', 'Law later cycle pp/yr', 'Grade later rank',
    'Cycle later rank', 'Strict rank', 'Strict exclusion flag', 'Law cycle 2018–19 %', 'Law cycle 2021–22 %',
    'Later grade gap', 'HCP cycle baseline gap']];
  sheet.getRange('B9:S9').format = { ...header, wrapText: true, rowHeight: 35 };

  const rows = commonRows.map(entry => {
    const { row, outcome, cycle, grade, group, cycleRoadmap, gradeCheck, gaps } = entry;
    const gradeTest = gradeSensitivity.rows.find(test => test.outcome === outcome && test.level === grade && test.group === group);
    assert.ok(gradeTest);
    const [before, after] = gradeTest.later.periods;
    assert.equal(before, entry.gradeLaw.periods[0]);
    assert.equal(after, entry.gradeRoadmap.periods[0]);
    const [from, to] = [before, after].map(period => ministryCyclePoint(datasets, entry, period));
    const years = plotYear(after) - plotYear(before);
    assert.equal(years, gradeTest.later.years);
    const laterCycleAnnual = Number((to.rate - from.rate).toFixed(2)) / years;
    const laterCycleRank = 1 + Number(laterCycleAnnual < cycleRoadmap.annual);
    const strictFlag = 'Gap · only one eligible reform';
    sheet.getRange('B' + row + ':S' + row).values = [[outcome, cycle, grade, group, null, null, null, null, null, null,
      null, null, null, strictFlag, null, null, gradeCheck.flag, gaps[0].flag]];
    const formulas = {
      F: '=' + ref(roadmapCommonWindowSheet, 'F' + row), G: '=' + ref(roadmapCommonWindowSheet, 'G' + row),
      H: '=' + ref(roadmapCommonWindowSheet, 'H' + row), I: '=' + ref(roadmapCommonWindowSheet, 'I' + row),
      J: '=' + ref(covidSensitivitySheet, 'M' + gradeTest.row),
      K: '=ROUND(Q' + row + '-P' + row + ',2)/' + years,
      L: '=' + ref(covidSensitivitySheet, 'O' + gradeTest.row),
      M: '=1+COUNTIF(K' + row + ',"<"&H' + row + ')',
      P: '=' + from.ref, Q: '=' + to.ref,
    };
    Object.entries(formulas).forEach(([col, formula]) => { sheet.getRange(col + row).formulas = [[formula]]; });
    return { ...entry, laterGradeAnnual: gradeTest.later.annual, laterGradeRank: gradeTest.roadmapRank,
      laterCycleAnnual, laterCycleRank, strictFlag };
  });
  const end = rows.at(-1).row;
  for (const col of ['F', 'H', 'J', 'K']) sheet.getRange(col + firstRow + ':' + col + end).setNumberFormat('0.00');
  sheet.getRange('P' + firstRow + ':Q' + end).setNumberFormat('0.0');
  sheet.getRange('N' + firstRow + ':O' + end).format.fill = '#EDF0F1';
  sheet.getRange('R' + firstRow + ':S' + end).format.fill = '#EDF0F1';
  sheet.getRange('B' + firstRow + ':S' + end).format.rowHeight = 29;
  line(sheet, end + 2, 'The 2021–22 endpoint omits observations in 2019–20 and 2020–21. The ranks still describe windows that include the pandemic.', text, 'S');
  line(sheet, end + 3, 'Lower and upper secondary cycle rates are national averages. There are no matched urban or rural ranks.', text, 'S');
  sheet.freezePanes.freezeRows(9);
  const charts = roadmapCommonCovidExports.map(([name], i) =>
    writeChart(workbook.worksheets.getItem(name), outcomes[i], rows.filter(row => row.outcome === outcomes[i]), 'covid'));
  return { rows, charts };
}

export function verifyRoadmapCommonCovid(workbook, { rows, charts }) {
  const sheet = workbook.worksheets.getItem(roadmapCommonCovidSheet);
  function verifyRate(actual, expected) {
    assert.ok(typeof actual === 'number' && Math.abs(actual - expected) < 1e-10);
  }
  rows.forEach(row => {
    const [gradeRate, gradeRank, cycleRate, cycleRank, lawGrade, lawCycle, laterGrade, laterCycle, strictRank, flag] =
      sheet.getRange('F' + row.row + ':O' + row.row).values[0];
    verifyRate(gradeRate, row.gradeRoadmap.annual);
    verifyRate(cycleRate, row.cycleRoadmap.annual);
    verifyRate(lawGrade, row.laterGradeAnnual);
    verifyRate(lawCycle, row.laterCycleAnnual);
    assert.deepEqual([gradeRank, cycleRank, laterGrade, laterCycle, strictRank, flag],
      [row.gradeRoadmap.rank, row.cycleRoadmap.rank, row.laterGradeRank, row.laterCycleRank, null, row.strictFlag]);
    assert.equal(laterGrade, 1 + Number(row.laterGradeAnnual < row.gradeRoadmap.annual));
    assert.equal(laterCycle, 1 + Number(row.laterCycleAnnual < row.cycleRoadmap.annual));
  });
  verifyCharts(workbook, roadmapCommonCovidExports, charts, verifyRate);
}
