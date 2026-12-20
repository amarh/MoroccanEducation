import assert from 'node:assert/strict';
import { flowComparisonSheet } from './secondary-reform-comparisons.mjs';
import { roadmapFollowupExports } from './roadmap-grade-followup.mjs';

export const secondaryRankingSheet = 'Secondary reform rankings';
export const roadmapRankingCheckSheet = 'Roadmap ranking check';
export const secondaryRankingExports = [
  ['Secondary dropout rankings', 'dropout-reform-rankings.png'],
  ['Secondary repetition rankings', 'repetition-reform-rankings.png'],
];
export const secondaryRankingRange = 'A1:Q40';

const firstRow = 8;
const grades = ['Grade 9', 'Bac year 2'];
const outcomes = ['Dropout', 'Repetition'];
const roadmapCoverageNotes = {
  Dropout: 'The Council benchmark has no verified alignment with the Ministry series.',
  Repetition: 'The HCP same-year repeater share differs from the Ministry repetition flow rate.',
};
const cohorts = [
  { label: 'CSEFRS public atlas', short: 'Atlas', sources: ['CSE-ATLAS-GRADE-FLOWS'], years: [1999, 2009], groups: ['Total'] },
  { label: 'Ministry grade tables', short: 'Ministry', sources: ['MEN2024-LOWER-FLOW', 'MEN2024-UPPER-FLOW'],
    years: [2019, 2022], groups: ['Total', 'Girls', 'Boys'] },
];
const reformLabels = {
  1999: '1999 Charter', 2009: '2009 Emergency Programme', 2015: '2015 Strategic Vision',
  2019: '2019 Framework Law', 2022: '2022 Roadmap',
};
const colors = ['#356F9D', '#6F52A2', '#B64A35', '#087867'];
const text = { font: { name: 'Helvetica Neue', size: 10, color: '#425766' }, rowHeight: 20 };
const ink = '#173443';
const heading = { ...text, font: { ...text.font, size: 19, bold: true, color: ink }, rowHeight: 30 };
const header = { ...text, fill: '#E6F1EF', font: { ...text.font, bold: true, color: ink }, rowHeight: 24 };

function line(sheet, row, content, style = text, lastColumn = 'P') {
  const range = sheet.getRange('B' + row + ':' + lastColumn + row);
  range.merge();
  range.format = style;
  sheet.getRange('B' + row).values = [[content]];
}

function collectRankings(flowRows) {
  const rows = flowRows.map((row, index) => ({ ...row, sourceRow: 7 + index }))
    .filter(row => row.scope !== 'National cycles' && row.scope !== 'Oriental cycles');
  const ranked = outcomes.flatMap(outcome => cohorts.flatMap(cohort => grades.flatMap(level =>
    cohort.groups.map(group => {
      const pairs = rows.filter(row => row.outcome === outcome && row.level === level && row.group === group &&
        row.annual !== null && cohort.years.includes(row.year) &&
        row.points.every(point => cohort.sources.includes(point.source)));
      assert.deepEqual(pairs.map(row => row.year).sort(), cohort.years);
      const groupRows = pairs.sort((a, b) => a.annual - b.annual);
      return { outcome, cohort, level, group, rows: groupRows.map(row => ({ ...row, rank: 1 +
        groupRows.filter(peer => peer.annual < row.annual).length })) };
    }),
  )));
  const rankedSourceRows = new Set(ranked.flatMap(group => group.rows.map(row => row.sourceRow)));
  const excluded = rows.filter(row => !rankedSourceRows.has(row.sourceRow));
  return { ranked, excluded };
}

function writeRankingTable(sheet, ranked, excluded) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 27, 16, 15, 12, 28, 13, 13, 15, 10, 27, 43].forEach((width, index) => {
    sheet.getCell(0, index).format.columnWidth = width;
  });
  line(sheet, 2, 'Secondary reform rankings by annualized change', heading, 'L');
  line(sheet, 3, 'Rank 1 is the lowest change in percentage points per year within the same publication, grade, outcome and group.', text, 'L');
  line(sheet, 4, 'The CSEFRS public atlas gives grade totals only. The Ministry grade series gives totals, girls and boys.', text, 'L');
  line(sheet, 5, 'The 2019 endpoint overlaps COVID-19. The 2022 endpoint measures early rollout. Both use the same Ministry grade series.', text, 'L');
  line(sheet, 6, 'See Roadmap ranking check for newer observations and gaps after the last comparable Ministry grade year.', text, 'L');
  const labels = [['Source series', 'Outcome', 'Grade', 'Group', 'Reform', 'Before', 'After', 'Change pp/year', 'Rank', 'Flag', 'Ranking note']];
  sheet.getRange('B7:L7').values = labels;
  sheet.getRange('B7:L7').format = header;

  function writeRow(row, n, source, status) {
    sheet.getRange('B' + n + ':L' + n).values = [[source, row.outcome, row.level, row.group, reformLabels[row.year],
      ...row.periods, null, null, row.flag, status]];
    if (row.annual !== null) sheet.getRange('I' + n).formulas = [["='" + flowComparisonSheet + "'!M" + row.sourceRow]];
    sheet.getRange('I' + n).setNumberFormat('0.00');
    if (row.flag === 'Gap') sheet.getRange('K' + n).format.fill = '#EDF0F1';
    else if (row.flag !== 'Matched series') sheet.getRange('K' + n).format.fill = '#FAEACB';
  }

  let n = firstRow;
  ranked.forEach(group => {
    const start = n;
    const range = '$I$' + start + ':$I$' + (start + group.rows.length - 1);
    group.rows.forEach(row => {
      row.rankRow = n;
      writeRow(row, n, group.cohort.label, 'Ranked within source series');
      sheet.getRange('J' + n).formulas = [['=1+COUNTIF(' + range + ',"<"&I' + n + ')']];
      sheet.getRange('J' + n).format.fill = '#E6F1EF';
      n++;
    });
  });
  line(sheet, n++, 'Unranked national grade observations', header, 'L');
  excluded.forEach(row => {
    const gap = row.annual === null;
    writeRow(row, n++, row.year === 2015 ? 'CSEFRS territorial atlas' : 'Ministry monograph',
      gap ? 'Missing matched grade rates' : 'No second reform in this series');
  });
  line(sheet, n + 1, 'Secondary reform coverage lists all 13 markers. National grade pairs by urban or rural area are missing.', text, 'L');
  line(sheet, n + 2, 'See COVID ranking sensitivity for results after excluding or replacing the 2019–20 endpoint.', text, 'L');
  sheet.freezePanes.freezeRows(7);
  return n - excluded.length;
}

function writeRankingChart(sheet, outcome, groups) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 14;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  line(sheet, 2, outcome + ' rankings in grade 9 and bac year 2', heading);
  line(sheet, 3, 'Percentage-point change per school year. Rank 1 is the lowest change within each grade, group and source series.');
  line(sheet, 4, 'Atlas = CSEFRS public-school grades, totals only. Ministry = grade tables, totals and sex breakdowns.');
  line(sheet, 5, 'Roadmap ranked window   2021–22 to 2022–23. Later comparable rank unavailable. ' + roadmapCoverageNotes[outcome],
    { ...text, fill: '#EDF0F1' });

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
  const end = start + groups.length - 1;
  sheet.getRange('B' + start + ':B' + end).values = groups.map(({ cohort, level, group }) =>
    [cohort.short + ' · ' + level + (cohort.short === 'Atlas' ? '' : ' · ' + group)]);
  const years = cohorts.flatMap(cohort => cohort.years);
  const expected = groups.map(() => years.map(() => null));
  years.forEach((year, j) => {
    const col = String.fromCharCode(67 + j);
    const series = chart.series.add(reformLabels[year]);
    series.categoryFormula = "'" + sheet.name + "'!$B$" + start + ':$B$' + end;
    series.formula = "'" + sheet.name + "'!$" + col + '$' + start + ':$' + col + '$' + end;
    series.fill = colors[j];
    groups.forEach(({ rows }, i) => {
      const row = rows.find(row => row.year === year);
      if (!row) return;
      sheet.getRange(col + (start + i)).formulas = [["='" + secondaryRankingSheet + "'!I" + row.rankRow]];
      expected[i][j] = row.annual;
      const label = series.dataLabelOverrides.add(i);
      label.text = '#' + row.rank;
      label.textStyle.bold = true;
      label.textStyle.fontSize = 10;
      label.textStyle.color = ink;
    });
  });
  line(sheet, 35, 'Unranked   2015 Strategic Vision has no second reform in its grade dropout series. Its grade repetition pair is missing.', header);
  line(sheet, 36, 'The 2009 monograph provides sex breakouts. A second reform in that series is missing, so those rates stay unranked.');
  line(sheet, 37, 'No eligible grade comparisons   1957, 1963, 1985, 1990–91, 1997, 2000, 2003 and 2008.');
  line(sheet, 38, 'The Charter baseline is at rollout. The 2019 endpoint overlaps COVID-19 and the 2022 endpoint measures early rollout.');
  line(sheet, 39, 'National grade pairs by urban or rural area are missing. See Secondary reform coverage for all gap flags.');
  return { start, expected };
}

export function writeSecondaryRankings(workbook, flowRows) {
  const { ranked, excluded } = collectRankings(flowRows);
  const excludedStart = writeRankingTable(workbook.worksheets.getItem(secondaryRankingSheet), ranked, excluded);
  const charts = secondaryRankingExports.map(([name], index) => {
    const outcome = outcomes[index];
    return writeRankingChart(workbook.worksheets.getItem(name), outcome, ranked.filter(group => group.outcome === outcome));
  });
  return { ranked, excluded, excludedStart, charts };
}

export function verifySecondaryRankings(workbook, { ranked, excluded, excludedStart, charts }) {
  const sheet = workbook.worksheets.getItem(secondaryRankingSheet);
  ranked.flatMap(group => group.rows).forEach(row => {
    assert.equal(sheet.getRange('J' + row.rankRow).values[0][0], row.rank);
    assert.equal(sheet.getRange('K' + row.rankRow).values[0][0], row.flag);
  });
  excluded.forEach((row, index) => {
    assert.equal(sheet.getRange('J' + (excludedStart + index)).values[0][0], null);
    assert.equal(sheet.getRange('K' + (excludedStart + index)).values[0][0], row.flag);
  });
  secondaryRankingExports.forEach(([name], index) => {
    const graph = workbook.worksheets.getItem(name);
    const { start, expected } = charts[index];
    assert.equal(graph.charts.items[0].series.items.length, expected[0].length);
    const actual = graph.getRangeByIndexes(start - 1, 2, expected.length, expected[0].length).values;
    expected.forEach((row, i) => row.forEach((value, j) => {
      if (value === null) assert.equal(actual[i][j], null);
      else assert.ok(typeof actual[i][j] === 'number' && Math.abs(actual[i][j] - value) < 1e-10);
    }));
  });
}

export function writeRoadmapRankingCheck(workbook, { ranked }, followup) {
  const sheet = workbook.worksheets.getItem(roadmapRankingCheckSheet);
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 16, 16, 12, 13, 13, 17, 12, 20, 16, 21, 17, 15, 69].forEach((width, index) => {
    sheet.getCell(0, index).format.columnWidth = width;
  });
  line(sheet, 2, 'Roadmap ranking check with newer grade data', heading, 'N');
  line(sheet, 3, 'The existing rank compares the Roadmap with the 2019 Framework Law within the original Ministry grade series.', text, 'N');
  line(sheet, 4, 'A rank after 2022–23 requires a later grade flow rate for the same population, outcome and group.', text, 'N');
  line(sheet, 5, 'The follow-up rates shown here are evidence checks. Blank extended changes and ranks mark the comparable-data gap.', text, 'N');
  line(sheet, 6, 'The original 2019 endpoint overlaps COVID-19. See COVID ranking sensitivity for the alternative endpoint test.', text, 'N');
  sheet.getRange('B7:N7').values = [['Outcome', 'Grade', 'Group', 'Before', 'Last comparable',
    'Ranked pp/year', 'Existing rank', 'New evidence period', 'Follow-up %', 'Eligibility flag', 'Extended pp/year',
    'Extended rank', 'Coverage note']];
  sheet.getRange('B7:N7').format = { ...header, rowHeight: 34, wrapText: true };

  const checks = ranked.filter(group => group.cohort.short === 'Ministry').map((group, index) => {
    const { outcome, level, group: sex } = group;
    const roadmap = group.rows.find(row => row.year === 2022);
    assert.ok(roadmap);
    const outcomeIndex = outcomes.indexOf(outcome);
    const { start, records } = followup[outcomeIndex];
    const evidenceIndex = records.findLastIndex(record => record.entries.some(entry => entry !== null));
    assert.ok(evidenceIndex >= 0);
    const evidence = records[evidenceIndex];
    const seriesIndex = grades.indexOf(level) * 3 + group.cohort.groups.indexOf(sex);
    const entry = evidence.entries[seriesIndex];
    const coverage = entry ? roadmapCoverageNotes[outcome] : 'The Council’s grade dropout rates by sex are missing.';
    const flag = entry ? 'Coverage gap' : 'Data gap';
    const row = 8 + index;
    const evidenceColumn = String.fromCharCode(67 + seriesIndex);
    sheet.getRange('B' + row + ':N' + row).values = [[outcome, level, sex, ...roadmap.periods, null, null,
      evidence.label, null, flag, null, null, coverage]];
    sheet.getRange('G' + row).formulas = [["='" + secondaryRankingSheet + "'!I" + roadmap.rankRow]];
    sheet.getRange('H' + row).formulas = [["='" + secondaryRankingSheet + "'!J" + roadmap.rankRow]];
    if (entry) sheet.getRange('J' + row).formulas = [["='" + roadmapFollowupExports[outcomeIndex][0] +
      "'!" + evidenceColumn + (start + evidenceIndex)]];
    return { row, roadmap, rate: entry?.rate ?? null, flag };
  });
  assert.equal(checks.length, 12);
  const end = checks.at(-1).row;
  sheet.getRange('G8:G' + end).setNumberFormat('0.00');
  sheet.getRange('J8:J' + end).setNumberFormat('0.0"%"');
  sheet.getRange('K8:M' + end).format.fill = '#EDF0F1';
  sheet.getRange('N8:N' + end).format.wrapText = true;
  sheet.getRange('B8:N' + end).format.rowHeight = 29;
  line(sheet, end + 2, 'Whole-cycle rates and grade 9 repeater shares by school setting remain in their own tables. See Secondary reform coverage for all 13 markers.', text, 'N');
  sheet.freezePanes.freezeRows(7);
  return checks;
}

export function verifyRoadmapRankingCheck(workbook, checks) {
  const sheet = workbook.worksheets.getItem(roadmapRankingCheckSheet);
  checks.forEach(({ row, roadmap, rate, flag }) => {
    const [annual, rank, , followupRate, actualFlag, extendedChange, extendedRank] = sheet.getRange('G' + row + ':M' + row).values[0];
    assert.ok(typeof annual === 'number' && Math.abs(annual - roadmap.annual) < 1e-10);
    assert.deepEqual([rank, actualFlag, extendedChange, extendedRank], [roadmap.rank, flag, null, null]);
    if (rate === null) assert.equal(followupRate, null);
    else assert.ok(typeof followupRate === 'number' && Math.abs(followupRate - rate) < 1e-9);
  });
}
