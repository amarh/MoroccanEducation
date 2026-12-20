import assert from 'node:assert/strict';
import { plotYear } from './long-run-enrollment.mjs';

export const cycleRankingSheet = 'Roadmap cycle rankings';
export const cycleRankingExports = [
  ['Cycle dropout rankings', 'cycle-dropout-reform-rankings.png'],
  ['Cycle repetition rankings', 'cycle-repetition-reform-rankings.png'],
];
export const cycleRankingRange = 'A1:Q40';

const outcomes = ['Dropout', 'Repetition'];
const cycles = ['Lower secondary', 'Upper secondary'];
const groups = [['Total', 2], ['Girls', 1], ['Boys', 0]];
const windows = [
  ['2015 Strategic Vision', '2014–15', '2017–18', 'Revised endpoint'],
  ['2019 Framework Law', '2018–19', '2019–20', 'COVID-19 overlap'],
  ['2022 Roadmap', '2022–23', '2023–24', 'Within rollout · revised'],
];
const gapWindows = [
  ['2022 Roadmap · pre-rollout', '2021–22', '2023–24', 'Gap · 2021–22 baseline'],
  ['2022 Roadmap · later year', '2023–24', '2024–25', 'Gap · 2024–25 endpoint'],
];
const firstRow = 9;
const text = { font: { name: 'Helvetica Neue', size: 10, color: '#425766' }, rowHeight: 20 };
const ink = '#173443';
const title = { ...text, font: { ...text.font, size: 19, bold: true, color: ink }, rowHeight: 29 };
const header = { ...text, fill: '#E6F1EF', font: { ...text.font, bold: true, color: ink }, rowHeight: 24 };
const ref = (tab, address) => "'" + tab + "'!" + address;
const letter = index => String.fromCharCode(65 + index);

function line(sheet, row, message, style = text, lastCol = 'P') {
  const range = sheet.getRange('B' + row + ':' + lastCol + row);
  range.merge();
  range.format = style;
  sheet.getRange('B' + row).values = [[message]];
}

function prepareCycleRankings(datasets) {
  const ids = ['secondary-dropout-national', 'secondary-repetition-national'];
  let tableRow = firstRow;
  return outcomes.flatMap((outcome, oi) => {
    const data = datasets.find(dataset => dataset.id === ids[oi]);
    const firstYear = plotYear(data.rows[0][0]);
    return cycles.flatMap((cycle, ci) => groups.map(([group, si]) => {
      const column = ci * groups.length + si;
      function point(period) {
        const year = plotYear(period);
        const rate = data.rows.find(row => row[0] === period)?.[column + 1];
        if (rate == null) return null;
        return { rate, revised: data.revised.includes(year), ref: ref(data.tab, letter(3 + column) + (42 + year - firstYear)) };
      }
      function pair([reform, before, after, flag]) {
        const points = [point(before), point(after)];
        const years = plotYear(after) - plotYear(before);
        assert.ok(years > 0);
        const annual = points.includes(null) ? null : Number((points[1].rate - points[0].rate).toFixed(2)) / years;
        return { reform, before, after, flag, points, years, annual, source: data.source, row: tableRow++ };
      }
      const ranked = windows.map(pair);
      const gaps = gapWindows.map(pair);
      assert.ok(ranked.every(row => row.annual !== null));
      assert.ok(gaps.every(row => row.annual === null));
      ranked.forEach((row, i) => {
        row.rank = 1 + ranked.filter(peer => peer.annual < row.annual).length;
        row.rankWithoutCovid = i === 1 ? null :
          1 + ranked.filter((peer, j) => j !== 1 && peer.annual < row.annual).length;
      });
      return { outcome, cycle, group, ranked, gaps };
    }));
  });
}

function writeTable(sheet, comparisons) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  [2, 15, 20, 11, 29, 13, 13, 13, 13, 9, 16, 10, 17, 28, 24].forEach((width, i) => {
    sheet.getCell(0, i).format.columnWidth = width;
  });
  line(sheet, 2, 'Roadmap rankings for lower- and upper-secondary cycles', title, 'O');
  line(sheet, 3, 'Rank 1 is the lowest annualized change within each cycle, outcome and group. Ties share a rank.', text, 'O');
  line(sheet, 4, 'All rates use HCP’s 2026 edition, tables 3.9 and 3.10. R marks a revised rate as printed.', text, 'O');
  line(sheet, 5, 'The Roadmap window covers 2022–23 to 2023–24. The same edition omits the 2021–22 baseline and 2024–25 endpoint.', text, 'O');
  line(sheet, 6, 'The 2019–20 endpoint overlaps COVID-19. The second rank column drops that window from the ranking.', text, 'O');
  line(sheet, 7, 'These are national cycle averages. The source tables do not provide an urban–rural split.', text, 'O');
  sheet.getRange('B8:O8').values = [['Outcome', 'Cycle', 'Group', 'Reform window', 'Before', 'Before %', 'After', 'After %',
    'Years', 'Change pp/year', 'Rank', 'Rank excluding 2019–20', 'Flag', 'Source ID']];
  sheet.getRange('B8:O8').format = { ...header, rowHeight: 34, wrapText: true };

  comparisons.forEach(({ outcome, cycle, group, ranked, gaps }) => {
    const range = '$K$' + ranked[0].row + ':$K$' + ranked.at(-1).row;
    [...ranked, ...gaps].forEach(({ reform, before, after, points, years, annual, flag, source, row, rankWithoutCovid }) => {
      sheet.getRange('B' + row + ':O' + row).values = [[outcome, cycle, group, reform,
        before + (points[0]?.revised ? ' R' : ''), null, after + (points[1]?.revised ? ' R' : ''), null,
        years, null, null, null, flag, source]];
      for (const [i, p] of points.entries()) {
        if (p) sheet.getRange((i === 0 ? 'G' : 'I') + row).formulas = [['=' + p.ref]];
      }
      if (annual !== null) {
        sheet.getRange('K' + row).formulas = [['=ROUND(I' + row + '-G' + row + ',2)/J' + row]];
        sheet.getRange('L' + row).formulas = [['=1+COUNTIF(' + range + ',"<"&K' + row + ')']];
        if (rankWithoutCovid !== null) {
          const peer = row === ranked[0].row ? ranked[2].row : ranked[0].row;
          sheet.getRange('M' + row).formulas = [['=1+COUNTIF(K' + peer + ',"<"&K' + row + ')']];
        }
      }
      sheet.getRange('N' + row).format.fill = annual === null ? '#EDF0F1' : '#FAEACB';
    });
  });
  const end = comparisons.at(-1).gaps.at(-1).row;
  for (const column of ['G', 'I']) sheet.getRange(column + firstRow + ':' + column + end).setNumberFormat('0.0');
  sheet.getRange('K' + firstRow + ':K' + end).setNumberFormat('0.00');
  sheet.getRange('B' + firstRow + ':O' + end).format.rowHeight = 20;
  line(sheet, end + 2, 'The other 10 reform markers lack a cycle-rate pair in this edition or concern higher education. See Secondary reform coverage.', text, 'O');
  sheet.freezePanes.freezeRows(8);
}

function writeChart(sheet, outcome, comparisons) {
  sheet.showGridLines = false;
  sheet.tabColor = '#00695F';
  sheet.getRange('A:A').format.columnWidth = 2;
  sheet.getRange('B:P').format.columnWidth = 13;
  sheet.getRange('Q:Q').format.columnWidth = 2;
  line(sheet, 2, outcome + ' rankings for lower and upper secondary', title);
  line(sheet, 3, 'Percentage-point change per school year · Rank 1 is the lowest change within each cycle and group.');
  line(sheet, 4, 'HCP 2026 · Vision 2014–15 → 2017–18 · Law 2018–19 → 2019–20 · Roadmap 2022–23 → 2023–24');

  const chart = sheet.charts.add('bar', {});
  chart.setPosition('B6', 'Q34');
  chart.barOptions.direction = 'column';
  chart.barOptions.grouping = 'clustered';
  chart.displayBlanksAs = 'gap';
  chart.hasLegend = true;
  const axisText = { typeface: text.font.name, fontSize: 11 };
  chart.legend = { position: 'top', textStyle: axisText };
  chart.xAxis = { axisType: 'textAxis', tickLabelPosition: 'low', textStyle: axisText, majorGridlines: null };
  const [min, max, majorUnit] = outcome === 'Dropout' ? [-3.5, 1, 0.5] : [-12, 4, 2];
  chart.yAxis = { min, max, majorUnit, textStyle: axisText, numberFormatCode: outcome === 'Dropout' ? '0.0" pp/yr"' : '0" pp/yr"',
    numberFormatSourceLinked: false, majorGridlines: { fill: '#DFE7E7', width: 1 } };
  const start = 43;
  const end = start + comparisons.length - 1;
  sheet.getRange('B' + start + ':B' + end).values = comparisons.map(({ cycle, group }) => [cycle + ' · ' + group]);
  const colors = ['#6F52A2', '#B64A35', '#087867'];
  windows.forEach(([reform], i) => {
    const column = letter(2 + i);
    const series = chart.series.add(reform);
    series.categoryFormula = ref(sheet.name, '$B$' + start + ':$B$' + end);
    series.formula = ref(sheet.name, '$' + column + '$' + start + ':$' + column + '$' + end);
    series.fill = colors[i];
    comparisons.forEach(({ ranked }, j) => {
      const row = ranked[i];
      sheet.getRange(column + (start + j)).formulas = [['=' + ref(cycleRankingSheet, 'K' + row.row)]];
      const label = series.dataLabelOverrides.add(j);
      label.text = '#' + row.rank;
      label.textStyle.bold = true;
      label.textStyle.fontSize = 10;
      label.textStyle.color = ink;
    });
  });
  line(sheet, 35, 'Gaps   HCP 2026 omits 2021–22 and 2024–25 for these outcomes. The Roadmap bar covers one year within rollout.', header);
  line(sheet, 36, 'The 2019–20 endpoint overlaps COVID-19. The workbook also gives ranks excluding that window.');
  line(sheet, 37, 'The source marks the Roadmap rates as revised. This comparison uses a single HCP edition.');
  line(sheet, 38, 'The tables give national rates and no urban–rural split. Grade-level ranks are on separate sheets.');
  return { start, comparisons };
}

export function writeCycleRankings(workbook, datasets) {
  const comparisons = prepareCycleRankings(datasets);
  writeTable(workbook.worksheets.getItem(cycleRankingSheet), comparisons);
  const charts = cycleRankingExports.map(([name], oi) => {
    const outcome = outcomes[oi];
    return writeChart(workbook.worksheets.getItem(name), outcome, comparisons.filter(group => group.outcome === outcome));
  });
  return { comparisons, charts };
}

export function verifyCycleRankings(workbook, { comparisons, charts }) {
  function verifyValue(actual, expected) {
    if (expected === null) assert.equal(actual, null);
    else assert.ok(typeof actual === 'number' && Math.abs(actual - expected) < 1e-10);
  }
  const sheet = workbook.worksheets.getItem(cycleRankingSheet);
  comparisons.flatMap(({ ranked, gaps }) => [...ranked, ...gaps]).forEach(row => {
    verifyValue(sheet.getRange('G' + row.row).values[0][0], row.points[0]?.rate ?? null);
    verifyValue(sheet.getRange('I' + row.row).values[0][0], row.points[1]?.rate ?? null);
    verifyValue(sheet.getRange('K' + row.row).values[0][0], row.annual);
    assert.deepEqual(sheet.getRange('L' + row.row + ':N' + row.row).values[0],
      [row.rank ?? null, row.rankWithoutCovid ?? null, row.flag]);
  });
  cycleRankingExports.forEach(([name], i) => {
    const sheet = workbook.worksheets.getItem(name);
    const { start, comparisons } = charts[i];
    assert.equal(sheet.charts.items[0].series.items.length, windows.length);
    comparisons.forEach(({ ranked }, r) => ranked.forEach((row, c) =>
      verifyValue(sheet.getCell(start - 1 + r, c + 2).values[0][0], row.annual)));
  });
}
