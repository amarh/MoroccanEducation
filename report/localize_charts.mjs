import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { FileBlob, SpreadsheetFile } from '@oai/artifact-tool';
import { chromium } from 'playwright';
import { comparisonExport, comparisonRange, longRunExports, longRunRange } from '../long-run-enrollment.mjs';
import { reformChartExport, reformChartRange } from '../reform-change-chart.mjs';
import { rankingLevels } from '../reform-comparisons.mjs';
import { progressionExports, progressionChartRange } from '../secondary-progression.mjs';
import { roadmapFollowupExports, roadmapFollowupRange } from '../roadmap-grade-followup.mjs';
import { roadmapCommonCovidExports, roadmapCommonWindowExports, roadmapRankComparisonRange } from '../roadmap-rank-comparison.mjs';

const bookFile = fileURLToPath(new URL('../outputs/initial/MoroccanEducation.xlsx', import.meta.url));
const targets = [
  [longRunExports.filter(([, file]) => !/^(lower|upper)-secondary/.test(file)), longRunRange],
  [[comparisonExport], comparisonRange],
  [[reformChartExport], reformChartRange],
  [[['Schools 2000–25', 'school-enrollment.png'],
    ['Master and doctorate 2018–25', 'master-and-doctorate-enrollment.png']], 'G7:N24'],
  [progressionExports.filter(([tab]) => [
    'Secondary transition', 'Upper secondary access', 'Secondary completion', 'Modeled pathway to bac', 'Bac pass rates by sex',
    'Dropout by secondary grade', 'Repetition by secondary grade', '2018 dropout by setting',
  ].includes(tab)), progressionChartRange],
  [roadmapFollowupExports, roadmapFollowupRange],
  [[...roadmapCommonWindowExports, ...roadmapCommonCovidExports], roadmapRankComparisonRange],
];

const modernTitles = new Map([
  ['school-enrollment.png', 'School enrollment, 2000–2025'],
  ['master-and-doctorate-enrollment.png', 'Master and doctorate enrollment, 2018–2025'],
]);
const translations = new Map((await fs.readFile(new URL('./chart_labels.txt', import.meta.url), 'utf8'))
  .trim().split(/\r?\n/).map(line => {
    const [key, fr, ar, ...rest] = line.split(' | ');
    assert.ok(key && fr && ar && !rest.length, line);
    return [key, { fr, ar }];
  }));
const numeric = /^[\d\s,–.]+$/;
const gapHeadings = ['Years with no plotted count', 'Years with no reported value in this series',
  'The source flags these years as revised'];
const statuses = ['Data gaps by level', 'Changes left uncalculated', 'Years with no plotted count',
  'Years with no reported value', 'Missing bars', 'Blank bars', 'The 2025–26 rates are missing', 'Gaps   ', 'Strict exclusion'];
const rankColors = new Map(rankingLevels.map(([level, color]) => [level, color]));

function translation(text, lang) {
  if (numeric.test(text)) return text;
  if (translations.has(text)) return translations.get(text)[lang];
  if (text.includes('  |  ')) return text.split('  |  ').map(part => translation(part, lang)).join(' — ');
  if (text.includes(' · ')) return text.split(' · ').map(part => translation(part, lang)).join(' · ');
  if (text.startsWith('●  ')) return '● ' + translation(text.slice(3), lang);
  for (const heading of gapHeadings) {
    if (text.startsWith(heading + '  ')) {
      return translation(heading, lang) + ' — ' + text.slice(heading.length).trim();
    }
  }
  const source = /^Source\s+([A-Z\d, -]+)$/.exec(text);
  if (source) return translation('Source', lang) + ' — ' + source[1];
  const datedReform = /^(\d{4}(?:–\d{2})?)  (.+)$/.exec(text);
  if (datedReform) return datedReform[1] + ' — ' + translation(datedReform[2], lang);
  if (text.includes('%/yr')) return text.replaceAll('%/yr', lang === 'fr' ? ' %/an' : '% سنوياً');
  assert.fail('Missing chart translation: ' + text);
}

function axisLabel(text, lang) {
  if (lang === 'ar' && / · /.test(text)) {
    // Chart ticks and legends use separate text layouts. Set the order of the
    // components explicitly while leaving Arabic letter shaping to the renderer.
    return text.split(' · ').reverse().map(part => translation(part, lang)).join(' · ');
  }
  return translation(text, lang);
}

function localizePlot(sheet, chart, lang, roadmapRanks) {
  const categories = new Set();
  const axisStyle = { typeface: 'Arial', fontSize: 14 };
  const axisSettings = axis => [axis.min, axis.max, axis.majorUnit, axis.logBase, axis.tickLabelPosition, axis.numberFormatCode];
  const scales = [axisSettings(chart.xAxis), axisSettings(chart.yAxis)];
  const legendPosition = chart.legend.position;
  chart.xAxis = { textStyle: axisStyle };
  chart.yAxis = { textStyle: axisStyle };
  if (chart.hasLegend) chart.legend = { textStyle: { ...axisStyle, fontSize: 15 } };
  assert.deepEqual([axisSettings(chart.xAxis), axisSettings(chart.yAxis)], scales, sheet.name);
  assert.equal(chart.legend.position, legendPosition, sheet.name);
  for (const series of chart.series.items) {
    series.name = axisLabel(series.name, lang);
    if (series.categoryFormula) categories.add(series.categoryFormula.split('!').at(-1));
    for (const tag of series.dataLabelOverrides.items) {
      tag.textStyle.fontSize = 13;
      const match = /^#(\d+) of (\d+)( \(tie\))?$/.exec(tag.text);
      if (!match) continue;
      const [, rank, peers, tie] = match;
      tag.text = lang === 'fr' ? `${rank}/${peers}${tie ? ' (ex æquo)' : ''}` :
        `${rank}/${peers}${tie ? ' (تعادل)' : ''}`;
    }
  }
  for (const address of categories) {
    const cells = sheet.getRange(address);
    const values = cells.values;
    if (values.some(([label]) => !numeric.test(label))) {
      cells.values = values.map(([label]) => [axisLabel(label, lang)]);
    }
  }
  if (roadmapRanks) {
    chart.yAxis.numberFormatCode = chart.yAxis.numberFormatCode.replace(' pp/yr', '');
  }
}

function chartLayout(file, range) {
  if (modernTitles.has(file)) return { plot: range, top: 0, x: 'School year', y: 'Number enrolled' };
  if (file === 'enrollment-changes-by-reform.png') {
    return { plot: 'B9:Q35', top: 8, x: 'Reform', y: 'Percent change per year' };
  }
  if (file.startsWith('roadmap-') && file.includes('-common-years')) {
    return { plot: 'B6:Q34', top: 5, x: 'Group', y: 'Percentage points per year' };
  }
  if (file.startsWith('roadmap-')) return { plot: 'B5:Q34', top: 4, x: 'School year', y: 'Rate (%)' };
  if (range === progressionChartRange) {
    const x = file === 'dropout-by-sex-and-setting-2018.png' ? 'Level' : 'Ending year';
    const y = file === 'modeled-pathway-to-baccalaureate.png' ? 'Outcomes per 100 entrants' : 'Rate (%)';
    return { plot: 'B7:Q35', top: 6, x, y };
  }
  return { plot: 'B7:Q35', top: 6, x: 'Ending year', y: 'Number enrolled' };
}

function collectRows(sheet, range) {
  return sheet.getRange(range).values.map((cells, row) => ({
    row: row + 1, labels: cells.filter(value => typeof value === 'string' && /[a-z]/i.test(value)),
  })).filter(({ labels }) => labels.length);
}

const escape = value => String(value).replace(/[&<>"']/g, ch =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
const display = value => escape(value).replace(/\d+(?:[–./]\d+)+(?:%|\b)/g, '<bdi dir="ltr">$&</bdi>');

function noteRows(rows, lang) {
  return rows.map(({ labels }) => {
    const rankKey = labels.every(label => label.startsWith('●  '));
    const alert = labels.some(label => statuses.some(status => label.startsWith(status)));
    const note = labels.map(label =>
      `<span${rankKey ? ` style="color:${rankColors.get(label.slice(3))}"` : ''}>${display(translation(label, lang))}</span>`).join('');
    return `<div class="note${alert ? ' gap' : ''}${rankKey ? ' rank-key' : ''}">${note}</div>`;
  }).join('');
}

async function renderEdition(lang, browser) {
  // Reopen for each language. Localized labels never enter the source workbook.
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(bookFile));
  const page = await browser.newPage({ viewport: { width: 1350, height: 1500 }, deviceScaleFactor: 1.4 });
  const directory = fileURLToPath(new URL(`../outputs/report/charts/${lang}/`, import.meta.url));
  await fs.mkdir(directory, { recursive: true });
  for (const [charts, range] of targets) {
    for (const [name, file] of charts) {
      const sheet = workbook.worksheets.getItem(name);
      assert.equal(sheet.charts.items.length, 1, name);
      const chart = sheet.charts.items[0];
      const layout = chartLayout(file, range);
      const rows = layout.top ? collectRows(sheet, range) : [];
      const title = rows.find(({ row }) => row === 2)?.labels[0] ?? modernTitles.get(file);
      localizePlot(sheet, chart, lang, layout.y === 'Percentage points per year');
      if (!layout.top) chart.title = '';
      const plot = await workbook.render({ sheetName: name, range: layout.plot, scale: 1.35, format: 'png', headers: false });
      const image = Buffer.from(await plot.arrayBuffer()).toString('base64');
      await page.setContent(`<!doctype html><html lang="${lang}" dir="${lang === 'ar' ? 'rtl' : 'ltr'}">
        <meta charset="utf-8"><style>
        *{box-sizing:border-box} body{margin:0;background:#fff;color:#173443;font:18px Arial,sans-serif}
        article{padding:18px 18px 14px} h1{font-size:31px;line-height:1.2;margin:3px 0 10px}
        .note{display:flex;gap:18px;padding:3px 5px;font-size:17px;line-height:1.32;color:#324b59}
        .note span{flex:1} .gap{background:#e6eeee;color:#243c47;font-weight:700}
        .rank-key{font-weight:700} .axis{color:#324b59;font-weight:700;padding:7px 6px 3px}
        .x{text-align:center;padding:2px 0 7px} img{display:block;width:100%}
        </style><article><h1>${display(translation(title, lang))}</h1>
        ${noteRows(rows.filter(({ row }) => row !== 2 && row <= layout.top), lang)}
        <div class="axis">${escape(translation(layout.y, lang))}</div>
        <img src="data:image/png;base64,${image}" alt="" dir="ltr">
        <div class="axis x">${escape(translation(layout.x, lang))}</div>
        ${noteRows(rows.filter(({ row }) => row > layout.top), lang)}</article></html>`);
      await page.locator('article').screenshot({ path: path.join(directory, file) });
    }
  }
  await page.close();
}

assert.equal(targets.reduce((count, [charts]) => count + charts.length, 0), 23);
const browser = await chromium.launch({ executablePath: process.env.CHART_CHROMIUM || undefined });
try {
  for (const lang of process.argv.slice(2).length ? process.argv.slice(2) : ['fr', 'ar']) {
    assert.ok(['fr', 'ar'].includes(lang), lang);
    await renderEdition(lang, browser);
    console.log(`Exported 23 localized report charts (${lang}).`);
  }
} finally {
  await browser.close();
}
