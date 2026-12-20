"""Selected chart data from the published MoroccanEducation workbook."""

from pathlib import Path

from docx.enum.table import WD_TABLE_DIRECTION, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent.parent
WORKBOOK = ROOT / 'outputs' / 'initial' / 'MoroccanEducation.xlsx'
LABELS = Path(__file__).with_name('statistical_labels.txt')
GAP = '—'
SEX = ('Girls', 'Boys', 'Total')
PLACES = ('Urban girls', 'Urban boys', 'Urban total', 'Rural girls', 'Rural boys', 'Rural total')
GRADES = ('Grade 7', 'Grade 8', 'Grade 9', 'Common core', 'Bac year 1', 'Bac year 2')
FIGURE_REFERENCES = ('1–4, 6–7', '1–2', '1, 5–8', '9', '10', '11', '13', '12', '14–15',
                     '16', '17–18', '18', '19', '20–23')
PERIOD = 'Period'
STATUS = 'Notes / status'


def word_element(tag, **attrs):
    marker = OxmlElement('w:' + tag)
    for name, value in attrs.items():
        marker.set(qn('w:' + name), str(value))
    return marker


class Appendix:
    def __init__(self, doc, book, language, bookmark_offset):
        self.doc = doc
        self.book = book
        self.rtl = language == 'ar'
        self.language = language
        self.bookmark_offset = bookmark_offset
        self.entries = []
        locale = {'en': 0, 'fr': 1, 'ar': 2}[language]
        self.labels = {}
        for line in LABELS.read_text(encoding='utf-8').splitlines():
            translations = line.split(' | ')
            key = translations[0]
            assert len(translations) == 3 and key not in self.labels, line
            self.labels[key] = translations[locale]

    def tr(self, keys):
        if isinstance(keys, str):
            return self.labels[keys]
        return [self.labels[key] for key in keys]

    def rows(self, sheet, start, end, first=2, last=10):
        return list(self.book[sheet].iter_rows(min_row=start, max_row=end, min_col=first,
                                               max_col=last, values_only=True))

    def number(self, value, decimals=0, signed=False):
        if value is None:
            return GAP
        result = format(value, f'{"+" if signed and value else ""},.{decimals}f').replace('-', '−')
        if self.language == 'fr':
            result = result.replace(',', '\u202f').replace('.', ',')
        return result

    def numbers(self, values, decimals=1):
        return [self.number(value, decimals) for value in values]

    def period(self, value):
        if value in (None, 'Unavailable'):
            return GAP
        return str(value).replace(' (year-end)', ' (' + self.tr('year-end') + ')').replace('Dec ', self.tr('December') + ' ')

    def table(self, title, note, sheets, headers, widths, rows, keep_on_page=False):
        number = len(self.entries) + 1
        label, anchor = f'A{number}. {self.tr(title)}', f'tab_a{number}'
        bookmark_id = self.bookmark_offset + number
        heading = self.doc.add_paragraph(style='Appendix Table Title')
        heading._p.append(word_element('bookmarkStart', id=bookmark_id, name=anchor))
        heading.add_run(label)
        heading._p.append(word_element('bookmarkEnd', id=bookmark_id))
        self.entries.append((label, anchor))
        reference = self.tr('Figures') + ' ' + FIGURE_REFERENCES[number - 1]
        explainer = self.doc.add_paragraph(reference + '. ' + self.tr(note), style='Appendix Note')
        explainer.paragraph_format.keep_with_next = True
        table = self.doc.add_table(rows=1, cols=len(headers))
        table.style = 'Light Shading Accent 1'
        table.autofit = False
        if self.rtl:
            table.table_direction = WD_TABLE_DIRECTION.RTL
        for col, width in zip(table.columns, widths, strict=True):
            col.width = Inches(width)
        header = table.rows[0]
        header._tr.get_or_add_trPr().append(word_element('tblHeader'))
        for n, values in enumerate([self.tr(headers), *rows]):
            row = header if n == 0 else table.add_row()
            row._tr.get_or_add_trPr().append(word_element('cantSplit'))
            for i, (cell, width, value) in enumerate(zip(row.cells, widths, values, strict=True)):
                cell.width = Inches(width)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                if GAP in str(value).splitlines():
                    cell._tc.get_or_add_tcPr().append(word_element('shd', fill='ECEFF0'))
                p = cell.paragraphs[0]
                p.style = self.doc.styles['Appendix Cell']
                if n == 0 or (keep_on_page and n < len(rows)):
                    p.paragraph_format.keep_with_next = True
                if i > 0 and ('\n' in str(value) or n == 0 or len(str(value)) < 16):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(str(value))
                run.bold = n == 0
                if self.rtl and n == 0:
                    run._r.get_or_add_rPr().append(word_element('bCs'))
        source = self.doc.add_paragraph(style='Appendix Note')
        source.add_run(self.tr('Workbook sheets') + ' · ' + ' / '.join(sheets))
        source.paragraph_format.space_after = Pt(7)

    def enrollment(self):
        specs = [
            ('Long run - Early schools', [
                (1912, 'protectorate', 'School network in bulletin, grades unspecified'),
                (1913, 'protectorate', 'School network in bulletin, grades unspecified'),
                (1916, 'protectorate_1916', 'French zone, primary'),
                (1916, 'protectorate_tangier_1916', 'Tangier, primary'),
                (1948, 'protectorate_french_primary', 'French zone, Muslim primary'),
                (1950, 'protectorate_french_primary', 'French zone, Muslim primary'),
                (1955, 'protectorate_spanish_moroccan', 'Spanish zone, Muslim public primary'),
            ]),
            ('Long run - Primary', [
                (1958, 'independence-early-public-school', 'Primary, public'),
                (1962, 'independence-early-public-school', 'Primary, public'),
                (1980, 'independence-primary-1973-80', 'Primary, public and private'),
                (1990, 'reform-public-schools-1980s', 'Primary, public grades 1–5'),
                (1991, 'reform-public-schools-1990s', 'Primary, public grades 1–6, rounded'),
                (1992, 'reform-all-schools-1990s', 'Primary, public and private'),
                (2000, 'reform-all-schools-1990s', 'Primary, public and private'),
            ]),
            ('Long run - Secondary total', [
                (1980, 'independence-secondary-1977-80', 'Secondary, both cycles, public and private'),
                (1990, 'reform-public-schools-1980s', 'Secondary, public grades 6–12'),
                (1991, 'reform-public-schools-1990s', 'Secondary, public grades 7–12, rounded'),
            ]),
            ('Long run - University', [
                (1980, 'independence-university-1979-80', 'Six listed universities'),
                (2000, 'reform-higher-1990s', 'Annual university register'),
            ]),
            ('Long run - Doctorate', [
                (1979, 'independence-doctorate', 'Doctorate, six listed institutions'),
                (1980, 'independence-doctorate', 'Doctorate, six listed institutions'),
                (2001, 'reform-doctoral-tracks', 'Doctorate and state doctorate'),
                (2001, 'modern-doctorate-historical', 'Historical doctorate count'),
                (2008, 'modern-doctorate-historical', 'Historical doctorate count'),
                (2018, 'modern-doctorate-historical', 'Historical doctorate count'),
            ]),
        ]
        history = []
        for sheet, points in specs:
            observations = self.rows(sheet, 41, 170, 44, 50)
            for year, dataset, coverage in points:
                hit, = [r for r in observations if r[0] == year and r[4] == dataset]
                _, period, enrolled, _, _, _, source = hit
                history.append([self.period(period), self.tr(coverage), self.number(enrolled), source])
        self.table('Selected historical enrollment counts',
                   'Coverage of the historical points varies by territory, institution and sector. The 1990–91 transfer of grade 6 changed the primary and secondary counts. Its public totals are rounded. The two 2001 doctorate points have different definitions.',
                   [sheet for sheet, _ in specs], (PERIOD, 'Level and coverage', 'Enrolled', 'Source ID'),
                   (0.85, 2.95, 0.8, 1.9), history)
        labels = ('Primary', 'Secondary (combined)', 'Lower secondary', 'Upper secondary', 'University', 'Licence', 'Master', 'Doctorate')
        missing = self.rows('Enrollment comparison', 44, 51, 2, 2)
        rows = [[self.tr(k), GAP + '  ' + r[0].split('  |  ')[1]] for k, r in zip(labels, missing, strict=True)]
        gap = self.rows('Long run - Early schools', 36, 36, 2, 2)[0][0]
        rows.append([self.tr('Early-school missing plot years:'), GAP + '  ' + gap.split('  ')[-1]])
        self.table('Years without points on the long-run comparison',
                   'Years are plotted by school-year end where applicable. Combined secondary gives way to separate cycles from 1979. The comparison also marks 13 reforms.',
                   ('Enrollment comparison', 'Long run - Early schools'), ('Level', 'Years with no plotted count'), (2.25, 4.25), rows)
        schools = 'Schools 2000–25'
        university = 'Universities 2000–25'
        degrees = 'Master and doctorate 2018–25'
        licence = 'Licence diploma 2023–25'
        school_rows = self.rows(schools, 8, 32, 2, 5)
        university_rows = dict(self.rows(university, 8, 32, 2, 3))
        degree_rows = {r[0]: r[1:] for r in self.rows(degrees, 8, 14, 2, 4)}
        licence_rows = dict(self.rows(licence, 8, 9, 2, 3))
        selected = {'2000–01', '2005–06', '2010–11', '2015–16', *degree_rows}
        rows = [[period, *self.numbers((*counts, university_rows[period], licence_rows.get(period),
                                       *degree_rows.get(period, (None, None))), 0)]
                for period, *counts in school_rows if period in selected]
        self.table('Modern enrollment by level and degree',
                   'School counts cover public and private institutions. The university column covers public universities. The Licence diploma category and the master’s and doctoral cycles overlap the university total. Earlier degree observations in other series have different coverage.',
                   (schools, university, licence, degrees),
                   (PERIOD, 'Primary', 'Lower secondary', 'Upper secondary', 'Public universities', 'Licence', 'Master', 'Doctorate'),
                   (0.78, 0.85, 0.81, 0.81, 1.0, 0.85, 0.68, 0.72), rows)

    def chronological_rates(self, sheet, title, note, headers, indices, end, decimals=1):
        rows = []
        header = self.rows(sheet, 41, 41, 2, 14)[0]
        for r in self.rows(sheet, 42, end, 2, header.index('Status') + 2):
            year, period = r[:2]
            if r[-1] is None:
                continue
            period = f'{year-1}–{str(year)[-2:]}' if period is None else str(period)
            rows.append([period, *self.numbers((r[i] for i in indices), decimals), self.tr(r[-1])])
        widths = (0.87, *((6.5 - 0.87 - 0.77) / len(headers) for _ in headers), 0.77)
        self.table(title, note, (sheet,), (PERIOD, *headers, STATUS), widths, rows)

    def progression(self):
        for sheet, title, note, headers, indices in [
            ('Secondary transition', 'Transition into upper secondary by sex and setting',
             'Figures are percentages of the preceding year’s final lower-secondary grade. Revised rows follow the HCP release used in the chart.',
             PLACES, (3, 2, 4, 6, 5, 7)),
            ('Upper secondary access', 'Net upper-secondary enrollment by sex and setting',
             'Percentages use the corresponding official-age population. The geographic breakdown uses the source’s urban and rural classification.',
             PLACES, (3, 2, 4, 6, 5, 7)),
            ('Secondary completion', 'Completion of secondary school by sex',
             'National cumulative completion rates in percent, allowing repetition. No urban–rural breakdown is available in this series.',
             ('Lower girls', 'Lower boys', 'Lower total', 'Upper girls', 'Upper boys', 'Upper total'), (3, 2, 4, 6, 5, 7)),
            ('Bac pass rates by sex', 'Baccalaureate pass rates among candidates',
             'Percent of examination candidates in all branches, by sex. The separate 2025 results by candidate status have different coverage.',
             SEX, (3, 2, 4)),
        ]:
            self.chronological_rates(sheet, title, note, headers, indices, 57)
        self.chronological_rates('Modeled pathway to bac', 'Modeled pathway to the baccalaureate',
                                 'Expected outcomes per 100 entrants to public primary. These are synthetic cohorts that allow repetition. The chart has no estimates from 2012–13 onward.',
                                 ('Finish lower secondary', 'Finish upper secondary', 'Obtain baccalaureate'), (2, 3, 4), 67, 0)

    def flows(self):
        drop = 'Dropout by secondary grade'
        repeat = 'Repetition by secondary grade'
        drop_row, = [r for r in self.rows(drop, 42, 48, 2, 22) if r[1] == '2022–23']
        repeat_row, = [r for r in self.rows(repeat, 42, 48, 2, 22) if r[1] == '2022–23']
        rows = [[self.tr(grade), *self.numbers(row[2 + 3*i + j] for row in (drop_row, repeat_row) for j in (1, 0, 2))]
                for i, grade in enumerate(GRADES)]
        self.table('Dropout and repetition by secondary grade, 2022–23',
                   'National ministry flow rates (%). The grade tables have no matched 2023–24 or 2024–25 endpoint and no breakdown by school setting.',
                   (drop, repeat), ('Stage', 'Dropout girls', 'Dropout boys', 'Dropout total',
                                    'Repetition girls', 'Repetition boys', 'Repetition total'),
                   (1.25, *((6.5 - 1.25) / 6 for _ in range(6))), rows)
        sheet = '2018 dropout by setting'
        rows = [[self.tr(r[0]), *self.numbers(r[i] for i in (1, 2, 5, 3, 4, 6))]
                for r in self.rows(sheet, 42, 45, 2, 9)]
        self.table('Public-school dropout by sex and setting, 2018',
                   'Public-school rates (%). Grade 9 has no published urban breakdown by sex in this extract. No matched breakdown is available for the final baccalaureate year.',
                   (sheet,), ('Stage', *PLACES), (1.25, *((6.5 - 1.25) / 6 for _ in range(6))), rows)
        recent, repeaters = 'Roadmap grade dropout', 'Roadmap public repeaters'
        rows = []
        for sheet, n, measure in [(recent, 47, 'Dropout'), (repeaters, 45, 'Repeater share')]:
            for period, *values, status in self.rows(sheet, 42, n, 2, 9):
                parts = period.split(' · ')
                period = ' · '.join([parts[0], *self.tr(parts[1:])])
                rows.append([self.tr(measure), period, *self.numbers(values[i] for i in (1, 2, 0, 4, 5, 3)),
                             self.tr('Council benchmark / gap by sex') if 'Council' in parts else self.tr(status)])
        self.table('Recent dropout benchmarks and public repeater shares',
                   'All values are percentages. The Council’s 2024 dropout benchmark has unverified alignment with the Ministry series. Repeater shares divide repeaters by enrolled pupils in the same year in public schools. The Ministry’s repetition flow has a different denominator.',
                   (recent, repeaters), ('Measure', PERIOD, 'Grade 9 girls', 'Grade 9 boys', 'Grade 9 total',
                                         'Bac 2 girls', 'Bac 2 boys', 'Bac 2 total', STATUS),
                   (0.8, 1.02, *(0.59 for _ in range(6)), 1.14), rows)
        rows = []
        for period, total, girls, boys, coverage in self.rows(repeaters, 50, 55, 2, 6):
            year, setting = period.split(' · ')
            rows.append([year, self.tr(setting), *self.numbers((girls, boys, total)), self.tr(coverage)])
        self.table('Public repeater shares in grade 9 by setting',
                   'Percent of same-year public enrollment. The workbook has no comparable setting breakdown for the final baccalaureate year.',
                   (repeaters,), (PERIOD, 'Setting', *SEX, STATUS), (1, 1.25, .9, .9, .9, 1.55), rows)

    def reforms(self):
        sheet = 'Reform comparisons'
        rows = []
        reform_rows = self.rows(sheet, 9, 48, 2, 19)
        assert len({row[0] for row in reform_rows}) == 13
        for reform, _, measure, before_period, before, after_period, after, *detail in reform_rows:
            rate, status, rank = detail[3], detail[4], detail[-1]
            rows.append([reform, self.tr(measure), f'{self.period(before_period)}\n{self.number(before)}',
                         f'{self.period(after_period)}\n{self.number(after)}', self.number(None if rate is None else rate*100, 2, True),
                         self.number(rank), self.tr(status)])
        self.table('Annualized enrollment comparisons around the 13 reforms',
                   'Growth is compound percent per year. Rank is within level and applies only to the workbook’s comparable rows. Qualified rates are shown as context and excluded from the ranking. A gap or coverage break suppresses the rate.',
                   (sheet, 'Reform change chart'), ('Reform', 'Measure', 'Before', 'After', '% / year', 'Rank', STATUS),
                   (.62, 1.95, 1.04, 1.04, .63, .48, .74), rows)
        self.doc.add_paragraph(self.tr('The 1957 census incorporates the former Northern zone in service counts. The 1990–91 series move grade 6 into primary. Around 2003, Licence and master’s counts are missing and the doctoral counts have different coverage.'),
                               style='Appendix Note')
        common, covid = 'Roadmap common school years', 'Roadmap common-year COVID test'
        rows = []
        for c, s in zip(self.rows(common, 10, 21, 2, 18), self.rows(covid, 10, 21, 2, 19), strict=True):
            assert c[:8] == s[:8]
            outcome, _, stage, group, grade_change, grade_rank, cycle_change, cycle_rank = c[:8]
            rows.append([*self.tr((outcome, stage, group)), self.number(grade_change, 2, True),
                         self.number(cycle_change, 2, True), f'{grade_rank} / {s[10]}', f'{cycle_rank} / {s[11]}',
                         self.tr(s[-2])])
        self.table('Roadmap common-window changes and COVID endpoint sensitivity',
                   'Roadmap changes span 2021–22 to 2022–23. Ranks compare two reforms and show the original Framework Law endpoint and the later one (2021–22). Strictly excluding its window leaves no relative rank. The later HCP cycle series omits 2021–22, and there is no comparable 2023–24 endpoint by grade or matched urban–rural ranking.',
                   (common, covid), ('Measure', 'Stage', 'Group', 'Grade pp/yr', 'Cycle pp/yr',
                                    'Grade rank first / later', 'Cycle rank first / later', 'Later grade data'),
                   (.75, .85, .67, .7, .7, .89, .89, 1.05), rows, keep_on_page=True)


def add_statistical_appendix(doc, language, link, workbook_url, bookmark_offset):
    book = load_workbook(WORKBOOK, read_only=True, data_only=True)
    try:
        appendix = Appendix(doc, book, language, bookmark_offset)
        heading = doc.add_paragraph(appendix.tr('Statistical appendix'), style='Heading 1')
        heading.paragraph_format.page_break_before = True
        p = doc.add_paragraph(appendix.tr('Selected observations from the report’s charts. Full annual series, source IDs and definitions are in the') + ' ')
        link(p._p, doc.part, appendix.tr('Excel workbook'), workbook_url)
        p.add_run('.')
        doc.add_paragraph(appendix.tr('A dash (—) marks a missing observation or a change that could not be calculated. Read the status and coverage notes before comparing figures. Zero is a reported value.'))
        appendix.enrollment()
        appendix.progression()
        appendix.flows()
        appendix.reforms()
        assert len(appendix.entries) == len(FIGURE_REFERENCES)
        return appendix.entries
    finally:
        book.close()
