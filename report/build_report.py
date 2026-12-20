"""Rebuild the three editable reports from the project text and charts."""
import json
from pathlib import Path
import re
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import nsmap, qn
from docx.shared import Inches, Pt, RGBColor
from lxml import etree
from PIL import Image
from statistical_appendix import add_statistical_appendix

ROOT = Path(__file__).resolve().parent.parent
WEB = 'https://github.com/amarh/MoroccanEducation/blob/main/'
OUTPUT = ROOT / 'outputs' / 'report'
CONTENT = ROOT / 'report'
STEMS = {'en': 'Education-in-Morocco-1912-2025-EN',
         'fr': 'Education-au-Maroc-1912-2025-FR',
         'ar': 'Education-in-Morocco-1912-2025-AR'}
FIGURE = {
    'all': ('1912-2025', 'enrollment-all-levels'),
    'early': ('1912-2025', 'early-school-enrollment'),
    'primary': ('1912-2025', 'primary-enrollment'),
    'secondary': ('1912-2025', 'secondary-enrollment'),
    'schools': ('2000-2025', 'school-enrollment'),
    'universities': ('1912-2025', 'university-enrollment'),
    'doctorate': ('1912-2025', 'doctoral-enrollment'),
    'degrees': ('2000-2025', 'master-and-doctorate-enrollment'),
    **{key: ('secondary-progression', filename) for key, filename in {
        'transition': 'lower-to-upper-secondary', 'access': 'upper-secondary-access',
        'completion': 'secondary-completion', 'pathway': 'modeled-pathway-to-baccalaureate',
        'bac': 'baccalaureate-pass-rates-by-sex', 'dropgrade': 'dropout-by-grade',
        'repeatgrade': 'repetition-by-grade', 'setting': 'dropout-by-sex-and-setting-2018',
        'recentdrop': 'roadmap-grade-dropout-follow-up', 'recentrepeat': 'roadmap-public-repeaters-follow-up',
        'commondrop': 'roadmap-dropout-common-years', 'commonrepeat': 'roadmap-repetition-common-years',
        'coviddrop': 'roadmap-dropout-common-years-covid', 'covidrepeat': 'roadmap-repetition-common-years-covid',
    }.items()},
    'reforms': ('1912-2025', 'enrollment-changes-by-reform'),
}
HCP = 'https://www.hcp.ma/file/248623/'
MINISTRY = 'https://fr.scribd.com/document/742518366/Indicateurs-2023-2024-Doc'
SOURCES = {
    'project': [('MoroccanEducation, Excel workbook and source register', WEB + 'outputs/initial/MoroccanEducation.xlsx'),
                ('Project chart index', WEB + 'README.md')],
    'policy': [('Ministère de l’Éducation nationale, Référentiels stratégiques',
                'https://www.men.gov.ma/fr/r%C3%A9f%C3%A9rentiels-strat%C3%A9giques'),
               ('UNESCO, Global Education Monitoring Report, Morocco case study',
                'https://www.unesco.org/gem-report/en/2026-gem-report-country-case-studies/morocco'),
               ('World Bank, Morocco’s Pioneer Schools',
                'https://www.worldbank.org/en/news/feature/2026/05/21/morocco-s-pioneer-schools-advancing-improved-student-learning')],
    'international': [('United Nations, Sustainable Development Goal 4', 'https://sdgs.un.org/goals/goal4'),
                      ('OECD, PISA 2025, Morocco student performance',
                       'https://gpseducation.oecd.org/CountryProfile?primaryCountry=MAR&topic=PI'),
                      ('UNESCO, Global Education Monitoring Report, Morocco case study',
                       'https://www.unesco.org/gem-report/en/2026-gem-report-country-case-studies/morocco')],
    'method': [('MoroccanEducation, source register', WEB + 'data/sources.json'),
               ('UNESCO UIS, SDG 4 profile and education structure, Morocco',
                'https://download.uis.unesco.org/SDG4/SDG4-Profile-Morocco.pdf#page=1')],
    'colonial': [('MoroccanEducation, Protectorate extracts and archival table locators', WEB + 'context/protectorate-enrollment.md')],
    'independence': [('MoroccanEducation, post-independence enrollment sources and historical benchmarks', WEB + 'context/independence-enrollment.md'),
                     ('World Bank, Building Human Capital: Morocco, historical context',
                      'https://documents1.worldbank.org/curated/en/343551595404101570/pdf/Building-Human-Capital-Lessons-from-Country-Experiences-Morocco.pdf#page=25')],
    'basic': [('MoroccanEducation, enrollment sources, 1980–2000', WEB + 'context/enrollment-1980-2000.md'),
              ('World Bank, basic education project appraisal, grade 6 transfer',
               'https://documents1.worldbank.org/curated/en/147691468324566502/pdf/multi-page.pdf#page=11')],
    'modern': [('MoroccanEducation, modern enrollment counts and source revisions, 2000–2025', WEB + 'context/enrollment-2000-2025.md')],
    'university': [('MoroccanEducation, university and degree enrollment, 2000–2025', WEB + 'context/enrollment-2000-2025.md'),
                   ('CSEFRS, L’enseignement supérieur au Maroc, open-admission programmes',
                    'https://www.csefrs.ma/wp-content/uploads/2018/10/Rapport-Enseignement-sup--rieur-Fr-03-10.pdf'),
                   ('CSEFRS, doctoral reforms and research',
                    'https://www.csefrs.ma/wp-content/uploads/2022/04/Rapport-Recherche-S-au-Maroc-FR-VF.pdf#page=39')],
    'transition': [('HCP, Les indicateurs sociaux du Maroc, 2026, table 3.32', HCP + '#page=136'),
                   ('Ministère de l’Éducation nationale, Glossaire des indicateurs, transition',
                    'https://www.etakhtit.com/wp-content/uploads/2022/02/Glossaire-des-indicateurs-2022-Version-05-01-2022.pdf#page=57')],
    'access': [('HCP, Les indicateurs sociaux du Maroc, 2026, table 3.39', HCP + '#page=140'),
               ('HCP, Les indicateurs sociaux du Maroc, 2026, table 3.7', HCP + '#page=122')],
    'summaryaccess': [('HCP, Les indicateurs sociaux du Maroc, 2026, tables 3.7 and 3.39', HCP + '#page=140'),
                      ('Ministère de l’Éducation nationale, Indicateurs de l’éducation 2018–2024, pp. 45, 66', MINISTRY)],
    'bac': [('CSEFRS, Atlas graphique, table 18', 'https://www.csefrs.ma/wp-content/uploads/2017/10/ATLAS_Graphique.pdf#page=38'),
            ('HCP, Les indicateurs sociaux du Maroc, 2026, table 3.43', HCP + '#page=142'),
            ('Ministère de l’Éducation nationale, baccalauréat 2025, résultats finaux',
             'https://pw.men.gov.ma/sites/default/files/publication_docs/77-CPBAC2025.pdf#page=1')],
    'flows': [('Ministère de l’Éducation nationale, Indicateurs de l’éducation 2018–2024, pp. 45, 66', MINISTRY)],
    'territory': [('CSEFRS, Atlas territorial de l’abandon scolaire, pp. 16–17',
                   'https://www.csefrs.ma/wp-content/uploads/2019/12/ATLAS-TERRITORIAL-DE-LABANDON-SCOLAIRE-18-12-web.pdf#page=18'),
                  ('UNICEF and INE-CSEFRS, Morocco out-of-school children study, table 2.13',
                   'https://www.unicef.org/mena/media/6576/file/Morocco%20Country%20Report%20on%20OOSC_FR.pdf%20.pdf#page=35'),
                  ('MoroccanEducation, Oriental yearbook comparisons and data sources', WEB + 'context/secondary-dropout-reforms.md#urban-and-rural-comparisons')],
    'recent': [('CSEFRS, Cadre de performance, p. 59',
                'https://www.csefrs.ma/wp-content/uploads/woocommerce_uploads/2026/06/Web-Cadre-de-performance-du-suivi-de-la-Vision-2015-2025.pdf#page=59'),
               ('MoroccanEducation, Roadmap follow-up and HCP yearbook locators', WEB + 'context/roadmap-grade-followup.md')],
    'enrollreform': [('MoroccanEducation, national enrollment benchmarks and coverage filter', WEB + 'context/reform-change-analysis.md')],
    'schoolreform': [('Ministère de l’Éducation nationale, Monographie de l’éducation 2008–2013, pp. 24–25, 36–37',
                      'https://www.scribd.com/document/847942401/Monog2008-13-Partie1'),
                     ('CSEFRS, Atlas graphique, tables 16 and 17',
                      'https://www.csefrs.ma/wp-content/uploads/2017/10/ATLAS_Graphique.pdf#page=37')],
    'roadmap': [('MoroccanEducation, matched Roadmap windows and COVID endpoint sensitivity', WEB + 'context/roadmap-cycle-vs-grade.md'),
                ('Ministère de l’Éducation nationale, Indicateurs de l’éducation 2018–2024, pp. 45, 66', MINISTRY),
                ('HCP, Les indicateurs sociaux du Maroc, 2026, tables 3.9 and 3.10', HCP + '#page=124')],
    'roadmapsummary': [('MoroccanEducation, matched Roadmap windows and COVID endpoint sensitivity',
                        WEB + 'context/roadmap-cycle-vs-grade.md')],
}


def make_element(tag, **attrs):
    element = OxmlElement('w:' + tag)
    for name, value in attrs.items():
        element.set(qn('w:' + name), str(value))
    return element


def link(parent, owner, label, url):
    element = make_element('hyperlink')
    element.set(qn('r:id'), owner.relate_to(url, RT.HYPERLINK, is_external=True))
    run = make_element('r')
    properties = make_element('rPr')
    properties.append(make_element('color', val='174F73'))
    properties.append(make_element('u', val='single'))
    run.append(properties)
    text = make_element('t')
    text.text = label
    run.append(text)
    element.append(run)
    parent.append(element)


class Notes:
    def __init__(self, doc, rtl):
        self.root = OxmlElement('w:footnotes', nsdecls={'w': nsmap['w'], 'r': nsmap['r']})
        self.part = Part(PackURI('/word/footnotes.xml'),
                         'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
                         b'', doc.part.package)
        doc.part.relate_to(self.part, RT.FOOTNOTES)
        self.n = 0
        self.rtl = rtl
        for ident, kind in [(-1, 'separator'), (0, 'continuationSeparator')]:
            note = make_element('footnote', id=ident, type=kind)
            p, run = make_element('p'), make_element('r')
            run.append(make_element(kind))
            p.append(run)
            note.append(p)
            self.root.append(note)

    def add(self, paragraph, key):
        self.n += 1
        reference = paragraph.add_run()
        reference.font.superscript = True
        reference._r.append(make_element('footnoteReference', id=self.n))
        note = make_element('footnote', id=self.n)
        p = make_element('p')
        fmt = make_element('pPr')
        fmt.append(make_element('pStyle', val='FootnoteText'))
        p.append(fmt)
        run = make_element('r')
        properties = make_element('rPr')
        properties.append(make_element('vertAlign', val='superscript'))
        run.append(properties)
        run.append(make_element('footnoteRef'))
        p.append(run)
        for i, (label, url) in enumerate(SOURCES[key]):
            run = make_element('r')
            text = make_element('t')
            text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            text.text = ' ' if i == 0 else '. '
            run.append(text)
            p.append(run)
            link(p, self.part, label, url)
        note.append(p)
        self.root.append(note)

    def finish(self):
        self.part._blob = etree.tostring(self.root, encoding='UTF-8', xml_declaration=True, standalone=True)


def field(paragraph, instruction):
    for kind in ('begin', 'instruction', 'end'):
        run = paragraph.add_run()
        if kind == 'instruction':
            code = make_element('instrText')
            code.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            code.text = ' ' + instruction + ' '
        else:
            code = make_element('fldChar', fldCharType=kind)
        run._r.append(code)


def add_index_entry(paragraph, label, anchor):
    jump = make_element('hyperlink', anchor=anchor)
    run = make_element('r')
    text = make_element('t')
    text.text = label
    run.append(text)
    jump.append(run)
    paragraph._p.append(jump)
    paragraph.add_run().add_tab()
    field(paragraph, fr'PAGEREF {anchor} \h')


def add_indexes(doc, language, figure_label, titles, figure_order):
    contents, figures = {
        'en': ('Table of contents', 'List of figures'),
        'fr': ('Table des matières', 'Liste des figures'),
        'ar': ('جدول المحتويات', 'قائمة الأشكال'),
    }[language]
    heading = doc.add_paragraph(contents, style='Index Heading')
    heading.paragraph_format.page_break_before = True
    field(doc.add_paragraph(style='TOC 1'), r'TOC \o "1-2" \h \z')
    heading = doc.add_paragraph(figures, style='Heading 1')
    heading.paragraph_format.page_break_before = True
    for number, key in enumerate(figure_order, start=1):
        add_index_entry(doc.add_paragraph(style='TOC 1'), f'{figure_label} {number}. {titles[key]}', 'fig_' + key)


def add_statistical_table_index(introduction, language, entries):
    title = {
        'en': 'List of statistical appendix tables',
        'fr': 'Liste des tableaux de l’annexe statistique',
        'ar': 'قائمة جداول الملحق الإحصائي',
    }[language]
    heading = introduction.insert_paragraph_before(title, style='Heading 1')
    heading.paragraph_format.page_break_before = True
    for label, anchor in entries:
        add_index_entry(introduction.insert_paragraph_before(style='TOC 1'), label, anchor)


def add_reform_timeline(doc, language):
    locale = {'en': 0, 'fr': 1, 'ar': 2}[language]
    title, early, recent, intro = (
        ('Timeline of education reforms, 1912–2025', '1912–1999. From the Protectorate to the National Charter',
         '2000–2025. Laws, programmes and implementation',
         'The timeline includes the 13 reform markers in Figure 1, alongside historical milestones and subsequent measures. Each date marks adoption, promulgation or implementation as described.'),
        ('Chronologie des réformes de l’éducation, 1912–2025', '1912–1999. Du Protectorat à la Charte nationale',
         '2000–2025. Lois, programmes et mise en œuvre',
         'Cette chronologie reprend les 13 jalons de réforme de la figure 1 et présente des repères historiques ainsi que des mesures ultérieures. Les dates renvoient à l’adoption, à la promulgation ou à la mise en œuvre selon le cas.'),
        ('التسلسل الزمني لإصلاحات التعليم من 1912 إلى 2025', 'من 1912 إلى 1999، من عهد الحماية إلى الميثاق الوطني',
         'من 2000 إلى 2025، القوانين والبرامج وتنفيذها',
         'يضم هذا التسلسل الإصلاحات الثلاثة عشر المشار إليها في الشكل الأول، إلى جانب محطات تاريخية وتدابير لاحقة. وتواريخ الأحداث هي تواريخ الاعتماد أو الإصدار أو التنفيذ بحسب الحالة.'),
    )[locale]
    heading = doc.add_paragraph(title, style='Heading 1')
    heading.paragraph_format.page_break_before = True
    doc.add_paragraph(intro)
    doc.add_paragraph(early, style='Timeline Period')
    for line in (CONTENT / 'reform_timeline.txt').read_text(encoding='utf-8-sig').splitlines():
        marker, en, fr, ar, url, source_en, source_fr, source_ar, *texts = line.split(' | ')
        assert len(texts) == 3
        if marker == '2000':
            heading = doc.add_paragraph(recent, style='Timeline Period')
            heading.paragraph_format.page_break_before = True
        date = (en, fr, ar)[locale]
        label, description = texts[locale].split('. ', 1)
        para = doc.add_paragraph(style='Timeline Entry')
        run = para.add_run(f'{date} · {label}')
        run.bold = True
        if language == 'ar':
            run._r.get_or_add_rPr().append(make_element('bCs'))
        run.add_break()
        para.add_run(description + ' ')
        link(para._p, doc.part, (source_en, source_fr, source_ar)[locale], url)


def add_glossary(doc, language):
    locale = {'en': 0, 'fr': 1, 'ar': 2}[language]
    title, education, statistics, acronyms, guides = (
        ('Glossary', 'Education terms', 'Statistical indicators and comparisons', 'Acronyms and institutions', 'Definition guides'),
        ('Glossaire', 'Termes de l’éducation', 'Indicateurs statistiques et comparaisons', 'Sigles et institutions', 'Guides de référence'),
        ('المسرد', 'مصطلحات التعليم', 'المؤشرات الإحصائية والمقارنات', 'الاختصارات والمؤسسات', 'مراجع التعريفات'),
    )[locale]
    headings = {'education': education, 'statistics': statistics, 'acronyms': acronyms}
    heading = doc.add_paragraph(title, style='Heading 1')
    heading.paragraph_format.page_break_before = True
    group = None
    for row in (CONTENT / 'glossary.txt').read_text(encoding='utf-8-sig').splitlines():
        category, *entries = row.split(' | ')
        assert len(entries) == 6
        if category != group:
            doc.add_paragraph(headings[category], style='Heading 2')
            group = category
        term, meaning = entries[2*locale:2*locale+2]
        p = doc.add_paragraph(style='Glossary Entry')
        run = p.add_run(term + '. ')
        run.bold = True
        if language == 'ar':
            run._r.get_or_add_rPr().append(make_element('bCs'))
        p.add_run(meaning)
    references = [
        (('Moroccan ministry indicator glossary', 'Glossaire des indicateurs du ministère marocain', 'معجم المؤشرات للوزارة المغربية'),
         SOURCES['transition'][1][1]),
        (('HCP social indicators', 'Indicateurs sociaux du HCP', 'المؤشرات الاجتماعية للمندوبية السامية للتخطيط'),
         HCP + '#page=116'),
        (('UNESCO Institute for Statistics glossary', 'Glossaire de l’Institut de statistique de l’UNESCO', 'مسرد معهد اليونسكو للإحصاء'),
         'https://databrowser.uis.unesco.org/resources/glossary'),
    ]
    p = doc.add_paragraph(style='Glossary Entry')
    p.add_run(guides + '. ')
    for i, (labels, url) in enumerate(references):
        if i:
            p.add_run(' · ')
        link(p._p, doc.part, labels[locale], url)


def add_bibliography(doc, language):
    title, intro, register, archive, national, international = {
        'en': ('Bibliography', 'The publications below support the report’s historical series, indicators and reform analysis. Table locators and additional sources are available in the ',
               'project source register', 'Archival and historical sources', 'Moroccan national sources', 'International sources'),
        'fr': ('Bibliographie', 'Les publications ci-dessous documentent les séries historiques, les indicateurs et l’analyse des réformes. Les références aux tableaux et les sources complémentaires figurent dans le ',
               'registre des sources du projet', 'Sources d’archives et publications historiques', 'Sources nationales marocaines', 'Sources internationales'),
        'ar': ('المراجع', 'تستند السلاسل التاريخية والمؤشرات وتحليلات الإصلاحات إلى المنشورات أدناه. وترد مواضع الجداول والمصادر الإضافية في ',
               'سجل مصادر المشروع', 'المصادر الأرشيفية والمنشورات التاريخية', 'المصادر الوطنية المغربية', 'المصادر الدولية'),
    }[language]
    headings = {'archive': archive, 'national': national, 'international': international}
    edition_labels = {
        'en': {'INE1956-SECONDARY': 'Secondary, p. 959', 'INE1956-HIGHER': 'Higher education, p. 960',
               'https://www.men.gov.ma/node/1027': 'Arabic edition'},
        'fr': {'INE1956-SECONDARY': 'Secondaire, p. 959', 'INE1956-HIGHER': 'Supérieur, p. 960',
               'https://www.men.gov.ma/node/1027': 'Version arabe'},
        'ar': {'INE1956-SECONDARY': 'الثانوي، ص 959', 'INE1956-HIGHER': 'التعليم العالي، ص 960',
               'https://www.men.gov.ma/node/1027': 'النسخة العربية'},
    }[language]
    registry = json.loads((ROOT / 'data' / 'sources.json').read_text(encoding='utf-8-sig'))
    heading = doc.add_paragraph(title, style='Heading 1')
    heading.paragraph_format.page_break_before = True
    paragraph = doc.add_paragraph(intro)
    link(paragraph._p, doc.part, register, WEB + 'data/sources.json')
    paragraph.add_run('.')
    group = None
    for row in (CONTENT / 'bibliography.txt').read_text(encoding='utf-8-sig').splitlines():
        category, sources, en, fr, ar = row.split(' | ')
        if category != group:
            doc.add_paragraph(headings[category], style='Heading 2')
            group = category
        paragraph = doc.add_paragraph(style='Bibliography Entry')
        for index, source in enumerate(sources.split(',')):
            url = source if source.startswith('https://') else registry[source][1]
            if index == 0:
                label = {'en': en, 'fr': fr, 'ar': ar}[language]
            else:
                paragraph.add_run(' · ')
                label = edition_labels.get(source) or source.split('-')[2]
            link(paragraph._p, doc.part, label, url)


def styles(doc, language):
    from docx.enum.style import WD_STYLE_TYPE
    rtl = language == 'ar'
    for name, size in [('Normal', 12), ('Title', 19), ('Subtitle', 12), ('Heading 1', 15),
                       ('Heading 2', 12), ('Caption', 10), ('Footer', 10), ('Footnote Text', 9),
                       ('TOC 1', 11), ('TOC 2', 11), ('Index Heading', 15), ('Bibliography Entry', 11),
                       ('Appendix Table Title', 12), ('Appendix Note', 10), ('Appendix Cell', 10),
                       ('Glossary Entry', 10.5), ('Timeline Period', 12), ('Timeline Entry', 11)]:
        if name not in doc.styles:
            doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style = doc.styles[name]
        style.font.name = 'Times New Roman'
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string('000000')
        rpr = style.element.get_or_add_rPr()
        rfonts = rpr.find(qn('w:rFonts'))
        for att in ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'csTheme']:
            rfonts.attrib.pop(qn('w:' + att), None)
        for att in ['ascii', 'hAnsi', 'eastAsia', 'cs']:
            rfonts.set(qn('w:' + att), 'Times New Roman')
        rpr.append(make_element('szCs', val=int(size * 2)))
        rpr.append(make_element('lang', val={'fr':'fr-FR', 'en':'en-US', 'ar':'ar-MA'}[language], bidi='ar-MA'))
        if name in ('Title', 'Heading 1', 'Heading 2', 'Index Heading', 'Appendix Table Title', 'Timeline Period'):
            style.font.bold = True
            rpr.append(make_element('bCs'))
        fmt = style.paragraph_format
        fmt.space_before = Pt(11 if name.startswith('Heading') or name == 'Index Heading' else 0)
        fmt.space_after = Pt(4 if name == 'Caption' else 6)
        fmt.line_spacing = 1.1
        fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        if rtl and name != 'Footnote Text':
            style.element.get_or_add_pPr().append(make_element('bidi'))
        if name in ('Title', 'Subtitle', 'Heading 1', 'Heading 2', 'Caption', 'Index Heading',
                    'Appendix Table Title', 'Timeline Period'):
            fmt.keep_with_next = True
        if name in ('Title', 'Subtitle'):
            style.font.italic = False
        if name in ('Bibliography Entry', 'Glossary Entry'):
            fmt.space_after = Pt(2 if name == 'Glossary Entry' else 3)
            fmt.line_spacing = 1.0
            fmt.keep_together = True
        if name == 'Timeline Entry':
            fmt.space_after = Pt(6)
            fmt.line_spacing = 1.0
            fmt.keep_together = True
        if name == 'Appendix Table Title':
            fmt.space_before = Pt(9)
        if name == 'Appendix Cell':
            fmt.space_after = Pt(2)
            fmt.line_spacing = 1.0
        if name.startswith('TOC'):
            fmt.space_after = Pt(2)
            fmt.keep_together = True
            if name == 'TOC 2':
                if rtl:
                    fmt.right_indent = Inches(0.23)
                else:
                    fmt.left_indent = Inches(0.23)
            fmt.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    for border in doc.styles['Title'].element.xpath('./w:pPr/w:pBdr/w:bottom'):
        border.set(qn('w:val'), 'nil')


def build(language):
    rtl = language == 'ar'
    doc = Document()
    doc.core_properties.author = 'MoroccanEducation'
    doc.core_properties.subject = 'Education in Morocco, 1912–2025'
    doc.core_properties.language = {'en': 'en', 'fr': 'fr', 'ar': 'ar'}[language]
    styles(doc, language)
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(1)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer._p.append(make_element('fldSimple', instr='PAGE'))
    notes = Notes(doc, rtl)
    image_number = 0
    lines = [line.strip() for line in (CONTENT / (language + '.txt')).read_text(encoding='utf-8-sig').splitlines() if line.strip()]
    figure_label = {'en': 'Figure', 'fr': 'Figure', 'ar': 'الشكل'}[language]
    open_label = {'en': 'Full-size chart', 'fr': 'Graphique en pleine résolution', 'ar': 'عرض الرسم بالدقة الكاملة'}[language]
    titles = {}
    for entry in (CONTENT / 'figure_titles.txt').read_text(encoding='utf-8-sig').splitlines():
        key, en, fr, ar = entry.split(' | ')
        titles[key] = {'en': en, 'fr': fr, 'ar': ar}[language]
    assert titles.keys() == FIGURE.keys()
    figure_order = [line[len('@figure '):].split(' | ', 1)[0] for line in lines if line.startswith('@figure ')]
    numbers = []
    introduction = None
    for i, line in enumerate(lines):
        new_page = line.startswith('@new-page ')
        line = line.removeprefix('@new-page ')
        if new_page and introduction is None:
            add_indexes(doc, language, figure_label, titles, figure_order)
        if line.startswith('@figure '):
            key, caption = line[len('@figure '):].split(' | ', 1)
            image_number += 1
            numbers.append(key)
            folder, name = FIGURE[key]
            chart_directory = (Path('outputs/charts') / folder if language == 'en'
                               else Path('outputs/report/charts') / language)
            chart = chart_directory / (name + '.png')
            p = doc.add_paragraph(style='Caption')
            p._p.append(make_element('bookmarkStart', id=image_number, name='fig_' + key))
            p.add_run(f'{figure_label} {image_number}. ').bold = True
            p.add_run(caption + ' ')
            link(p._p, doc.part, open_label, WEB + chart.as_posix())
            p._p.append(make_element('bookmarkEnd', id=image_number))
            image = doc.add_paragraph()
            image.alignment = WD_ALIGN_PARAGRAPH.CENTER
            image.paragraph_format.space_after = Pt(9)
            image.paragraph_format.keep_together = True
            image._p.get_or_add_pPr().append(make_element('bidi', val=0))
            with Image.open(ROOT / chart) as source:
                width = min(6.5, (4.55 if key in ('all', 'reforms') else 3.35) * source.width / source.height)
            shape = image.add_run().add_picture(str(ROOT / chart), width=Inches(width))
            shape._inline.docPr.set('descr', caption)
            continue
        style = 'Title' if line.startswith('# ') else 'Heading 1' if line.startswith('## ') else (
            'Heading 2' if line.startswith('### ') else 'Subtitle' if i == 1 else 'Normal')
        if style in ('Title', 'Heading 1', 'Heading 2'):
            line = line.split(' ', 1)[1]
        p = doc.add_paragraph(style=style)
        if new_page:
            p.paragraph_format.page_break_before = True
            if introduction is None:
                introduction = p
        if style == 'Title':
            doc.core_properties.title = line
        for index, part in enumerate(re.split(r'\[\[([a-z]+)\]\]', line)):
            if index % 2 == 0:
                if part.rstrip():
                    p.add_run(part.rstrip())
            else:
                notes.add(p, part)
    assert len(numbers) == len(set(numbers)) == len(FIGURE), numbers
    add_reform_timeline(doc, language)
    entries = add_statistical_appendix(doc, language, link, WEB + 'outputs/initial/MoroccanEducation.xlsx', len(numbers))
    assert introduction is not None
    add_statistical_table_index(introduction, language, entries)
    add_glossary(doc, language)
    add_bibliography(doc, language)
    notes.finish()
    doc.save(OUTPUT / (STEMS[language] + '.docx'))


if __name__ == '__main__':
    OUTPUT.mkdir(parents=True, exist_ok=True)
    for language in sys.argv[1:] or STEMS:
        build(language)
