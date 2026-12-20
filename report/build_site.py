"""Publish the Word editions as static GitHub Pages HTML."""

from html import escape
import re
from pathlib import Path
from urllib.parse import quote, urlsplit

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from lxml import etree
from PIL import Image

from build_report import FIGURE, ROOT, STEMS


REPORT = ROOT / 'report'
DOCS = ROOT / 'docs'
SITE = 'https://amarh.github.io/MoroccanEducation/'
REPO = 'https://github.com/amarh/MoroccanEducation'
RAW = 'https://raw.githubusercontent.com/amarh/MoroccanEducation/main/'
BLOB = REPO + '/blob/main/'
EDITION_PATHS = {'fr': '', 'ar': 'ar/', 'en': 'en/'}
LANGUAGES = {'fr': 'Français', 'ar': 'العربية', 'en': 'English'}
SECTIONS = (
    'summary', 'introduction', 'method', 'protectorate', 'independence', 'basic-education',
    'enrollment', 'progression', 'dropout-repetition', 'reform-comparisons', 'conclusion',
    'recommendations', 'timeline', 'appendix', 'glossary', 'bibliography',
)
COPY = {
    'en': {
        'description': 'Explore Morocco’s education system from 1912 to 2025, from primary school to the doctorate.',
        'language': 'Report language', 'contents': 'Contents', 'figure': 'Figure',
        'read': 'Read the report', 'downloads': 'Downloads and data', 'workbook': 'Excel workbook', 'repository': 'GitHub repository',
        'pdf': 'PDF edition', 'word': 'Word edition', 'figures': 'Figures', 'tables': 'Appendix tables',
        'overview': 'Enrollment by education level, 1912–2025', 'full_chart': 'Open chart at full size',
        'notes': 'Source notes', 'return': 'Return to citation',
        'enrollment': 'Enrollment in 2024–25', 'top': 'Back to top', 'skip': 'Skip to report',
        'stats': (('4.51 million', 'Primary pupils'), ('1.10 million', 'Public university students'), ('47,743', 'Doctoral students')),
    },
    'fr': {
        'description': 'Explorez l’évolution de l’éducation au Maroc de 1912 à 2025, de l’enseignement primaire au doctorat.',
        'language': 'Langue du rapport', 'contents': 'Sommaire', 'figure': 'Figure',
        'read': 'Lire le rapport', 'downloads': 'Téléchargements et données', 'workbook': 'Classeur Excel', 'repository': 'Dépôt GitHub',
        'pdf': 'Édition PDF', 'word': 'Édition Word', 'figures': 'Figures', 'tables': 'Tableaux de l’annexe',
        'overview': 'Effectifs par niveau d’enseignement, 1912–2025', 'full_chart': 'Ouvrir le graphique en pleine résolution',
        'notes': 'Notes et sources', 'return': 'Revenir à l’appel de note',
        'enrollment': 'Effectifs en 2024–2025', 'top': 'Retour en haut', 'skip': 'Aller au rapport',
        'stats': (('4,51 millions', 'Élèves du primaire'), ('1,10 million', 'Étudiants des universités publiques'), ('47 743', 'Doctorants')),
    },
    'ar': {
        'description': 'تتبّع تطور التعليم في المغرب من 1912 إلى 2025، من التعليم الابتدائي إلى الدكتوراه الجامعية.',
        'language': 'لغة التقرير', 'contents': 'المحتويات', 'figure': 'الشكل',
        'read': 'اقرأ التقرير', 'downloads': 'التنزيلات والبيانات', 'workbook': 'مصنف إكسل', 'repository': 'مستودع غيت هاب',
        'pdf': 'نسخة PDF', 'word': 'نسخة Word', 'figures': 'الأشكال', 'tables': 'جداول الملحق',
        'overview': 'أعداد المسجلين حسب المستوى التعليمي من 1912 إلى 2025', 'full_chart': 'عرض الرسم بالدقة الكاملة',
        'notes': 'الهوامش والمصادر', 'return': 'العودة إلى موضع الإحالة',
        'enrollment': 'أعداد المسجلين في موسم 2024–2025', 'top': 'العودة إلى الأعلى', 'skip': 'انتقل إلى التقرير',
        'stats': (('4.51 مليون', 'تلميذ في الابتدائي'), ('1.10 مليون', 'طالب في الجامعات العمومية'), ('47,743', 'طالب دكتوراه')),
    },
}


def anchor_list(entries):
    return '<ol>' + ''.join(f'<li><a href="#{key}">{escape(label)}</a></li>' for key, label in entries) + '</ol>'


def href_for(hyperlink, part):
    ident = hyperlink.get(qn('r:id'))
    fragment = hyperlink.get(qn('w:anchor'))
    url = part.rels[ident].target_ref if ident else ''
    if fragment:
        url += '#' + fragment
    if url.startswith((BLOB + 'outputs/initial/', BLOB + 'outputs/report/')):
        url = RAW + url.removeprefix(BLOB)
    return url if urlsplit(url).scheme in ('http', 'https') or url.startswith('#') else ''


def inline(element, part):
    output = []
    for child in element:
        if child.tag == qn('w:r'):
            run = []
            for item in child:
                if item.tag == qn('w:t'):
                    run.append(escape(item.text or ''))
                elif item.tag == qn('w:br'):
                    run.append('<br>')
                elif item.tag == qn('w:tab'):
                    run.append(' ')
                elif item.tag == qn('w:footnoteReference'):
                    number = int(item.get(qn('w:id')))
                    run.append(f'<sup id="ref-{number}"><a href="#note-{number}">{number}</a></sup>')
            content = ''.join(run)
            props = child.find(qn('w:rPr'))
            if props is not None and content:
                for word_style, html_style in (('i', 'em'), ('b', 'strong')):
                    prop = props.find(qn('w:' + word_style))
                    if prop is not None and prop.get(qn('w:val'), '1') not in ('false', '0'):
                        content = f'<{html_style}>{content}</{html_style}>'
            output.append(content)
        elif child.tag == qn('w:hyperlink'):
            label = inline(child, part)
            href = href_for(child, part)
            output.append(f'<a href="{escape(href)}">{label}</a>' if href else label)
    return ''.join(output)


def chart_asset(lang, key):
    folder, stem = FIGURE[key]
    original_dir = Path('outputs/charts') / folder if lang == 'en' else Path('outputs/report/charts') / lang
    return original_dir / (stem + '.png'), f'assets/{lang}/{stem}.webp'


def export_charts(lang):
    for key in FIGURE:
        source, path = chart_asset(lang, key)
        dest = DOCS / path
        dest.parent.mkdir(parents=True, exist_ok=True)
        with Image.open(ROOT / source) as image:
            image.save(dest, format='WEBP', lossless=True, method=4)


def chart(lang, key, base, alt, eager=False):
    relative, path = chart_asset(lang, key)
    with Image.open(ROOT / relative) as image:
        width, height = image.size
    loading = 'fetchpriority="high"' if eager else 'loading="lazy" decoding="async"'
    return (f'<img src="{base}{path}" width="{width}" height="{height}" '
            f'alt="{escape(alt)}" {loading}>')


def table_html(table, heading):
    rows = []
    for row_number, row in enumerate(table.rows):
        cells = []
        for column, cell in enumerate(row.cells):
            tag = 'th' if row_number == 0 or column == 0 else 'td'
            scope = (' scope="col"' if row_number == 0 else ' scope="row"') if tag == 'th' else ''
            text = '<br>'.join(inline(p._p, p.part) for p in cell.paragraphs)
            missing = ' class="missing"' if any(s.strip() == '—' for s in cell.text.splitlines()) else ''
            cells.append(f'<{tag}{scope}{missing}>{text}</{tag}>')
        rows.append('<tr>' + ''.join(cells) + '</tr>')
    return (f'<div class="table-scroll" role="region" aria-labelledby="{heading}" tabindex="0">'
            f'<table><thead>{rows[0]}</thead><tbody>{"".join(rows[1:])}</tbody></table></div>')


def footnotes(doc, copy):
    part = next(rel.target_part for rel in doc.part.rels.values() if rel.reltype == RT.FOOTNOTES)
    rows = []
    for note in etree.fromstring(part.blob):
        number = int(note.get(qn('w:id')))
        if number > 0:
            content = ' '.join(inline(p, part).strip() for p in note.findall(qn('w:p')))
            rows.append(f'<li id="note-{number}" value="{number}">{content} '
                        f'<a href="#ref-{number}" aria-label="{escape(copy["return"])}">↩</a></li>')
    assert len(rows) == 26
    return '<section id="notes"><h2>' + copy['notes'] + '</h2><ol class="source-notes">' + ''.join(rows) + '</ol></section>'


def article(doc, lang, base, copy):
    index = {'sections': [], 'figures': [], 'tables': []}
    blocks = {key: [] for key in SECTIONS}
    source = (REPORT / f'{lang}.txt').read_text(encoding='utf-8-sig')
    figures = iter(re.findall(r'^@figure (\w+) \|', source, flags=re.M))
    legend = {}
    for row in (REPORT / 'figure_titles.txt').read_text(encoding='utf-8-sig').splitlines():
        key, en, fr, ar = row.split(' | ')
        legend[key] = {'en': en, 'fr': fr, 'ar': ar}[lang]
    excluded = {
        'en': ('List of figures', 'List of statistical appendix tables'),
        'fr': ('Liste des figures', 'Liste des tableaux de l’annexe statistique'),
        'ar': ('قائمة الأشكال', 'قائمة جداول الملحق الإحصائي'),
    }[lang]
    css_by_style = {'TimelineEntry': 'milestone', 'GlossaryEntry': 'definition',
                    'BibliographyEntry': 'reference', 'AppendixNote': 'table-note'}
    section = None
    table_label = None
    for block in doc.iter_inner_content():
        if not isinstance(block, Paragraph):
            assert section == 'appendix' and table_label
            blocks[section].append(table_html(block, table_label))
            continue
        style = block.style.style_id
        if style == 'Heading1':
            if block.text in excluded:
                continue
            section = SECTIONS[len(index['sections'])]
            index['sections'].append((section, block.text))
            blocks[section].append(f'<h2>{escape(block.text)}</h2>')
        elif style == 'Caption':
            key = next(figures)
            relative, _ = chart_asset(lang, key)
            number = len(index['figures']) + 1
            figure_id = f'figure-{number}'
            figure_label = f'{copy["figure"]} {number}.'
            index['figures'].append((figure_id, f'{figure_label} {legend[key]}'))
            caption = ''.join(run.text for run in block.runs).removeprefix(figure_label).strip()
            chart_href = escape(RAW + quote(relative.as_posix(), safe='/'))
            blocks[section].append(f'<figure id="{figure_id}">'
                                   f'<a class="chart-link" href="{chart_href}">{chart(lang, key, base, legend[key])}</a>'
                                   f'<figcaption><bdi>{escape(figure_label)}</bdi> {escape(caption)} '
                                   f'<a href="{chart_href}">{escape(copy["full_chart"])}</a></figcaption></figure>')
        elif style == 'AppendixTableTitle':
            table_label = f'table-{len(index["tables"]) + 1}'
            index['tables'].append((table_label, block.text))
            blocks[section].append(f'<h3 id="{table_label}">{escape(block.text)}</h3>')
        elif style in ('Heading2', 'TimelinePeriod'):
            blocks[section].append(f'<h3>{escape(block.text)}</h3>')
        elif section is not None and (style == 'Normal' or style in css_by_style):
            contents = inline(block._p, block.part)
            if contents.strip():
                css = f' class="{css_by_style[style]}"' if style in css_by_style else ''
                blocks[section].append(f'<p{css}>{contents}</p>')
    assert [len(index[k]) for k in index] == [len(SECTIONS), 23, 14]
    rendered = '\n'.join(f'<section id="{key}">{"".join(blocks[key])}</section>' for key in SECTIONS)
    return rendered + footnotes(doc, copy), index


def write_edition(lang):
    base = '' if lang == 'fr' else '../'
    doc = Document(ROOT / 'outputs/report' / (STEMS[lang] + '.docx'))
    copy = COPY[lang]
    contents, index = article(doc, lang, base, copy)
    title = doc.core_properties.title
    cover_title = re.sub(r'(?:de |من )?1912(?: à | إلى |–)2025',
                         lambda match: f'<span class="cover-years">{match[0]}</span>', escape(title))
    subtitle = next(p.text for p in doc.paragraphs if p.style.style_id == 'Subtitle')
    current_url = SITE + EDITION_PATHS[lang]
    edition_nav = ''.join(
        f'<a href="{base or "./"}{path}" lang="{code}" hreflang="{code}" data-language'
        + (' aria-current="page"' if lang == code else '')
        + f'>{LANGUAGES[code]}</a>' for code, path in EDITION_PATHS.items()
    )
    alternates = ''.join(f'<link rel="alternate" hreflang="{code}" href="{SITE}{path}">'
                         for code, path in EDITION_PATHS.items())
    lead_chart = chart(lang, 'all', base, copy['overview'], eager=True)
    stats = ''.join(f'<div><dt>{escape(label)}</dt><dd><bdi>{escape(value)}</bdi></dd></div>'
                    for value, label in copy['stats'])
    file_url = RAW + 'outputs/report/' + STEMS[lang]
    nav = anchor_list(index['sections'] + [('notes', copy['notes'])])
    direction = 'rtl' if lang == 'ar' else 'ltr'
    html = f'''<!doctype html>
<html lang="{lang}" dir="{direction}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="theme-color" content="#17362d">
<meta name="description" content="{escape(copy['description'])}">
<title>{escape(title)} · MoroccanEducation</title>
<link rel="canonical" href="{current_url}">
{alternates}<link rel="alternate" hreflang="x-default" href="{SITE}">
<link rel="stylesheet" href="{base}style.css">
<script defer src="{base}reader.js"></script>
</head>
<body id="top">
<a class="skip-link" href="#summary">{copy['skip']}</a>
<header class="masthead">
  <div class="frame masthead-inner">
    <a class="brand" href="{base or './'}{EDITION_PATHS[lang]}"><span aria-hidden="true" class="brand-mark"></span><bdi>MoroccanEducation</bdi></a>
    <nav class="languages" aria-label="{escape(copy['language'])}">{edition_nav}</nav>
  </div>
</header>
<main>
  <section class="cover" aria-labelledby="report-title">
    <div class="frame cover-grid">
      <div class="cover-text">
        <h1 id="report-title">{cover_title}</h1>
        <p class="subtitle">{escape(subtitle)}</p>
        <div class="cover-actions">
          <a class="read-button" href="#summary">{copy['read']} <span aria-hidden="true">↓</span></a>
          <a class="cover-pdf" href="{file_url}.pdf">{copy['pdf']}</a>
        </div>
      </div>
      <a class="cover-chart" href="#figure-1">{lead_chart}<span>{escape(copy['overview'])} <b aria-hidden="true">↗</b></span></a>
    </div>
  </section>
  <section class="frame metric-strip" aria-label="{escape(copy['enrollment'])}">
    <h2>{copy['enrollment']}</h2><dl>{stats}</dl>
  </section>
  <div class="frame reader">
    <aside class="rail">
      <nav class="desktop-contents" aria-label="{escape(copy['contents'])}"><h2>{copy['contents']}</h2>{nav}</nav>
      <details class="mobile-contents"><summary>{copy['contents']}</summary><nav aria-label="{escape(copy['contents'])}">{nav}</nav></details>
      <details class="jump-list"><summary>{copy['figures']}</summary>{anchor_list(index['figures'])}</details>
      <details class="jump-list"><summary>{copy['tables']}</summary>{anchor_list(index['tables'])}</details>
      <section class="downloads" aria-label="{escape(copy['downloads'])}">
        <h2>{copy['downloads']}</h2>
        <div class="download-links">
          <a href="{file_url}.pdf">{copy['pdf']}</a><a href="{file_url}.docx">{copy['word']}</a>
          <a href="{RAW}outputs/initial/MoroccanEducation.xlsx">{copy['workbook']}</a>
        </div>
      </section>
    </aside>
    <article aria-labelledby="report-title">{contents}</article>
  </div>
</main>
<footer class="site-footer"><div class="frame">
  <a href="{REPO}">{copy['repository']}</a><a href="#top">{copy['top']} <span aria-hidden="true">↑</span></a>
</div></footer>
</body>
</html>
'''
    output = DOCS / EDITION_PATHS[lang] / 'index.html'
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(html, encoding='utf-8', newline='\n')


if __name__ == '__main__':
    for lang in EDITION_PATHS:
        export_charts(lang)
        write_edition(lang)
