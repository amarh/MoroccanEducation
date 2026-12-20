# Education in Morocco since 1912

This project tracks how Morocco’s education system, access to schooling and educational outcomes have changed from primary school through the university doctorate. It combines a chronology of institutional changes with quantitative series from archives and statistical publications.

## Report

Read the complete report online in [French](https://amarh.github.io/MoroccanEducation/), [Arabic](https://amarh.github.io/MoroccanEducation/ar/) or [English](https://amarh.github.io/MoroccanEducation/en/).

The report synthesizes the 1912–2025 study, with 23 figures on enrollment, school progression, dropout, repetition and reform comparisons. The executive summary is followed by a table of contents, a list of figures and a list of statistical appendix tables, all with page references. The conclusion and recommendations are followed by a dated reform timeline, a statistical appendix, a glossary, and a linked bibliography.

The French and Arabic editions include localized chart titles, axes, legends and coverage notes. The full-size charts are available in [French](outputs/report/charts/fr) and [Arabic](outputs/report/charts/ar).

| Language | Word | PDF |
| --- | --- | --- |
| English | [DOCX](outputs/report/Education-in-Morocco-1912-2025-EN.docx) | [PDF](outputs/report/Education-in-Morocco-1912-2025-EN.pdf) |
| Français | [DOCX](outputs/report/Education-au-Maroc-1912-2025-FR.docx) | [PDF](outputs/report/Education-au-Maroc-1912-2025-FR.pdf) |
| العربية | [DOCX](outputs/report/Education-in-Morocco-1912-2025-AR.docx) | [PDF](outputs/report/Education-in-Morocco-1912-2025-AR.pdf) |

## Data and workbook

- [Excel workbook](outputs/initial/MoroccanEducation.xlsx) contains editable charts, the underlying observations, a source register and a short chronology.
- [Transcribed data](data/raw/observations.json) retain the reported periods and source categories. [Observations CSV](data/observations.csv) provides one record per series, period and indicator. [Source register](data/sources.json) gives publication links, table locations and coverage notes.
- [Chronology](context/timeline.json) records selected milestones since 1912. The workbook presents these alongside the data.

The [protectorate enrollment extracts](data/raw/protectorate-enrollment.json) add archival counts for the French and Spanish zones and a separate 1916 snapshot for Tangier. See the [protectorate source notes](context/protectorate-enrollment.md) for table references and breaks in coverage.

The [1956–1980 enrollment extracts](data/raw/independence-enrollment.json) cover primary, secondary, higher education, universities and doctoral programs. The [post-independence source notes](context/independence-enrollment.md) explain differences in sector, level and institutional coverage.

The [1980–2000 enrollment extracts](data/raw/enrollment-1980-2000.json) add school and university series and two doctoral snapshots. The [1980–2000 source notes](context/enrollment-1980-2000.md) explain the grade 6 transfer and the distinctions between university, third-cycle and doctoral counts.

The [2000–2025 enrollment extracts](data/raw/enrollment-2000-2025.json) add annual school and public university totals, selected higher education totals, and Licence, Master and doctoral enrollment. The [2000–2025 source notes](context/enrollment-2000-2025.md) record revisions, coverage and remaining gaps.

## Long-run enrollment graphs, 1912–2025

The [all-level comparison graph](outputs/charts/1912-2025/enrollment-all-levels.png) shows enrollment from primary through doctorate on one logarithmic scale. Dated diamonds mark major education reforms, and the panels below the plot name the reforms and list missing years by level. The editable version is on the **Enrollment comparison** worksheet.

The [1912–2025 enrollment analysis](context/enrollment-analysis-1912-2025.md) explains the main turning points, the reforms that shaped education at each level, and the breaks in comparability.

The [reform change graph](outputs/charts/1912-2025/enrollment-changes-by-reform.png) ranks annualized changes within levels using the Comparable rows and flags exclusions for all 13 marked reforms. The [before-and-after reform comparisons](context/reform-comparisons-1912-2025.md) give the counts, rates, original and filtered ranks, and source IDs. Both the chart and table are in the workbook.

The [reform change analysis](context/reform-change-analysis.md) shows how the rankings change when restricted to the Comparable rows and explains the remaining limits.

Open the **Long run** worksheets in the [Excel workbook](outputs/initial/MoroccanEducation.xlsx) for the editable graphs and the source rows behind each series. Grey marks and the year ranges below each graph identify gaps.

- [Selected Protectorate school enrollment, 1912–1956](outputs/charts/1912-2025/early-school-enrollment.png)
- [Primary enrollment](outputs/charts/1912-2025/primary-enrollment.png)
- [Secondary enrollment, both cycles](outputs/charts/1912-2025/secondary-enrollment.png)
- [Lower secondary](outputs/charts/1912-2025/lower-secondary-enrollment.png) and [upper secondary](outputs/charts/1912-2025/upper-secondary-enrollment.png)
- [University enrollment](outputs/charts/1912-2025/university-enrollment.png)
- [Doctoral enrollment](outputs/charts/1912-2025/doctoral-enrollment.png)

The [long-run chart notes](context/enrollment-1912-2025.md) explain how the series were assembled and where coverage changes.

## Enrollment graphs, 2000–2025

The [secondary progression study](context/secondary-progression.md) compares transition into upper secondary, net enrollment, completion, and the baccalaureate. It includes sex and urban–rural breakdowns where the sources support them, six editable workbook charts and standalone graphs with missing years marked.

The [secondary dropout and repetition study](context/secondary-dropout-repetition.md) shows where students leave or repeat grades, including national series by sex and historical urban–rural comparisons.

The [secondary dropout and repetition reform comparison](context/secondary-dropout-reforms.md) gives total and annualized changes for grade 9 and bac year 2, includes an urban–rural comparison for Oriental, and records coverage gaps for all 13 reform markers. The workbook includes rankings within matched source series and two graphs testing how those rankings change without the 2019–20 endpoint.

The [Roadmap grade follow-up](context/roadmap-grade-followup.md) adds a 2024 grade dropout benchmark and public-school repeater shares by sex through 2024–25. Its [ranking check](context/roadmap-grade-followup.md#can-the-newer-data-change-the-roadmap-ranks) records why these observations leave the original Ministry grade ranking window at 2022–23.

The [Roadmap cycle rankings](context/roadmap-cycle-rankings.md) compare lower- and upper-secondary dropout and repetition using the HCP series through 2023–24. They include rankings by sex, missing baseline and endpoint flags, and a check excluding the COVID-overlap window.

The [Roadmap cycle and grade comparison](context/roadmap-cycle-vs-grade.md) puts both rankings side by side by sex and retests them for the common 2021–22 to 2022–23 window. The workbook and graphs also show what happens when the Framework Law’s 2019–20 endpoint is dropped or replaced.

- [Primary, lower-secondary and upper-secondary enrollment](outputs/charts/2000-2025/school-enrollment.png)
- [Public university enrollment](outputs/charts/2000-2025/public-university-enrollment.png) and [first-time entrants](outputs/charts/2000-2025/public-university-enrollment-and-entrants.png)
- [Higher education across sectors, selected years](outputs/charts/2000-2025/higher-education-benchmarks.png)
- [Historical doctoral enrollment](outputs/charts/2000-2025/historical-doctoral-enrollment.png) and [public-university Master’s and doctoral enrollment since 2018](outputs/charts/2000-2025/master-and-doctorate-enrollment.png)
- [Enrollment in the Licence diploma category](outputs/charts/2000-2025/licence-diploma-enrollment.png)

## Comparing periods

Use the source’s institution type, geographic coverage, reporting period and population when comparing observations. School years are shown by their starting and ending years. Preserve counts, net enrollment rates, gross enrollment ratios and graduate counts as distinct measures. Gross ratios can exceed 100%. A missing observation stays blank. When the coverage changes, document the break and start a new comparable segment.

Use the [UNESCO UIS Morocco mapping](https://download.uis.unesco.org/SDG4/SDG4-Profile-Morocco.pdf#page=1) for modern programme classification. Record separate mappings for primary, collège, lycée, short-cycle tertiary programmes, licence, master and doctorate where the sources support them. For historical categories, record the original label and justify any mapping using admissions requirements, programme duration and credential. Document technical, vocational and traditional programmes where they intersect those levels.

## Research priorities

1. Transcribe the 1912–1930 appendix and more protectorate yearbooks. Extend coverage of Tangier, traditional education and school networks such as the Alliance Israélite Universelle.
2. Fill gaps in post-independence school series from the HCP yearbooks and ministry tables. Extend coverage to completion, transitions and the baccalauréat, with sex, geography and sector where available.
3. Extend the higher education series by qualification, including licence and short-cycle programmes. Track doctoral entrants, enrollment and graduates separately, and preserve the reported university sector.
4. Review overlapping observations before combining sources. Keep documented differences visible and add charts when comparable observations span multiple years.

## Rebuild

Run `node build-workbook.mjs` with `@oai/artifact-tool` available to Node. The builder reads the source data and chronology, writes the long-format CSV and reform comparison tables, and recreates the Excel workbook and its charts.

Run `node export-enrollment-charts.mjs` to export the 1912–2025, 2000–2025 and secondary progression graphs from the saved workbook as PNG files.

Run `python report/build_report.py` with `python-docx`, `Pillow` and `openpyxl` to rebuild the three Word editions from the report text, chart images and workbook values.
After rebuilding, update the table of contents and the figure and appendix table page-reference fields in Word. Repaginate, refresh the page numbers, then save the Word files and export the PDFs.

Run `python report/build_site.py` with the report build dependencies to regenerate the static website in `docs/` from the finalized Word editions and chart images. GitHub Pages publishes `main` → `/docs`. The website’s download links point to the canonical Word, PDF and Excel files in this repository.

Run `node report/localize_charts.mjs` with `@oai/artifact-tool`, Playwright and Chromium to regenerate the French and Arabic figures from the source workbook. Set `CHART_CHROMIUM` to the browser executable path if using a local Chromium-based browser.
