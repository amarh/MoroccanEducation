# Secondary dropout and repetition around education reforms

The comparison follows grade 9 (third year of collège) and bac year 2 (the final year of upper secondary). Five of the 13 reform markers have a pair of grade observations for at least one outcome. The workbook’s **Secondary reform comparisons** sheet gives both rates, elapsed school years, total and annualized changes, source IDs and timing flags. **Secondary reform coverage** records the gaps for all 13 markers.

The [Roadmap grade follow-up](roadmap-grade-followup.md) covers the Council’s 2024 dropout benchmark and the HCP yearbook counts through 2024–25. The sources use different coverage or measures from the Ministry grade-flow series.

## National grade totals

Annualized changes are in percentage points per school year. Subtract the before rate from the after rate, then divide by the elapsed years. For example, 2008–09 to 2011–12 spans three years, so a 4.0-point drop equals 1.33 points per year. These averages describe the pace between the endpoints. Each pair comes from the same publication and statistical series.

| Reform | Before → after | Years | Grade 9 dropout | Grade 9 repetition | Bac year 2 dropout | Bac year 2 repetition |
| --- | --- | ---: | ---: | ---: | ---: | ---: |
| 1999 National Charter | 2000 → 2001 (atlas) | 1 | −1.60 | +1.00 | −0.80 | +1.90 |
| 2009 Emergency Programme | 2008–09 → 2011–12 | 3 | −1.33 | +0.63 | −2.00 | −1.27 |
| 2015 Strategic Vision | 2015 → 2018 | 3 | +0.07 | Gap | −3.30 | Gap |
| 2019 Framework Law | 2018–19 → 2019–20 | 1 | −3.60 | −17.90 | −0.80 | −0.90 |
| 2022 Education Roadmap | 2021–22 → 2022–23 | 1 | −2.50 | −6.30 | +1.30 | +3.40 |

In the Ministry grade tables, grade 9 dropout fell by 3.60 points per year around the Framework Law and 2.50 in the first Roadmap year. The earlier of those windows overlaps COVID-19. The Roadmap window shows declining dropout and repetition in grade 9 alongside increases in both at bac year 2.

For the Emergency Programme, the grade 9 dropout rate fell by 1.57 points per year for boys and 1.03 for girls. Bac year 2 dropout fell by 2.33 points per year for boys and 1.70 for girls. The workbook applies the same calculation to all available sex-specific rates.

## Rankings with consistent coverage

Rank 1 is the lowest signed change in percentage points per year. Each ranking holds the publication, grade, outcome and group constant. Positive changes can still rank first when both rates rise. The workbook also shows ranks for girls and boys in the Ministry grade tables.

| Source series | Grade and outcome | Rank 1 (pp/year) | Rank 2 (pp/year) |
| --- | --- | --- | --- |
| CSEFRS public-school atlas | Grade 9 dropout | 1999 Charter −1.60 | 2009 Emergency Programme −1.33 |
| CSEFRS public-school atlas | Grade 9 repetition | 2009 Emergency Programme +0.63 | 1999 Charter +1.00 |
| CSEFRS public-school atlas | Bac year 2 dropout | 2009 Emergency Programme −2.93 | 1999 Charter −0.80 |
| CSEFRS public-school atlas | Bac year 2 repetition | 2009 Emergency Programme −1.27 | 1999 Charter +1.90 |
| Ministry grade tables | Grade 9 dropout | 2019 Framework Law −3.60 | 2022 Roadmap −2.50 |
| Ministry grade tables | Grade 9 repetition | 2019 Framework Law −17.90 | 2022 Roadmap −6.30 |
| Ministry grade tables | Bac year 2 dropout | 2019 Framework Law −0.80 | 2022 Roadmap +1.30 |
| Ministry grade tables | Bac year 2 repetition | 2019 Framework Law −0.90 | 2022 Roadmap +3.40 |

The historical rankings use atlas columns 2000 and 2001 for the Charter rollout and 2008 and 2011 for the Emergency Programme. The atlas uses year labels, and the Charter baseline is already in the rollout year. The Emergency Programme’s bac year 2 dropout declined by 2.93 points per year in the atlas. Its 2.00-point annual decline in the Ministry monograph belongs to a separate series, which supplies the historical sex breakdowns. Those monograph observations remain visible without ranks. [CSEFRS atlas, tables 16 and 17](https://www.csefrs.ma/wp-content/uploads/2017/10/ATLAS_Graphique.pdf#page=37) · [Ministry monograph](https://www.scribd.com/document/847942401/Monog2008-13-Partie1)

In the Ministry grade tables, the 2019 window ranks first in all four grade and outcome combinations for totals, girls and boys. Its after observation overlaps with COVID-19. For girls in bac year 2, repetition rose in both windows, by 0.10 points in 2019–20 and 3.60 points in the first Roadmap year. The Strategic Vision has no other reform window in the same grade dropout series and its grade repetition pair is missing. [Ministry grade rates](../data/raw/secondary-dropout-repetition.json) · [Territorial atlas, table 2](https://www.csefrs.ma/wp-content/uploads/2019/12/ATLAS-TERRITORIAL-DE-LABANDON-SCOLAIRE-18-12-web.pdf#page=18)

[Dropout ranking graph](../outputs/charts/secondary-progression/dropout-reform-rankings.png) · [Repetition ranking graph](../outputs/charts/secondary-progression/repetition-reform-rankings.png)

The [Roadmap follow-up ranking check](roadmap-grade-followup.md#can-the-newer-data-change-the-roadmap-ranks) keeps the original ranks through 2022–23. The newer Council dropout benchmark and HCP repeater shares cannot extend the matched Ministry grade-flow comparison.

## Sensitivity to the 2019–20 endpoint

**Removing the Framework Law window leaves too few reforms to rank in the Ministry series.** The Roadmap is the only remaining eligible reform for either grade, outcome, or sex. The workbook leaves the strict ranks blank and flags the missing comparison. The earlier CSEFRS atlas rankings are unchanged.

**Using 2021–22 as the Framework Law endpoint reverses the grade 9 order.** The alternative uses the same Ministry grade and sex tables and keeps the 2018–19 baseline. It skips the 2019–20 and 2020–21 observations and ends in 2021–22, which is also the Roadmap baseline. The three-year change still spans the pandemic. This tests sensitivity to the endpoint, and the two windows share an observation. [Ministry grade rates](../data/raw/secondary-dropout-repetition.json)

| National total | Law original pp/year | Law later pp/year | Roadmap pp/year | Rank 1 with later endpoint |
| --- | ---: | ---: | ---: | --- |
| Grade 9 dropout | −3.60 | −0.13 | −2.50 | Roadmap |
| Grade 9 repetition | −17.90 | +1.00 | −6.30 | Roadmap |
| Bac year 2 dropout | −0.80 | −0.37 | +1.30 | Framework Law |
| Bac year 2 repetition | −0.90 | +0.43 | +3.40 | Framework Law |

The same pattern appears for girls and boys. For example, grade 9 repetition around the Framework Law changes from −16.70 to +1.03 points per year for girls and from −19.00 to +1.00 for boys. Bac year 2 repetition shifts from a decline to an increase for the total and for boys, even as the Framework Law window stays first. The two grades therefore differ in the stability of their ranks and in the direction of some changes.

The Strategic Vision and the Emergency Programme monograph retain their original ranking exclusions. National grade pairs by urban or rural area remain unavailable. The workbook’s **COVID ranking sensitivity** sheet has the original and later annualized rates, ranks, and strict-exclusion flags for totals, girls and boys.

[Dropout sensitivity graph](../outputs/charts/secondary-progression/dropout-ranking-covid-sensitivity.png) · [Repetition sensitivity graph](../outputs/charts/secondary-progression/repetition-ranking-covid-sensitivity.png)

## Findings by reform

The figures in the following notes are total changes across each observation window.

- **National Charter.** Dropout fell modestly at both grades while repetition rose. The CSEFRS public-school series uses the atlas columns labelled 2000 and 2001, during early implementation. Its grade tables give totals only. [Graphic atlas, tables 16 and 17](https://www.csefrs.ma/wp-content/uploads/2017/10/ATLAS_Graphique.pdf#page=36)
- **Emergency Programme.** Grade 9 dropout declined for boys (−4.7 points) and girls (−3.1), while repetition rose for boys (+2.5) and girls (+1.0). Bac year 2 dropout and repetition both fell for each sex. The dropout decline was 7.0 points for boys and 5.1 for girls. The endpoint is the final programme year. Bac year 2 dropout in 2008–09 is 25.3% in the Ministry monograph and 28.1% in the graphic atlas. Both endpoints here use the monograph. [Ministry monograph, printed pp. 24–25 and 36–37](https://www.scribd.com/document/847942401/Monog2008-13-Partie1) · [Graphic atlas, table 17](https://www.csefrs.ma/wp-content/uploads/2017/10/ATLAS_Graphique.pdf#page=37)
- **Strategic Vision.** Public-school bac year 2 dropout fell from 27.0% to 17.1%. Grade 9 dropout changed little, from 19.1% to 19.3%. The Massar-based grade series starts in the adoption year and the paired table gives totals only. The separate HCP cycle series shows lower-secondary repetition rising for boys (+6.2 points) and girls (+5.1), while upper-secondary repetition fell for boys (−4.9) and girls (−3.6), from 2014–15 to the revised 2017–18 observation. A comparable grade-level repetition pair is missing. [Territorial atlas, table 2](https://www.csefrs.ma/wp-content/uploads/2019/12/ATLAS-TERRITORIAL-DE-LABANDON-SCOLAIRE-18-12-web.pdf#page=18) · [Project source register for HCP tables 3.9 and 3.10](../data/sources.json)
- **Framework Law.** Grade 9 repetition fell from 25.3% to 7.4% during a school year that overlapped with COVID-19. The decline was 19.0 points for boys and 16.7 for girls. Total grade 9 repetition rose to 32.7% in 2020–21. Bac year 2 repetition rose 0.1 point for girls and fell 1.9 for boys. [Ministry grade rates and source IDs](../data/raw/secondary-dropout-repetition.json)
- **Education Roadmap.** During the first observed year, grade 9 dropout and repetition fell for both sexes. Bac year 2 dropout rose 1.5 points for boys and 1.1 for girls, while repetition rose 3.2 points for boys and 3.6 for girls. The grade-level source ends in 2022–23. [Ministry grade rates and source IDs](../data/raw/secondary-dropout-repetition.json)

## Urban and rural comparisons

The Oriental regional yearbooks give a matched pair of AREF dropout rates for 2021–22 and 2022–23. The lower-secondary tables specify place of residence. The upper-secondary tables label the split urban or rural without specifying residence or school location.

| Cycle | Urban before → after | Urban pp/year | Rural before → after | Rural pp/year |
| --- | ---: | ---: | ---: | ---: |
| Lower secondary | 3.74% → 3.44% | −0.30 pp | 4.69% → 4.18% | −0.51 pp |
| Upper secondary | 2.83% → 3.04% | +0.21 pp | 4.29% → 3.08% | −1.21 pp |

The window spans one school year, so the annualized and total changes have the same values. These are cycle rates for one region. The matched tables have no sex split and give dropout only. The national 2012 repetition and 2018 dropout tables are individual public-school benchmarks. Matched grade pairs by setting or by the intersection of sex and setting remain missing. [HCP Oriental 2022, lower secondary](https://www.hcp.ma/region-oriental/docs/AHMesfichiers/ASR2022.pdf#page=133) · [HCP Oriental 2022, upper secondary](https://www.hcp.ma/file/243280/#page=142) · [HCP Oriental 2023, lower secondary](https://www.hcp.ma/region-oriental/docs/ASR2020/Annuaire%20Statitistique%20regional_ASR2023%20%282%29.pdf#page=146) · [HCP Oriental 2023, upper secondary](https://www.hcp.ma/region-oriental/docs/ASR2020/Annuaire%20Statitistique%20regional_ASR2023%20%282%29.pdf#page=158)

## Coverage and interpretation

- Matched grade rates were unavailable for the 1957, 1963, 1985 and 1990–91 reforms. The 1997, 2000, 2003 and 2008 markers concern higher education.
- The source populations and methods vary across the reform windows. The Charter and Vision observations cover public school grades, and the Vision atlas uses Massar administrative records. Keep national cycle averages, Oriental cycle rates and national grade rates in their respective series.
- Changes describe timing around each reform. The windows differ in length, overlap other events, and do not track the same pupils or estimate the effect of a reform. The 2019 and 2022 endpoints warrant particular care because of pandemic disruption and partial rollout, respectively. Blank bars represent data gaps.

[Workbook](../outputs/initial/MoroccanEducation.xlsx) · [Grade dropout graph](../outputs/charts/secondary-progression/dropout-before-after-reforms.png) · [Grade repetition graph](../outputs/charts/secondary-progression/repetition-before-after-reforms.png) · [Oriental urban–rural graph](../outputs/charts/secondary-progression/oriental-dropout-before-after-roadmap.png)
