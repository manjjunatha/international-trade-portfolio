# EUDR-Ready or Lose Europe? An Export Market & Product-Mix Model for Karnataka Coffee Exporters

Portfolio project 3 (Export). Data checked **8 December 2026**. Every number below is computed in `Coffee_Export_Model.xlsx` and repeated unchanged in the memo, report, deck and video.

## Decision (Scenario A, base)
- **Top 3 markets:** USA (78.9), Russia (58.4, provisional), Germany (56.8, provisional). Italy ranks 5th (39.2).
- **Instant-coffee shift:** 0%. At EU prices instant earns EUR 1.65 less than green per kg of green-bean equivalent (EUR 3.77 vs 5.43); it pays only above EUR 15.11/kg (India gets EUR 10.81/kg).
- **EUDR:** GO at Base cost, NO-GO at High cost. Cost EUR 32 / 67 / 147 per tonne (low / base / high, assumptions). Break-even premium EUR 43 / 135 / 586. India's volume-weighted EU premium: 6.1% vs 2.6% needed at Base.
- **Reversal:** EUDR flips to no-go if the weighted premium falls below 2.6% or cost reaches the High case (11.2% of unit value); Italy fails first (1.9%). Instant flips above EUR 15.11/kg.

## What changed in 2026 (corrections to the original PRD)
1. Soluble coffee enters EUDR only from 30 Dec 2027 (Delegated Reg. (EU) 2026/2102, via secondary summaries).
2. India is already classed low risk (Impl. Reg. (EU) 2025/1093, via secondary summaries).
3. Coffee is exempt from the US 10% Section 301 duty on India (USTR notice 23 Jul 2026, pp. 51-52, 55, 61-62). US general duty on coffee is Free (HTS 2026 Rev. 24).
4. On EU duties India is not at the full third-country rate: roasted 2.6% and soluble 3.1% (GSP), against Vietnam 0% (EVFTA) and Brazil 6.0% / 7.2% (Access2Markets, 8 Dec 2026). Green is 0% for all.
5. India-EU FTA not yet signed (signing scheduled 16 Dec 2026).

## Files
| File | What it is |
|---|---|
| `Coffee_Export_Model.xlsx` | 6 tabs, live formulas: 1_Sources, 2_India_Exports, 3_Market_Data, 4_Duties_Rules, 5_Scoring, 6_Decision |
| `Coffee_Recommendation_Memo.pdf` | 2-page decision memo |
| `Coffee_Report_Simple.pdf` | Plain-language report (4 pages) |
| `Coffee_Deck.pptx` | 12 slides |
| `Coffee_Explainer_3min.mp4` | 3:00 video, captions only (no text-to-speech was available) |
| `Coffee_Explainer_VoiceOver_Script.txt` | Timed voice-over script for recording |
| `comext_tidy_IT_DE_BE.csv` | Eurostat Comext extract in one table (3,456 rows) |
| `*.py` | Scripts: analysis, workbook build, charts, memo, report, deck, video |

## Folder layout
Root: README.md and the six deliverables. `data/` holds the Eurostat extract. `scripts/` holds the Python used to build everything (Scripts folder note: file paths inside the scripts point to the original build environment, so edit them before re-running).

## Method
Six markets (Italy, Germany, Belgium, Russia, USA, Japan) x two products (green 0901 11, soluble 2101 11). Score = 30% size and growth + 25% India price premium vs competitors + 25% duty and EUDR access + 20% India share. Scores are min-max within product; size is log-scaled; a component with no data is dropped and the weights re-normalised (Coverage column). Competitor mean = Vietnam, Brazil, Uganda, Indonesia (origins under 100 t excluded); price score needs 1,000 t of Indian volume. The EUDR cost model, buyer cost-sharing, conversion range and processing cost are labelled assumptions.

## Data checks that passed
- Italy green imports 2025: Eurostat 641,879 t vs press 641,234 t (+0.10%).
- Italy from India Jan-Sep 2026: Eurostat 43,168 t vs press 43,200 t (-0.07%).
- Brazil green to Russia 2025: Comtrade US$459.3 mn vs press US$459.3 mn (+0.01%).

## Limits (read before quoting)
- Not found in the files: Russian and Japanese import duties, MRL rules, Russia payment data, Vietnam Comtrade rows for 2024-25, Coffee Board tables by type and destination for 2023-2026. Russia and Japan scores are provisional; Germany's is provisional (soluble price premium n/s).
- Russia does not report to Comtrade: its "imports" are the sum of India, Brazil, Indonesia and Uganda exports to Russia (a floor). India to Russia in 2025 is 15,142 t in Comtrade mirror data vs 31,505 t in Coffee Board press figures; unresolved.
- Eurostat "World" imports for member states include intra-EU trade. HS6 does not separate arabica and robusta. Unit-value premiums mix quality and bean type.
- FTA line-level schedule not read: zero duty on roasted and soluble after the FTA is an assumption. The OJ text of Delegated Reg. 2026/2102 was not read.
- Files in the research bundle not used: TradeStat all-countries files (commodity unnamed, FY2022-23), Access2Markets trade-flow pages (units unclear), freight and contract documents, scanned PDFs.

## Sources
Full log with file names and page numbers: workbook tab `1_Sources`. Main links: Eurostat Comext https://ec.europa.eu/eurostat/databrowser/view/ds-045409 | UN Comtrade https://comtradeplus.un.org | TradeStat https://tradestat.commerce.gov.in | Access2Markets https://trade.ec.europa.eu/access-to-markets | US HTS https://hts.usitc.gov | USTR notice https://ustr.gov/sites/default/files/files/Press/Releases/2026/FLIP%20301%20Investigation%20Final%20Action%20FRN%207-23-26%20FINAL.pdf | Eurostat news https://ec.europa.eu/eurostat/web/products-eurostat-news/w/ddn-20261001-1 | Commerce factsheet https://www.commerce.gov.in/wp-content/uploads/2026/01/Factsheet-on-India-EU-trade-deal-27.1.2026.pdf | ICO https://ico.org | World Bank Pink Sheet https://www.worldbank.org/en/research/commodity-markets | USDA https://www.fas.usda.gov/data/coffee-world-markets-and-trade.
