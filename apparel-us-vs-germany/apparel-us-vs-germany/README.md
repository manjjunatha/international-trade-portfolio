# US or Germany? A market-reallocation model for Bengaluru apparel exporters under the India–EU FTA

**Portfolio project #2 · International Business** · Manjunatha P · Data checked to **6 December 2026**

## The answer

| | |
|---|---|
| **Recommended shift** | **30% of capacity to Germany by FY2028**, phased 10% → 20% → 30% |
| **Lead lines (HS6)** | **610990** MMF T-shirts · **620443** women's synthetic dresses · **610910** cotton T-shirts |
| **Addressable German imports (top 3, 2025)** | €5,345 mn, of which India supplies 4.1%; headroom vs leading supplier €883 mn |
| **Breakeven price ratio** | **0.85**: Germany nets the same as the US even at a price 15% below the US price (base case, 50% pass-through). India's actual German/US price ratio on these lines: 1.48 per piece |
| **Reversal condition** | Cut the shift if the German/US price ratio for the top 3 falls below **0.96**, or if the FTA slips beyond 2028 while the US removes Section 301 on India |

The call holds in all four scenarios and at 30%, 50% and 70% pass-through. It weakens only if you assume the German price premium away entirely *and* the FTA is delayed *and* pass-through is 30%: the rule then gives 20%.

## Files

| File | What it is |
|---|---|
| `model/Apparel_Reallocation_Model.xlsx` | 6-tab model (1,454 live formulas, 0 errors, 8 check-sums all OK). Levers are the yellow cells in `5_Scoring` (scenario A/B/C/D, pass-through s, price concession, mix haircut, FX) |
| `Apparel_Recommendation_Memo.pdf` | 2-page decision memo |
| `Apparel_Deck.pptx` | 12-slide board deck (native, editable charts) |
| `Apparel_Report_Simple.pdf` | 4-page plain-language report |
| `Apparel_Explainer_3min.mp4` | 3:00 explainer, 1080p, with burnt-in captions (silent: record the voice-over from `Explainer_Script_Storyboard.md`) |
| `Explainer_Script_Storyboard.md` | Timed voice-over script, shot list, on-screen text |
| `Publishing_Kit.md` | LinkedIn post, resume bullet, 10 interview model answers |

## Method

1. **Pick the lines.** TradeStat (DGCI&S) chapter 61 and 62 exports at HS6, FY2024-25 and FY2025-26. Keep India's 11 biggest lines and drop any where German imports are under €400 mn (drops 621142). All 10 are core Bengaluru categories (tops, shirts, dresses, bottoms, babywear).
2. **Size Germany.** Eurostat Comext DS-045409: German imports from World, Extra-EU, India, Bangladesh, China, Türkiye and Viet Nam, 2023–2025 (value and kg), plus monthly to September 2026.
3. **Shares and unit values.** Share = origin ÷ World. UV = € ÷ kg. Per-piece prices from CN8 supplementary units.
4. **EU duties.** TARIC (reference date 6 Dec 2026): MFN 12% on all 10 lines; India 9.6% GSP today, 0% after the FTA; Bangladesh 0% (EBA); Türkiye 0% (customs union); Viet Nam 0% (EVFTA, from 1 Jan 2025); China 12%.
5. **US side.** UN Comtrade (US imports by partner, 2025, pieces); USITC HTS column-1 rates; USTR Section 301 (India and Bangladesh 10%; China, Viet Nam, Türkiye 12.5%; China also 7.5% List 4A).
6. **Landed index** = UV × (1 + duty) per origin and market.
7. **Line score** = 30% headroom + 30% duty swing vs rivals + 20% UV competitiveness + 20% CAGR, each min-max normalised.
8. **Scenarios** A Base, B Delay, C US deal (from the PRD) and D, added for the USTR excess-capacity proposal of 25 Nov 2026.
9. **Breakeven.** Net realisation = P × (1 − s × τ); breakeven ratio = (1 − s τ_US) ÷ (1 − s τ_DE), compared with India's actual German/US price per piece.
10. **Shift rule** (PRD): the highest of 0/10/20/30% where the Germany-minus-US margin gap stays ≥ 0 in Base and in Delay, after a 2% extra price cut per 10 points of capacity moved.

### Formulas (as in the workbook)

- Share = Imports(origin) ÷ Imports(World) · UV = € ÷ kg · CAGR = (V2025 ÷ V2023)^(1/2) − 1
- Headroom = Market × (Leader share − India share)
- Duty swing vs rivals = weighted competitor EU duty − India EU duty (scenario)
- UV competitiveness = weighted competitor landed index ÷ India landed index
- Gap(x) = ARadj × (1 − δ·x/10) × (1 − s τ_DE) − (1 − s τ_US), weighted by German market size over the top 3

## Corrections to the 25 Nov 2026 PRD (re-verified 6 Dec 2026)

| PRD said | Verified | Effect |
|---|---|---|
| EU GSP withdrawn on apparel from 1 Jan 2026 (9.6% → 12%) | **Wrong for apparel.** TARIC still shows 9.6% GSP for Indian ch. 61/62. Only textiles (S-11a) are graduated for 2026–28; apparel (S-11b) is not (Access2Markets, 1 Dec 2025) | FTA duty swing is **9.6 points**, not 12. Scenario B keeps the PRD's 12% as a stress case |
| Bangladesh graduates Nov 2026, GSP to 2029 | **Graduation deferred to 24 Nov 2029** (UNGA, 29 Oct 2026); EBA continues, then a 3-year EU transition | Bangladesh's duty-free edge lasts longer |
| Gokaldas ~75% US, UK+EU ~10% | North America ~84% of export revenue; Europe ~15%, target 25–30% in 3–5 years | Benchmark updated |
| US 301 effective 25 Jul | Effective **24 Jul 2026** | Date fixed |
| (not in PRD) | **USTR proposed excess-capacity tariffs on 25 Nov 2026**: India up to 25% (17% with a deal), Viet Nam up to 35%, Bangladesh up to 18%; not in force; comments due 5 Jan 2027 | Added Scenario D |
| FTA signing mid-Dec | Signing set for **16 Dec 2026** in Brussels; entry into force 2027 | Re-run after signing |

## Source log

| # | Source | Query | URL |
|---|---|---|---|
| Q1 | TradeStat EIDB (DGCI&S) | Chapter-wise, ch. 61 & 62, 6-digit, US$ mn, FY2025-26 | https://tradestat.commerce.gov.in/eidb/chapter_wise_all_commodities_export |
| Q2–Q5 | Eurostat Comext DS-045409 | DE imports, 7 partners, HS6 & CN8, annual 2023–25 + monthly to Sep 2026 | https://ec.europa.eu/eurostat/web/international-trade-in-goods/database |
| Q6 | UN Comtrade public API | USA imports, partners 0/699/50/156/792/704, 2025 | https://comtradeapi.un.org/public/v1/preview/C/A/HS |
| Q7 | EU TARIC | 6109100010, 6111209000, 6203423500; ref. 06-12-2026 | https://ec.europa.eu/taxation_customs/dds2/taric/taric_consultation.jsp |
| Q8 | USITC HTS | 10 HS6 headings, column-1 general | https://hts.usitc.gov/ |
| Q9 | USTR Section 301 final action | FRN 23 Jul 2026 | https://ustr.gov/sites/default/files/files/Press/Releases/2026/FLIP%20301%20Investigation%20Final%20Action%20FRN%207-23-26%20FINAL.pdf |
| Q10 | USTR excess-capacity proposal (law-firm summary) | 25 Nov 2026 | https://globalimportblog.bakermckenzie.com/2026/11/25/us-ustr-proposes-section-301-tariffs-on-14-economies-over-structural-excess-capacity/ |
| Q11 | Access2Markets GSP 2026–28 | India excluded sections | https://trade.ec.europa.eu/access-to-markets/en/news/gsp-system-updates-period-2026-2028 |
| Q12 | Ministry of Commerce FTA factsheet | 27 Jan 2026 | https://www.commerce.gov.in/wp-content/uploads/2026/01/Factsheet-on-India-EU-trade-deal-27.1.2026.pdf |
| Q13 | PIB, Ministry of Textiles | T&A exports by country FY24–FY26 | https://pib.gov.in/PressReleasePage.aspx?PRID=2290322 |
| Q14 | ECB reference rate (Bank of Finland table) | EUR/USD 2025 average 1.1300 | https://www.suomenpankki.fi/en/statistics/interest-rates-and-exchange-rates/exchange-rates/average-annual-exchange-rates-for-the-year-2025/ |
| Q15 | bdnews24 | Bangladesh LDC deferral | https://bdnews24.com/economy/qro0l7696k |

Full fact-check table with primary/secondary flags: workbook tab `1_Sources`.

## Assumptions (all labelled in the workbook)

| Assumption | Base | Range tested | Basis |
|---|---|---|---|
| Pass-through s (share of duty the exporter absorbs) | 50% | 30–70% | No public data on duty incidence for Indian apparel |
| Extra price cut to win German volume (δ) | 2% per 10 pts shifted | 1–4% | Judgement; makes larger shifts harder to justify |
| Mix haircut q (share of German price premium due to costlier products) | 0% | 0% and 100% | PRD uses the raw unit-value ratio; 100% shows the pure duty effect |
| FX | 1.13 US$/€ | — | ECB 2025 average |
| US MFN per HS6 | Main 8-digit line | Range shown in `4_Duties` | USITC HTS |

## Audit checks

- All 20 India/World values in the main Comext pull match an independent screening pull; 12 monthly values sum exactly to each 2025 annual total; CN8 values sum exactly to HS6 values.
- HS6 codes are identical across TradeStat (ITC-HS 2022), Comext (HS 2022) and Comtrade (H6); none of the 10 lines changed in HS 2022.
- Thin volumes (< 100 t) flagged only for Viet Nam in 620442 and 611120 (competitor UVs, not India's).
- The recommendation does not change between s = 30% and 70%, or between Scenarios A and B.
- Rank stability: 610990 and 620443 stay top 3 under all 5 weight sets tested; 610910 under 4 of 5.

## Limitations

No firm cost data, so margins are compared through prices and duties only; pass-through is assumed; unit values hide quality and product-mix differences (Germany's higher per-piece price partly reflects what it buys); US net-weight data are mostly estimated, so cross-market prices are per piece and babywear (611120) is excluded from the price comparison; Bengaluru HS6 district data (DGCI&S FTDDP) need a paid login, so line selection uses national data; the FTA is not yet signed, so staging and rules of origin must be re-checked after 16 December 2026; 2025 US flows were distorted by the IEEPA tariffs later struck down (20 Feb 2026). German imports of these lines fell 16% in January–September 2026, a demand risk the phased shift is designed to manage.

*Not investment or legal advice.*
