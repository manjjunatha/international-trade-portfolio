# What Will CBAM Really Cost a Karnataka Steel Exporter, and What Discount Should It Offer a German Buyer?

Project 1 · International Business · Manjunatha P · Rebuilt and verified 8 December 2026

## Answer in four lines
1. **2027 CBAM cost per tonne (CN 7208, India):** about **€326** on EU default values (49% of a €665/t price) versus about **€95** on verified data (14%). 2026: €262 versus €84.
2. **Verify.** Saving €231/t in 2027 and €267/t from 2028; breakeven about **108 tonnes a year** (132 t with a €50,000 set-up).
3. **Offer about 7% (about €48/t)** in 2027 German contracts, as a 50/50 cost-sharing clause tied to the Commission's weekly price, and only on verified data. Walk-away 14%.
4. The "15–22% price cut" headline (GTRI) matches the **verified** cost, not the default one (which is 39–71%).

## Files
| File | What it is |
|---|---|
| `CBAM_Calculator.xlsx` | 6 tabs, 436 live formulas, 0 errors: 1_Rules (legal citations), 2_Inputs (scenarios), 3_Calculator (2026–2034), 4_Decision (pass-through, NPV, breakeven), 5_Sensitivity, 6_Data (official figures used) |
| `CBAM_Recommendation_Memo.pdf` | 2-page memo with recommendation box and clause |
| `CBAM_Report_Simple.pdf` | 5-page plain-language report with sources |
| `CBAM_Deck.pptx` | 12-slide deck, native charts |
| `CBAM_Explainer_Video.mp4` | 3-minute narrated explainer (What / Why / How / Where), 1080p, captions burned in |
| `CBAM_Voiceover_Script.txt` | Exact narration text used in the video |
| `Source_Log.csv` | Every data point: value, source, URL, type, verification status, action |
| `charts/` | The PNG charts used in the memo, report and video |
| `scripts/` | Python scripts that built the workbook, charts, PDFs, deck and video (paths point to the build environment) |
| `extras/` | `Interview_Prep.md`, `LinkedIn_Post.md`, `Resume_Bullet.md`, `CBAM_Explainer_Video_captions.srt` |

The video voice is a synthetic text-to-speech voice (Kokoro). Re-record it yourself from `CBAM_Voiceover_Script.txt` if you prefer your own voice.

## Corrections to the original pack (important)
| # | Original | Corrected | Why |
|---|---|---|---|
| 1 | JSW "reports" 2.30 tCO2/tcs for FY26 | JSW's filed FY2025-26 BRSR actual is **2.423**; 2.30 on its website is the **FY26 target** | JSW targets table vs BRSR filing (2 Jul 2026) |
| 2 | Default value cited to Reg. 2025/2621 | Cited to 2025/2621 **as corrected by Reg. (EU) 2026/1740** (31 Jul 2026, retroactive to 1 Jan 2026). Value for India CN 7208 unchanged at 4.28 | Correcting act changed several values; mark-up now applied in the registry |
| 3 | CSCF "check whether it applies" | **100% for 2026–2030** (Implementing Decision (EU) 2026/1862); 2031–2034 not set, 1.0 assumed | Decision of 23 Jul 2026 |
| 4 | Future price €80 | Base **€85** (ICE Dec-2027 about €86; ABN AMRO Q4 forecast €86), range €60–120, plus a rising-path option | Latest forward prices |
| 5 | Verified case 2.30 | Base **2.42** (range 2.18–3.20 from five Indian producers' reports) | Point 1 |
| 6 | Verified case 2026 ≈ €75; "15–22% plausible only on default values" | Verified 2026 = **€84**; the headline matches **verified** cost; default is 39–71% of price | Unit value now €665/t (Nov 2026 market), not an unspecified Comext figure |
| 7 | Unit value from Comext (not yet obtained) | Official EU import data now used: 2024 €657/t, 2025 €579/t, Jan–Sep 2026 €544/t (low case), Aug–Sep 2026 €685/€632/t. Base €665/t = current spot, consistent with Aug–Sep | EU Trade Explorer export supplied 8 Dec 2026 |
| 8 | Safeguard "note only" | New EU steel regime, Reg. (EU) 2026/1384, 50% out-of-quota duty from 1 Jul 2026 | Replaced the safeguard on 30 Jun 2026 |
| 9 | Q3 price flagged "verify" | Q3 = €82.32 confirmed on the Commission page; **Q4 still unpublished** (due 4 Jan 2027) | Commission page supplied |
| 10 | Verified-intensity range 1.95–2.60 | **2.18–3.20** from AM/NS, JSW, Jindal, SAIL and Tata BRSR / sustainability reports | Company reports supplied |
| 11 | Germany treated as a major destination | Germany took about 40 t in 2025; Italy, Belgium, Spain and Denmark take 98% | Eurostat exports supplied |

## Where Indian steel actually goes (official data)
EU imports of CN 7208 from India in 2025: 805,973 t in total. Italy 282,297 t (35%), Belgium 255,659 t (32%), Spain 131,697 t (16%), Denmark 125,742 t (16%); Germany only about 40 t (3,297 t in 2023; 16 t in 2024). In Jan–Sep 2026 Italy took 243,559 t at €501/t, Belgium 145,848 t at €583/t, Spain 103,934 t at €596/t. India's own HS 7208 exports were US$1,240.96m in 2025 (TradeStat); the EU took about 42% of that value. The German buyer is therefore a scenario, as the brief specifies; CBAM is charged per tonne on the importer of record, so the cost per tonne is the same for an Italian or Belgian buyer.

## How the numbers were checked
**Read directly from official texts (supplied PDFs):**
- India default value for CN 7208: 4.280 direct, N/A indirect, 4.280 total, route (C) (Annex I of Implementing Regulation (EU) 2026/1740, India table).
- Mark-up 10% / 20% / 30% (Annex I opening text of 2026/1740).
- Benchmark for CN 7208: Column B 1.370 (C); Column A 0.044 (Implementing Regulation (EU) 2025/2620, Annex point 5.3), and Equation 6.
- CSCF 100% for 2026–2030 (Implementing Decision (EU) 2026/1862, recital 9).
- Quarterly certificate prices 75.36 / 75.28 / 82.32 and the Q4 publication date of 4 Jan 2027 (Commission price page).
- System boundary (direct emissions plus precursors) in Implementing Regulation (EU) 2025/2547, Art. 3(2).

**Official statistics (supplied exports):** Eurostat Comext via the EU Trade Explorer (imports by member state, monthly to Sep 2026) and TradeStat (India's exports).

**Company reports (supplied):** JSW BRSR FY25 (2.436), AM/NS India (2.18), Jindal (2.79), SAIL (3.01), Tata Steel BRSR (3.2 standalone, 2.7 consolidated). Boundaries differ.

**Still secondary:** CBAM factor schedule 2026–2034 (Directive 2023/959, four sources), market prices (Eurometal), the carbon-price outlook, GTRI's 15–22%, India's EU quota (about 1.64 Mt, single source), and the verification cost range (vendor estimate).

**Provisional benchmarks:** Reg. 2025/2620 recital 10 says the 2026 benchmarks will be updated for goods imported from 1 Jan 2027, so 1.370 may change.

**Arithmetic:** the 2026 default case was recomputed by hand (€261.87) and matches the model; 3.372 certificates/t matches an independent worked example. All check cells in `3_Calculator` show OK. Tab `6_Data` holds every official figure used.

## Assumptions to replace with real data
Verified intensity (proxy range 2.18–3.20; base 2.42 = JSW, a Karnataka producer), base unit value (€665 is current spot; official 2026 year to date €544), exporter's shipment volume (100,000 t/yr is hypothetical), verification cost (€5,000–50,000, market estimate) and set-up cost (€50,000), discount rate 10%, constant unit value, carbon price after 2026.

## Verification cost (no quotes obtained)
No verifier quotes were obtained in time. The model uses a market range of €5,000–50,000 per installation per year (CBAMGuide, April 2026), base €25,000, plus €50,000 one-off set-up. The conclusion does not depend on it: breakeven is about 108 t/yr at the base case and about 614 t/yr at the worst case in the grid (€100,000 a year, €60 carbon price). To replace it, get two or three written quotes (annual fee, pre-assessment cost, travel) from verifiers accredited for iron and steel and type them into `2_Inputs` C12 and C13.

## After 4 January 2027
Type the Q4 2026 price into `1_Rules!C11`; the model averages all four quarters (a GreenCalculus estimate of €85.70 is unofficial and would give about €79.7). Update the memo and deck.

## Limitations
Verified case uses the same column-B benchmark as the default case; for actual data the law uses process benchmarks (column A) with precursor adjustments. Quotas, anti-dumping duties, freight and any recognition of India's carbon market are not modelled. Not legal or investment advice.
