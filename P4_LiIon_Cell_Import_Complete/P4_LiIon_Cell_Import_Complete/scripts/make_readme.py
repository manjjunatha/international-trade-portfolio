import csv, json
from openpyxl import load_workbook
V=json.load(open('/home/claude/vals.json')); RB=json.load(open('/home/claude/robust.json')); K=V['kpi']; g=V['grid']
pct=lambda x,d=1: f"{x*100:.{d}f}%"
NRB=len(RB); NH=sum(1 for r in RB if r['headline']==0)
P='/mnt/user-data/outputs/LiIon_Import_Model.xlsx'
wb=load_workbook(P,data_only=True); ws=wb['1_Sources']
rows=[[c.value for c in r] for r in ws.iter_rows(min_row=4,max_row=ws.max_row) if r[0].value]
csv.writer(open('/mnt/user-data/outputs/Source_Log.csv','w',newline='')).writerows(rows)
nform=sum(1 for w in load_workbook(P).worksheets for r in w.iter_rows() for c in r if isinstance(c.value,str) and c.value.startswith('='))
R=f"""# China or China+1? Landed-Cost and Supplier-Diversification Model for Lithium-ion Cell Imports into Bengaluru

Portfolio project #4 (Import). Data checked 9 December 2026. Built on official TradeStat, UN Comtrade and customs-notification data.

## Result
- **{V['dec_rec']*100:.0f}% shift from China on cost grounds.** At Base inputs a 20% shift to {V['dec_alts']} nets -US${-g['A|Base']['net'][1]:.2f} per kWh. At Base premia the answer is 0% in all nine scenario and probability cases.
- **Why:** the alternatives land {pct(V['dec_altprem'],0)} above China on the shifted volume; a shift pays only below about {pct(V['dec_sunkprem'],0)}, or if a lost kWh of output cost about US${V['dec_revM']:,.0f} (assumed US$40).
- **Robustness (tab 7):** the headline is 0% in {NH} of {NRB} price-case runs (Low, Base, High, Observed; FTA rates on and off). Only with Low premia does a certain China outage (Scenario B) make a shift pay; the headline rule also needs it to pay at Base odds, and it does not.
- **Duty correction:** a pack-maker pays {pct(V['dutylines']['cell'],0)} BCD on cells (Notif. 45/2025-Customs S.No.319/321, valid to 31 Mar 2028), not the {pct(V['dutylines']['mfn'],0)} tariff rate. Japan and Korea CEPAs give 0% (proof of origin; compiled tables); ASEAN is 6.0%, above the concession.
- **Imports (TradeStat):** US${V['ts_total'][3]/1000:.2f} bn in FY2025-26 (+{pct(K['growth']['fy26'],0)}); China {pct(K['china']['fy26'])} of value ({pct(K['chinahk']['fy26'])} with Hong Kong); HHI {K['hhi']['fy26']:,.0f}. Apr-Sep 2026: US${V['ts_total'][5]/1000:.2f} bn (+{pct(K['growth']['ytd26'],0)}, provisional).

## Files
| File | What it is |
|---|---|
| LiIon_Import_Model.xlsx | 7 tabs, {nform} live formulas: Sources, India imports (TradeStat), origin prices (BNEF + Comtrade evidence), duties, scoring, decision (with checks), robustness |
| LiIon_Recommendation_Memo.pdf | 2-page decision memo |
| LiIon_Deck.pptx | 12 slides, native charts |
| LiIon_Report_Simple.pdf | 5-page plain-language report |
| LiIon_Explainer_Video.mp4 | 3:00, captioned, silent (no text-to-speech was available) |
| LiIon_Voiceover_Script.txt | Script to record over the video |
| Source_Log.csv | Every fact, source, type (primary/secondary), status vs PRD |
| scripts/ | Build scripts (parse, model, robustness, extract, charts, PDFs, deck, video, README) and cellmap.json |

## How to use the model
Change the yellow cells on `5_Scoring` (scenario, probability case, price case incl. Observed, FTA switch, loss per kWh, volume, qualification cost) and read `6_Decision`. The check cells at the bottom of `6_Decision` must all read OK. Tab `7_Robustness` holds pasted results of scripted re-runs; refresh with `scripts/robustness.py` after changing inputs.

## Verification done
- TradeStat: overlapping financial years across files are identical; country sums tie to reported totals within 0.01%; monthly sums tie to the cumulative columns; Business Today and Koan figures tie to TradeStat.
- Duties: Notification 45/2025 and 02/2026 texts read; ASEAN entry 1311 read from the data pack; Japan entry 650 read from the compiled table in the pack; Korea entry 808 read from a compiled table (custada.in); quantity unit NOS confirmed on ICEGATE.
- Model: independent Python re-computation of landed costs and net benefit matches the workbook.

## Known gaps
- Japan and Korea CEPA rates come from compiled tables, not the Gazette; ASEAN entry 1311 is the 2011 text. Later amendments not checked.
- EU-FTA rate for 8507 60 not found. DGTR portal not queried (web search found no case). Lithium-compound duty change unresolved and excluded.
- TradeStat F flag (Apr-Sep 2026) is undefined; Oct-Dec 2026 not yet available.
- Comtrade: no 2024-25 data for Vietnam; no quantity for Korea, Indonesia, Vietnam. Unit values mix cells and packs.
- Origin premia, freight, risk ratings, disruption odds, loss per kWh, qualification cost and volume are assumptions with ranges (yellow cells).

Not investment or legal advice.
"""
open('/mnt/user-data/outputs/README.md','w').write(R)
print(nform, NH, NRB)
