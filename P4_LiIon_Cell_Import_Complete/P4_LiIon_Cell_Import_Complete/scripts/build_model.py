import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

F = "Arial"
BLUE = Font(name=F, size=10, color="0000FF")
BLK = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
HDR = Font(name=F, size=10, bold=True, color="FFFFFF")
TTL = Font(name=F, size=14, bold=True, color="1F2933")
NOTE = Font(name=F, size=9, italic=True, color="52606D")
HFILL = PatternFill("solid", fgColor="1F2933")
YEL = PatternFill("solid", fgColor="FFFF00")
GRY = PatternFill("solid", fgColor="E4E7EB")
GRN = PatternFill("solid", fgColor="DCEFE2")
thin = Side(style="thin", color="BCCCDC")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")

wb = Workbook()
CM = {}  # cell map: label -> "Sheet!Cell"


def put(ws, ref, v, font=BLK, fmt=None, fill=None, wrap=False, bold=False):
    c = ws[ref]
    c.value = v
    c.font = BOLD if bold else font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if wrap:
        c.alignment = WRAP
    c.border = BOX
    return c


def hdr(ws, row, labels, col=1):
    for i, l in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=l)
        c.font = HDR
        c.fill = HFILL
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = BOX


def title(ws, text, sub=None):
    ws["A1"].value = text
    ws["A1"].font = TTL
    if sub:
        ws["A2"].value = sub
        ws["A2"].font = NOTE


ORIG = ["China", "South Korea", "Japan", "Vietnam", "Malaysia", "Indonesia", "EU (Poland/Hungary)"]
N = len(ORIG)

# ---------------------------------------------------------------- 1_Sources
ws = wb.active
ws.title = "1_Sources"
title(ws, "1_Sources - fact-check of PRD Section 5 and every data point used",
      "Checked 7 Dec 2026. Type: P = primary/official document, S = secondary (press, aggregator, law-firm). Status shows what changed vs the PRD.")
hdr(ws, 4, ["ID", "Fact", "Value as verified", "Source", "URL", "Type", "Status vs PRD"])
S = [
 ("T1", "India imports of HS 85076000 by country, FY2022-23 to FY2025-26 (value US$ million and quantity)", "Three TradeStat annual files; overlapping years identical; country sums tie to reported totals", "Ministry of Commerce, TradeStat (EIDB), report generated 8 Dec 2026", "Data pack: 01_TradeStat_India_Imports/Value_USD_Million/", "P", "REPLACES the earlier Comtrade-derived calendar-year panel"),
 ("T2", "Monthly imports Apr-2025 to Sep-2026", "Apr-Sep 2026 flagged F; Oct-Dec 2026 flagged A and empty (not yet available); legend for F/A not in the exports", "TradeStat monthly files", "Data pack: 01_TradeStat_India_Imports/", "P", "Used for Apr-Sep comparison only; F-flag figures treated as provisional"),
 ("T3", "Quantity unit for 85076000", "NOS (numbers of pieces), Rate 20%, Policy Free", "ICEGATE tariff enquiry screenshots (master, CN, JP, KR, ID)", "Data pack: 04_Indian_Tariff_Enquiry/", "P", "Confirms quantity is in NOS; unit values mix cells and packs"),
 ("T4", "Press and Koan figures (Rs 41,667 crore FY26; Rs 15,721 crore Q1 FY27; China 83.6% and US$3.9bn)", "All tie to TradeStat (implied exchange rates plausible; Koan share equals TradeStat share)", "Business Today 22 Oct 2026; Koan Advisory 2026", "https://www.koanadvisory.com/storage/2026/09/Beyond-Approximations-Vol-1_compressed.pdf", "S", "VERIFIED against TradeStat (see 2_India_Imports cross-checks)"),
 ("T5", "Earlier GTAIC / Comtrade-derived calendar-year panel", "China about 93% of CY2025 value", "GTAIC (aggregator)", "n/a", "S", "REMOVED: conflicts with TradeStat by country of origin; do not use"),
 ("C1", "UN Comtrade exports of HS 850760 by exporter, 2023-2025 (value, net weight, quantity)", "China, Korea, Japan, Vietnam (2023 only), Malaysia, Indonesia, Poland, Hungary; the two CSVs are identical", "UN Comtrade official data, downloaded 8 Dec 2026", "Data pack: 02_UN_Comtrade_Exports/", "P", "Gaps: Vietnam 2024-25 not reported; Korea/Indonesia/Vietnam quantity not reported; Korea 2024 weight missing"),
 ("C2", "Export unit values", "Depend on product mix (cells vs packs vs consumer batteries)", "Derived from C1", "n/a", "P", "Shown as evidence and as an 'Observed' stress case only, not as like-for-like prices"),
 ("D1", "Tariff rate, 8507 60 00", "BCD 20%; ICEGATE also shows parts 85079020 at 5% and 85079090 at 10%", "ICEGATE tariff enquiry; Circular 45/2026-Customs", "Data pack: 04_Indian_Tariff_Enquiry/", "P", "Confirmed"),
 ("D2", "Concessional BCD: S.No.319/321 cells for battery or pack manufacture 5% (condition 3, end-use); S.No.325 all other 10%; S.No.322 EV pack 15%", "Texts read", "Notification 45/2025-Customs, 24 Oct 2025", "https://www.caalley.com/cus25/cst-45-2025.pdf", "P", "CORRECTS PRD: a pack-maker pays 5%, not 20%"),
 ("D3", "Extension of S.No.319/320/321 to 31 Mar 2028", "Items 166-168, in force 2 Feb 2026", "Notification 02/2026-Customs, 1 Feb 2026", "https://www.indiabudget.gov.in/doc/cen/cus0226.pdf", "P", "Verified in primary text"),
 ("D4", "SWS and IGST", "SWS 10% of BCD (assumed); IGST 18% (creditable, excluded)", "Tariff aggregators", "https://eximpe.com/hsn/battery-hsn-code", "S", "Unverified in ICEGATE; SWS is an input cell"),
 ("F1", "Japan CEPA preferential BCD for 8506 to 8508 all goods", "0.0% (entry 650)", "Consolidated table of Notif. 69/2011 (806 items), substituted through 20/30.03.2021; CBIC Instruction 19/2023", "Data pack: 99_Unclassified_Source_Files/Unclassified_scan_dd.pdf; 03_FTA_Customs_Notifications/Japan_CEPA/", "P/S", "Compiled table (scan), not checked against the Gazette. Japan lands at 0% BCD with proof of origin; the original 2011 text (9.1%) is superseded"),
 ("F2", "ASEAN-India preferential BCD for 850740 to 850819 (includes 850760)", "6.0% for Malaysia, Singapore, Thailand, Vietnam, Myanmar, Indonesia, Brunei, Laos; 8.0% Philippines (entry 1311)", "Notification 46/2011-Customs, 1 Jun 2011", "Data pack: 03_FTA_Customs_Notifications/ASEAN_India_FTA/", "P", "REFUTES the aggregator claim of 0%. Later amendments to this line are not in the pack; the 14/2026 file amends other notifications"),
 ("F3", "India-Korea CEPA preferential BCD for 850730 to 850790 (includes 850760)", "0.00% (entry 808)", "Notif. 152/2009-Customs consolidated table (amended to 36/2019; HS2022 changes of 60/2021 incorporated), custada.in", "https://custada.in/CUSTADA-Online/document/document/Ntfn-152-31.12.2009.htm", "S", "NEW: Korea lands at 0% BCD with proof of origin. Compiled table, not checked against the Gazette; the 2011 staged rate (10.94%) is superseded"),
 ("F4", "India-EU FTA status", "Concluded 27 Jan 2026. Signing expected 16 Dec 2026 (Brussels). Entry into force expected H1 2027. EC proposal COM(2026) 483 final", "Business Standard 22 Nov 2026; European Commission", "https://data.consilium.europa.eu/doc/document/ST-13066-2026-INIT/en/pdf", "P/S", "Schedule for 8507 60 00 NOT FOUND"),
 ("L1", "Budget 2026-27 extension of cell-making capital-goods exemption to BESS cells", "Extension to 31 Mar 2028", "Union Budget 2026-27 annexure", "https://www.indiabudget.gov.in/doc/cen/dojstru1.pdf", "P", "Context only"),
 ("L2", "Lithium carbonate/oxide/hydroxide duty change", "Sources conflict", "Kochhar & Co vs other law-firm notes", "https://kochhar.com/wp-content/uploads/2026/02/Union-Budget-2026-27-Newsletter-1.pdf", "S", "UNRESOLVED: excluded from the model"),
 ("L3", "BIS compulsory registration", "IS 16046 (Part 2):2018 portable sealed secondary lithium cells and batteries, under CRS (Scheme II)", "BIS Scheme II page", "https://www.bis.gov.in/product-certification/products-under-compulsory-certification/scheme-ii-registration-scheme/?lang=en", "P", "Refined from the PRD; EV traction cells fall under IS 16893 (CRS coverage not verified)"),
 ("L4", "Trade remedies on 850760", "No Indian anti-dumping case on Li-ion cells found in a 7 Dec 2026 search; ITC and IFC databases show none at 19 Oct 2026", "cusbuzz.com; importsfromchina.com", "https://www.cusbuzz.com/custom-duty-india-lithium-ion-battery-hs-85076000", "S", "dgtr.gov.in not queried"),
 ("P1", "Cell and pack prices", "Global cell US$74/kWh; pack US$108; China pack US$84; Europe +56%; NA +44%", "BloombergNEF Battery Price Survey, 9 Dec 2025", "https://about.bnef.com/insights/clean-transport/lithium-ion-battery-pack-prices/", "P/S", "Price anchor; origin premia are assumptions with an Observed stress case"),
 ("A1", "Origin premia, freight, sea days, risk ratings, disruption probabilities, loss per kWh, severity exponent, volume, qualification cost", "Assumptions with low/base/high", "Author's assumptions (yellow cells)", "n/a", "A", "No public source exists; the decision is tested across ranges"),
 ("X1", "EU-27 total", "Built from TradeStat country rows; no Croatia or Cyprus rows appear in TradeStat", "TradeStat", "n/a", "P", "Scale proxy for the EU origin"),
]
for i, row in enumerate(S):
    r = 5 + i
    for j, v in enumerate(row):
        put(ws, ws.cell(row=r, column=j + 1).coordinate, v, wrap=True)
for col, w in zip("ABCDEFG", [6, 34, 48, 40, 38, 7, 48]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A5"

# ---------------------------------------------------------------- 2_India_Imports
import sys, json as _json
sys.path.insert(0, "/home/claude")
from common import pretty, EU27
TS = _json.load(open("/home/claude/tradestat.json"))
ws2 = wb.create_sheet("2_India_Imports")
title(ws2, "2_India_Imports - India's imports of HS 85076000 by country of origin (TradeStat, primary)",
      "Source: Ministry of Commerce TradeStat (Export Import Data Bank), report generated 8 Dec 2026. Values US$ million; quantity in NOS (ICEGATE unit for 85076000). Blue = typed from source.")
FYS = ["FY2022-23", "FY2023-24", "FY2024-25", "FY2025-26"]
allc = sorted(set(TS["countries"]) | set(TS["ytd"]["v26"]) | set(TS["ytd"]["v25"]), key=lambda c: -(TS["FY"].get(c, {}).get("FY2025-26", (0, 0))[0]))
hdr(ws2, 5, ["Country (TradeStat name)", "FY2022-23", "FY2023-24", "FY2024-25", "FY2025-26", "Apr-Sep 2025", "Apr-Sep 2026 (flag F)", "Qty FY2024-25 (NOS)", "Qty FY2025-26 (NOS)", "Qty Apr-Sep 2025", "Qty Apr-Sep 2026",
              "Share FY2022-23", "Share FY2023-24", "Share FY2024-25", "Share FY2025-26", "Share Apr-Sep 2026", "Share Apr-Sep 2025", "Unit value FY2025-26, US$/NOS", "Unit value Apr-Sep 2026, US$/NOS", "EU-27 member (1/0)"])
ws2.row_dimensions[5].height = 48
N0 = 6
ROWOF = {}
n = len(allc)
NL = N0 + n - 1
NT = NL + 1
for i, c in enumerate(allc):
    r = N0 + i
    ROWOF[c] = r
    put(ws2, f"A{r}", c)
    for j, fy in enumerate(FYS):
        put(ws2, ws2.cell(row=r, column=2 + j).coordinate, round(TS["FY"].get(c, {}).get(fy, (0, 0))[0], 4), BLUE, "#,##0.00")
    put(ws2, f"F{r}", round(TS["ytd"]["v25"].get(c, 0), 4), BLUE, "#,##0.00")
    put(ws2, f"G{r}", round(TS["ytd"]["v26"].get(c, 0), 4), BLUE, "#,##0.00")
    put(ws2, f"H{r}", TS["FY"].get(c, {}).get("FY2024-25", (0, 0))[1], BLUE, "#,##0")
    put(ws2, f"I{r}", TS["FY"].get(c, {}).get("FY2025-26", (0, 0))[1], BLUE, "#,##0")
    put(ws2, f"J{r}", TS["ytd"]["q25"].get(c, 0), BLUE, "#,##0")
    put(ws2, f"K{r}", TS["ytd"]["q26"].get(c, 0), BLUE, "#,##0")
    for col, src in zip("LMNO", "BCDE"):
        put(ws2, f"{col}{r}", f"={src}{r}/{src}${NT+1}", fmt="0.00%")
    put(ws2, f"P{r}", f"=G{r}/G${NT+1}", fmt="0.00%")
    put(ws2, f"Q{r}", f"=F{r}/F${NT+1}", fmt="0.00%")
    put(ws2, f"R{r}", f'=IF(I{r}>0,E{r}*1000000/I{r},"")', fmt="#,##0.00")
    put(ws2, f"S{r}", f'=IF(K{r}>0,G{r}*1000000/K{r},"")', fmt="#,##0.00")
    put(ws2, f"T{r}", 1 if c in EU27 else 0, BLUE, "0")
put(ws2, f"A{NT}", "Sum of countries", bold=True)
for col in "BCDEFGHIJK":
    put(ws2, f"{col}{NT}", f"=SUM({col}{N0}:{col}{NL})", fmt="#,##0.00" if col in "BCDEFG" else "#,##0", bold=True)
put(ws2, f"A{NT+1}", "Total (as reported by TradeStat; Apr-Sep = sum of monthly total rows)", bold=True)
for col, v in zip("BCDE", [TS["tot_fy"][f] for f in FYS]):
    put(ws2, f"{col}{NT+1}", v, BLUE, "#,##0.00")
MROW = NT + 20
put(ws2, f"F{NT+1}", f"=SUM(B{MROW+1}:G{MROW+1})", fmt="#,##0.00")
put(ws2, f"G{NT+1}", f"=SUM(B{MROW+2}:G{MROW+2})", fmt="#,##0.00")
put(ws2, f"A{NT+2}", "Check: sum of countries vs reported total (%)", bold=True)
for col in "BCDEFG":
    put(ws2, f"{col}{NT+2}", f"=({col}{NT}-{col}{NT+1})/{col}{NT+1}", fmt="0.000%")
put(ws2, f"A{NT+3}", "Check: shares sum to 100%", bold=True)
for col in "LMNOPQ":
    put(ws2, f"{col}{NT+3}", f"=SUM({col}{N0}:{col}{NL})", fmt="0.00%")
CM["chk_ts_diff"] = f"2_India_Imports!B{NT+2}:G{NT+2}"
CM["chk_ts_shares"] = f"2_India_Imports!L{NT+3}:Q{NT+3}"
C = ROWOF["CHINA P RP"]; HK = ROWOF["HONG KONG"]
# KPIs
K0 = NT + 6
ws2[f"A{K0-1}"].value = "KPIs (all formulas)"
ws2[f"A{K0-1}"].font = BOLD
hdr(ws2, K0, ["KPI", "FY2022-23", "FY2023-24", "FY2024-25", "FY2025-26", "Apr-Sep 2025", "Apr-Sep 2026"])
kp = [
 ("Total imports, US$ million (reported)", lambda col: f"={col}{NT+1}", "#,##0.0", "tot"),
 ("China share of value", lambda col: f"={col}{C}/{col}{NT+1}", "0.0%", "china"),
 ("China + Hong Kong share of value", lambda col: f"=({col}{C}+{col}{HK})/{col}{NT+1}", "0.0%", "chinahk"),
 ("HHI, all countries (0-10,000)", lambda col: f"=SUMPRODUCT(({col}{N0}:{col}{NL}/{col}{NT+1})*({col}{N0}:{col}{NL}/{col}{NT+1}))*10000", "#,##0", "hhi"),
 ("Non-China imports, US$ million", lambda col: f"={col}{NT+1}-{col}{C}", "#,##0.0", "nonchina"),
]
KR = {}
for i, (lab, f, fmt, key) in enumerate(kp):
    r = K0 + 1 + i
    KR[key] = r
    put(ws2, f"A{r}", lab)
    for col in "BCDEFG":
        put(ws2, f"{col}{r}", f(col), fmt=fmt)
r = K0 + 1 + len(kp)
put(ws2, f"A{r}", "Year-on-year growth in total imports")
for col, prev in zip("CDE", "BCD"):
    put(ws2, f"{col}{r}", f"={col}{NT+1}/{prev}{NT+1}-1", fmt="0.0%")
put(ws2, f"G{r}", f"=G{NT+1}/F{NT+1}-1", fmt="0.0%")
KR["growth"] = r
put(ws2, f"A{r+1}", "CAGR FY2022-23 to FY2025-26, total (3 years)")
put(ws2, f"B{r+1}", f"=(E{NT+1}/B{NT+1})^(1/3)-1", fmt="0.0%")
put(ws2, f"A{r+2}", "CAGR FY2022-23 to FY2025-26, China (3 years)")
put(ws2, f"B{r+2}", f"=(E{C}/B{C})^(1/3)-1", fmt="0.0%")
put(ws2, f"A{r+3}", "China unit value FY2025-26, US$ per NOS (mix-dependent)")
put(ws2, f"B{r+3}", f"=R{C}", fmt="#,##0.00")
put(ws2, f"A{r+4}", "Total quantity FY2025-26, million NOS (sum of countries)")
put(ws2, f"B{r+4}", f"=I{NT}/1000000", fmt="#,##0.0")
put(ws2, f"A{r+5}", "Total quantity growth FY2025-26 vs FY2024-25")
put(ws2, f"B{r+5}", f"=I{NT}/H{NT}-1", fmt="0.0%")
CM["ts_kpi_rows"] = KR
CM["ts_cols"] = {"fy23": "B", "fy24": "C", "fy25": "D", "fy26": "E", "ytd25": "F", "ytd26": "G"}
CM["ts_growth_row"] = KR["growth"]
CM["cagr_total"] = f"2_India_Imports!B{r+1}"
CM["cagr_china"] = f"2_India_Imports!B{r+2}"
CM["uv_china"] = f"2_India_Imports!B{r+3}"
CM["qty_mnos"] = f"2_India_Imports!B{r+4}"
CM["qty_growth"] = f"2_India_Imports!B{r+5}"
CM["ts_rowof"] = ROWOF
CM["ts_NT"] = NT
CM["ts_N0"] = N0
CM["ts_NL"] = NL
# monthly totals block
ws2[f"A{MROW-1}"].value = "Monthly total imports, US$ million (TradeStat monthly files; Oct-Dec 2026 not yet available)"
ws2[f"A{MROW-1}"].font = BOLD
hdr(ws2, MROW, ["Series", "Apr", "May", "Jun", "Jul", "Aug", "Sep"])
for k, yr in enumerate([2025, 2026]):
    rr = MROW + 1 + k
    put(ws2, f"A{rr}", f"Apr-Sep {yr}" + (" (R)" if yr == 2025 else " (flag F)"))
    for j, m in enumerate(["Apr", "May", "Jun", "Jul", "Aug", "Sep"]):
        put(ws2, ws2.cell(row=rr, column=2 + j).coordinate, TS["monthly_total_value"][f"{m}-{yr}"], BLUE, "#,##0.00")
# cross-checks vs press / Koan
X = MROW + 5
ws2[f"A{X-1}"].value = "Cross-checks against press and Koan figures (all now tie to TradeStat)"
ws2[f"A{X-1}"].font = BOLD
hdr(ws2, X, ["Item", "Value", "Note"])
put(ws2, f"A{X+1}", "Imports FY2025-26, Rs crore (Business Today)")
put(ws2, f"B{X+1}", 41667, BLUE, "#,##0")
put(ws2, f"A{X+2}", "Implied Rs per US$, FY2025-26 average")
put(ws2, f"B{X+2}", f"=B{X+1}*10000000/(E{NT+1}*1000000)", fmt="0.0")
put(ws2, f"C{X+2}", "Plausible FY26 average rate, so the press total ties to TradeStat.", wrap=True)
put(ws2, f"A{X+3}", "Koan: China FY2025-26 share")
put(ws2, f"B{X+3}", 0.836, BLUE, "0.0%")
put(ws2, f"A{X+4}", "TradeStat: China FY2025-26 share (difference vs Koan, points)")
put(ws2, f"B{X+4}", f"=O{C}-B{X+3}", fmt="0.00%")
put(ws2, f"C{X+4}", "Within rounding: Koan used TradeStat.", wrap=True)
put(ws2, f"A{X+5}", "Koan: China FY2025-26 value, US$ bn (rounded)")
put(ws2, f"B{X+5}", 3.9, BLUE, "0.0")
put(ws2, f"A{X+6}", "Business Today: Q1 FY2026-27 imports, Rs crore")
put(ws2, f"B{X+6}", 15721, BLUE, "#,##0")
put(ws2, f"A{X+7}", "Implied Rs per US$, Q1 FY2026-27 (Apr-Jun 2026)")
put(ws2, f"B{X+7}", f"=B{X+6}*10000000/(SUM(B{MROW+2}:D{MROW+2})*1000000)", fmt="0.0")
put(ws2, f"C{X+7}", "Rupee about 7% weaker than the FY2025-26 average, so Rs growth (+94%) exceeds US$ growth.", wrap=True)
put(ws2, f"A{X+8}", "Q1 growth in US$ terms (Apr-Jun 2026 vs Apr-Jun 2025)")
put(ws2, f"B{X+8}", f"=SUM(B{MROW+2}:D{MROW+2})/SUM(B{MROW+1}:D{MROW+1})-1", fmt="0.0%")
CM["fx_fy26"] = f"2_India_Imports!B{X+2}"
CM["fx_q1"] = f"2_India_Imports!B{X+7}"
CM["bt_fy26"] = f"2_India_Imports!B{X+1}"
CM["koan_diff"] = f"2_India_Imports!B{X+4}"
CM["q1_usd_growth"] = f"2_India_Imports!B{X+8}"
ws2.column_dimensions["A"].width = 52
for L in "BCDEFGHIJKLMNOPQRST":
    ws2.column_dimensions[L].width = 14
ws2.freeze_panes = "B6"

# ---------------------------------------------------------------- 3_Origin_Prices
ws3 = wb.create_sheet("3_Origin_Prices")
title(ws3, "3_Origin_Prices - price anchor, origin premia, freight and lead time",
      "Yellow = assumption (no public per-origin price exists). Blue = typed source figure. Black = formula.")
put(ws3, "A4", "BNEF 2025 global average cell price, US$/kWh", bold=True)
put(ws3, "B4", 74, BLUE, "0.0")
put(ws3, "A5", "BNEF 2025 global average pack price, US$/kWh")
put(ws3, "B5", 108, BLUE, "0.0")
put(ws3, "A6", "BNEF 2025 China average pack price, US$/kWh")
put(ws3, "B6", 84, BLUE, "0.0")
put(ws3, "A7", "China cell price estimate, US$/kWh (derived)", bold=True)
put(ws3, "B7", "=B4*B6/B5", fmt="0.0", fill=YEL)
put(ws3, "C7", "Assumes cell/pack price ratio is the same in China as globally. Estimate, not a quote.", font=NOTE)
put(ws3, "A8", "Rs per US$ (implied FY2025-26 average: Business Today Rs total / TradeStat US$ total)")
put(ws3, "B8", "='2_India_Imports'!" + CM["fx_fy26"].split("!")[1], fmt="0.0", fill=YEL)
put(ws3, "A9", "Port clearance + inland freight to Bengaluru, US$/kWh (all origins)")
put(ws3, "B9", 0.8, BLUE, "0.00", fill=YEL)
put(ws3, "A10", "Insurance + handling, % of price (all origins)")
put(ws3, "B10", 0.005, BLUE, "0.0%", fill=YEL)
CM["cell_china"] = "3_Origin_Prices!B7"
CM["fx"] = "3_Origin_Prices!B8"
CM["clear"] = "3_Origin_Prices!B9"
CM["ins"] = "3_Origin_Prices!B10"
CM["bnef_cell"] = "3_Origin_Prices!B4"
CM["bnef_pack"] = "3_Origin_Prices!B5"
CM["bnef_cn_pack"] = "3_Origin_Prices!B6"
hdr(ws3, 12, ["Origin", "Premium to China: Low", "Base", "High", "Sea freight, US$/kWh", "Sea days to Chennai", "Basis for premium", "Observed: export unit-value ratio vs China, minus 1 (mix-contaminated)"])
prem = [
 ("China", 0, 0, 0, 0.9, 20, "Baseline"),
 ("South Korea", .10, .20, .35, 1.0, 22, "Assumption; Europe pack premium over China is 56% in BNEF 2025 (upper anchor)"),
 ("Japan", .15, .30, .45, 1.1, 24, "Assumption; same anchor"),
 ("Vietnam", .03, .08, .15, 1.0, 18, "Assumption; many plants are foreign-owned, Chinese-chemistry"),
 ("Malaysia", .04, .10, .18, 0.9, 12, "Assumption"),
 ("Indonesia", .05, .12, .20, 1.0, 16, "Assumption"),
 ("EU (Poland/Hungary)", .30, .45, .56, 2.0, 32, "Assumption; upper bound = BNEF Europe pack premium 56%"),
]
for i, row in enumerate(prem):
    r = 13 + i
    put(ws3, f"A{r}", row[0])
    for j in range(1, 4):
        put(ws3, ws3.cell(row=r, column=1 + j).coordinate, row[j], BLUE, "0%", YEL if i else None)
    put(ws3, f"E{r}", row[4], BLUE, "0.00", YEL)
    put(ws3, f"F{r}", row[5], BLUE, "0", YEL)
    put(ws3, f"G{r}", row[6], font=NOTE, wrap=True)
CM["prem_rows"] = [13 + i for i in range(N)]
import pandas as pd
CT = pd.read_csv("/home/claude/new/02_UN_Comtrade_Exports/UNComtrade-trade-statistics-official-CAHS-20261208-1200.csv")
ws3["A22"].value = "Evidence: UN Comtrade exports of HS 850760 by exporter (official data, downloaded 8 Dec 2026). World destination. Unit values depend on product mix (cells vs packs vs consumer batteries): shown as evidence, not used as like-for-like prices."
ws3["A22"].font = BOLD
hdr(ws3, 23, ["Exporter", "Year", "Export value, US$", "Net weight, kg", "Quantity, units", "US$ per kg", "US$ per unit"])
EV = {}
evr = 24
for rep_ in ["China", "Rep. of Korea", "Japan", "Viet Nam", "Malaysia", "Indonesia", "Poland", "Hungary"]:
    for yr in [2023, 2024, 2025]:
        row_ = CT[(CT.reporterDesc == rep_) & (CT.refYear == yr)]
        if row_.empty:
            continue
        row_ = row_.iloc[0]
        put(ws3, f"A{evr}", rep_)
        put(ws3, f"B{evr}", yr)
        put(ws3, f"C{evr}", float(row_.primaryValue), BLUE, "#,##0")
        nw = row_.netWgt
        put(ws3, f"D{evr}", float(nw) if nw == nw else "not reported", BLUE, "#,##0")
        q = row_.qty
        put(ws3, f"E{evr}", float(q) if (q == q and q > 0) else "not reported", BLUE, "#,##0")
        put(ws3, f"F{evr}", f'=IF(ISNUMBER(D{evr}),C{evr}/D{evr},"n/a")', fmt="#,##0.0")
        put(ws3, f"G{evr}", f'=IF(ISNUMBER(E{evr}),C{evr}/E{evr},"n/a")', fmt="#,##0.0")
        EV[(rep_, yr)] = evr
        evr += 1
put(ws3, f"A{evr+1}", "Not reported to Comtrade: Viet Nam 2024-2025; Korea and Indonesia and Viet Nam quantity; Korea 2024 net weight. Vietnam premium therefore uses 2023 for both Vietnam and China.", font=NOTE, wrap=True)
ws3.merge_cells(f"A{evr+1}:G{evr+1}")
uvk = lambda r_, y_: f"F{EV[(r_, y_)]}"
obs = {
 "China": "=0",
 "South Korea": f"={uvk('Rep. of Korea', 2025)}/{uvk('China', 2025)}-1",
 "Japan": f"={uvk('Japan', 2025)}/{uvk('China', 2025)}-1",
 "Vietnam": f"={uvk('Viet Nam', 2023)}/{uvk('China', 2023)}-1",
 "Malaysia": f"={uvk('Malaysia', 2025)}/{uvk('China', 2025)}-1",
 "Indonesia": f"={uvk('Indonesia', 2025)}/{uvk('China', 2025)}-1",
 "EU (Poland/Hungary)": f"=((C{EV[('Poland', 2025)]}+C{EV[('Hungary', 2025)]})/(D{EV[('Poland', 2025)]}+D{EV[('Hungary', 2025)]}))/{uvk('China', 2025)}-1",
}
for i, o_ in enumerate(ORIG):
    put(ws3, f"H{13+i}", obs[o_], fmt="0%")
ws3.column_dimensions["H"].width = 26
ws3.column_dimensions["A"].width = 58
for L in "BCDEF":
    ws3.column_dimensions[L].width = 16
ws3.column_dimensions["G"].width = 60
ws3.row_dimensions[12].height = 60

# ---------------------------------------------------------------- 4_Duties
ws4 = wb.create_sheet("4_Duties")
title(ws4, "4_Duties - what a Bengaluru pack-maker actually pays on cells (HS 8507 60 00)",
      "Primary: Notification 45/2025-Customs Table I (24 Oct 2025) as amended by 02/2026-Customs (1 Feb 2026). IGST shown separately (creditable).")
hdr(ws4, 4, ["Duty line", "BCD rate", "Source / condition"])
D = [
 ("First Schedule tariff rate, 8507 60 00", 0.20, "Circular 45/2026-Customs quotes 20%"),
 ("S.No.325: all other 8507 60 00 (not EV pack, phone battery, power bank)", 0.10, "Notif. 45/2025-Customs, no end-use condition"),
 ("S.No.319/321: Li-ion CELL for manufacture of battery/pack (non-phone; EV)", 0.05, "Notif. 45/2025, condition 3 (IGCR 2022 end-use); sunset 31 Mar 2028 after 02/2026-Customs"),
 ("S.No.322: battery PACK for EV/hybrid vehicle manufacture", 0.15, "Notif. 45/2025-Customs"),
]
for i, (a, b, c) in enumerate(D):
    r = 5 + i
    put(ws4, f"A{r}", a, wrap=True)
    put(ws4, f"B{r}", b, BLUE, "0%")
    put(ws4, f"C{r}", c, wrap=True)
CM["bcd_mfn"] = "4_Duties!B5"
CM["bcd_325"] = "4_Duties!B6"
CM["bcd_cell"] = "4_Duties!B7"
CM["bcd_pack"] = "4_Duties!B8"
put(ws4, "A10", "Social Welfare Surcharge, % of BCD (assumption: aggregators; confirm in ICEGATE)", wrap=True)
put(ws4, "B10", 0.10, BLUE, "0%", YEL)
put(ws4, "A11", "IGST rate on 8507 (creditable, excluded from landed cost)")
put(ws4, "B11", 0.18, BLUE, "0%")
put(ws4, "A12", "Concession sunset date")
put(ws4, "B12", "31-Mar-2028", BLUE)
CM["sws"] = "4_Duties!B10"
CM["igst"] = "4_Duties!B11"
hdr(ws4, 14, ["Origin", "FTA", "FTA preferential BCD (input)", "Verified?", "Effective BCD, Scenarios A/B (cell concession)", "Effective BCD, Scenario C (concession lapsed)", "Duty cost A (BCD x (1+SWS))", "Duty cost C", "Post-EU-FTA rate"])
fta = [
 ("China", "none (MFN)", None, "n/a"),
 ("South Korea", "India-Korea CEPA (Notif. 152/2009 as amended)", 0.0, "Secondary: custada.in consolidated table, entry 808 (850730-850790), amended to 60/2021"),
 ("Japan", "India-Japan CEPA (Notif. 69/2011 as amended)", 0.0, "Primary: consolidated table entry 650, 8506-8508 all goods"),
 ("Vietnam", "ASEAN-India (Notif. 46/2011, entry 1311)", 0.06, "Primary: 6.0% for Appendix I countries"),
 ("Malaysia", "ASEAN-India (Notif. 46/2011, entry 1311)", 0.06, "Primary: 6.0% for Appendix I countries"),
 ("Indonesia", "ASEAN-India (Notif. 46/2011, entry 1311)", 0.06, "Primary: 6.0% for Appendix I countries"),
 ("EU (Poland/Hungary)", "India-EU FTA (not in force)", None, "NOT FOUND"),
]
for i, (o, f, rate, v) in enumerate(fta):
    r = 15 + i
    put(ws4, f"A{r}", o)
    put(ws4, f"B{r}", f)
    put(ws4, f"C{r}", rate if rate is not None else "NOT FOUND", BLUE, "0.0%", YEL if i else None)
    put(ws4, f"D{r}", v)
    put(ws4, f"E{r}", f"=IF(AND('5_Scoring'!$B$6=1,ISNUMBER(C{r})),MIN($B$7,C{r}),$B$7)", fmt="0.0%")
    put(ws4, f"F{r}", f"=IF(AND('5_Scoring'!$B$6=1,ISNUMBER(C{r})),MIN($B$6,C{r}),$B$6)", fmt="0.0%")
    put(ws4, f"G{r}", f"=E{r}*(1+$B$10)", fmt="0.00%")
    put(ws4, f"H{r}", f"=F{r}*(1+$B$10)", fmt="0.00%")
    put(ws4, f"I{r}", "NOT FOUND" if i == 6 else "n/a")
put(ws4, "A23", "Check: duty stack on CIF 100 recomputes (BCD + SWS + IGST on CIF+BCD+SWS), China, Scenario A")
put(ws4, "B23", "=100*E15+100*E15*B10+(100+100*E15+100*E15*B10)*B11", fmt="0.00")
put(ws4, "C23", "=100*(E15*(1+B10)+B11*(1+E15*(1+B10)))", fmt="0.00")
put(ws4, "D23", '=IF(ABS(B23-C23)<0.0001,"OK","ERROR")')
put(ws4, "A24", "Note: the lower of the FTA rate and the applicable end-use or MFN rate is used. FTA rates need proof of origin (a Korean-brand cell made in China is Chinese origin) and Japan CEPA claims need the HS 2007 code on the certificate correlated to HS 2022 (CBIC Instruction 19/2023). ASEAN 6.0% is above the 5% concession, so it changes nothing today but beats the 10% rate if the concession lapses. The EU rate was NOT FOUND and is not assumed; Japan and Korea rates come from compiled consolidations, not the Gazette.", font=NOTE, wrap=True)
ws4.merge_cells("A24:I24")
ws4.row_dimensions[24].height = 30
ws4.column_dimensions["A"].width = 62
for L in "BCDEFGHI":
    ws4.column_dimensions[L].width = 20
ws4.row_dimensions[14].height = 48

# ---------------------------------------------------------------- 5_Scoring
ws5 = wb.create_sheet("5_Scoring")
title(ws5, "5_Scoring - landed cost, supply risk and origin ranking",
      "Controls (yellow) drive everything. Landed cost per kWh in US$, IGST excluded (creditable).")
ctrl = [
 ("Scenario (A Base / B China shock / C Concession lapsed)", "A", None),
 ("Disruption-probability case (Low/Base/High)", "Base", None),
 ("Price-premium case (Low/Base/High/Observed unit-value ratio)", "Base", None),
 ("Apply verified FTA rates where lower than the concession? (1 = yes, 0 = no)", 1, "0"),
 ("Loss severity exponent gamma (1 = linear; higher = losing most supply hurts disproportionately)", 1.5, "0.0"),
 ("Loss per undelivered kWh, US$ (margin + idle fixed cost + penalties; assumption)", 40, "0"),
 ("Days of China disruption (Scenario B and expected-loss maths)", 60, "0"),
 ("Annual cell volume of the buyer, kWh (assumption: ~300 MWh mid-size pack maker)", 300000, "#,##0"),
 ("Qualification + BIS + audit cost per alternative origin per year, US$ (assumption)", 150000, "#,##0"),
]
for i, (lab, v, f) in enumerate(ctrl):
    r = 4 + i
    put(ws5, f"A{r}", lab, wrap=True)
    put(ws5, f"B{r}", v, BLUE, f, YEL)
# controls at B4..B12 ; note B6 is FTA switch? fix mapping below
# rows: 4 scen,5 case,6 price case,7 fta... adjust: FTA switch must be B6 for 4_Duties; reorder
ws5["A6"].value = ctrl[3][0]
ws5["B6"].value = ctrl[3][1]
ws5["B6"].number_format = "0"
ws5["A7"].value = ctrl[2][0]
ws5["B7"].value = ctrl[2][1]
ws5["B7"].number_format = "General"
CM["scen"] = "5_Scoring!B4"
CM["case"] = "5_Scoring!B5"
CM["fta_sw"] = "5_Scoring!B6"
CM["pcase"] = "5_Scoring!B7"
CM["gamma"] = "5_Scoring!B8"
CM["M"] = "5_Scoring!B9"
CM["D"] = "5_Scoring!B10"
CM["kwh"] = "5_Scoring!B11"
CM["qual"] = "5_Scoring!B12"
dv1 = DataValidation(type="list", formula1='"A,B,C"', allow_blank=False)
dv2 = DataValidation(type="list", formula1='"Low,Base,High"', allow_blank=False)
dv3 = DataValidation(type="list", formula1='"0,1"', allow_blank=False)
ws5.add_data_validation(dv1); ws5.add_data_validation(dv2); ws5.add_data_validation(dv3)
dv4 = DataValidation(type="list", formula1='"Low,Base,High,Observed"', allow_blank=False)
ws5.add_data_validation(dv4)
dv1.add("B4"); dv2.add("B5"); dv4.add("B7"); dv3.add("B6")

# landed-cost block
H = 15
ws5[f"A{H-1}"].value = "Landed cost by origin (US$/kWh)"
ws5[f"A{H-1}"].font = BOLD
hdr(ws5, H, ["Origin", "Price premium vs China", "FOB-equivalent price", "Freight + insurance", "CIF", "Duty cost % (A)", "Landed cost A", "Index A (China=100)", "Duty cost % (C)", "Landed cost C", "Index C (China=100)", "Landed Rs/kWh (A)", "Landed Rs/kWh (A) after -5% rupee shock"])
for i, o in enumerate(ORIG):
    r = H + 1 + i
    pr = 13 + i
    put(ws5, f"A{r}", o)
    put(ws5, f"B{r}", f"=CHOOSE(MATCH($B$7,{{\"Low\",\"Base\",\"High\",\"Observed\"}},0),'3_Origin_Prices'!B{pr},'3_Origin_Prices'!C{pr},'3_Origin_Prices'!D{pr},'3_Origin_Prices'!H{pr})", fmt="0.0%")
    put(ws5, f"C{r}", f"='3_Origin_Prices'!$B$7*(1+B{r})", fmt="0.00")
    put(ws5, f"D{r}", f"='3_Origin_Prices'!E{pr}+C{r}*'3_Origin_Prices'!$B$10", fmt="0.00")
    put(ws5, f"E{r}", f"=C{r}+D{r}", fmt="0.00")
    put(ws5, f"F{r}", f"='4_Duties'!G{15+i}", fmt="0.00%")
    put(ws5, f"G{r}", f"=E{r}*(1+F{r})+'3_Origin_Prices'!$B$9", fmt="0.00")
    put(ws5, f"H{r}", f"=G{r}/G${H+1}*100", fmt="0.0")
    put(ws5, f"I{r}", f"='4_Duties'!H{15+i}", fmt="0.00%")
    put(ws5, f"J{r}", f"=E{r}*(1+I{r})+'3_Origin_Prices'!$B$9", fmt="0.00")
    put(ws5, f"K{r}", f"=J{r}/J${H+1}*100", fmt="0.0")
    put(ws5, f"L{r}", f"=G{r}*'3_Origin_Prices'!$B$8", fmt="#,##0.0")
    put(ws5, f"M{r}", f"=G{r}*'3_Origin_Prices'!$B$8*1.05", fmt="#,##0.0")
LR0, LR1 = H + 1, H + N
CM["land_rows"] = [LR0 + i for i in range(N)]

# risk block
RH = LR1 + 4
ws5[f"A{RH-1}"].value = "Supply-risk rubric (1 = low risk, 5 = high risk; assumptions) and disruption probability per year (assumptions)"
ws5[f"A{RH-1}"].font = BOLD
hdr(ws5, RH, ["Origin", "Chinese inputs/ownership exposure", "Export-control & geopolitical exposure", "Lead time (1-5 from sea days)", "Qualification / BIS / quality friction", "Risk score (0-100)", "P(disruption) Low", "Base", "High", "P selected"])
put(ws5, f"A{RH+1+N}", "Weights", bold=True)
wts = [0.35, 0.30, 0.15, 0.20]
for j, w in enumerate(wts):
    put(ws5, ws5.cell(row=RH + 1 + N, column=2 + j).coordinate, w, BLUE, "0%", YEL)
put(ws5, f"F{RH+1+N}", f"=SUM(B{RH+1+N}:E{RH+1+N})", fmt="0%")
put(ws5, f"G{RH+1+N}", f'=IF(ABS(F{RH+1+N}-1)<0.0001,"weights OK","ERROR")')
risk = [
 ("China", 5, 5, None, 2, .05, .15, .30),
 ("South Korea", 3, 2, None, 2, .02, .04, .08),
 ("Japan", 2, 1, None, 2, .02, .03, .06),
 ("Vietnam", 4, 2, None, 3, .03, .06, .12),
 ("Malaysia", 4, 2, None, 3, .03, .06, .12),
 ("Indonesia", 4, 3, None, 4, .04, .08, .15),
 ("EU (Poland/Hungary)", 2, 1, None, 3, .02, .03, .06),
]
for i, rw in enumerate(risk):
    r = RH + 1 + i
    pr = 13 + i
    put(ws5, f"A{r}", rw[0])
    put(ws5, f"B{r}", rw[1], BLUE, "0", YEL)
    put(ws5, f"C{r}", rw[2], BLUE, "0", YEL)
    put(ws5, f"D{r}", f"=1+4*('3_Origin_Prices'!F{pr}-MIN('3_Origin_Prices'!$F$13:$F$19))/(MAX('3_Origin_Prices'!$F$13:$F$19)-MIN('3_Origin_Prices'!$F$13:$F$19))", fmt="0.0")
    put(ws5, f"E{r}", rw[4], BLUE, "0", YEL)
    put(ws5, f"F{r}", f"=(B{r}*$B${RH+1+N}+C{r}*$C${RH+1+N}+D{r}*$D${RH+1+N}+E{r}*$E${RH+1+N})/5*100", fmt="0.0")
    put(ws5, f"G{r}", rw[5], BLUE, "0%", YEL)
    put(ws5, f"H{r}", rw[6], BLUE, "0%", YEL)
    put(ws5, f"I{r}", rw[7], BLUE, "0%", YEL)
    put(ws5, f"J{r}", f"=CHOOSE(MATCH($B$5,{{\"Low\",\"Base\",\"High\"}},0),G{r},H{r},I{r})", fmt="0%")
RR0, RR1 = RH + 1, RH + N
CM["risk_rows"] = [RR0 + i for i in range(N)]

# scoring block
SH = RR1 + 5
ws5[f"A{SH-1}"].value = "Origin score = 35% landed cost (cheapest = 100) + 25% supply safety (100 - risk) + 20% duty advantage + 20% scale (FY2025-26 value shipped to India, TradeStat)"
ws5[f"A{SH-1}"].font = BOLD
hdr(ws5, SH, ["Origin", "Landed score", "Safety score", "Duty score", "Scale score", "Origin score", "Rank (all)", "Score excl. China", "India imports FY2025-26, US$ million (TradeStat; scale proxy; EU = EU-27 total)"])
sw = [0.35, 0.25, 0.20, 0.20]
put(ws5, f"A{SH+1+N}", "Weights", bold=True)
for j, w in enumerate(sw):
    put(ws5, ws5.cell(row=SH + 1 + N, column=2 + j).coordinate, w, BLUE, "0%", YEL)
put(ws5, f"F{SH+1+N}", f"=SUM(B{SH+1+N}:E{SH+1+N})", fmt="0%")
put(ws5, f"G{SH+1+N}", f'=IF(ABS(F{SH+1+N}-1)<0.0001,"weights OK","ERROR")')
_r = CM["ts_rowof"]
imp_src = {
 "China": f"='2_India_Imports'!E{_r['CHINA P RP']}",
 "South Korea": f"='2_India_Imports'!E{_r['KOREA RP']}",
 "Japan": f"='2_India_Imports'!E{_r['JAPAN']}",
 "Vietnam": f"='2_India_Imports'!E{_r['VIETNAM SOC REP']}",
 "Malaysia": f"='2_India_Imports'!E{_r['MALAYSIA']}",
 "Indonesia": f"='2_India_Imports'!E{_r['INDONESIA']}",
 "EU (Poland/Hungary)": f"=SUMPRODUCT('2_India_Imports'!E{CM['ts_N0']}:E{CM['ts_NL']},'2_India_Imports'!T{CM['ts_N0']}:T{CM['ts_NL']})",
}
for i, o in enumerate(ORIG):
    r = SH + 1 + i
    lr = LR0 + i
    rr = RR0 + i
    put(ws5, f"A{r}", o)
    put(ws5, f"B{r}", f"=IF($B$4=\"C\",100*MIN($K${LR0}:$K${LR1})/K{lr},100*MIN($H${LR0}:$H${LR1})/H{lr})", fmt="0.0")
    put(ws5, f"C{r}", f"=100-F{rr}", fmt="0.0")
    put(ws5, f"D{r}", f"=100*(1-IF($B$4=\"C\",'4_Duties'!F{15+i},'4_Duties'!E{15+i})/'4_Duties'!$B$5)", fmt="0.0")
    put(ws5, f"I{r}", imp_src[o], fmt="#,##0.0")
    put(ws5, f"E{r}", f"=IF(A{r}=\"China\",100,100*MIN(1,I{r}/MAX($I${SH+2}:$I${SH+N})))", fmt="0.0")
    put(ws5, f"F{r}", f"=B{r}*$B${SH+1+N}+C{r}*$C${SH+1+N}+D{r}*$D${SH+1+N}+E{r}*$E${SH+1+N}", fmt="0.0")
    put(ws5, f"G{r}", f"=RANK(F{r},$F${SH+1}:$F${SH+N})", fmt="0")
    put(ws5, f"H{r}", f'=IF(A{r}="China","",F{r})', fmt="0.0")
SR0, SR1 = SH + 1, SH + N
CM["score_rows"] = [SR0 + i for i in range(N)]
put(ws5, f"A{SH+N+3}", "Top alternative #1")
put(ws5, f"B{SH+N+3}", f"=INDEX($A${SR0}:$A${SR1},MATCH(LARGE($H${SR0}:$H${SR1},1),$H${SR0}:$H${SR1},0))", bold=True)
put(ws5, f"A{SH+N+4}", "Top alternative #2")
put(ws5, f"B{SH+N+4}", f"=INDEX($A${SR0}:$A${SR1},MATCH(LARGE($H${SR0}:$H${SR1},2),$H${SR0}:$H${SR1},0))", bold=True)
put(ws5, f"C{SH+N+3}", f"=MATCH(B{SH+N+3},$A${SR0}:$A${SR1},0)", fmt="0")
put(ws5, f"C{SH+N+4}", f"=MATCH(B{SH+N+4},$A${SR0}:$A${SR1},0)", fmt="0")
put(ws5, f"D{SH+N+3}", "(position in origin list)", font=NOTE)
CM["alt1"] = f"5_Scoring!B{SH+N+3}"
CM["alt2"] = f"5_Scoring!B{SH+N+4}"
CM["alt1_pos"] = f"5_Scoring!C{SH+N+3}"
CM["alt2_pos"] = f"5_Scoring!C{SH+N+4}"
ws5.column_dimensions["A"].width = 64
for L in "BCDEFGHIJKLM":
    ws5.column_dimensions[L].width = 17
ws5.row_dimensions[H].height = 60
ws5.row_dimensions[RH].height = 48
ws5.row_dimensions[SH].height = 48
ws5.freeze_panes = "B4"

# ---------------------------------------------------------------- 6_Decision
ws6 = wb.create_sheet("6_Decision")
title(ws6, "6_Decision - how much to move away from China, to where, at what premium, and what reverses the call",
      "All numbers are formulas. Net benefit = expected disruption-cost saving - extra landed cost - qualification cost (US$ per kWh of total volume).")
put(ws6, "A4", "Alternative origin #1", bold=True)
put(ws6, "B4", f"={CM['alt1']}")
put(ws6, "A5", "Alternative origin #2", bold=True)
put(ws6, "B5", f"={CM['alt2']}")
put(ws6, "A6", "Split of the shifted volume between the two (each)")
put(ws6, "B6", 0.5, BLUE, "0%", YEL)
LAND = lambda col, pos: f"INDEX('5_Scoring'!${col}${LR0}:${col}${LR1},{pos})"
PA = lambda col, pos: f"INDEX('5_Scoring'!${col}${RR0}:${col}${RR1},{pos})"
p1, p2 = CM["alt1_pos"].replace("5_Scoring!", "'5_Scoring'!"), CM["alt2_pos"].replace("5_Scoring!", "'5_Scoring'!")
gm, Mx, Dd, Kk, Qq = [CM[k].replace("5_Scoring!", "'5_Scoring'!") for k in ["gamma", "M", "D", "kwh", "qual"]]

hdr(ws6, 8, ["Scenario", "Case", "P(China disruption)", "P alt #1", "P alt #2", "China landed US$/kWh", "Alt #1 landed", "Alt #2 landed", "Net benefit: 0%", "20%", "30%", "40%", "Max shift where net >= 0", "Max acceptable premium at that shift", "Actual blended premium at that shift"])
combos = [(s, c) for s in ["A", "B", "C"] for c in ["Low", "Base", "High"]]
cmap = {"Low": "G", "Base": "H", "High": "I"}
for i, (s, c) in enumerate(combos):
    r = 9 + i
    put(ws6, f"A{r}", s)
    put(ws6, f"B{r}", c)
    col = cmap[c]
    put(ws6, f"C{r}", "=1" if s == "B" else f"='5_Scoring'!{col}{RR0}", fmt="0%")
    put(ws6, f"D{r}", f"={PA(col, p1)}", fmt="0%")
    put(ws6, f"E{r}", f"={PA(col, p2)}", fmt="0%")
    lc = "J" if s == "C" else "G"
    put(ws6, f"F{r}", f"='5_Scoring'!{lc}{LR0}", fmt="0.00")
    put(ws6, f"G{r}", f"={LAND(lc, p1)}", fmt="0.00")
    put(ws6, f"H{r}", f"={LAND(lc, p2)}", fmt="0.00")
    for k, sh in enumerate([0, 0.2, 0.3, 0.4]):
        L = "IJKL"[k]
        s_ = sh
        f = (f"={Mx}*{Dd}/365*($C{r}-($C{r}*(1-{s_})^{gm}+($D{r}+$E{r})*({s_}*$B$6)^{gm}))"
             f"-({s_}*($B$6*$G{r}+$B$6*$H{r}-$F{r}*2*$B$6)+IF({s_}>0,2*{Qq}/{Kk},0))")
        # extra landed cost = s*(split*LA1 + split*LA2 - LC) with split each = B6 and B6*2=1
        f = (f"={Mx}*{Dd}/365*($C{r}-($C{r}*(1-{s_})^{gm}+($D{r}+$E{r})*({s_}*$B$6)^{gm}))"
             f"-({s_}*($B$6*$G{r}+$B$6*$H{r}-$F{r})+IF({s_}>0,2*{Qq}/{Kk},0))")
        put(ws6, f"{L}{r}", f, fmt="0.000;(0.000);-")
    put(ws6, f"M{r}", f"=IF(L{r}>=0,0.4,IF(K{r}>=0,0.3,IF(J{r}>=0,0.2,0)))", fmt="0%")
    put(ws6, f"N{r}", f"=IF(M{r}=0,0,({Mx}*{Dd}/365*($C{r}-($C{r}*(1-M{r})^{gm}+($D{r}+$E{r})*(M{r}*$B$6)^{gm}))-2*{Qq}/{Kk})/$F{r})", fmt="0.00%")
    put(ws6, f"O{r}", f"=M{r}*($B$6*$G{r}+$B$6*$H{r}-$F{r})/$F{r}", fmt="0.00%")
CM["combo_rows"] = {f"{s}|{c}": 9 + i for i, (s, c) in enumerate(combos)}

# headline decision (A base AND B base)
hr = 20
put(ws6, f"A{hr}", "HEADLINE DECISION (Scenario A, Base case; must also hold in Scenario B)", bold=True, fill=GRN)
ws6.merge_cells(f"A{hr}:E{hr}")
ra, rb = CM["combo_rows"]["A|Base"], CM["combo_rows"]["B|Base"]
BEN = lambda r, sh: f"{Mx}*{Dd}/365*($C{r}-($C{r}*(1-{sh})^{gm}+($D{r}+$E{r})*({sh}*$B$6)^{gm}))"
put(ws6, f"A{hr+1}", "Recommended shift from China by FY2028 (highest of 0/20/30/40% with net >= 0 in A and B)")
put(ws6, f"B{hr+1}", f"=MIN(M{ra},M{rb})", fmt="0%", fill=GRN)
put(ws6, f"A{hr+2}", "Alternative origins (top 2 by origin score)")
put(ws6, f"B{hr+2}", '=B4&" + "&B5', fill=GRN)
put(ws6, f"A{hr+5}", "Shift tested for ceiling and break-evens (recommended shift, or 20% if none)")
put(ws6, f"B{hr+5}", f"=IF(B{hr+1}=0,0.2,B{hr+1})", fmt="0%")
put(ws6, f"A{hr+3}", "Max acceptable blended landed premium at the tested shift, Scenario A (negative = no premium is justified)")
put(ws6, f"B{hr+3}", f"=(" + BEN(ra, f"B{hr+5}") + f"-2*{Qq}/{Kk})/$F{ra}", fmt="0.00%", fill=GRN)
put(ws6, f"A{hr+4}", "Actual blended landed premium at the tested shift, Scenario A")
put(ws6, f"B{hr+4}", f"=B{hr+5}*($B$6*$G{ra}+$B$6*$H{ra}-$F{ra})/$F{ra}", fmt="0.00%", fill=GRN)
put(ws6, f"A{hr+6}", "Break-even 1: China-disruption probability above which the tested shift pays (>100% = unreachable)")
put(ws6, f"B{hr+6}", f"=((B{hr+5}*($B$6*$G{ra}+$B$6*$H{ra}-$F{ra})+2*{Qq}/{Kk})*365/({Mx}*{Dd})+($D{ra}+$E{ra})*(B{hr+5}*$B$6)^{gm})/(1-(1-B{hr+5})^{gm})", fmt="0.0%", fill=GRN)
put(ws6, f"A{hr+7}", "Base-case China disruption probability used")
put(ws6, f"B{hr+7}", f"=C{ra}", fmt="0%")
put(ws6, f"A{hr+8}", "Break-even 2: loss per undelivered kWh (US$) above which the tested shift pays, at base probability")
put(ws6, f"B{hr+8}", f"=((B{hr+5}*($B$6*$G{ra}+$B$6*$H{ra}-$F{ra})+2*{Qq}/{Kk})*365/{Dd})/($C{ra}*(1-(1-B{hr+5})^{gm})-($D{ra}+$E{ra})*(B{hr+5}*$B$6)^{gm})", fmt="#,##0", fill=GRN)
put(ws6, f"A{hr+9}", "China landed cost, US$/kWh (A)")
put(ws6, f"B{hr+9}", f"=F{ra}", fmt="0.00")
put(ws6, f"A{hr+10}", "China landed cost, Rs per kWh (A)")
put(ws6, f"B{hr+10}", f"=F{ra}*'3_Origin_Prices'!B8", fmt="#,##0")
put(ws6, f"A{hr+11}", "Qualification cost per kWh of total volume (if any shift), US$")
put(ws6, f"B{hr+11}", f"=2*{Qq}/{Kk}", fmt="0.00")

# reversal test: Scenario C (concession lapses) with verified FTA rates, same alternative pair
rr0 = 50
rc_ = CM["combo_rows"]["C|Base"]
put(ws6, f"A{rr0}", "REVERSAL TEST: the 5% cell concession lapses on 31 Mar 2028 (BCD 10%), with verified FTA rates applied (Japan 0%, ASEAN 6%)", bold=True, fill=GRN)
ws6.merge_cells(f"A{rr0}:H{rr0}")
put(ws6, f"A{rr0+1}", "China landed US$/kWh, Scenario C")
put(ws6, f"B{rr0+1}", f"=F{rc_}", fmt="0.00")
put(ws6, f"A{rr0+2}", "Alternative #1 index vs China, Scenario C (China = 100)")
put(ws6, f"B{rr0+2}", f"=G{rc_}/F{rc_}*100", fmt="0.0")
put(ws6, f"A{rr0+3}", "Alternative #2 index vs China, Scenario C (China = 100)")
put(ws6, f"B{rr0+3}", f"=H{rc_}/F{rc_}*100", fmt="0.0")
put(ws6, f"A{rr0+4}", "Net benefit at 20% / 30% / 40% shift, Scenario C, Base odds (US$/kWh)")
put(ws6, f"B{rr0+4}", f"=J{rc_}", fmt="0.000;(0.000);-")
put(ws6, f"C{rr0+4}", f"=K{rc_}", fmt="0.000;(0.000);-")
put(ws6, f"D{rr0+4}", f"=L{rc_}", fmt="0.000;(0.000);-")
put(ws6, f"A{rr0+5}", "Largest shift with net >= 0, Scenario C, Base odds")
put(ws6, f"B{rr0+5}", f"=M{rc_}", fmt="0%", fill=GRN)
put(ws6, f"A{rr0+6}", "Break-even China-disruption probability for a 40% shift under Scenario C (>100% = unreachable)")
put(ws6, f"B{rr0+6}", (f"=((0.4*($B$6*$G{rc_}+$B$6*$H{rc_}-$F{rc_})+2*{Qq}/{Kk})*365/({Mx}*{Dd})+($D{rc_}+$E{rc_})*(0.4*$B$6)^{gm})/(1-(0.6)^{gm})"), fmt="0.0%", fill=GRN)
CM["rev_shift"] = f"6_Decision!B{rr0+5}"
CM["rev_idx1"] = f"6_Decision!B{rr0+2}"
CM["rev_idx2"] = f"6_Decision!B{rr0+3}"
CM["rev_net20"] = f"6_Decision!B{rr0+4}"
CM["rev_net40"] = f"6_Decision!D{rr0+4}"
CM["rev_pstar"] = f"6_Decision!B{rr0+6}"

put(ws6, f"A{hr+12}", "Decision sentence")
put(ws6, f"B{hr+12}", (f'=IF(B{hr+1}=0,"Do not shift volume on cost grounds. At a "&TEXT(B{hr+7},"0%")&" annual China-disruption probability the saving is below the extra cost for every shift tested. It would take a loss of about US$"&TEXT(B{hr+8},"#,##0")&" per undelivered kWh (assumed US$"&TEXT({Mx},"0")&"). If the 5% cell concession lapses on 31 Mar 2028, "&IF(B{rr0+6}>1,"the shift still does not pay at any China-disruption probability up to 100%.","a 40% shift pays only if China-disruption probability exceeds "&TEXT(B{rr0+6},"0.0%")&"."),'
                       f'"Shift "&TEXT(B{hr+1},"0%")&" of cell volume from China to "&B4&" + "&B5&" by FY2028; blended premium "&TEXT(B{hr+4},"0.0%")&" vs ceiling "&TEXT(B{hr+3},"0.0%")&"; the call reverses if China-disruption probability falls below "&TEXT(B{hr+6},"0.0%")&".")'))
put(ws6, f"A{hr+13}", "Max premium on the SHIFTED volume at which the tested shift pays if qualification cost were already sunk")
put(ws6, f"B{hr+13}", f"=(" + BEN(ra, f"B{hr+5}") + f")/(B{hr+5}*$F{ra})", fmt="0.0%", fill=GRN)
put(ws6, f"A{hr+14}", "Actual average premium of the two alternatives vs China on the shifted volume (Scenario A)")
put(ws6, f"B{hr+14}", f"=($B$6*$G{ra}+$B$6*$H{ra}-$F{ra})/$F{ra}", fmt="0.0%", fill=GRN)
CM["dec_sunkprem"] = f"6_Decision!B{hr+13}"
CM["dec_altprem"] = f"6_Decision!B{hr+14}"
ws6.merge_cells(f"B{hr+12}:J{hr+12}")
ws6[f"B{hr+12}"].alignment = WRAP
ws6.row_dimensions[hr + 12].height = 60
for k, v in {"rec": hr + 1, "alts": hr + 2, "maxprem": hr + 3, "actprem": hr + 4, "tested": hr + 5, "revP": hr + 6, "baseP": hr + 7, "revM": hr + 8, "chinaland": hr + 9, "chinars": hr + 10, "qualkwh": hr + 11, "sentence": hr + 12}.items():
    CM["dec_" + k] = f"6_Decision!B{v}"

# checks
cr = hr + 16
put(ws6, f"A{cr}", "MODEL CHECKS", bold=True)
chk = [
 ("Import country sums match TradeStat totals within 0.05%", f"=IF(MAX(ABS(MIN('2_India_Imports'!B{CM['ts_NT']+2}:G{CM['ts_NT']+2})),ABS(MAX('2_India_Imports'!B{CM['ts_NT']+2}:G{CM['ts_NT']+2})))<0.0005,\"OK\",\"ERROR\")"),
 ("Import shares sum to 100% (all periods)", f"=IF(AND(MIN('2_India_Imports'!L{CM['ts_NT']+3}:Q{CM['ts_NT']+3})>0.9999,MAX('2_India_Imports'!L{CM['ts_NT']+3}:Q{CM['ts_NT']+3})<1.0001),\"OK\",\"ERROR\")"),
 ("Duty stack recomputes", "='4_Duties'!D23"),
 ("Risk weights sum to 100%", f"='5_Scoring'!G{RH+1+N}"),
 ("Score weights sum to 100%", f"='5_Scoring'!G{SH+1+N}"),
 ("China index = 100 (A)", f"=IF(ABS('5_Scoring'!H{LR0}-100)<0.0001,\"OK\",\"ERROR\")"),
 ("Alternatives are two different non-China origins", f"=IF(AND(B4<>B5,B4<>\"China\",B5<>\"China\"),\"OK\",\"ERROR\")"),
]
for i, (a, f) in enumerate(chk):
    put(ws6, f"A{cr+1+i}", a)
    put(ws6, f"B{cr+1+i}", f)
CM["checks"] = [f"6_Decision!B{cr+1+i}" for i in range(len(chk))]
put(ws6, f"A{cr+9}", "Assumption note: disruption probabilities, loss per kWh, gamma, price premia, risk scores, volume and qualification cost are assumptions with ranges (see 3_Origin_Prices, 5_Scoring). The break-even probability above is the robust output.", font=NOTE, wrap=True)
ws6.merge_cells(f"A{cr+9}:J{cr+9}")
ws6.row_dimensions[cr + 9].height = 30
ws6.column_dimensions["A"].width = 70
for L in "BCDEFGHIJKLMNO":
    ws6.column_dimensions[L].width = 16
ws6.row_dimensions[8].height = 48

CM["N"] = N
CM["orig"] = ORIG
CM["LR0"] = LR0
CM["SR0"] = SR0
CM["RR0"] = RR0
for w in wb.worksheets:
    w.sheet_view.showGridLines = False
wb.save("/home/claude/LiIon_Import_Model.xlsx")
json.dump(CM, open("/home/claude/cellmap.json", "w"), indent=1)
print("saved")
