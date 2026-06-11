#!/usr/bin/env python
# Builds output/star_citizen_analysis.xlsx for the Star Citizen PM opinion piece.
# DESIGN RULE (CLAUDE.md §4.2): raw data points are entered as VALUES and carry a
# Source ID referencing data/citations.json; every DERIVED number is a live FORMULA.
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference, Series
from openpyxl.utils import get_column_letter

OUT = os.path.join("output", "star_citizen_analysis.xlsx")

# ---- styles -----------------------------------------------------------------
TITLE = Font(bold=True, size=14, color="FFFFFF")
H = Font(bold=True, size=11, color="FFFFFF")
BOLD = Font(bold=True)
ITAL = Font(italic=True, size=9, color="555555")
NOTE = Font(italic=True, size=9, color="333333")
title_fill = PatternFill("solid", fgColor="1F3864")
hdr_fill = PatternFill("solid", fgColor="2E5496")
inp_fill = PatternFill("solid", fgColor="FFF2CC")      # yellow = raw input value
calc_fill = PatternFill("solid", fgColor="E2EFDA")     # green  = formula
sub_fill = PatternFill("solid", fgColor="D6DCE5")
thin = Side(style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
USD = '#,##0'
USD0 = '$#,##0'
IDX = '0.0000'
PCT = '0.0%'
MON = '#,##0.0'
wrap = Alignment(wrap_text=True, vertical="top")

wb = Workbook()

def title_row(ws, text, ncols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    c = ws.cell(1, 1, text); c.font = TITLE; c.fill = title_fill
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 22

def note_row(ws, r, text, ncols, height=44):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    c = ws.cell(r, 1, text); c.font = NOTE; c.alignment = wrap
    ws.row_dimensions[r].height = height

def hdr(ws, r, headers, start=1):
    for i, h in enumerate(headers):
        c = ws.cell(r, start + i, h); c.font = H; c.fill = hdr_fill
        c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = border

def put(ws, r, cdict, fill=None, fmt=None):
    for col, val in cdict.items():
        c = ws.cell(r, col, val); c.border = border
        if fill: c.fill = fill
        if fmt and isinstance(val, (int, float)): c.number_format = fmt
        c.alignment = Alignment(vertical="top", wrap_text=True)
    return r

# =============================================================== README =======
ws = wb.active; ws.title = "README"
title_row(ws, "Star Citizen — Project Management Analysis Workbook", 6)
ws.cell(2,1,"IIM Calcutta PGDBA — Project Management (Prof. Megha Sharma). Opinion piece companion workbook.").font = ITAL
ws.cell(3,1,"Generated 2026-06-09. YELLOW = raw data entered as value (carries Source ID -> data/citations.json). "
            "GREEN = live formula (click any cell to audit). No derived number is hardcoded (CLAUDE.md §4.2).").font = NOTE
ws.row_dimensions[3].height = 30; ws.cell(3,1).alignment = wrap; ws.merge_cells("A3:F3")
ws.cell(4,1,"Thesis: Star Citizen meets every definition of a project except temporariness; CIG has turned "
            "never-finishing into a sustainable business model.").font = NOTE
ws.merge_cells("A4:F4"); ws.cell(4,1).alignment = wrap; ws.row_dimensions[4].height = 30

ws.cell(6,1,"GLOBAL INPUTS (raw values; Source IDs reference data/citations.json)").font = BOLD
hdr(ws, 7, ["Input","Value","Unit","Source ID","Confidence","Note"])
put(ws,8,{1:"Current total raised",2:1006986611,3:"USD",4:"F02",5:"medium",6:"≈$1.007B as of ~2026-05-25; crossed $1B on 2026-05-24 (F01); drifts upward daily"},inp_fill,USD)
put(ws,9,{1:"Original Kickstarter goal",2:500000,3:"USD",4:"K02",5:"medium",6:"the literal KS 'goal' (go/no-go threshold)"},inp_fill,USD)
put(ws,10,{1:"Original KS amount raised",2:2134374,3:"USD",4:"K03",5:"high",6:"raised on Kickstarter alone"},inp_fill,USD)
put(ws,11,{1:"Original full campaign (KS + RSI site)",2:6238563,3:"USD",4:"K04",5:"high",6:"PRIMARY EVA baseline (money CIG closed 2012 with to build the pitched game)"},inp_fill,USD)
put(ws,12,{1:"Original promised launch date",2:"=DATE(2014,11,30)",3:"date",4:"K05",5:"high",6:"Nov 2014, 'all features at launch'"},inp_fill)
ws.cell(12,2).number_format = "yyyy-mm-dd"

ws.cell(14,1,"SHEET GUIDE").font = BOLD
hdr(ws,15,["Sheet","Purpose","Key Source IDs"])
guide = [
 ("Funding_Series","$/yr and $/month velocity, full series 2012→2026 + acceleration","FH01, FH02, F02"),
 ("Funding_Multiple","Current total ÷ original baseline (×)","F02, K02, K03, K04"),
 ("Schedule_Slip","Months between each announced window and today","K05, R01, R03, R04, R06"),
 ("Scope_Ledger","Original promise vs current scope; ambition-vs-funding index","K06, S01"),
 ("EVA","Illustrative earned value vs 2012 baseline (2 BAC × 2 EV)","F02, K02, K04, K05, FN01, FN02"),
 ("Chart_Funding","Cumulative + annual-increment charts","(from Funding_Series)"),
 ("Chart_Scope","Scope-ambition vs funding milestone","(from Scope_Ledger)"),
]
r=16
for s,p,src in guide:
    put(ws,r,{1:s,2:p,3:src}); r+=1
r+=1
ws.cell(r,1,"CONFIDENCE LEGEND").font = BOLD; r+=1
for k,v in [("high","cross-verified across ≥2 independent reputable sources, or primary (CIG/Companies House)"),
            ("medium","single reputable source or milestone-rounded/approximate; directionally reliable"),
            ("low","single weak/undated source or internally contradicted — labelled as estimate, calculation shown")]:
    put(ws,r,{1:k,2:v}); r+=1
r+=1
ws.cell(r,1,"KEY ASSUMPTIONS").font = BOLD; r+=1
for a in [
 "EVA 'Actual Cost' = cumulative funds raised, a proxy for cumulative spend (§7). Validated: CIG FY2023 income $143M ≈ costs $163M (FN01/FN02) → CIG spends ≈ what it raises.",
 "EVA 'Planned % complete' = 100%: the original schedule had the game fully delivered by Nov 2014 (K05), ~11.6 years before today.",
 "EVA is ILLUSTRATIVE. The 2012 plan was never frozen as a real baseline — that absence is itself the finding (Pinto 2013).",
 "Funding series is milestone-rounded (FH01, medium); milestone DATES are cross-verified (FH02, high). 2026 is YTD to May 24 (~4.73 months).",
 "Scope-ambition index (Scope_Ledger Part B) is illustrative/ordinal, not a verified feature count (K06/S01 low confidence)."]:
    note_row(ws, r, "• "+a, 6, 30); r+=1

ws.column_dimensions['A'].width = 30; ws.column_dimensions['B'].width = 20
ws.column_dimensions['C'].width = 10; ws.column_dimensions['D'].width = 12
ws.column_dimensions['E'].width = 12; ws.column_dimensions['F'].width = 52

# ============================================================ FUNDING_SERIES ===
fs = wb.create_sheet("Funding_Series")
title_row(fs, "Funding velocity — cumulative crowdfunding & annual increments (§7 calc 1)", 7)
note_row(fs, 2, "Cumulative figures: milestone-rounded series (Source FH01, medium). Milestone DATES cross-verified (FH02). "
               "2026 = YTD to 2026-05-24 (~4.73 months). Annual increment, $/month and growth multiple are FORMULAS.", 7, 40)
hdr(fs, 4, ["Year","Year-end cumulative (USD)","Source","Annual increment (USD)","Months in period","Funding per month (USD)","Cumulative × vs 2012"])
series = [(2012,6200000,12),(2013,35000000,12),(2014,67000000,12),(2015,102000000,12),
          (2016,138000000,12),(2017,178000000,12),(2018,211000000,12),(2019,250000000,12),
          (2020,333000000,12),(2021,412000000,12),(2022,500000000,12),(2023,600000000,12),
          (2024,700000000,12),(2025,855000000,12),(2026,1000000000,4.73)]
first = 5; r = first
for (yr,cum,mo) in series:
    put(fs,r,{1:yr,2:cum,3:"FH01",5:mo},inp_fill if False else None)
    fs.cell(r,2).fill = inp_fill; fs.cell(r,2).number_format = USD
    fs.cell(r,5).fill = inp_fill; fs.cell(r,5).number_format = MON
    prev = f"B{r-1}" if r>first else "0"
    fs.cell(r,4, f"=B{r}-{prev}").fill = calc_fill; fs.cell(r,4).number_format = USD
    fs.cell(r,6, f"=D{r}/E{r}").fill = calc_fill; fs.cell(r,6).number_format = USD
    fs.cell(r,7, f"=B{r}/$B${first}").fill = calc_fill; fs.cell(r,7).number_format = '#,##0.0"×"'
    for col in (1,3): fs.cell(r,col).border = border
    r+=1
last = r-1
r+=1
fs.cell(r,1,"SUMMARY (formulas)").font = BOLD; r+=1
def sm(label, formula, fmt):
    global r
    fs.cell(r,1,label).font = BOLD
    c=fs.cell(r,2,formula); c.fill=calc_fill; c.number_format=fmt; r+=1
sm("Avg $/year over full life", f"=(B{last}-B{first})/((DATE(2026,5,24)-DATE(2012,11,19))/365.25)", USD)
sm("Avg $/month over full life", f"=((B{last}-B{first})/((DATE(2026,5,24)-DATE(2012,11,19))/365.25))/12", USD)
sm("Peak FULL-YEAR increment", f"=MAX(D{first}:D{last-1})", USD)
sm("Year of peak full-year increment", f"=INDEX(A{first}:A{last-1},MATCH(MAX(D{first}:D{last-1}),D{first}:D{last-1},0))", "0")
sm("2026 YTD annualized run-rate", f"=D{last}/E{last}*12", USD)
note_row(fs, r+1, "Acceleration: the 2026 annualized run-rate exceeds every prior full year — the project funds FASTER the longer it fails to ship.", 7, 30)
widths=[8,24,8,22,16,22,18]
for i,w in enumerate(widths): fs.column_dimensions[get_column_letter(i+1)].width = w

# =========================================================== FUNDING_MULTIPLE ==
fm = wb.create_sheet("Funding_Multiple")
title_row(fm, "Funding-to-original-baseline multiple (§7 calc 2)", 4)
note_row(fm, 2, "Current total pulled from README!B8 (F02). Three baselines per GATE-2 decision: primary $6.2M campaign, "
               "plus $500K goal and $2.1M KS-raised for context. Multiple = current ÷ baseline (FORMULA).", 4, 36)
fm.cell(4,1,"Current total raised (USD):").font=BOLD
c=fm.cell(4,2,"=README!B8"); c.fill=calc_fill; c.number_format=USD
hdr(fm,6,["Baseline","Value (USD)","Source","Multiple (current ÷ baseline)"])
rows=[("Full original campaign (PRIMARY)","=README!B11","K04"),
      ("Kickstarter goal","=README!B9","K02"),
      ("Kickstarter raised","=README!B10","K03")]
r=7
for lab,ref,src in rows:
    put(fm,r,{1:lab,3:src})
    c=fm.cell(r,2,ref); c.fill=calc_fill; c.number_format=USD; c.border=border
    c=fm.cell(r,4,f"=$B$4/B{r}"); c.fill=calc_fill; c.number_format='#,##0"×"'; c.border=border
    r+=1
for i,w in enumerate([34,18,8,28]): fm.column_dimensions[get_column_letter(i+1)].width=w

# ============================================================ SCHEDULE_SLIP ====
sl = wb.create_sheet("Schedule_Slip")
title_row(sl, "Schedule slip — announced windows vs today (§7 calc 3)", 8)
note_row(sl, 2, "Slip = (TODAY() − target)/30.44 for unshipped originally-promised deliverables (LIVE formula; 'today' context 2026-06-09). "
               "Shipped items show (actual − target). SC 1.0 row shows months until the EARLIEST current target (negative = future).", 8, 40)
hdr(sl,4,["Deliverable","Promised window","Target date","Status","Actual ship","Slip (months)","Note","Source"])
rows=[
 ("Full game (original scope)","Nov 2014","=DATE(2014,11,30)","Never shipped (still alpha)","",            "=(TODAY()-C{r})/30.44","Months past the promised launch; still in alpha","K05/R03"),
 ("Squadron 42 (single-player)","2016","=DATE(2016,12,31)","Unreleased","",                                "=(TODAY()-C{r})/30.44","Feature-complete 2023; 2026 window now slipping to 2027+","R04"),
 ("Arena Commander module","Dec 2013","=DATE(2013,12,31)","Shipped late","=DATE(2014,6,30)",               "=(E{r}-C{r})/30.44","~6 months late","R06"),
 ("Star Marine module","2015 (H1)","=DATE(2015,6,30)","Shipped late","=DATE(2016,12,31)",                  "=(E{r}-C{r})/30.44",">1 year late","R06"),
 ("Alpha 3.0 (persistent universe)","Dec 2016","=DATE(2016,12,31)","Shipped late","=DATE(2017,12,23)",     "=(E{r}-C{r})/30.44","~12 months late","R01/R06"),
 ("Star Citizen 1.0 (current target)","2027–2028","=DATE(2027,12,31)","Future, no firm date","",           "=(C{r}-TODAY())/30.44","Months until earliest current target (negative slip)","R03"),
]
r=5
for d,win,tgt,st,act,slipf,note,src in rows:
    put(sl,r,{1:d,2:win,4:st,7:note,8:src})
    c=sl.cell(r,3,tgt); c.number_format="yyyy-mm-dd"; c.fill=inp_fill; c.border=border
    if act:
        c=sl.cell(r,5,act); c.number_format="yyyy-mm-dd"; c.fill=inp_fill; c.border=border
    c=sl.cell(r,6,slipf.format(r=r)); c.fill=calc_fill; c.number_format=MON; c.border=border
    r+=1
r+=1
sl.cell(r,1,"Original full-game deliverable: years past promise (still unshipped)").font=BOLD
c=sl.cell(r,6,"=F5/12"); c.fill=calc_fill; c.number_format='#,##0.0" yrs"'
for i,w in enumerate([30,16,14,24,14,14,40,12]): sl.column_dimensions[get_column_letter(i+1)].width=w

# ============================================================== SCOPE_LEDGER ===
sc = wb.create_sheet("Scope_Ledger")
title_row(sc, "Scope expansion ledger (§7 calc 4 & 6)", 6)
note_row(sc, 2, "A: qualitative original-vs-current comparison. Original feature counts are commonly-cited but UNVERIFIED "
               "(K06, low; Kickstarter/wikis bot-blocked). B: illustrative ordinal index of scope ambition vs funding "
               "for Chart_Scope — NOT a verified feature count (S01, medium).", 6, 44)
sc.cell(4,1,"A. Original 2012 promise vs current scope").font=BOLD
hdr(sc,5,["Dimension","Original 2012 promise","Current promised / actual","Direction","Conf.","Source"])
rowsA=[
 ("Star systems","~100 at launch","2 playable (Stanton, Pyro) of 100+ still promised","promise expanded, delivery minimal","low","K06/S01"),
 ("Single-player (Squadron 42)","Bundled, ~50 missions, 2014","Separate ~40-hr campaign, unreleased, 2027+","slipped & re-scoped","mixed","R04/K06"),
 ("Persistent universe (MMO)","Core deliverable","Alpha 4.8.1; no 1.0 date","unshipped","high","R02/R03"),
 ("Planetary tech","Not in original pitch","Procedurally generated planets/moons","scope added","medium","S01"),
 ("Server meshing","Not in original pitch","Major added tech dependency","scope added","medium","S01"),
 ("Monetisation","No subscription; ~$30–45 pledge","Concept-ship sales up to $thousands; subscriptions","model expanded","high","FH03/L04"),
 ("Game modes","Base set","Multiple modes added over time","scope added","medium","S01"),
]
r=6
for row in rowsA:
    put(sc,r,{1:row[0],2:row[1],3:row[2],4:row[3],5:row[4],6:row[5]}); r+=1
r+=1
sc.cell(r,1,"B. Scope-ambition index vs funding milestone (illustrative — see note)").font=BOLD; r+=1
hdr(sc,r,["Funding milestone (USD)","Scope-ambition index (illustrative)","Note","Source"]); bhdr=r; r+=1
B=[(2000000,20,"original KS pitch / base feature set"),
   (6238563,28,"end of 2012 campaign incl. early stretch goals"),
   (65000000,40,"2014 — planetary & expanded-systems ambitions"),
   (250000000,55,"2019 — persistent-universe tech expansion"),
   (500000000,65,"2022 — server meshing, Pyro, more systems"),
   (1000000000,75,"2026 — $1B, still pre-1.0")]
bfirst=r
for x,y,n in B:
    put(sc,r,{1:x,2:y,3:n,4:"K06/S01"},inp_fill)
    sc.cell(r,1).number_format=USD; sc.cell(r,2).number_format="0"
    r+=1
blast=r-1
for i,w in enumerate([24,28,40,12]): sc.column_dimensions[get_column_letter(i+1)].width=w

# ===================================================================== EVA =====
ev = wb.create_sheet("EVA")
title_row(ev, "Illustrative Earned Value Analysis vs the 2012 baseline (§7 calc 5)", 5)
note_row(ev, 2, "ILLUSTRATIVE ONLY. The 2012 plan was never frozen as a real baseline — that absence IS the finding "
               "(Pinto 2013, 'Lies, damned lies, and project plans').", 5, 26)
note_row(ev, 3, "AC = cumulative funds raised, a proxy for cumulative spend (§7); validated by CIG FY2023 income $143M ≈ costs "
               "$163M (FN01/FN02). Planned % complete = 100% (original schedule had the game done by Nov 2014, K05).", 5, 30)
note_row(ev, 4, "Two baselines (BAC): primary $6.2M campaign (K04); sensitivity $500K goal (K02). Two EV scenarios: "
               "(A) 0% — the originally-promised 2014 game never shipped; (B) scope-coverage % computed below.", 5, 30)

ev.cell(6,1,"INPUTS").font=BOLD
hdr(ev,7,["Input","Value","Source"])
put(ev,8,{1:"AC — cumulative raised (proxy for spend)",3:"F02"}); ev.cell(8,2,"=README!B8").fill=calc_fill; ev.cell(8,2).number_format=USD
put(ev,9,{1:"Planned % complete (orig. done Nov 2014)",2:1.0,3:"K05"},inp_fill); ev.cell(9,2).number_format=PCT
put(ev,10,{1:"BAC primary — full campaign",3:"K04"}); ev.cell(10,2,"=README!B11").fill=calc_fill; ev.cell(10,2).number_format=USD
put(ev,11,{1:"BAC sensitivity — KS goal",3:"K02"}); ev.cell(11,2,"=README!B9").fill=calc_fill; ev.cell(11,2).number_format=USD
for rr in (8,10,11): ev.cell(rr,2).border=border

ev.cell(13,1,"SCOPE-COVERAGE ESTIMATE for EV scenario B (calculation shown — §4.1)").font=BOLD
hdr(ev,14,["Component of the ORIGINAL deliverable","Weight","% of original delivered","Weighted (=W×%)"])
comp=[("Released, finished game (vs perpetual alpha)",0.30,0.00),
      ("Squadron 42 single-player campaign",0.20,0.00),
      ("Star systems live (2 of ~100)",0.20,0.02),
      ("Core gameplay loops playable in alpha",0.30,0.40)]
r=15
for lab,w,p in comp:
    put(ev,r,{1:lab,2:w,3:p},inp_fill)
    ev.cell(r,2).number_format='0.00'; ev.cell(r,3).number_format=PCT
    c=ev.cell(r,4,f"=B{r}*C{r}"); c.fill=calc_fill; c.number_format=PCT; c.border=border
    r+=1
clast=r-1
ev.cell(r,1,"Weight check (should = 1.00)").font=ITAL
ev.cell(r,2,f"=SUM(B15:B{clast})").number_format='0.00'; ev.cell(r,2).fill=calc_fill
ev.cell(r,4,f"=SUM(D15:D{clast})").number_format=PCT; ev.cell(r,4).fill=calc_fill; ev.cell(r,4).font=BOLD
evb_cell=f"D{r}"   # EV% scenario B
r+=2

ev.cell(r,1,"EARNED VALUE METRICS — 2 baselines × 2 EV scenarios (all formulas)").font=BOLD; r+=1
mhdr=r
hdr(ev,r,["Metric","BAC $6.2M / EV 0%","BAC $6.2M / EV B","BAC $500K / EV 0%","BAC $500K / EV B"]); r+=1
# scenario column BAC source and EV% source
bac = {2:"$B$10",3:"$B$10",4:"$B$11",5:"$B$11"}
evp = {2:"0",3:f"${evb_cell.replace('D','D$')}" if False else f"${'D'}${evb_cell[1:]}",4:"0",5:f"$D${evb_cell[1:]}"}
# build rows; record row numbers for cross-refs
def metric(label, builder, fmt):
    global r
    ev.cell(r,1,label).font=BOLD; ev.cell(r,1).border=border
    for col in (2,3,4,5):
        c=ev.cell(r,col,builder(col)); c.fill=calc_fill; c.number_format=fmt; c.border=border
    rr=r; r+=1; return rr
rBAC = metric("BAC (budget)", lambda c: f"={bac[c]}", USD)
rPLN = metric("Planned % complete", lambda c: "=$B$9", PCT)
rPV  = metric("PV = Planned% × BAC", lambda c: f"=B{rPLN}*B{rBAC}".replace("B",get_column_letter(c)), USD)
rEVP = metric("EV %", lambda c: f"={evp[c]}", PCT)
rEV  = metric("EV = EV% × BAC", lambda c: f"={get_column_letter(c)}{rEVP}*{get_column_letter(c)}{rBAC}", USD)
rAC  = metric("AC (cumulative spend proxy)", lambda c: "=$B$8", USD)
rCV  = metric("CV = EV − AC", lambda c: f"={get_column_letter(c)}{rEV}-{get_column_letter(c)}{rAC}", USD)
rSV  = metric("SV = EV − PV", lambda c: f"={get_column_letter(c)}{rEV}-{get_column_letter(c)}{rPV}", USD)
rCPI = metric("CPI = EV / AC", lambda c: f"={get_column_letter(c)}{rEV}/{get_column_letter(c)}{rAC}", IDX)
rSPI = metric("SPI = EV / PV", lambda c: f"={get_column_letter(c)}{rEV}/{get_column_letter(c)}{rPV}", IDX)
rEAC = metric("EAC = BAC / CPI", lambda c: f'=IFERROR({get_column_letter(c)}{rBAC}/{get_column_letter(c)}{rCPI},"undefined (CPI=0)")', USD)
rETC = metric("ETC = EAC − AC", lambda c: f'=IFERROR({get_column_letter(c)}{rBAC}/{get_column_letter(c)}{rCPI}-{get_column_letter(c)}{rAC},"undefined (CPI=0)")', USD)
rVAC = metric("VAC = BAC − EAC", lambda c: f'=IFERROR({get_column_letter(c)}{rBAC}-{get_column_letter(c)}{rBAC}/{get_column_letter(c)}{rCPI},"undefined (CPI=0)")', USD)
rOVR = metric("AC ÷ BAC (spend vs original budget)", lambda c: f"={get_column_letter(c)}{rAC}/{get_column_letter(c)}{rBAC}", '#,##0"×"')
r+=1
ev.cell(r,1,"Reading").font=BOLD; r+=1
for t in [
 "Best case (BAC $6.2M, EV ≈ scope-coverage): CPI ≈ 0.0008 — about $0.0008 of value per $1 spent — and the project has already spent ~160× its original budget.",
 "Worst/honest case (EV 0%, the promised 2014 game never shipped): CPI = SPI = 0, and EAC/ETC/VAC are undefined — the control tool divides by zero and stops producing a number.",
 "These are not 'bad-project' figures; they are out of range. EVA presumes variation around a stable plan (De Meyer/Loch/Pich 2002); applied to a chaos-type project with no frozen baseline (Pinto 2013), the instrument itself breaks. That breakdown is the analytical finding."]:
    note_row(ev,r,"• "+t,5,34); r+=1
for i,w in enumerate([40,20,20,20,20]): ev.column_dimensions[get_column_letter(i+1)].width=w

# ============================================================ CHART SHEETS =====
cf = wb.create_sheet("Chart_Funding")
cf.cell(1,1,"Funding velocity (data on Funding_Series)").font=BOLD
lc = LineChart(); lc.title="Cumulative crowdfunding 2012–2026 (USD)"; lc.height=9; lc.width=18
data = Reference(fs, min_col=2, min_row=4, max_row=last)
cats = Reference(fs, min_col=1, min_row=first, max_row=last)
lc.add_data(data, titles_from_data=True); lc.set_categories(cats)
lc.y_axis.title="USD"; lc.x_axis.title="Year"; lc.x_axis.delete=False; lc.y_axis.delete=False
cf.add_chart(lc, "A3")
bc = BarChart(); bc.title="Annual increment (USD/yr)"; bc.height=9; bc.width=18
bdata = Reference(fs, min_col=4, min_row=4, max_row=last)
bc.add_data(bdata, titles_from_data=True); bc.set_categories(cats)
bc.y_axis.title="USD/yr"; bc.x_axis.title="Year"; bc.x_axis.delete=False; bc.y_axis.delete=False
cf.add_chart(bc, "A22")

cs = wb.create_sheet("Chart_Scope")
cs.cell(1,1,"Scope-ambition index vs funding milestone (illustrative; data on Scope_Ledger Part B)").font=BOLD
sch = ScatterChart(); sch.title="Scope ambition vs cumulative funding (illustrative)"; sch.height=10; sch.width=18
sch.x_axis.title="Cumulative funding (USD)"; sch.y_axis.title="Scope-ambition index (illustrative)"
sch.x_axis.delete=False; sch.y_axis.delete=False
xref = Reference(sc, min_col=1, min_row=bfirst, max_row=blast)
yref = Reference(sc, min_col=2, min_row=bfirst, max_row=blast)
ser = Series(yref, xref, title="scope ambition")
ser.marker.symbol="circle"; ser.graphicalProperties.line.noFill = True
sch.series.append(ser)
cs.add_chart(sch, "A3")

# force Excel/LibreOffice to recalc all formulas on open
try:
    wb.calculation.fullCalcOnLoad = True
except Exception:
    pass

os.makedirs("output", exist_ok=True)
wb.save(OUT)
print("WROTE", OUT)
print("EVA metric rows:", dict(BAC=rBAC,PV=rPV,EV=rEV,AC=rAC,CPI=rCPI,EAC=rEAC))
print("Funding_Series data rows:", first, "to", last)
print("Scope Part B rows:", bfirst, "to", blast)
