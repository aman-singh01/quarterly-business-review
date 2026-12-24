"""Build the Excel model from results/. All analysis cells are live formulas; only source data and assumptions are typed in."""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
R = {f.stem: pd.read_csv(f, dtype={"item_no": str, "account": str}) for f in (HERE / "results").glob("*.csv")}
wb = Workbook()
F, NAVY, AMBER = "Arial", "7A3E12", "C8781E"
USD, PCT, PCT2, NUM, PPL = '$#,##0;($#,##0);"-"', '0.0%;(0.0%);"-"', '0.00%', '#,##0;(#,##0);"-"', '$#,##0.00'
thin = Side(style="thin", color="D9CFC5")


def put(ws, ref, v, fmt=None, bold=False, color="000000", fill=None, size=10, wrap=False, align=None):
    c = ws[ref]
    c.value = v
    c.font = Font(name=F, size=size, bold=bold, color=color)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, vertical="top", horizontal=align)
    return c


def head(ws, row, names, start=1):
    for i, n in enumerate(names):
        c = put(ws, f"{col(start + i)}{row}", n, bold=True, color="FFFFFF", fill=NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left" if i == 0 else "center")
    ws.row_dimensions[row].height = 32


def title(ws, t, sub):
    put(ws, "A1", t, bold=True, size=15, color=NAVY)
    put(ws, "A2", sub, color="595959")
    ws.sheet_view.showGridLines = False


def widths(ws, *w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[col(i)].width = x


S = wb.active
S.title = "Summary"
P, B, C, T, V, L, O, W, K, N = (wb.create_sheet(n) for n in ("Products", "Bridge", "Customers", "Trend", "Rival prices", "Luck test", "Forecast", "What-if", "Checks", "Notes"))
BLUE, GREEN = "0000FF", "008000"

# ---------- Products
p = R["product"]
title(P, "Every Jim Beam Brands product, both quarters", "Blue = source data from SQL. Black = formulas. Sales are what stores paid the state, in dollars.")
head(P, 4, ["Item no.", "Product", "Size (ml)", "Category", "Range", "Litres Q3 2025", "Litres Q3 2026", "Sales Q3 2025", "Sales Q3 2026",
            "Status", "$ per litre 2025", "$ per litre 2026", "Volume", "Mix", "Price", "Dropped out", "Came in", "Change"])
F0, L0 = 5, 4 + len(p)
for i, r in enumerate(p.itertuples(index=False), F0):
    for j, v in enumerate([r.item_no, r.item, r.ml, r.category, r.range_type, r.liters_before, r.liters_now, r.dollars_before, r.dollars_now], 1):
        put(P, f"{col(j)}{i}", v, color=BLUE if j > 5 else "000000", fmt={3: NUM, 6: NUM, 7: NUM, 8: USD, 9: USD}.get(j))
    put(P, f"J{i}", f'=IF(F{i}<=0,"Came in",IF(G{i}<=0,"Dropped out","Both"))')
    put(P, f"K{i}", f"=IF(F{i}>0,H{i}/F{i},0)", PPL)
    put(P, f"L{i}", f"=IF(G{i}>0,I{i}/G{i},0)", PPL)
    put(P, f"M{i}", f'=IF(J{i}="Both",(G{i}-F{i})*Bridge!$B$5,0)', USD)
    put(P, f"N{i}", f'=IF(J{i}="Both",(G{i}-F{i})*(K{i}-Bridge!$B$5),0)', USD)
    put(P, f"O{i}", f'=IF(J{i}="Both",G{i}*(L{i}-K{i}),0)', USD)
    put(P, f"P{i}", f'=IF(J{i}="Dropped out",-H{i},0)', USD)
    put(P, f"Q{i}", f'=IF(J{i}="Came in",I{i},0)', USD)
    put(P, f"R{i}", f"=I{i}-H{i}", USD)
widths(P, 10, 44, 9, 32, 10, 11, 11, 13, 13, 12, 11, 11, 12, 12, 12, 12, 12, 12)
P.freeze_panes = "C5"
P.auto_filter.ref = f"A4:R{L0}"
rng = lambda c: f"Products!${c}${F0}:${c}${L0}"  # noqa: E731

# ---------- Bridge
title(B, "Why sales changed: price, volume and mix", "The parts add up exactly to the change. Each part is a sum over the Products sheet.")
put(B, "A4", "Average price", bold=True)
put(B, "A5", "$ per litre in Q3 2025, products sold in both quarters")
put(B, "B5", f'=SUMIFS({rng("H")},{rng("J")},"Both")/SUMIFS({rng("F")},{rng("J")},"Both")', PPL)
head(B, 7, ["Step", "Amount ($)", "% of Q3 2025", "What it means", "Chart: base", "Chart: total", "Chart: down", "Chart: up"])
steps = [("Sales Q3 2025", f"=SUM({rng('H')})", "What stores paid for Jim Beam Brands products, July to September 2025"),
         ("Volume", f"=SUM({rng('M')})", "Fewer litres of the products sold in both quarters, at last year's average price"),
         ("Mix", f"=SUM({rng('N')})", "The litres lost were dearer than average, mostly Booker's and premium bourbon"),
         ("Dropped out", f"=SUM({rng('P')})", "Products sold in Q3 2025 but not in Q3 2026"),
         ("Came in", f"=SUM({rng('Q')})", "Products sold in Q3 2026 but not in Q3 2025"),
         ("Price", f"=SUM({rng('O')})", "Higher or lower price per litre on the litres sold this year"),
         ("Sales Q3 2026", f"=SUM({rng('I')})", "What stores paid, July to September 2026")]
for i, (n, f, m) in enumerate(steps, 8):
    ends = i in (8, 14)
    put(B, f"A{i}", n, bold=ends)
    put(B, f"B{i}", f, USD, bold=ends)
    put(B, f"C{i}", f"=B{i}/$B$8", PCT)
    put(B, f"D{i}", m)
    if ends:
        for c, v in zip("EFGH", (0, f"=B{i}", 0, 0)):
            put(B, f"{c}{i}", v, USD, color="7F7F7F")
    else:
        put(B, f"E{i}", f"=MIN(SUM($B$8:B{i - 1}),SUM($B$8:B{i}))", USD, color="7F7F7F")
        put(B, f"F{i}", 0, USD, color="7F7F7F")
        put(B, f"G{i}", f"=MAX(-B{i},0)", USD, color="7F7F7F")
        put(B, f"H{i}", f"=MAX(B{i},0)", USD, color="7F7F7F")
put(B, "A16", "Total change", bold=True)
put(B, "B16", "=B14-B8", USD, bold=True)
put(B, "C16", "=B16/B8", PCT)
put(B, "A17", "Parts add up to the change?")
put(B, "B17", '=IF(ABS(SUM(B9:B13)-B16)<0.5,"Yes","NO")')
head(B, 19, ["Range", "Sales Q3 2025", "Sales Q3 2026", "Change ($)", "Change (%)", "Share of total change"])
for i, n in enumerate(("Core", "Limited"), 20):
    put(B, f"A{i}", n)
    put(B, f"B{i}", f'=SUMIFS({rng("H")},{rng("E")},A{i})', USD)
    put(B, f"C{i}", f'=SUMIFS({rng("I")},{rng("E")},A{i})', USD)
    put(B, f"D{i}", f"=C{i}-B{i}", USD)
    put(B, f"E{i}", f"=D{i}/B{i}", PCT)
    put(B, f"F{i}", f"=D{i}/$B$16", PCT)
put(B, "A22", "Limited = gift packs, barrel picks and allocated releases such as Booker's. Core = everything else.", color="595959")
widths(B, 50, 15, 15, 70, 14, 21, 14, 14)
ch = BarChart()
ch.type, ch.grouping, ch.overlap, ch.gapWidth = "col", "stacked", 100, 45
ch.add_data(Reference(B, min_col=5, max_col=8, min_row=7, max_row=14), titles_from_data=True)
ch.set_categories(Reference(B, min_col=1, min_row=8, max_row=14))
for s, colr in zip(ch.series, (None, "7A3E12", "C0392B", "2E7D5B")):
    if colr:
        s.graphicalProperties.solidFill = colr
    else:
        s.graphicalProperties.noFill = True
    s.graphicalProperties.line.noFill = True
ch.title, ch.legend = "Volume and mix caused the drop, not price", None
ch.y_axis.scaling.min, ch.y_axis.number_format = 5500000, '$#,##0.0,,"M"'
ch.y_axis.title = "Axis starts at $5.5M"
ch.height, ch.width = 9.5, 24

# ---------- Customers
c_ = R["by_chain"]
title(C, "Which customers the change came from", "Share loss = Jim Beam's share last year x what the customer bought this year, minus what it bought from Jim Beam.")
head(C, 4, ["Customer", "Jim Beam Q3 2025", "Jim Beam Q3 2026", "All suppliers Q3 2025", "All suppliers Q3 2026", "Change ($)", "Change (%)",
            "Customer's total buying", "Share 2025", "Share 2026", "Share loss ($)", "% of total change"])
e = 4 + len(c_)
for i, r in enumerate(c_.itertuples(index=False), 5):
    put(C, f"A{i}", r.chain)
    for c, v in zip("BCDE", (r.beam_before, r.beam_now, r.all_before, r.all_now)):
        put(C, f"{c}{i}", v, USD, color=BLUE)
t_ = e + 1
put(C, f"A{t_}", "Total", bold=True)
for c in "BCDE":
    put(C, f"{c}{t_}", f"=SUM({c}5:{c}{e})", USD, bold=True)
for i in range(5, t_ + 1):
    b = i == t_
    put(C, f"F{i}", f"=C{i}-B{i}", USD, b)
    put(C, f"G{i}", f"=F{i}/B{i}", PCT, b)
    put(C, f"H{i}", f"=E{i}/D{i}-1", PCT, b)
    put(C, f"I{i}", f"=B{i}/D{i}", PCT2, b)
    put(C, f"J{i}", f"=C{i}/E{i}", PCT2, b)
    put(C, f"K{i}", f"=I{i}*E{i}-C{i}", USD, b)
    put(C, f"L{i}", f"=F{i}/$F${t_}", PCT, b)
widths(C, 26, 14, 14, 16, 16, 13, 11, 14, 10, 10, 13, 12)
C.freeze_panes = "B5"
a_ = R["by_account"].head(25)
r0 = t_ + 4
put(C, f"A{r0 - 1}", "The 25 stores with the largest drop (new account numbers linked to old ones)", bold=True, color=NAVY, size=12)
head(C, r0, ["Store", "Jim Beam Q3 2025", "Jim Beam Q3 2026", "All suppliers Q3 2025", "All suppliers Q3 2026", "Change ($)", "Change (%)", "County"])
for i, r in enumerate(a_.itertuples(index=False), r0 + 1):
    put(C, f"A{i}", r.store_name.title().replace("'S", "'s"), wrap=True)
    for c, v in zip("BCDE", (r.beam_before, r.beam_now, r.all_before, r.all_now)):
        put(C, f"{c}{i}", v, USD, color=BLUE)
    put(C, f"F{i}", f"=C{i}-B{i}", USD)
    put(C, f"G{i}", f"=F{i}/B{i}", PCT)
    put(C, f"H{i}", r.county.title())
C.column_dimensions["A"].width = 44

# ---------- Trend
q, h = R["quarterly"], R["hyvee_share"]
hv, ot = h[h.is_hyvee].reset_index(drop=True), h[~h.is_hyvee].reset_index(drop=True)
title(T, "Nineteen quarters of history", "Jim Beam's share of everything stores bought, overall, at Hy-Vee and at all other stores.")
head(T, 4, ["Quarter", "Jim Beam sales", "Market sales", "Share", "Growth on last year", "Market growth", "Jim Beam at Hy-Vee", "All sales at Hy-Vee",
            "Share at Hy-Vee", "Jim Beam elsewhere", "All sales elsewhere", "Share elsewhere"])
for k, r in q.iterrows():
    i, d = 5 + k, pd.Timestamp(r.qtr)
    put(T, f"A{i}", f"Q{d.quarter} {d.year}")
    for c, v in zip("BCGHJK", (r.beam, r.market, hv.beam[k], hv.all_sales[k], ot.beam[k], ot.all_sales[k])):
        put(T, f"{c}{i}", float(v), USD, color=BLUE)
    put(T, f"D{i}", f"=B{i}/C{i}", PCT2)
    if k >= 4:
        put(T, f"E{i}", f"=B{i}/B{i - 4}-1", PCT)
        put(T, f"F{i}", f"=C{i}/C{i - 4}-1", PCT)
    put(T, f"I{i}", f"=G{i}/H{i}", PCT2)
    put(T, f"L{i}", f"=J{i}/K{i}", PCT2)
te = 4 + len(q)
widths(T, 12, 14, 15, 10, 12, 11, 14, 15, 11, 14, 15, 11)
T.freeze_panes = "B5"
lc = LineChart()
for c, colr in ((9, "C0392B"), (12, "7F7F7F")):
    lc.add_data(Reference(T, min_col=c, min_row=4, max_row=te), titles_from_data=True)
    s = lc.series[-1]
    s.graphicalProperties.line.solidFill, s.graphicalProperties.line.width, s.smooth = colr, 28000, False
lc.set_categories(Reference(T, min_col=1, min_row=5, max_row=te))
lc.title, lc.y_axis.number_format, lc.y_axis.scaling.min = "Share fell faster at Hy-Vee", "0%", 0.04
lc.y_axis.title, lc.y_axis.majorUnit = "Axis starts at 4%", 0.01
lc.legend.position, lc.height, lc.width = "b", 9, 24
T.add_chart(lc, f"A{te + 3}")
aq = R["after_quarter"].set_index("is_hyvee")
r1 = te + 24
put(T, f"A{r1 - 1}", "Did it continue? October and November, after the quarter reviewed", bold=True, color=NAVY, size=12)
head(T, r1, ["Where", "Oct-Nov 2025", "Oct-Nov 2026", "Change"])
for i, (n, k) in enumerate((("Hy-Vee", True), ("Elsewhere", False)), r1 + 1):
    put(T, f"A{i}", n)
    put(T, f"B{i}", float(aq.beam_2025[k]), USD, color=BLUE)
    put(T, f"C{i}", float(aq.beam_2026[k]), USD, color=BLUE)
    put(T, f"D{i}", f"=C{i}/B{i}-1", PCT)

# ---------- Rival prices
title(V, "Did rivals get cheaper?", "Straight bourbon. Prices are what stores paid per bottle. Shoppers' shelf prices are not in the data.")
pi, sp, rv = R["price_index"], R["same_price"].iloc[0], R["rival_gain"]
head(V, 4, ["1. Price change on the same bottles", "Sales Q3 2025", "Sales Q3 2026", "Q3 2026 bottles at last year's price", "Price change", "Volume and mix change"])
for i, r in enumerate(pi.itertuples(index=False), 5):
    put(V, f"A{i}", f"{'Jim Beam' if r.is_beam else 'Rivals'} {'at Hy-Vee' if r.is_hyvee else 'everywhere else'}")
    for c, v in zip("BCD", (r.dollars_before, r.dollars_now, r.now_at_old_price)):
        put(V, f"{c}{i}", v, USD, color=BLUE)
    put(V, f"E{i}", f"=ROUND(C{i}/D{i}-1,3)", '0.0%;-0.0%;0.0%')
    put(V, f"F{i}", f"=D{i}/B{i}-1", '0.0%;-0.0%;0.0%')
put(V, "A9", "Core products sold in both quarters only.", color="595959")
head(V, 11, ["2. Does every store pay the same price?", "Product-days checked", "One price for all stores", "Share"])
put(V, "A12", "Same product, same day, two or more stores")
put(V, "B12", int(sp.product_days), NUM, color=BLUE)
put(V, "C12", int(sp.one_price), NUM, color=BLUE)
put(V, "D12", "=C12/B12", PCT2)
head(V, 14, ["3. Where rivals' extra bourbon sales at Hy-Vee came from", "Products", "Sales Q3 2025", "Sales Q3 2026", "Change ($)", "Share of the gain"])
for i, r in enumerate(rv.itertuples(index=False), 15):
    put(V, f"A{i}", r.price_group)
    put(V, f"B{i}", r.products, NUM, color=BLUE)
    put(V, f"C{i}", r.dollars_before, USD, color=BLUE)
    put(V, f"D{i}", r.dollars_now, USD, color=BLUE)
    put(V, f"E{i}", f"=D{i}-C{i}", USD)
rt = 15 + len(rv)
put(V, f"A{rt}", "Total", bold=True)
for c in "BCDE":
    put(V, f"{c}{rt}", f"=SUM({c}15:{c}{rt - 1})", NUM if c == "B" else USD, bold=True)
for i in range(15, rt + 1):
    put(V, f"F{i}", f"=E{i}/$E${rt}", PCT)
bp = R["bourbon_prices"]
bp = bp[bp.is_hyvee].assign(size=lambda d: (d.dollars_now - d.dollars_before).abs()).sort_values("size", ascending=False).head(25)
v0 = rt + 3
head(V, v0, ["4. The 25 bourbons that changed most at Hy-Vee", "Supplier", "Price Q3 2025", "Price Q3 2026", "Price change", "Bottles Q3 2025", "Bottles Q3 2026", "Sales Q3 2025", "Sales Q3 2026", "Change ($)"])
for i, r in enumerate(bp.itertuples(index=False), v0 + 1):
    put(V, f"A{i}", f"{r.item.title()} {r.ml:,.0f} ml")
    put(V, f"B{i}", "Jim Beam" if r.is_beam else "Rival")
    put(V, f"C{i}", f'=IF(F{i}>0,H{i}/F{i},"new")', PPL, align="right")
    put(V, f"D{i}", f'=IF(G{i}>0,I{i}/G{i},"gone")', PPL, align="right")
    put(V, f"E{i}", f'=IF(AND(F{i}>0,G{i}>0),D{i}/C{i}-1,"")', '0.0%;-0.0%;0.0%')
    for c, v, f in zip("FGHI", (r.bottles_before, r.bottles_now, r.dollars_before, r.dollars_now), (NUM, NUM, USD, USD)):
        put(V, f"{c}{i}", v, f, color=BLUE)
    put(V, f"J{i}", f"=I{i}-H{i}", USD)
widths(V, 62, 14, 14, 16, 12, 14, 12, 13, 13, 13)

# ---------- Luck test
title(L, "Is the Hy-Vee drop more than luck?", "Jim Beam's core share of what each group buys, against the same quarter a year earlier.")
head(L, 4, ["Quarter", "Core sales at Hy-Vee", "All sales at Hy-Vee", "Core sales elsewhere", "All sales elsewhere", "Share at Hy-Vee", "Share elsewhere",
            "Change at Hy-Vee", "Change elsewhere", "Gap"])
SG = '0.0%;-0.0%;0.0%'
for k in range(len(q)):
    i = 5 + k
    put(L, f"A{i}", f"=Trend!A{i}", color=GREEN)
    for c, v in zip("BCDE", (hv.beam_core[k], hv.all_sales[k], ot.beam_core[k], ot.all_sales[k])):
        put(L, f"{c}{i}", float(v), USD, color=BLUE)
    put(L, f"F{i}", f"=B{i}/C{i}", PCT2)
    put(L, f"G{i}", f"=D{i}/E{i}", PCT2)
    if k >= 4:
        put(L, f"H{i}", f"=F{i}/F{i - 4}-1", SG)
        put(L, f"I{i}", f"=G{i}/G{i - 4}-1", SG)
        put(L, f"J{i}", f"=H{i}-I{i}", SG)
put(L, "A26", "Worst gap before Q4 2025", bold=True); put(L, "J26", f"=MIN(J9:J{te - 4})", SG, bold=True)  # noqa: E702
put(L, "A27", "Mildest gap in the last four quarters", bold=True); put(L, "J27", f"=MAX(J{te - 3}:J{te})", SG, bold=True)  # noqa: E702
lk = R["luck"]
head(L, 30, ["Redraw the stores 10,000 times", "Share change (points)", "Low (95% range)", "High (95% range)", "Clear of zero?"])
for i, r in enumerate(lk.itertuples(index=False), 31):
    put(L, f"A{i}", f"{r.period}: {r.group}")
    for c, v in zip("BCD", (r.change, r.low, r.high)):
        put(L, f"{c}{i}", v * 100, '0.00;-0.00', color=BLUE)
    put(L, f"E{i}", f'=IF(C{i}*D{i}>0,"Yes","No")', align="center")
put(L, "A37", "From luck_and_forecast.py. Stores of one chain can move together, so treat the ranges as a guide.", color="595959")
su = R["suppliers"]
head(L, 40, ["Largest suppliers at Hy-Vee", "Core sales Q3 2025", "Core sales Q3 2026", "Share Q3 2025", "Share Q3 2026", "Change at Hy-Vee", "Change elsewhere"])
for i, r in enumerate(su.itertuples(index=False), 41):
    put(L, f"A{i}", r.supplier.title(), bold=r.supplier.startswith("JIM BEAM"))
    for c, v, f in zip("BCDEG", (r.hyvee_before, r.hyvee_now, r.hyvee_share_before, r.hyvee_share_now, r.other_share_now / r.other_share_before - 1), (USD, USD, PCT2, PCT2, SG)):
        put(L, f"{c}{i}", v, f, color=BLUE)
    put(L, f"F{i}", f"=E{i}/D{i}-1", SG)
widths(L, 44, 15, 15, 15, 15, 14, 14, 13, 13, 11)
L.freeze_panes = "B5"

# ---------- Forecast
title(O, "What comes next if nothing changes?", "Forecast = the same quarter last year x the yearly growth of the last two known quarters. Core range only.")
head(O, 4, ["Quarter", "Core sales", "Yearly growth, last 2 quarters", "Forecast made 1 quarter before", "Miss", "Forecast made 2 quarters before", "Miss", "Same as last year", "Miss"])
nq = len(q)
for k in range(nq + 2):
    i = 5 + k
    put(O, f"A{i}", f"=Trend!A{i}" if k < nq else ("Q4 2026", "Q1 2027")[k - nq], color=GREEN if k < nq else "000000", bold=k >= nq)
    if k < nq:
        put(O, f"B{i}", float(q.beam_core[k]), USD, color=BLUE)
        if k >= 5:
            put(O, f"C{i}", f"=SUM(B{i - 1}:B{i})/SUM(B{i - 5}:B{i - 4})-1", SG)
    for start, c, back, m in ((8, "D", 1, "E"), (9, "F", 2, "G"), (8, "H", 0, "I")):
        if start <= k < nq:
            put(O, f"{c}{i}", f"=B{i - 4}*(1+C{i - back})" if back else f"=B{i - 4}", USD)
            put(O, f"{m}{i}", f"={c}{i}/B{i}-1", SG)
oe = 4 + nq
put(O, f"D{oe + 1}", f"=B{oe - 3}*(1+C{oe})", USD, bold=True)
put(O, f"F{oe + 2}", f"=B{oe - 2}*(1+C{oe})", USD, bold=True)
put(O, "A28", "Average miss", bold=True)
put(O, "A29", "Largest miss", bold=True)
for c in "EGI":
    put(O, f"{c}28", f"=SUMPRODUCT(ABS({c}{14 if c == 'G' else 13}:{c}{oe}))/COUNT({c}13:{c}{oe})", PCT, bold=True)
    put(O, f"{c}29", f"=MAX(MAX({c}13:{c}{oe}),-MIN({c}13:{c}{oe}))", PCT, bold=True)
head(O, 32, ["Forecast", "Expected", "Low", "High", "Same quarter last year", "Change"])
for i, (n, f, m, b) in enumerate((("Q4 2026", f"D{oe + 1}", "E29", oe - 3), ("Q1 2027", f"F{oe + 2}", "G29", oe - 2)), 33):
    put(O, f"A{i}", n, bold=True)
    put(O, f"B{i}", f"={f}", USD, bold=True)
    put(O, f"C{i}", f"=B{i}*(1-{m})", USD)
    put(O, f"D{i}", f"=B{i}*(1+{m})", USD)
    put(O, f"E{i}", f"=B{b}", USD)
    put(O, f"F{i}", f"=B{i}/E{i}-1", SG)
put(O, "A35", "Low and high use the largest miss in the back-test. They are not a guarantee.", color="595959")
cm = R["core_monthly"].set_index("month").beam_core
head(O, 38, ["First check on new data", "Amount"])
for i, (n, v, f, c) in enumerate((("October and November 2025, core sales", float(cm["2025-10-01"] + cm["2025-11-01"]), USD, BLUE),
                                  ("What the method expected for October and November 2026", f"=B39*(1+C{oe})", USD, "000000"),
                                  ("What stores really bought", float(cm["2026-10-01"] + cm["2026-11-01"]), USD, BLUE),
                                  ("Actual against forecast", "=B41/B40-1", SG, "000000")), 39):
    put(O, f"A{i}", n)
    put(O, f"B{i}", v, f, color=c)
widths(O, 52, 15, 16, 17, 12, 17, 12, 15, 12)
O.freeze_panes = "B5"

# ---------- What-if
hyrow = 5 + list(c_.chain).index("Hy-Vee")
hc0, hc1 = hv.beam_core.iloc[-5], hv.beam_core.iloc[-1]
title(W, "What could be won back in one quarter?", "Change the yellow cells. The percentages are assumptions to discuss, not forecasts.")
head(W, 4, ["Assumption (edit these)", "Value", "Why this starting value"])
for i, (n, v, w) in enumerate((("Share of the Hy-Vee core loss won back", .5, "Placeholder: half. No history of a win-back plan is in the data."),
                               ("Share of lost listings outside Hy-Vee won back", .3, "Placeholder: about 1 in 3 store visits succeeds."),
                               ("Share of the missing limited sales repeated", 0, "Zero on purpose: supply is decided by the producer."),
                               ("Share of store price that reaches the supplier", 2 / 3, "The state adds about 50% to the supplier's price, so 1 / 1.5.")), 5):
    put(W, f"A{i}", n)
    put(W, f"B{i}", v, "0%", color=BLUE, fill="FFFF00")
    put(W, f"C{i}", w, color="595959")
dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", showErrorMessage=True, error="Enter 0% to 100%")
W.add_data_validation(dv)
dv.add("B5:B8")
head(W, 11, ["1. Hy-Vee core range", "Amount", "How"])
put(W, "A12", "Core Jim Beam sales at Hy-Vee, Q3 2025"); put(W, "B12", float(hc0), USD, color=BLUE)  # noqa: E702
put(W, "A13", "Core Jim Beam sales at Hy-Vee, Q3 2026"); put(W, "B13", float(hc1), USD, color=BLUE)  # noqa: E702
put(W, "A14", "Core share of Hy-Vee's buying, Q3 2025"); put(W, "B14", f"=B12/Customers!D{hyrow}", PCT2, color=GREEN)  # noqa: E702
put(W, "A15", "Sales this quarter if that share had held"); put(W, "B15", f"=B14*Customers!E{hyrow}", USD, color=GREEN)  # noqa: E702
put(W, "A16", "Core share loss at Hy-Vee", bold=True); put(W, "B16", "=B15-B13", USD, bold=True); put(W, "C16", "Row 15 minus row 13")  # noqa: E702
put(W, "A17", "Won back in this scenario"); put(W, "B17", "=B16*B5", USD)  # noqa: E702
li = R["listings"]
head(W, 20, ["2. Lost listings outside Hy-Vee", "Accounts Q3 2025", "Accounts Q3 2026", "Sales per account Q3 2026", "Accounts lost", "Worth per quarter"])
for i, r in enumerate(li.itertuples(index=False), 21):
    put(W, f"A{i}", f"{r.item.title()} {r.ml:,.0f} ml")
    put(W, f"B{i}", r.accounts_before, NUM, color=BLUE)
    put(W, f"C{i}", r.accounts_now, NUM, color=BLUE, align="right")
    put(W, f"D{i}", r.dollars_per_account, USD, color=BLUE)
    put(W, f"E{i}", f"=B{i}-C{i}", NUM)
    put(W, f"F{i}", f"=E{i}*D{i}", USD)
lt = 21 + len(li)
put(W, f"A{lt}", "Total", bold=True); put(W, f"E{lt}", f"=SUM(E21:E{lt - 1})", NUM, bold=True); put(W, f"F{lt}", f"=SUM(F21:F{lt - 1})", USD, bold=True)  # noqa: E702
g = lt + 3
head(W, g, ["Result", "Store dollars per quarter", "Supplier revenue per quarter"])
for i, (n, f) in enumerate((("Hy-Vee plan", "=B17"), ("Listings won back", f"=F{lt}*B6"), ("Limited releases repeated", "=-Bridge!D21*B7")), g + 1):
    put(W, f"A{i}", n)
    put(W, f"B{i}", f, USD, color=GREEN if "Bridge" in f else "000000")
    put(W, f"C{i}", f"=B{i}*$B$8", USD, align="right")
z = g + 4
put(W, f"A{z}", "Total", bold=True)
put(W, f"B{z}", f"=SUM(B{g + 1}:B{g + 3})", USD, bold=True)
put(W, f"C{z}", f"=SUM(C{g + 1}:C{g + 3})", USD, bold=True, align="right")
put(W, f"A{z + 1}", "Share of the total drop recovered")
put(W, f"B{z + 1}", f"=B{z}/-Bridge!B16", PCT, color=GREEN)
widths(W, 50, 18, 58, 18, 14, 16)

# ---------- Checks
import json  # noqa: E402
k = json.loads((HERE / "results" / "checks.json").read_text())
br = R["bridge"].iloc[0]
title(K, "Do the numbers agree?", "Each row compares two independent routes to the same number. The tolerance is $1.")
head(K, 4, ["Check", "Excel", "SQL or raw file", "Difference", "Result"])
rows = [("Q3 2025 sales: Products sheet vs raw invoices", "=Bridge!B8", k["beam_before"]), ("Q3 2026 sales: Products sheet vs raw invoices", "=Bridge!B14", k["beam_now"]),
        ("Volume: Excel formulas vs SQL", "=Bridge!B9", br.volume), ("Mix: Excel formulas vs SQL", "=Bridge!B10", br.mix), ("Price: Excel formulas vs SQL", "=Bridge!B13", br.price),
        ("Customers total Q3 2025 vs Products", f"=Customers!B{t_}", "=Bridge!B8"), ("Customers total Q3 2026 vs Products", f"=Customers!C{t_}", "=Bridge!B14"),
        ("Trend Q3 2026 vs Products", f"=Trend!B{te}", "=Bridge!B14"), ("Hy-Vee plus elsewhere vs total, Q3 2026", f"=Trend!G{te}+Trend!J{te}", f"=Trend!B{te}"),
        ("Core plus Limited vs total, Q3 2026", "=Bridge!C20+Bridge!C21", "=Bridge!B14"), ("Invoice lines before and after joining stores and products", k["joined_lines"], k["raw_lines"]),
        ("Rival bourbon at Hy-Vee: price groups vs product list", f"='Rival prices'!D{rt}", float(R["hyvee_bourbon"].query("not is_beam").dollars_now.sum())),
        ("Forecast of Q3 2026 made in Q2: Excel vs Python", f"=Forecast!D{oe}", float(R["backtest"].query("method == 'Growth of the last 2 quarters' and ahead == 1").forecast.iloc[-1]))]
for i, (n, a, b) in enumerate(rows, 5):
    put(K, f"A{i}", n)
    for c, v in (("B", a), ("C", b)):
        put(K, f"{c}{i}", v, NUM, color=GREEN if isinstance(v, str) else BLUE)
    put(K, f"D{i}", f"=B{i}-C{i}", '#,##0.00;(#,##0.00);"-"')
    put(K, f"E{i}", f'=IF(ABS(D{i})<1,"OK","CHECK")', bold=True)
ke = 4 + len(rows)
put(K, f"A{ke + 2}", "All checks", bold=True)
put(K, f"E{ke + 2}", f'=IF(COUNTIF(E5:E{ke},"OK")=ROWS(E5:E{ke}),"ALL OK","CHECK")', bold=True)
K.conditional_formatting.add(f"E5:E{ke + 2}", CellIsRule(operator="equal", formula=['"CHECK"'], fill=PatternFill("solid", bgColor="F4B6AE")))
widths(K, 58, 18, 18, 14, 12)

# ---------- Notes
title(N, "Method and sources", "Read this before using the numbers.")
notes = [("Source", "Iowa Liquor Sales, State of Iowa, CC BY 4.0. Yearly files downloaded 23 December 2026. https://catalog.data.gov/dataset/iowa-liquor-sales-2026"),
         ("What sales means", "What stores paid the state for bottles. It is not shopper sales, and the supplier receives roughly two thirds of it."),
         ("Quarters", "July to September 2026 against July to September 2025. The market traded on 76 and 77 days."),
         ("Store accounts", f"{k['linked_accounts']} old account numbers were linked to a new number at the same address, so a renumbered store is not counted as lost."),
         ("Limited", "The state's temporary and specialty packages, plus names containing Booker's, Little Book, Private Select, Single Barrel Select, Barrel Buy, or starting with HA."),
         ("Dropped out, came in", "Sold in only one of the two quarters. Some of these products exist in other quarters."),
         ("Miniatures", "The state counts a sleeve of 50 ml bottles as one 50 ml bottle. Counting ten per sleeve moves about $50,000 between volume and mix and changes no conclusion."),
         ("Colours", "Blue text = source data or assumption. Black = formula. Green = link to another sheet. Yellow = cell to edit."),
         ("Independence", "Practice project on public data. Not connected with Jim Beam, Suntory, Hy-Vee or the State of Iowa.")]
for i, (a, b) in enumerate(notes, 4):
    put(N, f"A{i}", a, bold=True, wrap=True)
    put(N, f"B{i}", b, wrap=True)
    N.row_dimensions[i].height = 30
widths(N, 24, 120)

# ---------- Summary
title(S, "Jim Beam Brands in Iowa: Q3 2026 business review", "July to September 2026 against the same months of 2025. Every number here is a formula.")
head(S, 4, ["Measure", "Q3 2025", "Q3 2026", "Change", "Change (%)"])
for i, (n, a, b) in enumerate((("Jim Beam sales", "=Bridge!B8", "=Bridge!B14"), ("Market sales, all suppliers", f"=Trend!C{te - 4}", f"=Trend!C{te}"),
                               ("Core range", "=Bridge!B20", "=Bridge!C20"), ("Limited releases", "=Bridge!B21", "=Bridge!C21"),
                               ("Jim Beam at Hy-Vee", f"=Customers!B{hyrow}", f"=Customers!C{hyrow}")), 5):
    put(S, f"A{i}", n, bold=i == 5)
    put(S, f"B{i}", a, USD, color=GREEN)
    put(S, f"C{i}", b, USD, color=GREEN)
    put(S, f"D{i}", f"=C{i}-B{i}", USD)
    put(S, f"E{i}", f"=D{i}/B{i}", PCT)
for i, (n, c) in enumerate((("Share of market", "D"), ("Share at Hy-Vee", "I"), ("Share elsewhere", "L")), 10):
    put(S, f"A{i}", n)
    put(S, f"B{i}", f"=Trend!{c}{te - 4}", PCT2, color=GREEN)
    put(S, f"C{i}", f"=Trend!{c}{te}", PCT2, color=GREEN)
    put(S, f"D{i}", f"=(C{i}-B{i})*100", '0.00" pts";-0.00" pts"')
put(S, "A14", "What the numbers say", bold=True, size=12, color=NAVY)
says = ['="Sales fell "&TEXT(ROUND((-D5)/1000,0),"$0")&",000"&" ("&TEXT(-E5,"0.0%")&") while the market fell "&TEXT(-E6,"0.0%")&"."',
        '="Price did not cause it: price added "&TEXT(ROUND((Bridge!B13)/1000,0),"$0")&",000"&". Volume and mix took away "&TEXT(ROUND((-Bridge!B9-Bridge!B10)/1000,0),"$0")&",000"&"."',
        '="Limited releases are "&TEXT(Bridge!F21,"0%")&" of the drop. They sold "&TEXT(ROUND((C8)/1000,0),"$0")&",000"&" against "&TEXT(ROUND((B8)/1000,0),"$0")&",000"&" a year earlier."',
        f'="Hy-Vee bought "&TEXT(Customers!H{hyrow},"0.0%")&" more in total but "&TEXT(-E9,"0.0%")&" less Jim Beam."',
        f'="It continued: in October and November, Jim Beam fell "&TEXT(-Trend!D{r1 + 1},"0.0%")&" at Hy-Vee and moved "&TEXT(Trend!D{r1 + 2},"+0.0%;-0.0%")&" elsewhere."',
        f'="Rivals did not get cheaper: on the same bourbons at Hy-Vee their price moved "&TEXT(\'Rival prices\'!E6,"+0.0%;-0.0%")&". Bottles new to Hy-Vee brought "&TEXT(ROUND(\'Rival prices\'!E15/1000,0),"$0")&",000."',
        '="If nothing changes, core sales in Q1 2027 would be about "&TEXT(-Forecast!F34,"0%")&" below last year."']
for i, f in enumerate(says, 15):
    put(S, f"A{i}", f)
put(S, "A23", f'="Checks: "&Checks!E{ke + 2}', bold=True)
B.add_chart(ch, "A25")
widths(S, 46, 16, 16, 16, 12)
for ws in wb:
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
for ws in (V, L, O):
    ws.page_setup.fitToHeight = 1
for chart in (ch, lc):
    chart.roundedCorners = False
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.title.overlay = False
    chart.y_axis.title.overlay = False
    chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill="E3DDD6")))
lc.legend.overlay = False
wb.save(HERE / "excel" / "jim-beam-q3-2026-model.xlsx")
