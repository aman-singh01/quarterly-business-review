"""Build the slides and the Word report from results/, so every number comes from the same tables."""
import io
import re
import zipfile
from pathlib import Path

import matplotlib
import pandas as pd

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from docx import Document  # noqa: E402
from docx.enum.table import WD_TABLE_ALIGNMENT  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Inches as DIn, Pt as DPt, RGBColor as DRGB  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.chart.data import CategoryChartData  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION  # noqa: E402
from pptx.enum.dml import MSO_THEME_COLOR as TC  # noqa: E402
from pptx.enum.shapes import MSO_SHAPE  # noqa: E402
from pptx.enum.text import MSO_ANCHOR  # noqa: E402
from pptx.oxml import parse_xml  # noqa: E402
from pptx.util import Inches, Pt  # noqa: E402

from luck_and_forecast import forecast  # noqa: E402

HERE = Path(__file__).parent
R = {f.stem: pd.read_csv(f, dtype={"item_no": str, "account": str}) for f in (HERE / "results").glob("*.csv")}

# ---------- facts
b = R["bridge"].iloc[0]
q, h, ch = R["quarterly"], R["hyvee_share"], R["by_chain"].set_index("chain")
rg, lim, aq = R["by_range"].set_index("range_type"), R["limited"].set_index("limited_group"), R["after_quarter"].set_index("is_hyvee")
hv, ot = h[h.is_hyvee].reset_index(drop=True), h[~h.is_hyvee].reset_index(drop=True)
hb = R["hyvee_bourbon"]
drop = b.now - b.before
hyd = ch.beam_now["Hy-Vee"] - ch.beam_before["Hy-Vee"]
core_hv = hv.beam_core.iloc[-1] - hv.beam_core.iloc[-5]
core = rg.dollars_now["Core"] - rg.dollars_before["Core"]
limd = rg.dollars_now["Limited"] - rg.dollars_before["Limited"]
hv_gap = hv.beam_core.iloc[-5] / hv.all_sales.iloc[-5] * hv.all_sales.iloc[-1] - hv.beam_core.iloc[-1]
li = R["listings"]
list_worth = ((li.accounts_before - li.accounts_now) * li.dollars_per_account).sum()
bourbon_hv = hb[hb.is_beam].dollars_now.sum() - hb[hb.is_beam].dollars_before.sum()
rivals_hv = hb[~hb.is_beam].dollars_now.sum() - hb[~hb.is_beam].dollars_before.sum()
K = lambda x: f"${abs(x) / 1000:,.0f},000"  # noqa: E731
M = lambda x: f"${x / 1e6:.2f}M"  # noqa: E731
pc = lambda x, d=1: f"{abs(x) * 100:.{d}f}%"  # noqa: E731
mkt = q.market.iloc[-1] / q.market.iloc[-5] - 1
sh0, sh1 = q.share.iloc[-5], q.share.iloc[-1]
hs0, hs1 = hv.beam.iloc[-5] / hv.all_sales.iloc[-5], hv.beam.iloc[-1] / hv.all_sales.iloc[-1]
os0, os1 = ot.beam.iloc[-5] / ot.all_sales.iloc[-5], ot.beam.iloc[-1] / ot.all_sales.iloc[-1]
hy_buy = ch.all_now["Hy-Vee"] / ch.all_before["Hy-Vee"] - 1
on_h, on_o = aq.beam_2026[True] / aq.beam_2025[True] - 1, aq.beam_2026[False] / aq.beam_2025[False] - 1
p = R["product"]
both = p[(p.liters_before > 0) & (p.liters_now > 0) & (p.range_type == "Core")]
pr = (both.dollars_now / both.liters_now) / (both.dollars_before / both.liters_before) - 1
flat = both.dollars_now[pr.abs() < .01].sum() / both.dollars_now.sum()
gain = lambda n, ml: (lambda r: r.dollars_now - r.dollars_before)(hb[(hb.item.str.contains(n)) & (hb.ml == ml)].iloc[0])  # noqa: E731
qn_ = [f"Q{pd.Timestamp(d).quarter} {str(pd.Timestamp(d).year)[2:]}" for d in q.qtr]
SRC = "Source: Iowa Liquor Sales, State of Iowa, CC BY 4.0. Sales are what stores paid. Independent practice project."

pi = R["price_index"].set_index(["is_hyvee", "is_beam"])
price = {k: pi.dollars_now[k] / pi.now_at_old_price[k] - 1 for k in pi.index}
same = R["same_price"].one_price[0] / R["same_price"].product_days[0]
rv = R["rival_gain"].assign(change=lambda d: d.dollars_now - d.dollars_before).set_index("price_group").change
grow = lambda d: (lambda z: (z / z.shift(4) - 1).iloc[4:].reset_index(drop=True))(d.beam_core / d.all_sales)  # noqa: E731
gap = grow(hv) - grow(ot)
assert (gap[-4:] < gap[:-4].min()).all()
lk = R["luck"].set_index(["period", "group"]) * [100, 100, 100, 1]
su = R["suppliers"].assign(change=lambda d: d.hyvee_share_now / d.hyvee_share_before - 1)
lost, rank = int((su.change < 0).sum()), int(su.supplier.str.startswith("JIM BEAM").to_numpy().argmax()) + 1
assert (len(su), lost, rank) == (11, 8, 5)
assert set(su[su.change > 0].supplier.str.split().str[0]) == {"DIAGEO", "SAZERAC", "BACARDI"}
core_q = q.beam_core.tolist()
f1, f2 = forecast(core_q, len(core_q) - 1, 1, 2), forecast(core_q, len(core_q) - 1, 2, 2)
bt = R["backtest"].assign(miss=lambda d: d.error.abs()).groupby(["method", "ahead"]).miss.agg(["mean", "max", "count"])
G2, SL = "Growth of the last 2 quarters", "Same as last year"
m1, m2 = bt["max"][G2, 1], bt["max"][G2, 2]
cm = R["core_monthly"].set_index("month").beam_core
on_a, on_f = cm["2026-10-01"] + cm["2026-11-01"], (cm["2025-10-01"] + cm["2025-11-01"]) * f1 / core_q[-4]
plan = hv_gap * .5 + list_worth * .3
assert plan < bt["mean"][G2, 2] * f2
pt = lambda x: f"{abs(x):.2f}"  # noqa: E731

def keep_fill(series):
    """PowerPoint paints negative bars white unless every coloured point says not to."""
    for d in series._element.findall(".//{*}dPt"):
        for old in d.findall("{*}invertIfNegative"):
            d.remove(old)
        d.find("{*}idx").addnext(parse_xml('<c:invertIfNegative xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="0"/>'))


r1792 = R["bourbon_prices"].query("is_hyvee and ml == 1750 and item.str.startswith('1792')", engine="python").iloc[0]

# ---------- slides
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
lay = prs.slide_layouts[5]
for ph in list(lay.placeholders):
    if ph.placeholder_format.type is not None and ph.placeholder_format.idx != 0:
        ph._element.getparent().remove(ph._element)
tp = lay.placeholders[0]
tp.left, tp.top, tp.width, tp.height = Inches(.6), Inches(.4), Inches(12.1), Inches(1.15)
lst = prs.slide_layouts._sldLayoutIdLst
for i in reversed(range(len(prs.slide_layouts))):
    if i != 5:
        prs.slide_layouts.remove(prs.slide_layouts[i])
prs.core_properties.title, prs.core_properties.author = "Jim Beam Brands in Iowa: Q3 2026 business review", "Aman Singh Rajpoot"


def text(s, x, y, w, ht, runs, size=16, color=TC.TEXT_1, bold=False, anchor=MSO_ANCHOR.TOP, gap=6):
    t = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(ht)).text_frame
    t.word_wrap, t.vertical_anchor = True, anchor
    t.margin_left = t.margin_right = t.margin_top = t.margin_bottom = 0
    for i, para in enumerate(runs if isinstance(runs, list) else [runs]):
        pp = t.paragraphs[0] if i == 0 else t.add_paragraph()
        pp.space_after = Pt(gap)
        for j, bit in enumerate(para.split("**")):
            if bit:
                r = pp.add_run()
                r.text, r.font.size, r.font.bold = bit, Pt(size), bold or j % 2 == 1
                r.font.color.theme_color = color


def slide(t, notes):
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = t
    tf = s.shapes.title.text_frame
    tf.vertical_anchor, tf.word_wrap, tf.margin_left = MSO_ANCHOR.TOP, True, 0
    from pptx.enum.text import PP_ALIGN
    tf.paragraphs[0].alignment = PP_ALIGN.LEFT
    f = tf.paragraphs[0].runs[0].font
    f.size, f.bold = Pt(30), True
    f.color.theme_color = TC.ACCENT_1
    text(s, .6, 7.02, 12.1, .3, SRC, 10, TC.ACCENT_4)
    s.notes_slide.notes_text_frame.text = notes
    return s


def card(s, x, y, w, ht, fill=TC.BACKGROUND_2):
    c = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(ht))
    c.fill.solid()
    c.fill.fore_color.theme_color = fill
    c.line.fill.background()
    c.shadow.inherit = False
    return c


def style(c, fmt, size=12, lo=None, hi=None, legend=False, grid=True, unit=None):
    c.font.size = Pt(size)
    c.font.color.theme_color = TC.ACCENT_4
    v = c.value_axis
    v.has_major_gridlines = grid
    if grid:
        v.major_gridlines.format.line.color.rgb = RGBColor(0xE3, 0xDD, 0xD6)
    v.format.line.fill.background()
    v.tick_labels.number_format, v.tick_labels.number_format_is_linked = fmt, False
    if lo is not None:
        v.minimum_scale = lo
    if hi is not None:
        v.maximum_scale = hi
    if unit:
        v.major_unit = unit
    c.category_axis.format.line.color.rgb = RGBColor(0xB9, 0xAE, 0xA4)
    c.has_legend = legend
    if legend:
        c.legend.position, c.legend.include_in_layout = XL_LEGEND_POSITION.TOP, False


s = slide(f"Jim Beam lost {K(drop)} in a flat market, and Hy-Vee is where to fix it",
          "Open with the answer. Sales fell 8.8% while the market fell under 1%, so this is lost share, not a weak market. Half the fall is limited releases. The part that continues is Hy-Vee.")
for i, (n, l, d) in enumerate(((pc(drop / b.before), "fall in Jim Beam sales", f"{M(b.before)} to {M(b.now)}. The whole market fell {pc(mkt)}."),
                               (pc(limd / drop, 0), "of the fall is limited releases", f"Booker's, barrel picks and gift packs sold {K(limd)} less."),
                               (pc(on_h), "fall at Hy-Vee since the quarter", f"October and November. Everywhere else was flat ({on_o * 100:+.1f}%)."))):
    x = .6 + i * 4.13
    card(s, x, 1.95, 3.83, 2.75)
    text(s, x + .25, 2.1, 3.4, .95, n, 54, TC.ACCENT_1, True)
    text(s, x + .25, 3.1, 3.4, .35, l, 16, bold=True)
    text(s, x + .25, 3.55, 3.35, 1, d, 14)
text(s, .6, 5.1, 12.1, 1.7, ["**What to do:** agree a win-back plan with Hy-Vee, plan limited releases as their own line, and win back lost listings elsewhere.",
                             "**What not to do first:** cut prices. Neither Jim Beam's prices nor rivals' prices moved enough to explain the fall.", "July to September 2026 against the same months of 2025."], 16)

s = slide("Fewer litres and a cheaper mix caused the fall, not price",
          "Volume is litres lost at last year's average price. Mix means the litres lost were dearer than average, mostly Booker's and barrel picks. The parts add exactly to the total. The axis starts at 5.5 million.")
st = [("Q3 2025", b.before), ("Volume", b.volume), ("Mix", b.mix), ("Dropped out", b.dropped_out), ("Came in", b.came_in), ("Price", b.price), ("Q3 2026", b.now)]
base, tot, dn, up, run_ = [], [], [], [], 0
for i, (n, v) in enumerate(st):
    if i in (0, 6):
        base.append(0); tot.append(v); dn.append(0); up.append(0); run_ = v  # noqa: E702
    else:
        base.append(min(run_, run_ + v)); tot.append(0); dn.append(max(-v, 0)); up.append(max(v, 0)); run_ += v  # noqa: E702
cd = CategoryChartData(number_format='$0.00,,"M"')
cd.categories = [n for n, _ in st]
for n, v in (("base", base), ("Total", tot), ("Down", dn), ("Up", up)):
    cd.add_series(n, [float(x) for x in v])
c = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(.6), Inches(1.75), Inches(8.6), Inches(5.05), cd).chart
style(c, '$0.0,,"M"', lo=5.5e6, hi=7.1e6, unit=5e5)
c.plots[0].gap_width, c.plots[0].overlap = 45, 100
for sr, col in zip(c.plots[0].series, (None, TC.ACCENT_1, TC.ACCENT_3, TC.ACCENT_5)):
    if col is None:
        sr.format.fill.background()
    else:
        sr.format.fill.solid()
        sr.format.fill.fore_color.theme_color = col
for i, (n, v) in enumerate(st):
    k = 1 if i in (0, 6) else (2 if v < 0 else 3)
    d = c.plots[0].series[k].points[i].data_label
    r = d.text_frame.paragraphs[0].add_run()
    r.text = M(v) if k == 1 else f"{'-' if v < 0 else '+'}${abs(v) / 1000:.0f}K"
    r.font.size, r.font.bold = Pt(12), True
    if n == "Price":
        r.font.color.theme_color = TC.TEXT_1
        d.position = XL_LABEL_POSITION.INSIDE_BASE
    else:
        r.font.color.theme_color = TC.BACKGROUND_1
        d.position = XL_LABEL_POSITION.CENTER
text(s, 9.6, 2.0, 3.1, 4.6, [f"**{pc(flat, 0)} of core sales were at last year's price**, within 1%.",
                             "**Volume:** fewer litres of the same products.", "**Mix:** the litres lost were the dearer ones.",
                             "**Dropped out, came in:** products sold in only one of the two quarters.", "The axis starts at $5.5M."], 15, gap=12)

s = slide(f"Half of the fall is limited releases, which sold {K(limd)} less than last year",
          "Limited releases depend on what the producer ships. The data shows they sold less, not whether fewer were offered. Judge them against their own plan, not against the core range.")
cd = CategoryChartData(number_format='$0,"K"')
names = ["Booker's", "Barrel picks", "Gift packs and other releases"]
cd.categories = names
cd.add_series("Q3 2025", [float(lim.dollars_before[n]) for n in names])
cd.add_series("Q3 2026", [float(lim.dollars_now[n]) for n in names])
c = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(.6), Inches(1.75), Inches(7.4), Inches(5.05), cd).chart
style(c, '$0,"K"', legend=True, lo=0, grid=False)
c.value_axis.visible = False
c.plots[0].gap_width, c.plots[0].overlap, c.plots[0].has_data_labels = 60, -5, True
c.plots[0].data_labels.font.size, c.plots[0].data_labels.font.bold = Pt(13), True
c.plots[0].data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
for sr, col in zip(c.plots[0].series, (TC.ACCENT_6, TC.ACCENT_1)):
    sr.format.fill.solid()
    sr.format.fill.fore_color.theme_color = col
for i, (n, a, z) in enumerate((("Limited releases", rg.dollars_before["Limited"], rg.dollars_now["Limited"]), ("Core range", rg.dollars_before["Core"], rg.dollars_now["Core"]))):
    y = 1.95 + i * 1.75
    card(s, 8.4, y, 4.3, 1.5)
    text(s, 8.65, y + .15, 3.9, .7, f"-{pc(z / a - 1)}", 36, TC.ACCENT_1, True)
    text(s, 8.65, y + .9, 3.9, .5, f"**{n}:** {K(a) if a < 1e6 else M(a)} to {K(z) if z < 1e6 else M(z)}", 14)
text(s, 8.4, 5.6, 4.3, 1.2, ["These bottles arrive in bursts, so one quarter can mislead. **The core range is the number to manage.**"], 15)

s = slide(f"Hy-Vee bought {pc(hy_buy)} more overall but {pc(hyd / ch.beam_before['Hy-Vee'])} less Jim Beam",
          "This is the actionable part. Hy-Vee is 41 percent of the total fall and 55 percent of the core fall. October and November came after the quarter, so they are a fair test of whether the problem continued. The rival bottles are leads for a conversation, not proof that shoppers switched.")
cd = CategoryChartData(number_format="0.0%")
cd.categories = qn_[-9:]
cd.add_series("Hy-Vee", [float(x) for x in (hv.beam / hv.all_sales)[-9:]])
cd.add_series("Everyone else", [float(x) for x in (ot.beam / ot.all_sales)[-9:]])
c = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(.6), Inches(1.75), Inches(7.4), Inches(5.05), cd).chart
style(c, "0%", lo=.05, hi=.09, unit=.01, legend=True)
for sr, col, ser in zip(c.plots[0].series, (TC.ACCENT_1, TC.ACCENT_4), (hv, ot)):
    sr.smooth, sr.format.line.width = False, Pt(2.5)
    sr.format.line.color.theme_color = col
    sr.marker.size = 7
    sr.marker.format.fill.solid()
    sr.marker.format.fill.fore_color.theme_color = col
    sr.marker.format.line.color.theme_color = col
    z = (ser.beam / ser.all_sales).tolist()[-9:]
    for i in (4, 8):
        d = sr.points[i].data_label
        d.position = XL_LABEL_POSITION.ABOVE
        r = d.text_frame.paragraphs[0].add_run()
        r.text, r.font.size, r.font.bold = f"{z[i] * 100:.1f}%", Pt(13), True
text(s, 8.4, 1.95, 4.3, .4, "Jim Beam's share of what each group buys. The axis starts at 5%.", 12, TC.ACCENT_4)
text(s, 8.4, 2.6, 4.3, 4.3, [f"**{pc(core_hv / core, 0)} of the core range's fall is at Hy-Vee.**",
                             f"**It has continued.** In October and November, Jim Beam fell {pc(on_h)} at Hy-Vee and was flat elsewhere.",
                             f"**Bourbon is the gap.** Hy-Vee bought {K(bourbon_hv)} less Jim Beam bourbon and {K(rivals_hv)} more from rivals.",
                             f"**Bottles that grew most there:** 1792 Small Batch 1.75 L (+{K(gain('1792 SMALL', 1750))}), 1847 Bourbon (+{K(gain('1847', 750))}) and Buffalo Trace (+{K(gain('BUFFALO TRACE', 750))})."], 15, gap=11)

s = slide(f"Rivals did not win at Hy-Vee on price: cheaper bottles added only {K(rv['Price went down'])}",
          "The state sells each product to every store at one price. So no supplier can give Hy-Vee alone a cheaper invoice in this data. New at Hy-Vee means no sales there in Q3 2025. Shelf prices and promotions are not in the data.")
cd = CategoryChartData(number_format='$0,"K";-$0,"K"')
order = ["New at Hy-Vee", "Same price", "Price went up", "Price went down", "No longer bought"]
assert set(order) == set(rv.index)
cd.categories = order
cd.add_series("Change in rivals' bourbon sales", [float(rv[n]) for n in order])
c = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(.6), Inches(1.75), Inches(7.4), Inches(5.05), cd).chart
style(c, '$0,"K"', grid=False)
c.has_title, c.value_axis.visible = False, False
from pptx.enum.chart import XL_TICK_LABEL_POSITION  # noqa: E402
c.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
c.plots[0].gap_width, c.plots[0].has_data_labels = 55, True
c.plots[0].data_labels.font.size, c.plots[0].data_labels.font.bold = Pt(13), True
c.plots[0].data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
sr = c.plots[0].series[0]
sr.invert_if_negative = False
for i, n in enumerate(order):
    fl = sr.points[i].format.fill
    fl.solid()
    fl.fore_color.theme_color = TC.ACCENT_1 if n == "Price went down" else TC.ACCENT_6
keep_fill(sr)
text(s, 8.4, 1.95, 4.3, .5, "Change in rivals' straight bourbon sales at Hy-Vee, Q3 2025 to Q3 2026", 12, TC.ACCENT_4)
text(s, 8.4, 2.7, 4.3, 4.2, [f"**Prices hardly moved.** On the same bottles at Hy-Vee, rivals' prices fell {pc(price[True, False])} and Jim Beam's did not change.",
                             "**Every store pays the same price** for a product on the same day. So a cheaper invoice cannot be why Hy-Vee differs from other customers.",
                             f"**The range changed.** 1847 Bourbon is new and sold {K(gain('1847', 750))}. 1792 Small Batch 1.75 L went from {r1792.bottles_before:,.0f} bottles to {r1792.bottles_now:,.0f} at the same price.",
                             "Shelf prices to shoppers are not in the data."], 15, gap=11)

s = slide("The Hy-Vee drop is more than luck: four quarters outside the normal range",
          "Each bar compares Jim Beam's core share at Hy-Vee with its share everywhere else, both against a year earlier. Redrawing the stores 10,000 times shows whether a few stores could explain the drop. On this quarter alone the gap with other customers is a close call. Over twelve months it is clear.")
cd = CategoryChartData(number_format='0%')
cd.categories = qn_[4:]
cd.add_series("Gap", [float(x) for x in gap])
c = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(.6), Inches(1.75), Inches(7.4), Inches(5.05), cd).chart
style(c, '0%', lo=-.12, hi=.12, unit=.04)
c.has_title = False
c.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW
c.category_axis._element.find(".//{*}noMultiLvlLbl").addprevious(parse_xml('<c:tickLblSkip xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" val="2"/>'))
c.plots[0].gap_width = 45
sr = c.plots[0].series[0]
sr.invert_if_negative = False
for i in range(len(gap)):
    fl = sr.points[i].format.fill
    fl.solid()
    fl.fore_color.theme_color = TC.ACCENT_3 if i >= len(gap) - 4 else TC.ACCENT_6
keep_fill(sr)
text(s, 8.4, 1.95, 4.3, .7, "Growth of Jim Beam's core share at Hy-Vee minus its growth everywhere else, against a year earlier", 12, TC.ACCENT_4)
yr = lk.loc[("Last 12 months", "Difference")]
text(s, 8.4, 2.8, 4.3, 4.1, [f"**Outside the normal range.** Before this, the worst gap was {pc(gap[:-4].min())}. The last four are {pc(gap[-4:].max())} to {pc(gap[-4:].min())}.",
                             f"**Not a few unlucky stores.** Over 12 months, Hy-Vee's share fell {pt(yr.change)} points more than elsewhere. The 95% range is {pt(yr.high)} to {pt(yr.low)}.",
                             f"**Not only Jim Beam.** {lost} of Hy-Vee's {len(su)} largest suppliers lost share. Diageo, Sazerac and Bacardi gained."], 15, gap=11)

s = slide(f"If nothing changes, core sales would be about {pc(f2 / core_q[-3] - 1, 0)} lower in early 2027",
          "The forecast takes the same quarter last year and applies the yearly growth of the last two quarters. The range uses the largest miss in the back-test. October and November were not used to make it, so they are a fair first check.")
cd = CategoryChartData(number_format='$0.0,,"M"')
k0 = 10
cd.categories = qn_[k0:] + ["Q4 26", "Q1 27"]
n_ = len(core_q) - k0
cd.add_series("Core sales", [float(v) for v in core_q[k0:]] + [None, None])
cd.add_series("Forecast", [None] * (n_ - 1) + [core_q[-1], f1, f2])
cd.add_series("Low", [None] * (n_ - 1) + [core_q[-1], f1 * (1 - m1), f2 * (1 - m2)])
cd.add_series("High", [None] * (n_ - 1) + [core_q[-1], f1 * (1 + m1), f2 * (1 + m2)])
c = s.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(.6), Inches(1.75), Inches(7.4), Inches(5.05), cd).chart
style(c, '$0,,"M"', lo=4e6, hi=9e6, unit=1e6, legend=True)
from pptx.enum.chart import XL_MARKER_STYLE  # noqa: E402
from pptx.enum.dml import MSO_LINE  # noqa: E402
for sr, col, dash in zip(c.plots[0].series, (TC.ACCENT_1, TC.ACCENT_3, TC.ACCENT_4, TC.ACCENT_4), (None, MSO_LINE.DASH, MSO_LINE.ROUND_DOT, MSO_LINE.ROUND_DOT)):
    sr.smooth, sr.format.line.width = False, Pt(1.5 if col == TC.ACCENT_4 else 2.5)
    sr.format.line.color.theme_color = col
    if dash:
        sr.format.line.dash_style = dash
    if col == TC.ACCENT_4:
        sr.marker.style = XL_MARKER_STYLE.NONE
    else:
        sr.marker.size = 7
        sr.marker.format.fill.solid()
        sr.marker.format.fill.fore_color.theme_color = col
        sr.marker.format.line.color.theme_color = col
text(s, 8.4, 1.95, 4.3, .4, "Core range, sales per quarter. The axis starts at $4M.", 12, TC.ACCENT_4)
text(s, 8.4, 2.5, 4.3, 4.4, [f"**Expected:** {M(f1)} in Q4 2026 and {M(f2)} in Q1 2027.",
                             f"**Tested on the past.** Two quarters ahead, it missed by {pc(bt['mean'][G2, 2])} on average. Assuming no change missed by {pc(bt['mean'][SL, 2])}.",
                             f"**First check:** October and November came in {pc(on_a / on_f - 1)} above the forecast, inside the range.",
                             f"**Judge the plan on share, not total sales.** The what-if plan adds about {K(plan)} a quarter. That is less than the usual forecast miss."], 15, gap=11)

s = slide("Three actions, in this order",
          "The two dollar figures are what the lost business is worth, not a forecast. The Excel what-if sheet lets you choose how much comes back. Supplier revenue is about two thirds of these store dollars.")
for i, (t, v, d, m) in enumerate((
        ("Agree a win-back plan with Hy-Vee", f"{K(hv_gap)} a quarter", "Offer a trial in half of its stores: shelf space, feature dates and one new bottle. Start with Maker's Mark and Jim Beam 750 ml, which fewer Hy-Vee stores now stock.", "Core share in trial stores against the other half"),
        ("Plan limited releases on their own", f"{K(limd)} swing", "Set a yearly plan for Booker's, barrel picks and gift packs. Report them apart, so they neither hide nor exaggerate the core trend.", "Core and limited sales, shown on separate lines"),
        ("Win back lost listings elsewhere", f"{K(list_worth)} a quarter", "Ten core products are in fewer stores outside Hy-Vee. Basil Hayden, Jim Beam 750 ml and Maker's 46 matter most.", "Number of accounts stocking each of the ten"))):
    y = 1.6 + i * 1.77
    card(s, .6, y, 12.1, 1.6)
    text(s, .85, y, .7, 1.6, str(i + 1), 40, TC.ACCENT_2, True, MSO_ANCHOR.MIDDLE)
    text(s, 1.6, y + .15, 7.4, 1.4, [f"**{t}**", d], 15, gap=4)
    text(s, 9.4, y + .15, 3.1, 1.4, [f"**{v}**", f"Measure: {m}"], 14, gap=4)

buf = io.BytesIO()
prs.save(buf)
colors = {"dk1": "2B1A10", "lt1": "FFFFFF", "dk2": "4A2A14", "lt2": "F4EFEA", "accent1": "7A3E12", "accent2": "A85F12", "accent3": "B5392B",
          "accent4": "6B625B", "accent5": "2E7D5B", "accent6": "D9B48A", "hlink": "7A3E12", "folHlink": "6B625B"}
out = HERE / "deck" / "jim-beam-q3-2026-review.pptx"
with zipfile.ZipFile(buf) as zi, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zo:
    for n in zi.namelist():
        data = zi.read(n)
        if re.match(r"ppt/theme/theme\d+\.xml", n):
            x = data.decode("utf-8")
            for k, v in colors.items():
                x = re.sub(rf"<a:{k}>.*?</a:{k}>", f'<a:{k}><a:srgbClr val="{v}"/></a:{k}>', x, flags=re.S)
            x = re.sub(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*', r"\1Cambria", x)
            x = re.sub(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*', r"\1Calibri", x)
            data = x.encode("utf-8")
        zo.writestr(n, data)

# ---------- Word report
BR, GR = "#7A3E12", "#6B625B"
plt.rcParams.update({"font.family": "Calibri", "font.size": 11, "axes.spines.top": False, "axes.spines.right": False})
fig, ax = plt.subplots(figsize=(6.5, 2.9))
run_ = 0
for i, (n, v) in enumerate(st):
    if i in (0, 6):
        ax.bar(i, v, color=BR, width=.7); y, run_ = v, v  # noqa: E702
    else:
        ax.bar(i, abs(v), bottom=min(run_, run_ + v), color="#B5392B" if v < 0 else "#2E7D5B", width=.7)
        y = max(run_, run_ + v); run_ += v  # noqa: E702
    ax.text(i, y + 15000, M(v) if i in (0, 6) else f"{'-' if v < 0 else '+'}${abs(v) / 1000:.0f}K", ha="center", va="bottom", fontweight="bold", fontsize=10)
ax.set_xticks(range(7), [n for n, _ in st])
ax.set_ylim(5.5e6, 7.1e6)
ax.set_yticks([5.5e6, 6e6, 6.5e6, 7e6], ["$5.5M", "$6.0M", "$6.5M", "$7.0M"])
fig.tight_layout()
w1 = io.BytesIO(); fig.savefig(w1, dpi=200); plt.close(fig)  # noqa: E702
fig, ax = plt.subplots(figsize=(6.5, 2.6))
for d, col, lab in ((hv, BR, "Hy-Vee"), (ot, GR, "Everyone else")):
    z = d.beam / d.all_sales * 100
    ax.plot(range(len(z)), z, color=col, lw=2)
    ax.text(len(z) - .8, z.iloc[-1], f"{lab} {z.iloc[-1]:.1f}%", color=col, va="center", fontweight="bold")
ax.set_xticks(range(0, len(qn_), 3), qn_[::3])
ax.set_xlim(-.5, len(qn_) + 3.6)
ax.set_ylim(5, 9)
ax.set_yticks(range(5, 10), [f"{i}%" for i in range(5, 10)])
fig.tight_layout()
w2 = io.BytesIO(); fig.savefig(w2, dpi=200); plt.close(fig)  # noqa: E702

D = Document()
sec = D.sections[0]
sec.page_width, sec.page_height = DIn(8.27), DIn(11.69)
sec.left_margin = sec.right_margin = DIn(.88)
sec.top_margin = sec.bottom_margin = DIn(.85)
D.core_properties.title, D.core_properties.author = "Jim Beam Brands in Iowa: Q3 2026 business review", "Aman Singh Rajpoot"
for name, size, before, after in (("Normal", 11, 0, 7), ("Title", 20, 0, 2), ("Heading 1", 15, 14, 5), ("Caption", 9.5, 2, 10), ("List Number", 11, 0, 5), ("List Bullet", 11, 0, 4)):
    sty = D.styles[name]
    sty.font.name, sty.font.size = "Cambria" if name in ("Title", "Heading 1") else "Calibri", DPt(size)
    rf = sty.element.get_or_add_rPr().get_or_add_rFonts()
    for a in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"):
        rf.attrib.pop(qn(f"w:{a}"), None)
    rf.set(qn("w:ascii"), sty.font.name); rf.set(qn("w:hAnsi"), sty.font.name)  # noqa: E702
    sty.paragraph_format.space_before, sty.paragraph_format.space_after = DPt(before), DPt(after)
    if name in ("Title", "Heading 1"):
        sty.font.color.rgb, sty.font.bold = DRGB(0x7A, 0x3E, 0x12), True
        sty.paragraph_format.keep_with_next = True
    if name == "Caption":
        sty.font.color.rgb, sty.font.bold = DRGB(0x6B, 0x62, 0x5B), False
for sp in D.styles["Title"].element.rPr.findall(qn("w:spacing")):
    D.styles["Title"].element.rPr.remove(sp)
bd = D.styles["Title"].element.pPr.find(qn("w:pBdr"))
if bd is not None:
    D.styles["Title"].element.pPr.remove(bd)


def para(t, style="Normal"):
    pp = D.add_paragraph(style=style)
    for j, bit in enumerate(t.split("**")):
        if bit:
            pp.add_run(bit).bold = j % 2 == 1
    return pp


def table(rows, w, right=()):
    t = D.add_table(rows=len(rows), cols=len(rows[0]))
    t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    for i, r in enumerate(rows):
        trp = t.rows[i]._tr.get_or_add_trPr()
        trp.append(OxmlElement("w:cantSplit"))
        if i == 0:
            trp.append(OxmlElement("w:tblHeader"))
        for j, v in enumerate(r):
            ce = t.cell(i, j)
            ce.width = DIn(w[j])
            pp = ce.paragraphs[0]
            pp.paragraph_format.space_after = DPt(2); pp.paragraph_format.space_before = DPt(2)  # noqa: E702
            pp.paragraph_format.keep_with_next = i < len(rows) - 1
            if j in right:
                pp.alignment = 2
            rr = pp.add_run(v)
            rr.font.size = DPt(10)
            if i == 0:
                rr.bold, rr.font.color.rgb = True, DRGB(255, 255, 255)
                sh = OxmlElement("w:shd")
                sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), "7A3E12")  # noqa: E702
                ce._tc.get_or_add_tcPr().append(sh)
    D.add_paragraph().paragraph_format.space_after = DPt(2)


def picture(buf_, alt, cap):
    pp = D.add_paragraph()
    pp.paragraph_format.keep_with_next, pp.paragraph_format.space_after = True, DPt(0)
    buf_.seek(0)
    pic = pp.add_run().add_picture(buf_, width=DIn(6.4))
    pic._inline.docPr.set("descr", alt)
    para(cap, "Caption")


sg = lambda x: ("-" if x < 0 else "+") + f"${abs(x):,.0f}"  # noqa: E731
para("Jim Beam Brands in Iowa: Q3 2026 business review", "Title")
para("Aman Singh Rajpoot, December 2026. July to September 2026 against the same months of 2025.", "Caption")
D.add_heading("Summary", 1)
para(f"Stores in Iowa bought **{M(b.now)}** of Jim Beam Brands products in the quarter, **{K(drop)} ({pc(drop / b.before)}) less** than a year earlier. The whole market fell {pc(mkt)}, so Jim Beam lost share: {sh0 * 100:.2f}% to {sh1 * 100:.2f}%.")
para(f"**Price did not cause it.** {pc(flat, 0)} of core sales were at last year's price, within 1%. Rivals' bourbon prices hardly moved either.", "List Bullet")
para(f"**{pc(limd / drop, 0)} of the fall is limited releases**: Booker's, barrel picks and gift packs. They come in bursts, so they say little about the trend.", "List Bullet")
para(f"**The lasting problem is Hy-Vee.** It bought {pc(hy_buy)} more overall but {pc(hyd / ch.beam_before['Hy-Vee'])} less Jim Beam. In October and November the fall there was {pc(on_h)}, while sales everywhere else were flat. Tests show it is more than luck.", "List Bullet")
para(f"**If nothing changes,** core sales in Q1 2027 would be about {M(f2)}, {pc(f2 / core_q[-3] - 1, 0)} below last year.", "List Bullet")
para("I recommend a win-back plan with Hy-Vee first, a separate plan for limited releases, and a push to regain lost listings elsewhere. I would not start with price cuts.")
D.add_heading("Why sales changed", 1)
para("I split the change into parts that add up exactly. The calculation runs on each product and is done twice, in SQL and in Excel. The two agree to the cent.")
picture(w1, "Waterfall chart from Q3 2025 sales to Q3 2026 sales", "Figure 1. From Q3 2025 to Q3 2026 sales. The axis starts at $5.5M.")
table([["Part", "Amount", "Meaning"],
       ["Volume", sg(b.volume), "Fewer litres of products sold in both quarters, at last year's average price"],
       ["Mix", sg(b.mix), "The litres lost were dearer than average, mostly Booker's and barrel picks"],
       ["Dropped out", sg(b.dropped_out), "Products sold last year but not this year"],
       ["Came in", sg(b.came_in), "Products sold this year but not last year"],
       ["Price", sg(b.price), "Change in price per litre, on the litres sold this year"],
       ["Total", sg(drop), ""]], (1.2, 1.1, 4.2), (1,))
para(f"Seen another way, limited releases fell {K(limd)} ({pc(limd / rg.dollars_before['Limited'], 0)}) and the core range fell {K(core)} ({pc(core / rg.dollars_before['Core'])}). The core range is the number to manage.")
D.add_heading("Where it happened", 1)
picture(w2, "Line chart of Jim Beam's share at Hy-Vee and at everyone else since 2022", "Figure 2. Jim Beam's share of what each group buys, by quarter. The axis starts at 5%.")
para(f"Hy-Vee makes up {pc(hyd / drop, 0)} of the total fall and {pc(core_hv / core, 0)} of the core range's fall. Jim Beam's share there went from {hs0 * 100:.2f}% to {hs1 * 100:.2f}%. Elsewhere it went from {os0 * 100:.2f}% to {os1 * 100:.2f}%.")
para(f"The gap is bourbon. Hy-Vee bought {K(bourbon_hv)} less Jim Beam straight bourbon and {K(rivals_hv)} more from other suppliers. The bottles that grew most were 1792 Small Batch 1.75 L (+{K(gain('1792 SMALL', 1750))}), 1847 Bourbon (+{K(gain('1847', 750))}) and Buffalo Trace (+{K(gain('BUFFALO TRACE', 750))}). These are leads for a conversation, not proof that shoppers switched.")
D.add_heading("Did rivals get cheaper?", 1)
para(f"No. On the same straight bourbons at Hy-Vee, rivals' prices fell {pc(price[True, False])} and Jim Beam's did not change. The state also charges every store the same: I checked every product bought by two or more stores on one day, and {same * 100:.2f}% of the {R['same_price'].product_days[0]:,} checks showed a single price. A cheaper invoice cannot be why Hy-Vee differs from other customers.")
para(f"Rivals sold {K(rivals_hv)} more bourbon at Hy-Vee. Bottles with no Hy-Vee sales in Q3 2025 brought {K(rv['New at Hy-Vee'])}, while bottles Hy-Vee stopped buying took away {K(rv['No longer bought'])}. Bottles whose price fell brought only {K(rv['Price went down'])}. The rest came mostly from bottles at the same price, such as 1792 Small Batch 1.75 L, which went from {r1792.bottles_before:,.0f} bottles to {r1792.bottles_now:,.0f}. A changed range explains the gain, not discounts.")
D.add_heading("Is the Hy-Vee drop just luck?", 1)
para("I compared the growth of Jim Beam's core share at Hy-Vee with its growth everywhere else, and looked at it in three ways.")
qd, yd = lk.loc[("Quarter", "Difference")], lk.loc[("Last 12 months", "Difference")]
para(f"**Against its own past.** From Q1 2023 to Q3 2025 the worst gap was {pc(gap[:-4].min())}. The last four quarters are all worse, from {pc(gap[-4:].max())} to {pc(gap[-4:].min())}.", "List Bullet")
para(f"**Against chance in the stores.** I redrew the stores 10,000 times. Over 12 months, share at Hy-Vee fell {pt(yd.change)} points more than elsewhere, with a 95% range of {pt(yd.high)} to {pt(yd.low)}. For this quarter alone the gap is {pt(qd.change)} points, with a range of {pt(qd.high)} to {pt(qd.low)}. That is a close call, so the 12 months are the stronger evidence.", "List Bullet")
para(f"**Against other suppliers.** Jim Beam is not alone. {lost} of Hy-Vee's {len(su)} largest suppliers lost share, and Jim Beam had the fifth largest drop. Diageo, Sazerac and Bacardi gained. Hy-Vee seems to be changing what it buys, so the first step is to ask its buyers why.", "List Bullet")
D.add_heading("What comes next", 1)
para("The forecast takes the same quarter of last year and applies the yearly growth of the last two quarters. It covers the core range only and uses data up to September 2026.")
table([["Quarter", "Expected", "Range", "Against last year"],
       ["Q4 2026", M(f1), f"{M(f1 * (1 - m1))} to {M(f1 * (1 + m1))}", f"{(f1 / core_q[-4] - 1) * 100:.1f}%"],
       ["Q1 2027", M(f2), f"{M(f2 * (1 - m2))} to {M(f2 * (1 + m2))}", f"{(f2 / core_q[-3] - 1) * 100:.1f}%"]], (1.3, 1.3, 2.4, 1.5), (1, 2, 3))
para(f"I tested four simple methods on past quarters, using only what was known at the time. This one missed by {pc(bt['mean'][G2, 1])} on average one quarter ahead ({bt['count'][G2, 1]} tests) and {pc(bt['mean'][G2, 2])} two quarters ahead ({bt['count'][G2, 2]} tests). Assuming no change missed by {pc(bt['mean'][SL, 1])} and {pc(bt['mean'][SL, 2])}. The range uses the largest miss.")
para(f"October and November give a first check on new data. Core sales were {M(on_a)}, {pc(on_a / on_f - 1)} above what the method expected. That is inside the range, but on the high side.")
para(f"The what-if plan would add about {K(plan)} a quarter, less than the usual forecast miss. Total sales cannot show whether the plan worked. A trial in half of the Hy-Vee stores can, by comparing core share with the other half.")
D.add_heading("What to do", 1)
para(f"**Agree a win-back plan with Hy-Vee.** If the core range had kept its share there, Hy-Vee would have bought {K(hv_gap)} more this quarter. Start with Maker's Mark and Jim Beam 750 ml, which fewer Hy-Vee stores now stock, and offer one new bottle. Run it in half of the stores first and compare core share with the other half.", "List Number")
para("**Plan limited releases on their own.** Set a yearly plan and report them apart from the core range.", "List Number")
para(f"**Win back lost listings elsewhere.** Ten core products are in fewer stores outside Hy-Vee. At current sales per store, those listings are worth about {K(list_worth)} a quarter.", "List Number")
para("These figures show the size of the lost business, not a forecast. The What-if sheet in the Excel model turns them into a scenario. Its win-back percentages are my placeholders and should be agreed with the sales team.")
D.add_heading("Definitions", 1)
table([["Term", "Definition"],
       ["Sales", "What stores paid the state for bottles. Not shopper sales. The supplier receives roughly two thirds."],
       ["Share", "Jim Beam Brands sales divided by all suppliers' sales, for the same stores and dates"],
       ["Share loss", "Last year's share times what the customer bought this year, minus what it bought from Jim Beam"],
       ["Limited", "The state's temporary and specialty packages, plus allocated and barrel-pick releases found by name"],
       ["Core", "Every other Jim Beam Brands product"]], (1.2, 5.3))
D.add_heading("Problems found in the data", 1)
import json  # noqa: E402
ck = json.loads((HERE / "results" / "checks.json").read_text())
para(f"**Stores that change account number look like lost customers.** The biggest apparent loss, a $126,000 store in West Des Moines, looked gone. It had moved to a new number and still bought $86,000, so the real loss was $40,000. The state had also written its address two ways, so a simple match missed it. I linked {ck['linked_accounts']} old numbers to new ones.", "List Bullet")
para("**Brands change supplier.** Four Roses moved between suppliers in July 2026. Compared by supplier, it looks like $283,000 of new bourbon sales. I compared bottles, not suppliers.", "List Bullet")
para("**Miniatures are undercounted.** A sleeve of 50 ml bottles is recorded as one bottle. Counting ten per sleeve moves about $50,000 between volume and mix and changes no conclusion.", "List Bullet")
D.add_heading("Limits", 1)
para("The data shows what stores bought, not why. It does not include promotions, shelf space, stock levels or shopper sales.", "List Bullet")
para("Limited releases sold less, but I cannot tell whether fewer were offered or stores ordered fewer.", "List Bullet")
para("Prices here are what stores paid. A discount on the shelf, paid for by a rival or by Hy-Vee, would not show here.", "List Bullet")
para("Stores of one chain can move together, so the 95% ranges may be a little too narrow.", "List Bullet")
para("The forecast assumes the recent trend goes on. It rests on 19 quarters, and I chose the method after seeing how all four did.", "List Bullet")
para("Source: Iowa Liquor Sales, State of Iowa, CC BY 4.0, files of 23 December 2026. Independent practice project, not connected with Jim Beam, Suntory, Hy-Vee or the State of Iowa.", "Caption")
D.save(HERE / "report" / "jim-beam-q3-2026-report.docx")
