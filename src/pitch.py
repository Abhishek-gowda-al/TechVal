"""Create a 15-page analyst presentation with editable text and tables."""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from exhibits import *

deck = Presentation()
deck.slide_width = Inches(13.3333)
deck.slide_height = Inches(7.5)
white = "#FFFFFF"


def rgb(s):
    return RGBColor.from_string(s[1:])


def box(
    x,
    y,
    w,
    h,
    content,
    size=16,
    color=navy,
    b=False,
    face="Calibri",
    align=PP_ALIGN.LEFT,
):
    obj = slide.shapes.add_textbox(*[Inches(t) for t in (x, y, w, h)])
    t = obj.text_frame
    t.word_wrap = True
    t.auto_size = None
    t.margin_left = t.margin_right = t.margin_top = t.margin_bottom = 0
    p = t.paragraphs[0]
    p.text = content
    p.alignment = align
    p.font.name = face
    p.font.size = Pt(size)
    p.font.color.rgb = rgb(color)
    p.font.bold = b
    return obj


def page(section, title, caption, source):
    global slide
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    box(0.64, 0.33, 11, 0.3, "TECHVAL     /     " + section.upper(), 11, teal, True)
    box(
        11.3,
        0.33,
        1.35,
        0.3,
        str(len(deck.slides)).zfill(2) + "   /   15",
        11,
        gray,
        False,
        align=PP_ALIGN.RIGHT,
    )
    box(0.61, 0.77, 12.25, 1.0, title, 27, navy, True, "Cambria")
    box(0.65, 1.68, 11.9, 0.4, caption, 14, gray)
    box(0.65, 6.94, 12.1, 0.45, source, 10, gray)


def insight(metric, body, more):
    box(9.08, 2.32, 3.75, 0.73, metric, 31, teal, True, "Cambria")
    box(9.10, 3.17, 3.56, 1.51, body, 16, navy, True)
    box(9.10, 4.88, 3.56, 1.92, more, 14, gray)


def graph(name):
    slide.shapes.add_picture(
        "charts/" + name + ".png", Inches(0.57), Inches(2.15), width=Inches(8.18)
    )


def table(rows, widths=None):
    n = len(rows)
    m = len(rows[0])
    t = slide.shapes.add_table(
        n, m, Inches(0.66), Inches(2.27), Inches(7.96), Inches(min(4.06, n * 0.59))
    ).table
    widths = widths or [2.28] + [(7.96 - 2.28) / (m - 1)] * (m - 1)
    for j, w in enumerate(widths):
        t.columns[j].width = Inches(w)
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            cell = t.cell(i, j)
            cell.text = str(v)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(
                navy if not i else "#EDF3F5" if i % 2 else "#F8FAFB"
            )
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell.margin_bottom = Pt(1)
            p = cell.text_frame.paragraphs[0]
            p.font.name = "Calibri"
            p.font.size = Pt(13 if m > 4 else 15)
            p.font.bold = i == 0 or j == 0
            p.font.color.rgb = rgb(white if not i else navy if j == 0 else teal)
            p.alignment = PP_ALIGN.RIGHT if j else PP_ALIGN.LEFT


slide = deck.slides.add_slide(deck.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = rgb(navy)
box(
    0.78,
    0.67,
    11,
    0.42,
    "TECHVAL     /     TECHNOLOGY INVESTMENT BANKING",
    14,
    "#8DDACA",
    True,
)
box(0.72, 2, 12, 1.1, "Persistent Systems", 54, white, True, "Cambria")
box(
    0.78,
    3.32,
    11.5,
    1.16,
    "What must growth and the Nagarro acquisition deliver\nto justify the market premium?",
    26,
    "#CCEFE8",
)
box(
    0.8,
    6.22,
    11,
    0.76,
    "Abhishek Gowda A L     /     IIT Bombay\nIndependent valuation and M&A case study     •     17 December 2026",
    15,
    white,
)
hist = "Stock Analysis, Persistent consolidated financials, FY22–FY26 and September 2026. TechVal calculations."
peer = "Screener, 17 December 2026 close and trailing September accounts. Stock Analysis, September balance sheets. TechVal calculations."
ir = "Persistent Systems, Q2 FY27 analyst presentation, pp. 3, 5 and 12, and interim consolidated statements, pp. 5–8."
deal = "Persistent, October placement document and final offer results. Nagarro, audited FY25 results. TechVal full-ownership illustration."
page(
    "Executive view",
    "The market premium depends on growth beyond the base case",
    "Standalone values include gross placement cash. The observed price also reflects expectations for Nagarro.",
    peer,
)
table(
    [
        ["Measure", "Estimate", "Basis"],
        ["Closing price", "INR 6,195", "17 Dec 2026"],
        ["Growth DCF", "INR 2,487", "5% terminal growth"],
        ["Exit DCF", "INR 4,237", "16× FY31 EBITDA"],
        ["Peer midpoint", "INR 2,649", "Median EV / EBITDA"],
        ["Year-one EPS", "−2.2%", "Full acquisition"],
        ["Run-rate EPS", "+3.8%", "After integration"],
    ],
    [2.65, 2.05, 3.26],
)
insight(
    "34.2×",
    "Persistent trades at more than twice the eight-peer median of 13.4× trailing EBITDA.",
    "Prioritize evidence of contract conversion and delivery savings before assigning the combined business a higher multiple.",
)
page(
    "Business mix",
    "Software and banking account for three quarters of sales",
    "Revenue by vertical for the twelve months to September 2026, INR crore",
    hist + " " + ir.split(", pp.")[0] + ".",
)
graph("verticals")
insight(
    "46.8%",
    "The top ten clients contributed nearly half of quarterly revenue, up from 43.0% in Q1.",
    "Review renewal dates and customer overlap. A delayed programme at a major client could affect both staffing plans and margins.",
)
page(
    "Operating history",
    "Revenue more than doubled in four years",
    "INR thousand crore, with reported revenue in navy and the standalone forecast in teal",
    hist,
)
graph("revenue")
insight(
    "26.8%",
    "Annual revenue growth compounded from FY22 to FY26. The base case slows to about 16% in FY28.",
    "The forecast assumes that the current pace eases as the revenue base expands. FY27 includes six reported months.",
)
page(
    "Cash conversion",
    "Free cash flow fell as investment rose",
    "INR crore. Free cash flow equals operating cash flow less gross capital purchases.",
    hist,
)
table(
    [["Measure", "FY24", "FY25", "FY26", "TTM"]]
    + [
        [k] + [f"{v:,.0f}" for v in list(wb["Actuals"].values)[i - 1][4:8]]
        for k, i in [
            ("Revenue", 5),
            ("Operating profit", 9),
            ("Net income", 13),
            ("Operating cash", 34),
            ("Capex outflow", 35),
            ("Free cash flow", 42),
        ]
    ]
)
insight(
    "8.2%",
    "Trailing free cash flow margin fell from 10.6% in FY26 as capex climbed to INR 352 crore.",
    "Ask how much recent spending supports new contracts and how much is required to maintain delivery capacity.",
)
page(
    "Public comparables",
    "Growth explains only part of the valuation gap",
    "Horizontal axis shows FY23–26 sales CAGR. Vertical axis shows trailing enterprise value to EBITDA.",
    peer,
)
graph("growth")
insight(
    "18%",
    "Growth and EBITDA margin explain 18% of multiple variation in an eight-peer regression.",
    "The small sample mixes specialist engineering firms and diversified providers. Use the comparison to identify diligence questions.",
)
page(
    "Forecast",
    "The base case reaches INR 31,193 crore of sales in FY31",
    "Standalone forecast in INR crore. Operating cash flows reflect working capital and reinvestment.",
    ir + " TechVal assumptions.",
)
table(
    [["INR crore", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]]
    + [
        [k] + [f"{x:,.0f}" for x in series("Forecast", r)]
        for k, r in [
            ("Banking", 5),
            ("Healthcare", 6),
            ("Software", 7),
            ("Revenue", 8),
            ("EBITDA", 14),
            ("Net profit", 20),
        ]
    ]
)
insight(
    "19.1%",
    "FY31 EBITDA margin assumes 60 basis points of improvement from the 18.5% H2 starting point.",
    "The independent workforce model assumes 12% headcount growth and 3.5% productivity growth. Compare actual hiring with sales each quarter.",
)
page(
    "Discounted cash flow",
    "The terminal assumption changes value by INR 1,750 per share",
    "INR crore except per-share amounts. The first discount period covers the remaining 104 days of FY27.",
    "Digrin, 60 monthly returns through November 2026. World Government Bonds, India 10-year yield on 17 December. TechVal DCF.",
)
table(
    [["Value bridge", "Growth method", "Exit method"]]
    + [
        [k] + [f"{x:,.0f}" for x in list(wb["DCF"].values)[r - 1][1:3]]
        for k, r in [
            ("PV of forecast", 12),
            ("PV of terminal", 15),
            ("Enterprise value", 16),
            ("Net cash", 17),
            ("Equity value", 18),
            ("INR per share", 19),
        ]
    ],
    [3.3, 2.33, 2.33],
)
insight(
    "76.9%",
    "Terminal cash flows account for over three quarters of enterprise value under perpetual growth.",
    "The growth case uses 13.15% WACC and 5% perpetual growth. A 16× exit assumes buyers still pay a premium in FY31.",
)
page(
    "Market expectations",
    "A standalone reverse DCF requires a sharp acceleration",
    "Implied FY28 growth before vertical adjustments, holding each scenario’s remaining assumptions fixed.",
    "TechVal reverse DCF. The solver matches the INR 6,195 reference to within one paisa in each case.",
)
table(
    [
        ["Operating case", "Bear", "Base", "Bull"],
        ["H2 FY27 growth", "12%", "21%", "29%"],
        ["H2 EBITDA margin", "15.8%", "18.5%", "20.9%"],
        ["Perpetual growth", "4%", "5%", "6%"],
        ["Planned FY28 growth", "10%", "16%", "22%"],
        ["Required FY28 growth", "68.0%", "53.1%", "41.3%"],
    ],
    [3.5, 1.48, 1.48, 1.5],
)
insight(
    "53.1%",
    "Matching the market price requires a growth rate more than three times the base assumption.",
    "This stress test holds the acquisition outside cash flows. Investors may also expect a longer runway or a lower cost of capital.",
)
page(
    "Range of outcomes",
    "The reference price exceeds all five standalone ranges",
    "Indicative INR per share. The orange line shows the 17 December close.",
    peer,
)
graph("football")
insight(
    "INR 5,846",
    "Even the bull case with a 16× exit finishes below the market price.",
    "Peer methods value existing earnings. The DCF gives credit for future growth. Neither includes a completed Nagarro combination.",
)
page(
    "Risk analysis",
    "The discount rate drives the largest swing in value",
    "10,000 simulated values per share, grouped into INR 250 intervals. Bar height represents draw count.",
    "TechVal simulation, seed 624. Independent triangular assumptions for growth, margin, WACC, perpetual growth and working capital.",
)
graph("simulation")
insight(
    "−0.64",
    "The correlation between WACC and simulated value exceeds the growth correlation of +0.52 in magnitude.",
    "The middle 90% of draws span INR 1,812 to INR 4,183. These bounds depend on the chosen assumptions and exclude merger outcomes.",
)
page(
    "Transactions",
    "Two disclosed deals offer very different pricing benchmarks",
    "Eight transactions screened. Only the first two have enterprise values and usable operating denominators.",
    "Coforge, Encora announcement. Persistent, placement document. Nagarro FY25 results. Infosys FY20, FY21 and FY26 disclosures.",
)
table(
    [
        ["Target", "Buyer", "Deal basis", "EV / sales"],
        ["Nagarro", "Persistent", "EUR 1.27bn", "1.27×"],
        ["Encora", "Coforge", "USD 2.35bn", "3.92×"],
        ["The Missing Link", "Infosys", "INR 813cr", "n.a."],
        ["in-tech", "Infosys", "INR 3,228cr", "n.a."],
        ["InSemi", "Infosys", "INR 198cr", "n.a."],
        ["Three 2020 deals", "Infosys", "Capped terms", "n.a."],
    ],
    [2.45, 1.7, 2.11, 1.7],
)
insight(
    "6 of 8",
    "Six disclosures provide purchase prices or maximum payments. They cannot support a reliable EV multiple.",
    "Nagarro uses audited 2025 revenue. Encora uses forecast FY26 sales. Keep these observations separate when discussing price.",
)
page(
    "Strategic fit",
    "Nagarro offers European reach with higher integration risk",
    "Analyst scores out of five, weighted for strategy, AI capabilities, valuation, growth, geography and integration.",
    deal,
)
graph("screen")
insight(
    "94.04%",
    "Persistent reported this portion of shares tendered or otherwise secured, excluding treasury stock.",
    "The model assumes full ownership. Confirm settlement, minority terms and integration costs before treating benefits as realized.",
)
page(
    "Merger economics",
    "First-year EPS parity requires INR 54 crore more in benefits",
    "Annual EBIT contribution in INR crore. The first bar excludes one-time integration costs.",
    deal,
)
graph("hurdle")
insight(
    "−2.2%",
    "The illustrative deal dilutes year-one EPS. EPS rises 3.8% once INR 150 crore of integration costs roll off.",
    "At 8.5% funding cost and INR 108 per euro, incremental borrowing reaches INR 7,615 crore. Estimated net leverage is 1.76× EBITDA.",
)
page(
    "Decision",
    "Test the integration plan before underwriting the premium",
    "The first review should focus on customer commitments, financing terms and recurring delivery costs.",
    deal,
)
table(
    [
        ["Priority", "Evidence to request"],
        ["Revenue", "Named account pipeline, timing and overlap"],
        ["Margin", "Utilization, pricing and staffing by delivery hub"],
        ["Funding", "Final debt coupons, hedge costs and maturities"],
        ["Integration", "One-time spending and retention agreements"],
        ["Accounting", "Purchase allocation and intangible amortization"],
        ["Ownership", "Settlement date and remaining minority rights"],
    ],
    [2, 5.96],
)
insight(
    "INR 351 cr",
    "Use the first-year synergy hurdle as the budget test for the integration team.",
    "Rebuild the combined valuation after settlement with a common period, actual financing, purchase accounting and verified cross-selling.",
)
deck.save("presentations/TechVal.pptx")
