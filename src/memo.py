from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.colors import HexColor
from reportlab.lib.utils import simpleSplit
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from pathlib import Path

pdfmetrics.registerFont(TTFont("Regular", "C:/Windows/Fonts/arial.ttf"))
pdfmetrics.registerFont(TTFont("Bold", "C:/Windows/Fonts/arialbd.ttf"))
pdfmetrics.registerFont(TTFont("Display", "C:/Windows/Fonts/georgiab.ttf"))
c = Canvas("reports/Investment_Memorandum.pdf", pagesize=A4)
c.setTitle("Persistent Systems | Investment memorandum")
c.setAuthor("Abhishek Gowda A L")
ink = "#102F47"
teal = "#00796F"
body = "#293F50"


def text(x, y, s, f="Regular", n=10, col=ink):
    c.setFont(f, n)
    c.setFillColor(HexColor(col))
    c.drawString(x, y, s)


def rule(y):
    c.setStrokeColor(HexColor("#B6C9CE"))
    c.line(40, y, 555, y)


def page(n, title, deck):
    global y
    text(40, 799, "TECHVAL     /     INVESTMENT MEMORANDUM", "Bold", 9, teal)
    text(433, 799, "17 DECEMBER 2026", "Bold", 9, teal)
    rule(785)
    text(40, 745, title, "Display", 22)
    y = 717
    para(deck, 12, 17, "Bold")
    rule(57)
    text(
        40,
        39,
        "Abhishek Gowda A L    /    IIT Bombay                                     Independent company research",
        "Regular",
        8,
    )
    text(521, 39, f"{n}   /   2", "Bold", 9, teal)


def para(s, n=11, h=16.5, font="Regular"):
    global y
    for line in simpleSplit(s, font, n, 510):
        text(40, y, line, font, n, body)
        y -= h
    y -= 9


def heading(s):
    global y
    y -= 8
    text(40, y, s, "Bold", 13, teal)
    y -= 19


def table(rows):
    global y
    y -= 5
    for i, row in enumerate(rows):
        if i % 2 == 0:
            c.setFillColor(HexColor(ink if i == 0 else "#EFF5F6"))
            c.rect(40, y - 7, 515, 23, fill=1, stroke=0)
        for j, x in enumerate([49, 243, 352, 458]):
            text(
                x,
                y,
                row[j],
                "Bold" if not i or not j else "Regular",
                9.5,
                "#FFFFFF" if not i else ink,
            )
        y -= 23
    y -= 4


def end(s):
    print("Last content baseline", y)
    assert y > 95
    for i, line in enumerate(simpleSplit(s, "Regular", 8, 508)):
        text(40, 85 - i * 11, line, "Regular", 8, body)
    c.showPage()


page(
    1,
    "Persistent Systems and its growth premium",
    "Persistent’s recent growth supports a premium to peers. At ₹6,195 per share, the market also appears to expect a longer period of rapid expansion or material benefits from Nagarro.",
)
heading("The business has outgrown its cash generation")
para(
    "Revenue rose from ₹5,711 crore in FY22 to ₹14,748 crore in FY26, a 26.8% compound annual increase. For the twelve months through September 2026, software and banking contributed 75% of sales. The ten largest accounts supplied 46.8% of Q2 revenue, making renewals a critical part of the forecast."
)
para(
    "Q2 contract bookings totalled $633.5 million. New bookings accounted for $367.1 million. The timing of conversion matters because staff costs arrive before many projects reach full utilization. Trailing free cash flow fell to ₹1,385 crore from ₹1,559 crore in FY26 as capital spending increased."
)
heading("What the standalone model supports")
table(
    [
        ["INR per share unless stated", "Bear", "Base", "Bull"],
        ["FY28 starting growth", "10%", "16%", "22%"],
        ["Growth DCF", "1,644", "2,487", "3,756"],
        ["16× EBITDA exit", "2,968", "4,237", "5,846"],
        ["FY28 growth to match spot", "68.0%", "53.1%", "41.3%"],
    ]
)
para(
    "The base case starts with first-half results and assumes 21% second-half growth before segment adjustments. By FY31, sales reach ₹31,193 crore and EBITDA margin reaches 19.1%. A 13.15% discount rate and 5% perpetual growth give ₹2,487 per share. Terminal value contributes 77% of enterprise value."
)
para(
    "The DCF includes gross placement cash and post-issue shares. It excludes the purchase and operating results of Nagarro. The quoted price reflects the market’s view of both businesses, so the gap cannot be interpreted as a direct measure of mispricing."
)
heading("Where to challenge the model")
para(
    "Persistent trades at 34.2× trailing operating EBITDA versus a 13.4× peer median. A growth and margin regression explains only 18% of the cross-sectional variation. Before assigning a premium, request deal conversion by quarter and evidence that AI-enabled delivery is improving cash margins."
)
end(
    "Sources  •  Persistent Q2 FY27 presentation and analyst transcript, consolidated interim results, NSE placement document, Screener and Stock Analysis. Market observations as of 17 December. See the workbook source register and assumptions."
)
page(
    2,
    "The Nagarro integration hurdle",
    "The illustrative acquisition needs ₹351 crore in first-year operating benefits to preserve earnings per share. The model identifies ₹297 crore, leaving a ₹54 crore shortfall.",
)
heading("What the transaction adds")
para(
    "The offer gives Persistent a route to broader European distribution and ERP expertise. Nagarro generated €999.3 million in 2025 sales, €118.7 million in EBITDA and €39.5 million in net income. A roughly €1.27 billion enterprise value implies 1.27× sales and 10.7× reported EBITDA."
)
para(
    "Persistent reported 94.04% of outstanding shares tendered or secured. This analysis assumes 100% ownership for a full year. It uses a rounded €1.10 billion equity cheque and ₹108 per euro. The October placement provides ₹4,265 crore gross, leaving ₹7,615 crore of illustrative acquisition borrowing."
)
heading("Financing and integration determine year-one EPS")
table(
    [
        ["Equity cost sensitivity", "Lower cost", "Central", "Higher cost"],
        ["Change in consideration", "−10%", "0%", "+10%"],
        ["First-year EPS impact", "+1.9%", "−2.2%", "−6.2%"],
        ["Interest rate", "8.5%", "8.5%", "8.5%"],
    ]
)
para(
    "The model assumes additional revenue equal to 2.5% of target sales at a 30% contribution margin. Cost savings add another 2% of sales. After ₹150 crore in integration expense rolls off, the recurring hurdle falls to ₹201 crore and estimated EPS accretion reaches 3.8%."
)
heading("Three questions for management")
para(
    "1. Which European customers have committed to additional work? Link the ₹270 crore cross-selling assumption to signed orders, implementation dates and customer-level margins."
)
para(
    "2. Which delivery costs can be removed without increasing staff turnover? Identify the teams accountable for ₹216 crore of annual savings and agree on quarterly reporting."
)
para(
    "3. How will the purchase be funded and accounted for? Confirm the final stake, currency hedges, financing costs and amortization. Rebuild the model on a common reporting period before using the EPS result to approve a financing plan."
)
end(
    "Sources  •  Persistent offer results and placement document, Nagarro audited FY25 results and QVSCL transaction coverage. The illustration combines Persistent September trailing earnings and Nagarro FY25. It excludes incremental purchase accounting, lost interest and minority claims."
)
c.save()
