"""Build the linked workbook with XlsxWriter. Recalculate in Excel after generation."""

from analysis import *
import xlsxwriter as xl
from string import ascii_uppercase as letters
from functools import lru_cache

book = xl.Workbook("models/TechVal.xlsx")
navy = "#102F47"
teal = "#067972"
num = "#,##0.0;[Red](#,##0.0);0.0"
pct = "0.00%;[Red](0.00%);0.00%"
mult = '0.00"x"'


@lru_cache(None)
def fmt(kind="label", form="General", band=0):
    bg = ["#FFFFFF", "#F1F6FA"][band]
    color = {
        "input": "#165AC5",
        "edit": "#1351A4",
        "ref": "#087247",
        "calc": "#101720",
        "label": navy,
    }.get(kind, "#FFFFFF")
    return book.add_format(
        dict(
            font_name="Calibri",
            font_size=15 if kind == "title" else 10,
            bold=kind in ["title", "head", "edit"],
            valign="vcenter",
            text_wrap=kind in ["label", "head"],
            font_color=color,
            bg_color={"title": navy, "head": teal, "edit": "#FFF1B6"}.get(kind, bg),
            num_format=form,
            indent=1,
        )
    )


names = "Dashboard Assumptions Forecast DCF WACC Ratios Peers Deals Screening Merger Sensitivity Reverse Simulation Actuals Interim Market Prices Sources Checks".split()
sheets = {n: book.add_worksheet(n) for n in names}


def start(name, title, sub, headers, widths=None):
    global s
    s = sheets[name]
    s.hide_gridlines(2)
    s.freeze_panes(4, 1)
    s.set_landscape()
    s.fit_to_pages(1, 0)
    s.repeat_rows(0, 3)
    s.set_default_row(23)
    s.set_tab_color(teal if names.index(name) < 13 else navy)
    widths = widths or [36] + [16] * (len(headers) - 1)
    for i, w in enumerate(widths):
        s.set_column(i, i, w)
    s.merge_range(0, 0, 0, len(headers) - 1, title, fmt("title"))
    s.set_row(0, 32)
    s.merge_range(1, 0, 1, len(headers) - 1, sub, fmt("label"))
    s.set_row(1, 34)
    header(4, headers)


def header(r, h):
    s.write_row(r - 1, 0, h, fmt("head"))
    s.set_row(r - 1, 31)


def put(r, c, v, form=num, kind=None):
    if v is None or v == "":
        return
    if isinstance(v, str) and v.startswith("="):
        kind = "ref" if "!" in v else "calc"
    elif isinstance(v, str):
        form = "General"
        kind = kind or "label"
    s.write(r - 1, c, v, fmt(kind or "input", form, r % 2))


def row(r, values, forms=()):
    for j, x in enumerate(values):
        put(r, j, x, forms[j] if j < len(forms) else num)


def note(r, text, n=6):
    s.merge_range(r - 1, 0, r - 1, n - 1, text, fmt("label", band=1))


def convert(v):
    try:
        return float(v)
    except ValueError:
        return v


def grid(data):
    for i, values in enumerate(data[1:], 5):
        row(i, list(map(convert, values)))


years = ["FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
start(
    "Actuals",
    "Persistent Systems   /   Consolidated financial history",
    "INR crore except EPS. Stock Analysis standardized series. Last column shows September balances or trailing flows.",
    history[0],
    [13, 45, 15, 15, 15, 15, 15, 23],
)
grid(history)
start(
    "Market",
    "Listed companies   /   17 December 2026 close",
    "Screener prices in INR and fundamentals in crore. Stock Analysis debt, liquidity, assets and minority interests in local millions.",
    market[0],
    [21] + [16] * 13,
)
grid(market)
note(
    20,
    "USD reporters use the ratio of September INR assets to USD assets as a translation proxy. Tata Elxsi uses standalone statements.",
    12,
)
start(
    "Prices",
    "Market risk   /   60 monthly returns",
    "Digrin adjusted month-end prices. Excludes the incomplete December period.",
    ["Month", "Persistent", "Nifty BeES", "Stock return", "ETF return"],
    [26, 20, 20, 20, 20],
)
grid(prices)
for i in range(6, 66):
    for j, c in enumerate("BC", 3):
        put(i, j, f"={c}{i}/{c}{i - 1}-1", pct)
start(
    "Interim",
    "First half   /   Six months to September",
    "INR crore. Vertical totals rounded independently. Q2 FY27 interim consolidated statements, pp. 5–8 and Stock Analysis quarterly mix.",
    ["Line", "H1 FY26", "H1 FY27", "Notes"],
    [35, 17, 17, 75],
)
grid(read("interim"))
for i, (k, v, n) in enumerate(
    [
        ("Employee costs", 4580.618, "Note 27.1"),
        ("Subcontractors", 1381.166, "Note 27.2"),
        ("Other operating costs", 1674.971, "Includes deal-related expenses"),
        ("D&A", 281.96, "Interim statement of profit and loss"),
        ("Other income", 95.081, "Reported income"),
        ("Interest", 66.712, "Finance costs"),
        ("Tax", 242.228, "Current and deferred"),
        ("PAT", 834.557, "Reported"),
        ("CFO", 928.006, "Cash flow statement"),
        ("CFI", 75.36, "Includes investment disposals"),
        ("Net increase before FX", 561.138, "Cash flow statement"),
        ("Capital expenditure", 246.757, "Gross purchases"),
        ("Dividends", 282.137, "Cash paid"),
        ("Current lease debt", 216.1, "Stock Analysis • current portion"),
        ("Headcount", 29598, "Q2 presentation p.5 • geographic sum"),
        ("Top ten clients", 0.468, "Q2 presentation p.12"),
        ("TTM ACV • USD m", 1964.8, "Q2 presentation p.3"),
        ("TTM sales • USD m", 1798.5, "Q2 presentation p.3"),
        ("Reported revenue", 8967.131, "Unrounded consolidated figure"),
    ],
    8,
):
    row(i, [k, None, v, n], [num, num, pct if i == 23 else num])
start(
    "Assumptions",
    "Model controls   /   Select a case in B5",
    "Yellow cells are editable. Blue numbers are inputs. Green formulas link sheets. Black formulas calculate locally.",
    ["Driver", "Selected", "Bear", "Base", "Bull", "Rationale"],
    [31, 16, 14, 14, 14, 67],
)
put(5, 0, "Operating scenario")
put(5, 1, "Base", kind="edit")
s.data_validation("B5", {"validate": "list", "source": ["Bear", "Base", "Bull"]})
drivers = [
    (
        "H2 sales growth",
        0.12,
        0.21,
        0.29,
        "H1 growth was near 30%. Base assumes moderation.",
    ),
    ("FY28 growth", 0.10, 0.16, 0.22, "Base is below FY23–26 compound growth."),
    (
        "H2 EBITDA margin",
        0.158,
        0.185,
        0.209,
        "Base approaches FY26 operating profitability.",
    ),
    (
        "Terminal growth",
        0.04,
        0.05,
        0.06,
        "Long-run nominal INR assumption below WACC.",
    ),
]
for i, (k, a, b, c, n) in enumerate(drivers, 6):
    row(i, [k, f"=INDEX(C{i}:E{i},1,MATCH(B5,C4:E4,0))", a, b, c, n], [num] + [pct] * 4)
    for j, v in enumerate([a, b, c], 2):
        put(i, j, v, pct, "edit")
for i, (k, v, n) in enumerate(
    [
        ("Tax", 0.24, "Near the historical effective rate."),
        (
            "Capital investment / sales",
            0.032,
            "Includes replacement investment and lease renewals.",
        ),
        ("D&A / sales", 0.029, "Near trailing reported D&A intensity."),
        (
            "Operating NWC / sales",
            0.115,
            "Based on adjusted September operating capital.",
        ),
        ("Annual growth fade", 0.012, "First fade in FY29 as the business scales."),
        ("Annual margin gain", 0.002, "Capped at three annual steps."),
        ("Payout", 0.34, "Near FY26 dividends relative to earnings."),
        ("Banking growth spread", 0.01, "Faster cross-selling scenario."),
        ("Health growth spread", -0.02, "Allowance for slower client conversion."),
        ("Software growth spread", 0, "Reference vertical."),
        ("Employee cost / revenue", 0.515, "H1 actual near 51%."),
        (
            "Subcontracting / revenue",
            0.15,
            "H1 actual near 15%. Other costs balance to margin.",
        ),
        ("Headcount growth", 0.12, "Productivity cross-check only."),
        ("Productivity growth", 0.035, "Independent sales per employee cross-check."),
        ("Exit EBITDA multiple", 16, "Analyst case. Compare with Peers."),
        ("Debt cost", 0.085, "Illustrative rupee funding rate."),
        (
            "Equity risk premium",
            0.055,
            "Assumed excess return over INR sovereign proxy.",
        ),
        (
            "QIP proceeds",
            4264.609,
            "Gross proceeds. Fees and subsequent cash use excluded.",
        ),
        (
            "Post-QIP shares • crore",
            16.5833981,
            "Placement document p.34. Basic share count.",
        ),
        ("QIP new shares • crore", 0.7683981, "Placement document p.34."),
        (
            "10Y sovereign yield",
            0.07229,
            "17 Dec 2026, 06:15 UTC. World Government Bonds.",
        ),
        ("Stub days", 104, "17 December 2026 to 31 March 2027."),
        ("Second half days", 182, "October to March."),
        ("Days per year", 365, "Actual/365 convention."),
    ],
    10,
):
    put(i, 0, k)
    put(
        i,
        1,
        v,
        mult
        if i == 24
        else ("0.0000000" if i in [28, 29] else num if i >= 27 and i != 30 else pct),
        "edit" if i <= 26 else "input",
    )
    put(i, 5, n)
start(
    "WACC",
    "Cost of capital   /   Nominal INR",
    "Pre-Nagarro market weights. Gross debt includes leases. Book value approximates debt market value.",
    ["Component", "Value", "Basis"],
    [35, 20, 80],
)
for i, (k, f, n) in enumerate(
    [
        (
            "Equity beta",
            "SLOPE(Prices!D6:D65,Prices!E6:E65)",
            "60 monthly returns against Nifty BeES",
        ),
        (
            "Cost of equity",
            "Assumptions!B30+B5*Assumptions!B26",
            "Local sovereign yield + beta × assumed premium",
        ),
        (
            "Equity value",
            "Market!B5*Assumptions!B28",
            "Price times post-placement shares",
        ),
        ("Debt", "Actuals!H30", "September debt including leases"),
        ("Debt weight", "B8/(B7+B8)", "Gross debt / capital"),
        (
            "After-tax debt cost",
            "Assumptions!B25*(1-Assumptions!B10)",
            "Debt cost after tax shield",
        ),
        ("WACC", "B6*(1-B9)+B10*B9", "Nominal rupee discount rate"),
        (
            "Net cash including QIP",
            "Actuals!H16-B8+Assumptions!B27",
            "Cash and short investments less debt plus gross placement",
        ),
    ],
    5,
):
    row(
        i,
        [k, "=" + f, n],
        [num, pct if i in [6, 9, 10, 11] else "0.000" if i == 5 else num],
    )
start(
    "Forecast",
    "Standalone operations   /   Linked statements",
    "INR crore. FY27 combines actual H1 with modelled H2. The balance sheet rolls forward from September 2026.",
    ["Statement line"] + years,
    [39] + [18] * 5,
)
labels = [
    "Banking and insurance",
    "Healthcare",
    "Software and other",
    "Revenue",
    "Growth",
    "Forecast sales in period",
    "Employee cost",
    "Subcontractors",
    "Other operating costs",
    "EBITDA",
    "D&A",
    "Operating profit",
    "Net other income",
    "Profit before tax",
    "Tax",
    "Net income",
    "Dividends paid",
    "Operating capital",
    "Change in operating capital",
    "Capital investment",
    "Operating cash flow",
    "Investing cash flow",
    "Financing cash flow",
    "FX and H1 rounding",
    "Closing cash",
    "Other liquid investments",
    "Operating current assets",
    "Fixed and intangible assets",
    "Other noncurrent assets",
    "Total assets",
    "Operating current liabilities",
    "Gross debt including leases",
    "Other long-term liabilities",
    "Shareholders’ equity",
    "Total liabilities and equity",
    "Balance check",
    "Forecast period FCFF",
    "Headcount proxy",
    "Revenue per employee • cr",
    "Productivity sales cross-check",
    "Cross-check vs primary",
    "Forward EBITDA margin",
    "Retained earnings",
    "Asset roll-forward check",
]
for i, k in enumerate(labels, 5):
    put(i, 0, k)
for j, c in enumerate("BCDEF", 1):
    p = letters[j - 1]
    first = j == 1

    def link(n):
        return f"Assumptions!B{n}"

    def prior_ref(n, x):
        return x if first else p + str(n)

    def add(n):
        return f"Interim!C{n}+" if first else ""

    def putf(i, f, form=num):
        put(i, j, "=" + f.replace("@", c), form)

    for r in range(5, 8):
        putf(
            r,
            f"Interim!C{r}+(Actuals!G{r + 39}-Interim!B{r})*(1+{link(6)}+{link(r + 12)})"
            if first
            else f"{p}{r}*(1+{link(7)}+{link(r + 12)}-{j - 2}*{link(14)})",
        )
    initwc = "(Actuals!H18-Actuals!H16-Actuals!H25+Interim!C21)"
    nci = "(Actuals!H26-Actuals!H25-Actuals!H30+Interim!C21)"
    equations = [
        "SUM(@5:@7)",
        "@8/" + prior_ref(8, "Actuals!G5") + "-1",
        "@8-SUM(Interim!C5:C7)" if first else "@8",
        add(8) + "@10*" + link(20),
        add(9) + "@10*" + link(21),
        add(10) + "@10*(1-@46-" + link(20) + "-" + link(21) + ")",
        "@8-SUM(@11:@13)",
        add(11) + "@10*" + link(12),
        "@14-@15",
        add(12)
        + ("-Interim!C13" if first else "0")
        + "-"
        + prior_ref(36, "Actuals!H30")
        + "*"
        + link(25)
        + ("*0.5" if first else ""),
        "@16+@17",
        add(14)
        + "(@18"
        + ("-Interim!C15-Interim!C14" if first else "")
        + ")*"
        + link(10),
        "@18-@19",
        add(20) + "(@20" + ("-Interim!C15" if first else "") + ")*" + link(16),
        "@8*" + link(13),
        "@22-" + prior_ref(22, initwc),
        add(19) + "@10*" + link(11),
        add(16)
        + "@20"
        + ("-Interim!C15" if first else "")
        + "+@10*"
        + link(12)
        + "-@23",
        add(17) + "(-@10*" + link(11) + ")",
        (
            "Interim!C18-Interim!C16-Interim!C17+Interim!C20+Assumptions!B27"
            if first
            else "0"
        )
        + "-@21",
        "Actuals!H15-Actuals!G15-Interim!C18" if first else "0",
        prior_ref(29, "Actuals!G15") + "+SUM(@25:@28)",
        "Actuals!H16-Actuals!H15",
        "@22+@35",
        prior_ref(32, "SUM(Actuals!H19,Actuals!H21:H22)")
        + "+@10*("
        + link(11)
        + "-"
        + link(12)
        + ")",
        "Actuals!H23-Actuals!H18-SUM(Actuals!H19,Actuals!H21:H22)",
        "SUM(@29:@33)",
        "@8*(Actuals!H25-Interim!C21)/Actuals!H5",
        "Actuals!H30",
        nci,
        prior_ref(38, "Actuals!H29+Assumptions!B27")
        + "+@20-@21"
        + ("-Interim!C15+Interim!C20" if first else ""),
        "SUM(@35:@38)",
        "@34-@39",
        "(@46-"
        + link(12)
        + ")*@10*(1-"
        + link(10)
        + ")+@10*("
        + link(12)
        + "-"
        + link(11)
        + ")-@23",
        prior_ref(42, "Interim!C22")
        + "*(1+"
        + link(22)
        + ")"
        + ("^0.5" if first else ""),
        prior_ref(43, "(Actuals!H5/Interim!C22)")
        + "*(1+"
        + link(23)
        + ")"
        + ("^0.5" if first else ""),
        "@42*@43",
        "@44/@8-1",
        link(8) + "+" + str(min(j - 1, 3)) + "*" + link(15),
        prior_ref(47, "Actuals!H28")
        + "+@20-@21"
        + ("-Interim!C15+Interim!C20" if first else ""),
        "@32-"
        + prior_ref(32, "SUM(Actuals!H19,Actuals!H21:H22)")
        + "-@24+@15"
        + ("+Interim!C19-Interim!C11" if first else ""),
    ]
    for i, f in enumerate(equations, 8):
        putf(i, f, pct if i in [9, 45, 46] else "0.000" if i == 43 else num)

start(
    "DCF",
    "Discounted cash flow   /   Standalone business",
    "December 17 close. Only remaining H2 cash flows enter FY27. Terminal working capital grows at the perpetual rate.",
    ["Line"] + years,
    [39] + [18] * 5,
)
for i, k in enumerate(
    [
        "Years to cash flow",
        "Share of period remaining",
        "Unlevered cash flow",
        "Discount factor",
        "Present value",
    ],
    5,
):
    put(i, 0, k)
    for j, c in enumerate("BCDEF", 1):
        put(
            i,
            j,
            "="
            + [
                f"Assumptions!B31/Assumptions!B33+{j - 1}",
                "Assumptions!B31/Assumptions!B32" if j == 1 else "1",
                f"Forecast!{c}41*{c}6",
                f"1/(1+WACC!B11)^{c}5",
                f"{c}7*{c}8",
            ][i - 5],
            "0.000" if i == 5 else pct if i in [6, 8] else num,
        )
header(11, ["Bridge", "Growth", "Exit multiple"])
for i, (k, f, g) in enumerate(
    [
        ("PV of forecast", "SUM(B9:F9)", "B12"),
        (
            "Terminal year FCFF",
            "(F7+Forecast!F23)*(1+Assumptions!B9)-Forecast!F22*Assumptions!B9",
            "",
        ),
        (
            "Terminal value",
            "B13/(WACC!B11-Assumptions!B9)",
            "Forecast!F14*Assumptions!B24",
        ),
        ("PV of terminal value", "B14*F8", "C14*F8"),
        ("Enterprise value", "B12+B15", "C12+C15"),
        ("Net cash", "WACC!B12", "B17"),
        ("Equity value", "B16+B17", "C16+C17"),
        ("INR per share", "B18/Assumptions!B28", "C18/Assumptions!B28"),
        ("Gap to reference", "B19/Market!B5-1", "C19/Market!B5-1"),
        ("Terminal share of EV", "B15/B16", "C15/C16"),
    ],
    12,
):
    row(i, [k, "=" + f, "=" + g if g else None], [num] + [pct if i >= 20 else num] * 2)
note(
    23,
    "Post-placement, pre-settlement basis. No Nagarro operations or incremental deal debt enter the standalone DCF.",
)
start(
    "Ratios",
    "Operating record   /   Growth and cash conversion",
    "Closing balances for return ratios and debtor days. EBITDA equals operating profit plus both amortization lines.",
    ["Metric", "FY22", "FY23", "FY24", "FY25", "FY26", "TTM"],
    [37] + [16] * 6,
)
ratios = [
    ("Sales growth", "5"),
    ("EBITDA growth", "E"),
    ("Net income growth", "13"),
    ("Diluted EPS growth", "14"),
    ("Gross margin", "@7/@5"),
    ("EBITDA margin", "E/@5"),
    ("EBIT margin", "@9/@5"),
    ("Net margin", "@13/@5"),
    ("ROE", "@13/@29"),
    ("ROCE", "@9/(@23-@25)"),
    ("ROIC", "@9*(1-@12/@11)/(@29+@30-@16)"),
    ("Current ratio", "@18/@25"),
    ("Quick ratio", "(@16+@17)/@25"),
    ("Gross debt / equity", "@30/@29"),
    ("Net debt / EBITDA", "(@30-@16)/E"),
    ("Interest cover", "-@9/@10"),
    ("Debtor days", "@17/@5*365"),
    ("Asset turnover", "@5/@23"),
    ("FCF margin", "@42/@5"),
    ("CFO / PAT", "@34/@13"),
    ("Capex / revenue", "-@35/@5"),
    ("Tax rate", "@12/@11"),
    ("EBITDA • INR cr", "E"),
]
for i, (k, v) in enumerate(ratios, 5):
    put(i, 0, k)
    for j, c in enumerate("CDEFGH", 1):
        if i < 9 and j == 1:
            continue
        f = (
            v
            if i >= 9
            else ("@" + v if v != "E" else "E")
            + "/("
            + ("~" + v if v != "E" else "T")
            + ")-1"
        )
        f = (
            f.replace("E", "(@9+@31+@32)")
            .replace("T", "(~9+~31+~32)")
            .replace("@", "Actuals!" + c)
            .replace("~", "Actuals!" + letters[j])
        )
        put(
            i,
            j,
            "=" + f,
            pct if i in [*range(5, 16), 23, 25, 26] else num if i in [21, 27] else mult,
        )
start(
    "Peers",
    "Public markets   /   September trailing fundamentals",
    "Core group in rows 6–10. Equity values use 17 December closes. Operating profit is a standardized EBITDA proxy.",
    [
        "Ticker",
        "Sales",
        "EBITDA",
        "PAT",
        "Net debt + NCI",
        "Enterprise value",
        "EV / sales",
        "EV / EBITDA",
        "P/E",
        "3Y CAGR",
        "Margin",
        "FX • INR",
    ],
    [20] + [17] * 11,
)
for i in range(5, 18):
    formulas = [
        "Market!A@",
        "Market!D@",
        "Market!E@",
        "Market!F@",
        "(Market!I@-Market!J@+Market!N@)*L@/10"
        + ("-Assumptions!B27" if i == 5 else ""),
        "Market!C@+E@",
        "F@/B@",
        "F@/C@",
        "Market!C@/D@",
        "(Market!H@/Market!G@)^(1/3)-1",
        "C@/B@",
        'IF(Market!M@="USD",Market!L@*10/Market!K@,1)',
    ]
    row(
        i,
        ["=" + f.replace("@", str(i)) for f in formulas],
        [num] * 6 + [mult] * 3 + [pct, pct, "0.000"],
    )
for i, fn in enumerate(["MIN", "QUARTILE", "MEDIAN", "QUARTILE", "MAX", "MEDIAN"], 19):
    put(
        i,
        0,
        ["Low", "25th percentile", "Median", "75th percentile", "High", "Core median"][
            i - 19
        ],
    )
    for j, c in enumerate("GHIJK", 6):
        put(
            i,
            j,
            f"={fn}({c}6:{c}{10 if i == 24 else 13}"
            + ({20: ",1", 22: ",3"}.get(i, ""))
            + ")",
            mult if j < 9 else pct,
        )
header(26, ["Implied INR/share", "EV / sales", "EV / EBITDA", "P/E"])
for i in range(27, 30):
    row(
        i,
        [
            ["25th", "Median", "75th"][i - 27],
            f"=(G{i - 7}*B5-E5)/Assumptions!B28",
            f"=(H{i - 7}*C5-E5)/Assumptions!B28",
            f"=I{i - 7}*D5/Assumptions!B28",
        ],
    )
row(
    31,
    ["Premium to median", "=G5/G21-1", "=H5/H21-1", "=I5/I21-1"],
    [num, pct, pct, pct],
)
note(
    33,
    "Rows 14–17 are potential targets. All eight peers exclude Persistent. Market values may reflect deals absent from trailing earnings.",
    11,
)
start(
    "Deals",
    "Transaction evidence   /   Eight disclosed transactions",
    "Offer EV and purchase accounting are different bases. Encora uses forecast adjusted EBITDA and Nagarro uses reported FY25 EBITDA.",
    read("deals")[0] + ["EV / sales", "EV / EBITDA"],
    [24, 17, 12, 21, 15, 15, 15, 15, 62, 16, 16, 17],
)
grid(read("deals"))
for i in [5, 6]:
    for j, c in enumerate("GH", 10):
        put(i, j, f"=F{i}/{c}{i}", mult)
note(
    15,
    "Only two deals disclose usable EV inputs. Treat these endpoints as context. Do not pool them into a transaction median.",
    10,
)
note(
    16,
    "Encora EBITDA estimate equals 19% of projected sales. InSemi revenue is FY23. Other blanks indicate insufficient comparable disclosure.",
    10,
)
put(6, 7, "=G6*0.19")
start(
    "Screening",
    "Corporate development   /   Target shortlist",
    "Judgment scores from 1 to 5. Higher integration score indicates less execution risk. Nagarro is an announced transaction.",
    [
        "Candidate",
        "Strategy",
        "AI fit",
        "Value",
        "Growth",
        "Geography",
        "Integration",
        "Score / 5",
        "Question for diligence",
    ],
    [23, 13, 12, 12, 12, 16, 16, 14, 61],
)
row(5, ["Weight", 0.25, 0.2, 0.2, 0.15, 0.1, 0.1, "=SUM(B5:G5)"], [num] + [pct] * 7)
for i, (k, scores, desc) in enumerate(
    [
        (
            "Nagarro",
            [5, 4, 4, 2, 5, 2],
            "Can European accounts absorb additional engineering teams?",
        ),
        ("Saksoft", [3, 3, 4, 4, 3, 4], "How concentrated are the largest accounts?"),
        ("Birlasoft", [4, 3, 4, 2, 4, 3], "Which ERP practices overlap with Nagarro?"),
        ("Happiest Minds", [4, 4, 3, 5, 3, 2], "How much growth came from purchases?"),
        (
            "Zensar",
            [4, 3, 4, 2, 4, 3],
            "Can shared delivery teams protect project margins?",
        ),
    ],
    6,
):
    row(i, [k, *scores, f"=SUMPRODUCT(B5:G5,B{i}:G{i})", desc])
header(13, ["Listed alternatives", "Sales cr", "EV / sales", "3Y CAGR"])
for i in range(14, 18):
    row(
        i,
        [f"=Peers!A{i}", f"=Peers!B{i}", f"=Peers!G{i}", f"=Peers!J{i}"],
        [num, num, mult, pct],
    )
note(
    19,
    "Treat the four listed names as research ideas only. Scores reflect analyst judgment and do not imply seller interest or control availability.",
    9,
)
start(
    "Merger",
    "Nagarro   /   Illustrative full ownership",
    "Static earnings test at 100% ownership. Offer acceptance differs from settlement. Amounts in INR crore unless specified.",
    ["Driver", "Amount", "Interpretation"],
    [38, 20, 91],
)
merger = [
    ("Target EV • EUR m", "=Deals!F5", "Offer enterprise value, approximate"),
    (
        "Equity cost • EUR m",
        1100,
        "Rounded offer equity estimate. Stress the cost below.",
    ),
    ("INR / EUR", 108, "Illustrative conversion rate, not a spot quote."),
    ("Target PAT • EUR m", 39.5, "FY25 audited net income"),
    (
        "QIP allocation",
        "=Assumptions!B27",
        "Gross placement cash applied to acquisition",
    ),
    ("Equity cheque", "=B6*B7/10", "100% ownership illustration"),
    ("New borrowing", "=MAX(0,B10-B9)", "Residual funding after placement"),
    ("Incremental interest", "=B11*Assumptions!B25", "Annual borrowing cost"),
    ("Cross-sell revenue rate", 0.025, "Percent of target sales"),
    ("Contribution margin", 0.30, "On incremental revenue"),
    ("Cost savings rate", 0.02, "Percent of target sales"),
    ("Integration expense", 150, "Year one only"),
    ("Target sales", "=Deals!G5*B7/10", "FY25 translated"),
    ("Revenue synergies", "=B17*B13", "Incremental sales"),
    ("Total EBIT synergies", "=B18*B14+B17*B15", "Contribution plus annual savings"),
    (
        "Pre-placement EPS proxy",
        "=Actuals!H13/(Assumptions!B28-Assumptions!B29)",
        "Pre-QIP share base, common earnings proxy",
    ),
    (
        "Combined revenue",
        "=Actuals!H5+B17+B18",
        "Mixed trailing periods, steady-state cross-sell",
    ),
    (
        "First-year combined PAT",
        "=Actuals!H13+B8*B7/10+(B19-B12-B16)*(1-Assumptions!B10)",
        "No new purchase-price amortization or lost cash yield",
    ),
    ("First-year EPS", "=B22/Assumptions!B28", "Post-placement shares"),
    ("First-year EPS impact", "=B23/B20-1", "Relative to pre-placement EPS"),
    (
        "Run-rate EPS impact",
        "=(B22+B16*(1-Assumptions!B10))/Assumptions!B28/B20-1",
        "Excludes integration costs",
    ),
    (
        "EPS-neutral EBIT synergies",
        "=(B20*Assumptions!B28-Actuals!H13-B8*B7/10)/(1-Assumptions!B10)+B12+B16",
        "Required for first-year parity",
    ),
    (
        "Pro forma net debt",
        "=B5*B7/10-WACC!B12",
        "EV includes estimated target net obligations.",
    ),
    (
        "Combined EBITDA",
        "=Peers!C5+Deals!H5*B7/10+B19",
        "Before one-off integration cost",
    ),
    ("Net debt / EBITDA", "=B27/B28", "Approximate post-deal leverage"),
    ("Offer price • EUR", 81, "Cash offer per share"),
    ("Premium vs 25 June close", 1.40, "Approximate premium per offer release"),
    (
        "Secured share fraction",
        0.9404,
        "Final acceptance results. Full ownership remains a scenario.",
    ),
    (
        "Annual synergy shortfall",
        "=B26-B19",
        "Positive means more synergies needed for year-one parity.",
    ),
    ("Run-rate parity hurdle", "=B26-B16", "Recurring EBIT contribution required"),
]
for i, (k, v, n) in enumerate(merger, 5):
    row(
        i,
        [k, v, n],
        [
            num,
            pct if i in [13, 14, 15, 24, 25, 31, 32] else mult if i == 29 else num,
            num,
        ],
    )
header(
    36, ["Equity price change", "EPS impact", "First-year impact • synergies unchanged"]
)
for i, x in enumerate([-0.2, -0.1, 0, 0.1, 0.2], 37):
    row(
        i,
        [
            x,
            f"=(B22-A{i}*B10*Assumptions!B25*(1-Assumptions!B10))/Assumptions!B28/B20-1",
        ],
        [pct, pct],
    )

start(
    "Sensitivity",
    "Valuation sensitivity   /   INR per share",
    "Rows show discount rates. Columns show perpetual growth or exit EBITDA multiples. All grids follow the selected operating case.",
    ["WACC / growth"] + [""] * 5,
    [29] + [16] * 5,
)
for r in [4, 13]:
    put(r, 0, "WACC / growth" if r == 4 else "WACC / multiple")
    for j in range(1, 6):
        put(
            r,
            j,
            f"=Assumptions!B9+({j - 3})*0.005"
            if r == 4
            else f"=Assumptions!B24+({j - 3})*2",
            pct if r == 4 else mult,
        )
    for i in range(r + 1, r + 6):
        put(i, 0, f"=WACC!B11+({i - r - 3})*0.01", pct)
        for j, c in enumerate("BCDEF", 1):
            pv = "+".join(f"DCF!{x}7/(1+A{i})^DCF!{x}5" for x in "BCDEF")
            tv = (
                f"((DCF!F7+Forecast!F23)*(1+{c}4)-Forecast!F22*{c}4)/(A{i}-{c}4)"
                if r == 4
                else f"Forecast!F14*{c}13"
            )
            put(i, j, f"=({pv}+{tv}/(1+A{i})^DCF!F5+WACC!B12)/Assumptions!B28")
start(
    "Reverse",
    "Reverse DCF   /   Growth embedded in the share price",
    "Bisection solves for FY28 growth before vertical spreads. FY29–31 growth fades. All other controls remain fixed.",
    [
        "Low",
        "High",
        "Growth",
        "FY27 sales",
        "FY28",
        "FY29",
        "FY30",
        "FY31",
        "Present EV",
        "INR/share",
    ],
    [15] * 10,
)


# Rebuild sales by vertical for each trial. Use normal terminal reinvestment.
def trial(i, g, m):
    for j in range(5):
        lines = []
        for a in range(3):
            path = "Forecast!B" + str(a + 5)
            for t in range(j):
                path += f"*(1+{g}+Assumptions!B{17 + a}-{t}*Assumptions!B14)"
            lines.append(path)
        put(i, 3 + j, "=" + "+".join(lines))
    flow = ["DCF!B9"]
    for j, c in enumerate("EFGH", 1):
        f = f"({c}{i}*(({m}+{min(j, 3)}*Assumptions!B15-Assumptions!B12)*(1-Assumptions!B10)+Assumptions!B12-Assumptions!B11)"
        flow.append(
            f
            + "-("
            + c
            + str(i)
            + "-"
            + letters[2 + j]
            + str(i)
            + ")*Assumptions!B13)*DCF!"
            + letters[1 + j]
            + "8"
        )
    flow.append(
        f
        + f"*(1+Assumptions!B9)-H{i}*Assumptions!B13*Assumptions!B9)/(WACC!B11-Assumptions!B9)*DCF!F8"
    )
    put(i, 8, "=" + "+".join(flow))
    put(i, 9, f"=(I{i}+WACC!B12)/Assumptions!B28")


for i in range(5, 33):
    row(
        i,
        [
            -0.05 if i == 5 else f"=IF(J{i - 1}<Market!B5,C{i - 1},A{i - 1})",
            0.95 if i == 5 else f"=IF(J{i - 1}<Market!B5,B{i - 1},C{i - 1})",
            f"=AVERAGE(A{i}:B{i})",
        ],
        [pct] * 3,
    )
    trial(i, f"C{i}", "Assumptions!B8")
header(
    34,
    [
        "FY28 growth",
        "Margin",
        "Growth",
        "FY27 sales",
        "FY28",
        "FY29",
        "FY30",
        "FY31",
        "Present EV",
        "INR/share",
    ],
)
for i in range(35, 60):
    row(
        i,
        [
            f"=Assumptions!B7+({(i - 35) // 5 - 2})*0.03",
            f"=Assumptions!B8+({(i - 35) % 5 - 2})*0.01",
            f"=A{i}",
        ],
        [pct] * 3,
    )
    trial(i, f"C{i}", f"B{i}")
s = sheets["Sensitivity"]
header(21, ["Growth / margin", "-2 pp", "-1 pp", "Selected", "+1 pp", "+2 pp"])
for i in range(22, 27):
    put(i, 0, f"=Reverse!A{35 + (i - 22) * 5}", pct)
    for j in range(5):
        put(i, j + 1, f"=Reverse!J{35 + (i - 22) * 5 + j}")
note(28, "FY28 growth and FY28–31 EBITDA margin shocks. H2 FY27 stays fixed.", 6)
start(
    "Simulation",
    "Monte Carlo   /   Frozen base calibration",
    "10,000 independent triangular draws. Seed 624. Inputs and results are a Python snapshot. Rebuild after changing model assumptions.",
    ["Driver", "Low", "Mode", "High", "Correlation to value", "Units"],
    [29, 16, 16, 16, 24, 21],
)
arr = np.loadtxt("data/simulations.csv", delimiter=",", skiprows=1)
for i, (k, lo, md, hi) in enumerate(
    [
        ("Growth", 0.06, 0.16, 0.32),
        ("EBITDA margin", 0.14, 0.185, 0.24),
        ("WACC", 0.095, wacc, 0.165),
        ("Terminal growth", 0.03, 0.05, 0.065),
        ("Working capital", 0.085, 0.115, 0.16),
    ],
    5,
):
    row(
        i,
        [k, lo, md, hi, np.corrcoef(arr[:, i - 5], arr[:, -1])[0, 1], "Share"],
        [num, pct, pct, pct, "0.000"],
    )
for i, q in enumerate([5, 50, 95], 11):
    row(i, [f"P{q} • INR", np.percentile(arr[:, -1], q)])
row(14, ["Above close", np.mean(arr[:, -1] > price)], [num, pct])
header(16, ["From INR", "Below INR", "Draws"])
h, bins = np.histogram(arr[:, -1], np.arange(0, int(arr[:, -1].max()) + 500, 500))
for i, count in enumerate(h, 17):
    row(i, [bins[i - 17], bins[i - 16], int(count)])
start(
    "Sources",
    "Evidence register   /   Source links",
    "Open a linked source for underlying disclosures. Market snapshots are preserved in data/. FY ends in March unless specified.",
    ["Key", "Document", "Period / locator", "Link"],
    [23, 88, 40, 22],
)
for i, (k, title, n, url) in enumerate(read("sources")[1:], 5):
    row(i, [k, title, n])
    s.write_url(i - 1, 3, url, string="Open source")
    s.set_row(i - 1, 34)
start(
    "Checks",
    "Audit checks   /   Reconciliation",
    "Zero residual indicates agreement. Small differences reflect rounded public disclosures. Status updates on recalculation.",
    ["Check", "Residual", "Tolerance", "Result"],
    [53, 18, 18, 20],
)
audit = []
for j, c in enumerate("BCDEF"):
    a = letters[j + 2]
    audit.extend(
        [
            (years[j] + " • balance sheet", f"Forecast!{c}40", 0.001),
            (years[j] + " • fixed asset movement", f"Forecast!{c}48", 0.001),
            (
                "FY" + str(22 + j) + " • reported balance",
                f"Actuals!{a}23-Actuals!{a}26-Actuals!{a}29",
                0.15,
            ),
            (
                "FY" + str(22 + j) + " • cash movements",
                f"Actuals!{a}34+Actuals!{a}37+Actuals!{a}39+Actuals!{a}40+Actuals!{a}47-Actuals!{a}41",
                0.25,
            ),
            (
                "FY" + str(22 + j) + " • earnings",
                f"Actuals!{a}11-Actuals!{a}12-Actuals!{a}13",
                0.15,
            ),
        ]
    )
audit.extend(
    [
        ("Revenue mix / H1", "SUM(Interim!C5:C7)-Interim!C26", 0.10),
        ("Growth DCF grid", "Sensitivity!D7-DCF!B19", 0.001),
        ("Exit DCF grid", "Sensitivity!D16-DCF!C19", 0.001),
        ("Growth and margin grid", "Sensitivity!D24-DCF!B19", 0.001),
        ("Reverse solve • price", "Reverse!J32-Market!B5", 0.01),
        ("Discount spread above grid", "IF(WACC!B11>Assumptions!B9+0.03,0,1)", 0),
        ("Screen weights", "Screening!H5-1", 0.001),
        ("Simulation population", f"SUM(Simulation!C17:C{16 + len(h)})-10000", 0),
        (
            "First-year cash roll",
            "Forecast!B29-Actuals!G15-SUM(Forecast!B25:B28)",
            0.001,
        ),
    ]
)
for i, (k, f, t) in enumerate(audit, 5):
    row(
        i,
        [k, "=" + f, t, f'=IF(ABS(B{i})<=C{i},"PASS","REVIEW")'],
        [num, "0.0000", "0.0000"],
    )
s.conditional_format(
    "D5:D44",
    {
        "type": "text",
        "criteria": "containing",
        "value": "REVIEW",
        "format": book.add_format({"bg_color": "#FFDAD0", "font_color": "#9A221B"}),
    },
)
start(
    "Dashboard",
    "TECHVAL    /    Persistent Systems",
    "17 December 2026     •     Standalone valuation after the equity placement     •     INR crore unless stated",
    ["Key output", "Selected case", "Interpretation"],
    [37, 21, 86],
)
for i, (k, f, n) in enumerate(
    [
        (
            "Operating case",
            "Assumptions!B5",
            "Change Assumptions B5 to select Bear, Base or Bull.",
        ),
        (
            "Market price • INR",
            "Market!B5",
            "Reference includes market expectations for Nagarro.",
        ),
        (
            "Growth DCF • INR",
            "DCF!B19",
            "Standalone value includes gross placement cash.",
        ),
        ("Exit DCF • INR", "DCF!C19", "Exit multiple applied to FY31 EBITDA."),
        (
            "Relative to market",
            "DCF!B20",
            "Standalone gap. The market also prices future deals.",
        ),
        ("WACC", "WACC!B11", "60 months of returns against Nifty BeES."),
        (
            "Implied FY28 growth",
            "Reverse!C32",
            "Required before segment spreads, with other assumptions fixed.",
        ),
        (
            "Median peer EV / EBITDA",
            "Peers!H21",
            "Eight listed peers. Mixed business profiles.",
        ),
        (
            "First-year EPS change",
            "Merger!B24",
            "Illustrative full purchase of Nagarro.",
        ),
        (
            "EBIT synergy gap • crore",
            "Merger!B33",
            "Year-one hurdle less modelled synergies.",
        ),
        (
            "Model checks requiring review",
            'COUNTIF(Checks!D5:D44,"REVIEW")',
            "Open Checks for residuals and rounding tolerance.",
        ),
    ],
    5,
):
    row(
        i,
        [k, "=" + f, n],
        [num, pct if i in [9, 10, 11, 13] else mult if i == 12 else num],
    )
for j, (sheet, title) in enumerate(
    [
        ("Forecast", "Revenue by vertical • INR crore"),
        ("Simulation", "Simulated prices • counts by lower bound"),
    ]
):
    chart = book.add_chart(
        {"type": "column", "subtype": "stacked"} if j == 0 else {"type": "column"}
    )
    for k in range(3 if j == 0 else 1):
        chart.add_series(
            {
                "name": f"=Forecast!$A${k + 5}" if not j else "Draws",
                "categories": "=Forecast!$B$4:$F$4"
                if not j
                else f"=Simulation!$A$17:$A${16 + len(h)}",
                "values": f"=Forecast!$B${k + 5}:$F${k + 5}"
                if not j
                else f"=Simulation!$C$17:$C${16 + len(h)}",
                "fill": {"color": [teal, navy, "#E1A954"][k]},
                "border": {"none": True},
            }
        )
    chart.set_size({"width": 800, "height": 290})
    chart.set_title({"name": title})
    chart.set_legend({"position": "bottom"} if not j else {"none": True})
    s.insert_chart("A" + str(17 + j * 13), chart)
s = sheets["Merger"]
header(44, ["EBIT contribution", "−10% cost", "Base cost", "+10% cost"])
for i in range(45, 50):
    put(i, 0, f"=B19*{(i - 43) * 0.25}")
    for j, q in enumerate([-0.10, 0, 0.10], 1):
        put(
            i,
            j,
            f"=(B22+(A{i}-B19-B10*({q})*Assumptions!B25)*(1-Assumptions!B10))/Assumptions!B28/B20-1",
            pct,
        )
header(52, ["Funding bridge", "INR crore", "Full ownership scenario"])
for i, (k, f, n) in enumerate(
    [
        (
            "Net target obligations",
            "B5*B7/10-B10",
            "Approximate target enterprise less equity value.",
        ),
        ("Gross cash sources", "B9+B11", "Placement and additional borrowing."),
        ("Uses", "B10", "Purchase of target equity."),
        (
            "Net debt after purchase",
            "WACC!B8-Actuals!H16+B11+B53-MAX(0,B9-B10)",
            "Accounts for target obligations and unused QIP cash.",
        ),
        (
            "First-year EBIT hurdle check",
            "(B22+(B26-B19)*(1-Assumptions!B10))/Assumptions!B28-B20",
            "EPS difference at break-even.",
        ),
        (
            "Run-rate earnings",
            "B22+B16*(1-Assumptions!B10)",
            "After one-time expense rolls off.",
        ),
        ("Combined EBITDA margin", "B28/B21", "Excludes integration cost."),
    ],
    53,
):
    row(i, [k, "=" + f, n], [num, pct if i == 59 else num])
s.set_column("C:C", 92)
s.set_column("D:D", 19)
s = sheets["Interim"]
header(28, ["Commercial measures", "Value", "Unit", "Q2 FY27 earnings call"])
for i, (k, v, n) in enumerate(
    [
        ("Total contract value", 633.5, "All bookings including renewals"),
        ("New TCV", 367.1, "New business"),
        ("Annual contract value", 481, "All bookings including renewals"),
        ("New ACV", 262.3, "New business"),
    ],
    29,
):
    row(i, [k, v, "USD m", n])
row(
    33,
    ["New share of TCV", "=B30/B29", None, "Booking volume is not recognized revenue."],
    [num, pct],
)
row(
    34,
    ["Trailing ACV / sales", "=C24/C25", None, "Directional measure only."],
    [num, mult],
)
s = sheets["Checks"]
for i, (k, f) in enumerate(
    [
        (
            "Financing sources and uses",
            "Merger!B54-Merger!B55-MAX(0,Merger!B9-Merger!B10)",
        ),
        ("Net debt bridge", "Merger!B56-Merger!B27"),
        ("Merger hurdle", "Merger!B57"),
        ("Merger grid", "Merger!C47-Merger!B24"),
        (
            "H1 earnings bridge",
            "SUM(Interim!C5:C7)-SUM(Interim!C8:C11)+Interim!C12-SUM(Interim!C13:C15)",
        ),
        ("Post-QIP market value", "WACC!B7-Market!C5"),
    ],
    39,
):
    row(
        i,
        [
            k,
            "=" + f,
            0.5 if i == 44 else 0.1 if i == 43 else 0.001,
            f'=IF(ABS(B{i})<=C{i},"PASS","REVIEW")',
        ],
        [num, "0.0000", "0.0000"],
    )
s = sheets["Simulation"]
note(
    39,
    "The simulation CSV preserves each draw. Rebuild the Python case if inputs change.",
    6,
)
book.close()
