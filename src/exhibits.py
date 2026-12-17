"""Render the quantitative exhibits from the recalculated workbook."""

import numpy as np
import openpyxl
from reportlab.pdfgen.canvas import Canvas
from reportlab.lib.colors import HexColor
from pathlib import Path
import pypdfium2 as pdf
import io, csv

wb = openpyxl.load_workbook("models/TechVal.xlsx", data_only=True)


def get(sheet, cell):
    return wb[sheet][cell].value


def records(sheet, start, end):
    return list(wb[sheet].values)[start - 1 : end]


def series(sheet, row):
    return list(wb[sheet].values)[row - 1][1:6]


navy = "#10304A"
teal = "#007D76"
gold = "#B25721"
gray = "#466074"
light = "#DFE8ED"


def new():
    global buf, cv
    buf = io.BytesIO()
    cv = Canvas(buf, pagesize=(720, 390))


def txt(x, y, s, size=14, col=navy, bold=False, align="left"):
    cv.setFillColor(HexColor(col))
    cv.setFont("Helvetica-Bold" if bold else "Helvetica", size)
    {
        "left": cv.drawString,
        "right": cv.drawRightString,
        "center": cv.drawCentredString,
    }[align](x, y, str(s))


def line(x, y, a, b, color=light, w=1):
    cv.setStrokeColor(HexColor(color))
    cv.setLineWidth(w)
    cv.line(x, y, a, b)


def save(name):
    cv.save()
    doc = pdf.PdfDocument(buf.getvalue())
    doc[0].render(scale=2.2).to_pil().save("charts/" + name + ".png")


def bars(name, labels, values, unit="", highlight=0):
    new()
    for i, (label, v) in enumerate(zip(labels, values)):
        y = 350 - i * (303 / max(1, len(labels) - 1))
        x = 158 + 458 * v / max(values)
        col = teal if i == highlight else navy
        txt(144, y - 5, label, 15, col, True, "right")
        line(158, y, 620, y, light, 18)
        line(158, y, x, y, col, 18)
        txt(x + 10, y - 5, f"{v:,.1f}" + unit, 15, col, True)
    save(name)


peers = records("Peers", 5, 13)
market = records("Market", 5, 13)


def exhibits():
    order = sorted(peers, key=lambda r: r[7], reverse=True)
    bars("multiples", [r[0] for r in order], [r[7] for r in order], "x")
    bars("verticals", ["Software", "Banking", "Healthcare"], [6833.3, 5752.2, 4215.8])
    bars(
        "screen",
        [r[0] for r in records("Screening", 6, 10)],
        [r[7] for r in records("Screening", 6, 10)],
        "/5",
    )
    bars(
        "hurdle",
        ["Before costs", "Modelled", "Year one"],
        [get("Merger", "B34"), get("Merger", "B19"), get("Merger", "B26")],
        "",
        1,
    )
    new()
    for i in range(5):
        y = 44 + 72 * i
        line(45, y, 700, y)
        txt(38, y - 4, str(8 * i) + "k", 12, gray, False, "right")
    for i, r in enumerate(
        list(wb["Actuals"].values)[4][2:7] + tuple(series("Forecast", 8))
    ):
        x = 80 + i * 64
        col = teal if i >= 5 else navy
        line(x, 44, x, 44 + r * 0.009, col, 40)
        txt(x, 53 + r * 0.009, f"{r / 1000:.1f}", 13, col, True, "center")
        txt(
            x,
            20,
            "FY" + str(22 + i) + ("E" if i >= 5 else ""),
            12,
            gray,
            False,
            "center",
        )
    save("revenue")
    new()
    for i in range(6):
        y = 40 + i * 62
        line(45, y, 695, y)
        txt(38, y - 5, str(5 + i * 6) + "x", 12, gray, False, "right")
        txt(45 + i * 124, 17, str(i * 6) + "%", 12, gray, False, "center")
    xx = np.array([[1, r[9], r[10]] for r in peers[1:]])
    yy = np.array([r[7] for r in peers[1:]])
    coef = np.linalg.lstsq(xx, yy, rcond=None)[0]
    pred = xx @ coef
    out = [
        [
            "Intercept",
            "CAGR coefficient",
            "Margin coefficient",
            "R squared",
            "Persistent model multiple",
        ],
        [
            *coef,
            1 - np.sum((yy - pred) ** 2) / np.sum((yy - yy.mean()) ** 2),
            np.dot([1, *peers[0][9:11]], coef),
        ],
    ]
    with open("data/regression.csv", "w", newline="") as f:
        csv.writer(f).writerows(out)
    offsets = [
        (-117, 0),
        (-92, 2),
        (-10, 14),
        (9, 2),
        (8, 11),
        (-72, 5),
        (8, -10),
        (-38, -16),
        (10, -14),
    ]
    for i, r in enumerate(peers):
        x = 45 + 2066.66 * r[9]
        y = 40 + (r[7] - 5) * 62 / 6
        col = teal if not i else navy
        cv.setFillColor(HexColor(col))
        cv.circle(x, y, 6, stroke=0, fill=1)
        txt(x + offsets[i][0], y + offsets[i][1], r[0], 12, col, True)
    save("growth")
    new()
    bounds = [
        ("Growth DCF", 1644, 3756),
        ("Exit DCF", 2968, 5846),
        ("EV / revenue", 2792, 3976),
        ("EV / EBITDA", 2515, 3296),
        ("P/E", 2204, 3284),
    ]
    for i, (k, lo, hi) in enumerate(bounds):
        y = 335 - 63 * i
        txt(5, y - 5, k, 15, navy, True)
        a, b = [145 + v * 0.083 for v in [lo, hi]]
        line(a, y, b, y, teal if i < 2 else navy, 15)
        txt(a - 5, y - 5, f"{lo:,}", 13, gray, False, "right")
        txt(b + 5, y - 5, f"{hi:,}", 13)
    line(659, 55, 659, 352, gold, 2)
    txt(658, 362, "Spot 6,195", 13, gold, True, "center")
    txt(
        5,
        16,
        "DCF ranges use bear and bull cases. Peer ranges use the 25th and 75th percentiles.",
        14,
        gray,
    )
    save("football")
    new()
    a = np.loadtxt("data/simulations.csv", delimiter=",", skiprows=1)[:, -1]
    counts, edges = np.histogram(a, bins=np.arange(0, 9001, 250))
    for i, v in enumerate(counts):
        x = 36 + 18 * i
        line(x, 40, x, 40 + 270 * v / counts.max(), teal, 15)
    for i in range(5):
        txt(27 + i * 144, 15, f"{i * 2000:,}", 13, gray)
    for v, k in [(np.median(a), "Median 2,640"), (6195, "Close 6,195")]:
        x = 27 + v * 0.072
        line(x, 40, x, 340, gold, 2)
        txt(x, 351, k, 14, gold, True, "center")
    txt(691, 14, "INR", 12, gray)
    save("simulation")
    for idx, kind in enumerate(["margin", "size"]):
        new()
        for i, r in enumerate(peers):
            x = 170 + 490 * r[9] / 0.30
            y = 352 - i * 39
            txt(0, y - 5, r[0], 13, navy, True)
            val = r[10] if idx == 0 else market[i][2]
            txt(
                145,
                y - 5,
                f"{val:.1%}" if idx == 0 else f"{val:,.0f}",
                13,
                gray,
                False,
                "right",
            )
            line(170, y, x, y, teal if i == 0 else navy, 13)
            txt(x + 8, y - 4, f"{r[9]:.1%}", 13)
        save(kind)


if __name__ == "__main__":
    exhibits()
