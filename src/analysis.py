"""Independent nominal INR valuation. Run from the repository root."""

import csv, json, sqlite3
from pathlib import Path
import numpy as np


def read(name):
    with open("data/" + name + ".csv", encoding="utf-8-sig") as f:
        return list(csv.reader(f))


history = read("history")
market = read("market")
prices = read("prices")
quotes = np.array(prices[1:])[:, 1:].astype(float)
ret = quotes[1:] / quotes[:-1] - 1
beta = np.polyfit(ret[:, 1], ret[:, 0], 1)[0]
shares = 16.5833981
net = 2281.8 - 575.2 + 4264.609
price = float(market[1][1])
weight = 575.2 / (shares * price + 575.2)
wacc = (0.07229 + beta * 0.055) * (1 - weight) + 0.085 * 0.76 * weight
stub = 104 / 365
cases = [
    (0.12, 0.10, 0.158, 0.04),
    (0.21, 0.16, 0.185, 0.05),
    (0.29, 0.22, 0.209, 0.06),
]
# H2 FY26 segment bases from FY26 annual sales less prior YTD.
h1 = np.array([3034.6, 2189.1, 3743.5])
fy26 = np.array([5093.3, 3772.2, 5883])
offset = np.array([0.01, -0.02, 0.0])


def value(
    growth=0.16, margin=0.185, discount=wacc, terminal=0.05, h2=0.21, exit_multiple=None
):
    segments = h1 + (fy26 - prior) * (1 + h2 + offset)
    revenue = segments.sum()
    if np.ndim(growth):
        segments = segments[:, None]
    wc = 7696.1 - 2281.8 - 3802.6 + 216.1
    pv = 0
    for i in range(5):
        if i:
            segments = segments * (
                1
                + growth
                + (offset[:, None] if np.ndim(growth) else offset)
                - (i - 1) * 0.012
            )
            revenue = segments.sum(axis=0)
        sales = revenue if i else revenue - h1.sum()
        ebitda = sales * (margin + 0.002 * min(i, 3))
        reinvest = sales * 0.032
        da = sales * 0.029
        next_wc = revenue * 0.115
        fcff = (ebitda - da) * 0.76 + da - reinvest - (next_wc - wc)
        old_wc = wc
        wc = next_wc
        pv += fcff * (1 if i else 104 / 182) / (1 + discount) ** (i + stub)
    tv = (
        ((fcff + next_wc - old_wc) * (1 + terminal) - next_wc * terminal)
        / (discount - terminal)
        if exit_multiple is None
        else ebitda * exit_multiple
    )
    return (pv + tv / (1 + discount) ** (4 + stub) + net) / shares


prior = np.array([float(x[1]) for x in read("interim")[1:4]])


def solve():
    lo, hi = -0.05, 0.95
    for _ in range(60):
        mid = (lo + hi) / 2
        if value(growth=mid) < price:
            lo = mid
        else:
            hi = mid
    return mid


def simulate():
    rng = np.random.default_rng(624)
    growth, margin, discount, terminal, working = [
        rng.triangular(*v, 10000)
        for v in [
            (0.06, 0.16, 0.32),
            (0.14, 0.185, 0.24),
            (0.095, wacc, 0.165),
            (0.03, 0.05, 0.065),
            (0.085, 0.115, 0.16),
        ]
    ]
    # Model the change in operating capital exactly as in the deterministic case.
    base = value(growth, margin, discount, terminal)
    segments = h1 + (fy26 - prior) * (1.21 + offset)
    segments = segments[:, None]
    delta = 0
    prior_delta = 0
    for i in range(5):
        if i:
            segments = segments * (1 + growth + offset[:, None] - (i - 1) * 0.012)
        next_delta = segments.sum(axis=0) * (working - 0.115)
        delta += (
            (next_delta - prior_delta)
            * (1 if i else 104 / 182)
            / (1 + discount) ** (i + stub)
        )
        if i == 4:
            delta += (
                next_delta
                * terminal
                / (discount - terminal)
                / (1 + discount) ** (i + stub)
            )
        prior_delta = next_delta
    result = base - delta / shares
    np.savetxt(
        "data/simulations.csv",
        np.column_stack([growth, margin, discount, terminal, working, result]),
        delimiter=",",
        header="Growth,Margin,WACC,Terminal,NWC,INR",
        comments="",
        fmt="%.9f",
    )
    print(
        "P05/50/95, above spot",
        np.percentile(result, [5, 50, 95]),
        np.mean(result > price),
    )
    return result


def is_number(x):
    try:
        float(x)
    except ValueError:
        return False
    return True


if __name__ == "__main__":
    print("Beta, WACC, DCF, reverse", beta, wacc, value(), solve())
    simulate()
    with sqlite3.connect("data/techval.db") as db:
        for f in Path("data").glob("*.csv"):
            rows = read(f.stem)
            db.execute(f'DROP TABLE IF EXISTS "{f.stem}"')
            fields = ", ".join(
                '"'
                + s
                + '" '
                + ("REAL" if all(is_number(x) for x in col if x) else "TEXT")
                for s, col in zip(rows[0], zip(*rows[1:]))
            )
            db.execute(f'CREATE TABLE "{f.stem}" ({fields})')
            db.executemany(
                f'INSERT INTO "{f.stem}" VALUES ({",".join("?" * len(rows[0]))})',
                rows[1:],
            )
