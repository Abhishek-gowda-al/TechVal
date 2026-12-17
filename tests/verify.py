"""Run from repository root after Excel recalculation."""

from pathlib import Path
import sys

sys.path.insert(0, str(Path("src").resolve()))
from analysis import *
import openpyxl, pypdfium2
from pptx import Presentation

book = openpyxl.load_workbook("models/TechVal.xlsx", data_only=True)
assert len(book.sheetnames) == 19
assert len(book["Dashboard"]._charts) == 2
assert all(c.data_type != "e" for s in book for r in s for c in r)
assert all(book["Checks"][f"D{r}"].value == "PASS" for r in range(5, 45))
assert book["Assumptions"]["B5"].value == "Base"
assert len([r for r in book["Sources"]["D"] if r.hyperlink]) == len(read("sources")) - 1
by_case = {r[0]: list(map(float, r[1:])) for r in read("cases")[1:]}
for name, (h, g, m, t) in zip(["Bear", "Base", "Bull"], cases):
    dcf, exit_val, reverse, flags = by_case[name]
    assert flags == 0
    assert abs(value(g, m, wacc, t, h) - dcf) < 0.01
    assert abs(value(g, m, wacc, t, h, 16) - exit_val) < 0.01
    assert abs(value(reverse, m, wacc, t, h) - price) < 0.01
assert abs(solve() - book["Reverse"]["C32"].value) < 0.000001
assert abs(book["DCF"]["B19"].value - value()) < 0.01
assert abs(book["Merger"]["B33"].value - 54.484993) < 0.001
samples = np.loadtxt("data/simulations.csv", delimiter=",", skiprows=1)
assert samples.shape == (10000, 6) and np.isfinite(samples).all()
assert np.all(samples[:, 2] > samples[:, 3])
for i, p in enumerate([5, 50, 95], 11):
    assert (
        abs(np.percentile(samples[:, -1], p) - book["Simulation"][f"B{i}"].value) < 0.01
    )
assert len(Presentation("presentations/TechVal.pptx").slides) == 15
for file, n in [
    ("presentations/TechVal.pdf", 15),
    ("reports/Investment_Memorandum.pdf", 2),
]:
    doc = pypdfium2.PdfDocument(file)
    assert len(doc) == n
    for page in doc:
        assert len(page.get_textpage().get_text_bounded()) > 100
with sqlite3.connect("data/techval.db") as db:
    assert db.execute("SELECT COUNT(*) FROM simulations").fetchone()[0] == 10000
print(
    "PASS | 19 sheets, 40 checks x 3 cases, 2 DCF methods and reverse solve, 10,000 draws, 15 slides and 2 memo pages."
)
