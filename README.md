# TechVal | Persistent Systems valuation and M&A

**Abhishek Gowda A L · IIT Bombay · 17 December 2026**

[Investment memo (2 pages)](reports/Investment_Memorandum.pdf) · [Pitchbook (15 slides)](presentations/TechVal.pdf) · [Excel model](models/TechVal.xlsx) · [PowerPoint](presentations/TechVal.pptx) · [Sources](data/sources.csv)

Persistent Systems traded at **34.2× trailing EV/EBITDA**, versus **13.4×** for eight listed peers. This independent case study asks what growth would justify that premium and how much the proposed Nagarro combination would need to earn to protect first-year earnings per share.

## What the price implies

At the **₹6,195** close, a standalone reverse DCF requires **53.1% FY28 revenue growth** before segment adjustments under the base assumptions. The operating forecast starts at 16%. The gap is sensitive to the duration of rapid growth and the value investors assign to the acquisition.

![Standalone DCF and peer valuation ranges against the market price in INR per share](charts/football.png)

| Scenario | Perpetual growth DCF | 16× exit DCF | FY28 growth needed to match the close |
| --- | ---: | ---: | ---: |
| Bear | ₹1,644 | ₹2,968 | 68.0% |
| Base | ₹2,487 | ₹4,237 | 53.1% |
| Bull | ₹3,756 | ₹5,846 | 41.3% |

The base case discounts cash flows at 13.15% and assumes 5% perpetual growth. Terminal cash flows contribute 77% of enterprise value. Both DCF methods include gross placement cash and the post-issue share count. The acquisition is modelled separately.

## Can the Nagarro deal preserve EPS?

Under an illustrative 100% purchase, ₹108 per euro and an 8.5% borrowing rate, first-year EPS falls **2.2%**. Once ₹150 crore of integration costs roll off, run-rate EPS rises **3.8%**.

| First-year EBIT bridge | ₹ crore |
| --- | ---: |
| Savings at 2% of target sales | 216 |
| Contribution from cross-selling | 81 |
| Total modelled benefit | **297** |
| Benefit needed for EPS parity | **351** |
| Additional benefit needed | **54** |

The diligence priority is to verify which accounts can support ₹270 crore in incremental sales and which costs can be removed without losing delivery capacity. The [memo](reports/Investment_Memorandum.pdf) sets out the questions for management.

## Explore the model

1. Download [TechVal.xlsx](models/TechVal.xlsx) and open **Dashboard**. Change **Assumptions → B5** to Bear, Base or Bull. The 19-sheet workbook recalculates the financial statements, DCF and implied growth.
2. Trace reported H1 FY27 results through **Interim → Forecast → DCF**. Only the remaining 104 days enter the first discounted cash flow.
3. Inspect **Peers** and **Deals**. Eight transactions were screened. Only Nagarro and Encora had usable EV and revenue figures, and their revenue periods differ.
4. Stress the purchase price and recurring savings in **Merger**. Review **Checks** for 40 reconciliations per scenario.
5. Explore the [10,000 simulation draws](data/simulations.csv) or query the [SQLite database](data/techval.db). The simulated distribution is a fixed Python snapshot.

![Monte Carlo valuation distribution with the median and December close marked](charts/simulation.png)

## Verification

Excel and the [independent Python calculation](src/analysis.py) agree within ₹0.01 per share for both DCF methods across all three operating cases. The [verification script](tests/verify.py) also checks the reverse solve, workbook errors, source links, simulation percentiles and document page counts.

## Data and model boundaries

- The source register lists issuer documents and the pages used for key events. CSV snapshots preserve the 17 December closing prices, September trailing fundamentals, March fiscal years and November 2021–November 2026 adjusted monthly prices. Live URLs will roll forward. The model uses consolidated Stock Analysis data for historical statements and market-wide Screener operating profit for peer multiples. Definitions differ on unusual costs. Tata Elxsi uses standalone figures. The historical series is vendor-standardized, with issuer cross-checks for the interim and FY26 figures. It has not been independently audited line by line.
- Monetary values are INR crore except where labelled. Convert INR millions by dividing by ten. For the two USD reporters, use the ratio of September INR assets to USD assets for balance-sheet translation. Debt includes leases. Enterprise value adds minority interests and debt and deducts cash and short investments. The equity bridge excludes long investments and carries September net cash forward plus gross QIP proceeds. The model uses post-placement basic shares, excludes issuance fees and assumes no further dilution.
- Growth by vertical uses actual H1 and like-for-like H2 growth. The expense schedule targets EBITDA margin. Other operating expenses absorb the balance. Operating working capital excludes liquid balances and current lease debt. Debt and other long-term assets and liabilities stay fixed. Gross investment includes replacement spending. The independent headcount check uses period-end staff as a proxy.
- The beta uses Nifty BeES as a market proxy. The 7.229% sovereign rate is observed. The 5.5% equity premium, 8.5% debt cost, 24% tax rate, perpetual rate and 16× exit multiple are assumptions. Forecast cash flows use period-end discounting. Terminal working capital grows at the steady-state rate. The historical cash-flow reconciliation includes separately disclosed miscellaneous adjustments.
- Monte Carlo uses 10,000 independent triangular draws with seed 624. The 5th, median and 95th percentiles are ₹1,812, ₹2,640 and ₹4,183. Eighteen draws exceed the close. These are conditional model frequencies. The peer regression has eight observations, two predictors and an intercept. Its R² of 0.18 makes it exploratory.
- Nagarro is a separate 100% ownership stress test. The 94.04% tender or secured figure is distinct from final settlement. The analysis combines September trailing Persistent earnings with Nagarro calendar 2025, uses a rounded €1.1 billion equity cost, and excludes purchase accounting, minority rights, fees, hedging and lost cash interest. No pro forma balance sheet is asserted. Actual consideration, timing and financing can change the result.

## Reproduce the dated case

The delivered files open independently. For a clean rebuild use a copy of the repository on Windows with Python 3.12, PowerShell 7, Arial and Georgia fonts and desktop Excel and PowerPoint. Close the project files before running. Excel populates formula caches and PowerPoint exports the slides to PDF.

~~~powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
./build.ps1
~~~

For verification alone run `python tests/verify.py`. The independent Python model checks both DCF methods and reverse prices within ₹0.01 in all three cases. Source snapshots, scenario outputs and simulation draws are also available in SQLite. Example query:

~~~sql
SELECT Company, ROUND(100.0 * PAT / Sales, 1) AS net_margin_pct
FROM market ORDER BY net_margin_pct DESC;
~~~

This is a dated research package. Rebuilding reproduces the snapshot. A new valuation date requires refreshing filings, prices, deal status, analyst assumptions and narrative figures. The presentation text and memo are written for this date. Scenario changes in Excel do not rewrite those documents.

