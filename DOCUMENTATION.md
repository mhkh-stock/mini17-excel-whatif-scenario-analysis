# Mini #17 — Excel What-If & Scenario Analysis Pack — Full Documentation

I am Muhammad Hashir. I built this project as the Excel What-If pack in my minis library. One pricing
model, then all four of Excel's What-If tools aimed at it: a one-variable data table, a two-variable
data table, three named scenarios, and a Goal Seek walkthrough, plus a break-even calculation that
cross-checks the Goal Seek answer.

All data in this project is SAMPLE / DEMO data. The shop, Noor Electronics, is fictional. The product,
the prices, and the volumes are invented for teaching. I do not claim any of it as real client data or
real business data.

## 1. Overview

Earlier Excel minis built trackers and formulas. This pack makes a decision. The shop sells one
product here: SoundBuds Pro wireless earbuds, sold online in Pakistan. The question is simple. What
price should the shop charge, and what happens to monthly profit when price, cost, volume, or fixed
costs move?

The whole pack hangs on one formula:

```text
Monthly profit = (unit price - unit cost) x volume - fixed costs
```

Base case: price PKR 4,500, cost PKR 2,700, volume 1,200 units a month, fixed costs PKR 1,500,000 a
month. Contribution is PKR 1,800 per unit. Monthly profit is PKR 660,000.

The deliverable is a workbook with 7 sheets and 2 charts. Every derived cell is a live formula. No
total is typed in by hand. Change a blue input cell on the model sheet and the whole workbook
recalculates.

The headline numbers are:

| Measure | Value |
|---|---|
| Base monthly profit | PKR 660,000 |
| Base revenue / variable cost / contribution | PKR 5,400,000 / 3,240,000 / 2,160,000 |
| Contribution per unit | PKR 1,800 |
| Break-even units | 833.33 exact, 834 whole units |
| Break-even revenue | PKR 3,750,000 exact, PKR 3,753,000 at whole units |
| Break-even price | PKR 3,950 |
| Margin of safety | 366.67 units, 30.56% |
| Goal Seek price for PKR 1,000,000 profit | PKR 4,783.33 |
| Scenario profit: Pessimistic / Base / Optimistic | PKR -610,000 / 660,000 / 2,350,000 |
| Workbook sheets | 7, with 2 charts |
| Verification checks | 186, all passing |

The workbook is built by Python with openpyxl, from one inputs file. The checks recompute every
workbook number independently in Python, confirm every derived cell is a live formula, and recalculate
the workbook in LibreOffice to compare actual values. A walkthrough document gives the exact Excel
steps for each technique, so a reader can rebuild any of them on their own numbers.

Two honest Excel notes run through the pack. Native Excel Data Table array formulas are documented,
not shipped, because LibreOffice cannot recalculate them. The shipped grids are explicit live formulas
computing exactly what a Data Table computes. And three newer functions are written with the `_xlfn.`
prefix the file format requires. Section 12 explains both in full.

## 2. Business problem

A pricing decision is never one number. A manager asks a family of questions:

- What is the profit at today's price, cost, volume, and fixed costs?
- If I change only the price, what happens to profit at each price I might try?
- What if price and volume move together? Where is the loss region, and where is the safe region?
- What does the whole business look like in a bad world, a normal world, and a good world, when
  several inputs move at once?
- I need PKR 1,000,000 monthly profit. What price gets me there?
- How much must the shop sell just to not lose money? How much cushion is there before losses start?

Each question needs a different tool. Answering all of them by typing new inputs into one model and
writing down results is slow and error-prone. One typed-over total and the model lies from then on.

Excel has four What-If tools for exactly this family: Data Table for one or two inputs swept over a
grid, Scenario Manager for named bundles of inputs, and Goal Seek for working backwards from a target.
Break-even analysis is the floor under all of them.

So the problem I set myself was this. Build one clean pricing model. Aim all four tools at it, plus
break-even. Keep every number a live formula. Then prove every number independently, so the workbook
is not just plausible, it is verified.

## 3. What it delivers

The project delivers a 7-sheet workbook, a walkthrough guide, four verified CSV tables, a verification
summary, and the Python builder and checker that produce them.

| Sheet | Technique | What it answers |
|---|---|---|
| `Cover` | Summary | The question, the sheet map, and four headline answers as live formulas |
| `1_Model` | Pricing model | What is the profit at today's inputs? |
| `2_DataTable_1Var` | One-variable data table | Profit at 11 prices, volume held at base |
| `3_DataTable_2Var` | Two-variable data table | Profit at 6 prices by 5 volumes, 30 cells |
| `4_Scenarios` | Scenarios and summary | The business in a bad, normal, and good world |
| `5_GoalSeek` | Goal Seek | What price hits a PKR 1,000,000 profit? |
| `6_BreakEven` | Break-even | How much must the shop sell to not lose money? |

Headline answers, all verified:

- Base monthly profit is PKR 660,000, on revenue of PKR 5,400,000.
- The one-variable table runs from PKR -540,000 at a PKR 3,500 price to PKR 2,460,000 at PKR 6,000.
  Profit turns positive at PKR 4,000, the first table price above the PKR 3,950 break-even price.
- The two-variable table runs from PKR -860,000 in the worst cell to PKR 3,780,000 in the best.
  Twenty-two of 30 cells make a profit.
- Scenarios span PKR 2,960,000, from losing PKR 610,000 to making PKR 2,350,000.
- The Goal Seek price for PKR 1,000,000 profit is PKR 4,783.33. Profit at that price is exactly
  PKR 1,000,000.
- Break-even is 833.33 units, so 834 whole units. The margin of safety is 366.67 units, 30.56% of
  base volume.

The workbook carries 2 charts: a line chart of profit against price on the one-variable sheet, and a
column chart of profit by scenario. The two-variable grid is colour-scaled from red for losses to
green for profits.

## 4. Data

The data is SAMPLE / DEMO data. There is one source file: `data/inputs.csv`. It is the single source
of truth for every number. The builder reads this file and nothing else. The checker reads the same
file and recomputes independently. The two can never drift apart, because both start from the same
26 values.

The dictionary is in `data/README.md`. The inputs are:

### Model inputs

| Key | Meaning | Value |
|---|---|---|
| `model_unit_price_pkr` | Base selling price per unit | PKR 4,500 |
| `model_unit_cost_pkr` | Base cost per unit | PKR 2,700 |
| `model_volume_units` | Base sales volume | 1,200 units a month |
| `model_fixed_costs_pkr` | Rent, salaries, ads | PKR 1,500,000 a month |

### Data-table axes

| Key | Meaning | Value |
|---|---|---|
| `table1_price_first` / `_step` / `_count` | One-variable prices | PKR 3,500 to 6,000, step 250, 11 values |
| `table2_price_first` / `_step` / `_count` | Two-variable price axis | PKR 3,500 to 6,000, step 500, 6 values |
| `table2_volume_first` / `_step` / `_count` | Two-variable volume axis | 800 to 1,600, step 200, 5 values |

### Goal Seek target and scenarios

| Key | Meaning | Value |
|---|---|---|
| `goalseek_target_profit_pkr` | Target monthly profit | PKR 1,000,000 |
| `scenario_pessimistic_*` | Price 4,000, cost 2,900, volume 900, fixed 1,600,000 | Profit PKR -610,000 |
| `scenario_base_*` | The model inputs above | Profit PKR 660,000 |
| `scenario_optimistic_*` | Price 5,000, cost 2,500, volume 1,500, fixed 1,400,000 | Profit PKR 2,350,000 |

The numbers were chosen to teach, not to look round. Break-even is 833.33 units, deliberately not a
round number, so the workbook must show the exact value and the whole-unit value separately. The Goal
Seek answer, PKR 4,783.33, is also not round, so it has to be verified, not guessed. The Pessimistic
scenario deliberately loses money. A scenario pack that only shows good news teaches nothing.

Everything is monthly. There is one product. There is no demand curve: volume does not fall as price
rises unless the reader changes it. Section 12 states that limit plainly.

## 5. Architecture / pipeline

The pipeline is small. One inputs file feeds a builder and an independent checker.

```text
data/inputs.csv
      |
      +--> src/build_workbook.py --> outputs/excel_whatif_scenario_analysis_SAMPLE.xlsx
      |
      +--> src/checks.py --------> recompute in Python
                                   + formula checks (openpyxl)
                                   + value checks (LibreOffice recalc)
                                   + outputs/*.csv and outputs/SUMMARY.md
```

`src/build_workbook.py` reads `data/inputs.csv`, builds the 7 sheets with openpyxl, and saves the
workbook. Inputs are typed values, in blue cells. Every derived cell is a formula string. Charts,
number formats, freeze panes, conditional formatting, and fit-to-page settings are set in code.

`src/checks.py` verifies the workbook three ways:

1. It recomputes every expected number in Python from `data/inputs.csv`, using the same profit
   formula the model teaches.
2. It opens the workbook with openpyxl and checks, cell by cell, that every derived cell holds a live
   formula, not a typed total. It also checks the 7 sheets exist, the Cover carries the SAMPLE label,
   and the four model inputs hold the input-file values as values, not formulas.
3. It recalculates the workbook in LibreOffice, headless, and compares the calculated values against
   the Python recomputation. It also scans every cell of the recalculated workbook for error values.

Then it writes the four verified CSVs and `outputs/SUMMARY.md`, prints the check count, and exits 0
only when every check passes. If LibreOffice is not installed, the value checks are meant to be
skipped and reported as skipped, not faked. Section 12 notes a rough edge in that path.

The model sheet's cell addresses are defined once in the builder. Every other sheet references those
addresses. There is one place to change if the model layout ever moves.

## 6. Database design

There is no database in this project. The design that matters is the workbook design: where inputs
live, where formulas live, and how sheets reference each other. I use this section for that design,
because it plays the same role a schema plays in a database project.

### One model, one answer cell

The `1_Model` sheet holds four blue input cells: price in B5, cost in B6, volume in B7, fixed costs
in B8. Results sit below: revenue B11, variable cost B12, contribution B13, contribution per unit B14,
fixed costs B15, monthly profit B16, profit margin B17, and contribution margin B18.

Monthly profit, B16, is the answer cell. Every What-If technique needs one cell that is the answer.
Data Table sweeps inputs and reads it. Scenario Manager reports it. Goal Seek sets it to a target.
If a reader cannot point at the answer cell, none of the four techniques has anything to work on.

### Inputs are values, results are formulas

This is the workbook's core rule. Typed numbers appear only where they are inputs: the four model
inputs, the table axes, the scenario input rows, and the Goal Seek target. Every other number is a
formula. The checker enforces the rule cell by cell. A typed-over total would fail the suite.

### How the sheets reference the model

- The Cover headline cells are formulas reading the model, break-even, Goal Seek, and scenario
  sheets. The Cover cannot drift from the sheets it summarises.
- One-variable profit cells reference the price in their own row, and cost, volume, and fixed costs
  from the model sheet. Change the model cost and the whole curve moves.
- Two-variable cells reference their row price, their column volume, and model cost and fixed costs.
- Scenario profit cells compute from their own scenario row. Scenarios are self-contained bundles.
  The Base scenario repeats the model inputs, and its profit equals the model profit. The checker
  asserts that agreement.
- Goal Seek and break-even cells reference model cost, volume, fixed costs, and price. Their answers
  stay true if the inputs change.

### Formats and reading aids

Money cells use a thousands format. Prices that can carry decimals use two decimals. Margins and the
margin of safety use a percent format. Input cells are blue and bold. Section headers are shaded.
The data-table sheets freeze panes so axes stay visible. Each sheet ends with a short reading note in
plain words. Each sheet is set to fit to page for printing.

## 7. Transformation & analysis logic

This section explains each sheet. The order matches the workbook. For each one I state the technique,
how it is built, and what it found. `docs/WALKTHROUGH.md` gives the exact Excel click-steps for
rebuilding each technique natively.

### Cover

The Cover states the question: what price should Noor Electronics charge for its SoundBuds Pro
earbuds? It maps the six working sheets. It shows four headline answers as live formulas: base
monthly profit PKR 660,000, break-even units 833.33, Goal Seek price PKR 4,783.33, and best scenario
profit PKR 2,350,000. The SAMPLE label is on the Cover, in the second row. The checker asserts it is
there.

### Sheet 1 — Pricing model

Revenue is price times volume: PKR 4,500 times 1,200 is PKR 5,400,000. Variable cost is cost times
volume: PKR 2,700 times 1,200 is PKR 3,240,000. Contribution is the difference, PKR 2,160,000, which
is PKR 1,800 per unit. Minus fixed costs of PKR 1,500,000 gives monthly profit of PKR 660,000.

Profit margin is profit over revenue: 12.22%. Contribution margin is contribution per unit over
price: 40.00%. Both are formulas. The reading note says it in one line: at PKR 4,500 the shop keeps
PKR 1,800 per earbud, and 1,200 earbuds cover the fixed costs and leave PKR 660,000.

### Sheet 2 — One-variable data table

Profit at 11 prices, from PKR 3,500 to PKR 6,000 in steps of PKR 250. Volume is held at the base
1,200 units. Cost and fixed costs come from the model sheet.

Each PKR 250 price step adds PKR 300,000 of profit, because 250 times 1,200 units is 300,000. The
table is a straight line, and the line chart shows it:

| Unit price (PKR) | Monthly profit (PKR) |
|---|---|
| 3,500 | -540,000 |
| 3,750 | -240,000 |
| 4,000 | 60,000 |
| 4,250 | 360,000 |
| 4,500 | 660,000 |
| 4,750 | 960,000 |
| 5,000 | 1,260,000 |
| 5,250 | 1,560,000 |
| 5,500 | 1,860,000 |
| 5,750 | 2,160,000 |
| 6,000 | 2,460,000 |

Profit turns positive at PKR 4,000. That is the first table price above the PKR 3,950 break-even
price. The base price row, PKR 4,500, returns the model profit, PKR 660,000.

The answers block under the table uses the functions that make a table useful instead of just long.
`MAX` and `MIN` give the highest and lowest profit, PKR 2,460,000 and PKR -540,000. `MINIFS` finds
the first price with profit at or above zero: PKR 4,000. `MAXIFS` finds the highest profit at prices
of PKR 4,500 or more: PKR 2,460,000. `AGGREGATE` repeats the largest and smallest profit, showing the
function that can ignore errors and hidden rows in harder tables.

The classic mistake with this table is reading it as a recommendation. It assumes volume stays at
1,200 at every price. In real life, higher prices usually cut volume. That is exactly why the
two-variable table exists next.

Native Excel builds this grid with a Data Table, writing `{=TABLE(,B5)}` array formulas. This workbook
ships explicit live formulas instead, for the LibreOffice reason stated in section 12. The walkthrough
gives the native steps: prices down column A, `=1_Model!B16` above the profit column, select the
block, Data, What-If Analysis, Data Table, column input cell `1_Model!$B$5`.

### Sheet 3 — Two-variable data table

Profit at 6 prices by 5 volumes. Prices run PKR 3,500 to 6,000 in steps of PKR 500. Volumes run 800
to 1,600 in steps of 200. Thirty cells. Cost and fixed costs come from the model sheet. The grid is
colour-scaled, red for losses through yellow to green for profits.

| Price \ Volume | 800 | 1,000 | 1,200 | 1,400 | 1,600 |
|---|---|---|---|---|---|
| 3,500 | -860,000 | -700,000 | -540,000 | -380,000 | -220,000 |
| 4,000 | -460,000 | -200,000 | 60,000 | 320,000 | 580,000 |
| 4,500 | -60,000 | 300,000 | 660,000 | 1,020,000 | 1,380,000 |
| 5,000 | 340,000 | 800,000 | 1,260,000 | 1,720,000 | 2,180,000 |
| 5,500 | 740,000 | 1,300,000 | 1,860,000 | 2,420,000 | 2,980,000 |
| 6,000 | 1,140,000 | 1,800,000 | 2,460,000 | 3,120,000 | 3,780,000 |

The worst cell is PKR -860,000, at price PKR 3,500 and volume 800. The best cell is PKR 3,780,000,
at price PKR 6,000 and volume 1,600. Twenty-two cells make a profit. Eight lose money. The base cell,
price PKR 4,500 and volume 1,200, returns the model profit, PKR 660,000.

At the lowest price, PKR 3,500, every volume loses money. Volume cannot save a price that is too low,
because each unit contributes only PKR 800 against PKR 1,500,000 of fixed costs. At PKR 5,000 and
above, every volume in the grid makes money. At the base price, PKR 4,500, the lowest volume still
loses PKR 60,000. Price and volume both matter, and the grid shows exactly where the border runs.

One reading note in the workbook and walkthrough says that at PKR 4,500 every volume makes money. The
grid itself shows that is not so at volume 800. The numbers are right. That sentence is wrong, and
section 12 records it for a review pass. I state the correct reading here.

The base-cell answer under the grid uses `INDEX` and `MATCH` to find the profit at the model's price
and volume inside the grid. It has an `IFERROR` fallback to the direct formula. If a reader changes
the model price or volume to a value not on the table axes, plain `INDEX` and `MATCH` would show an
error. The fallback still answers. The checker asserts the fallback is present in the formula.

Native Excel builds this grid with a two-variable Data Table: row input cell for volume, column input
cell for price. The shipped grid is explicit formulas, for the same reason as sheet 2. The walkthrough
gives the native steps.

### Sheet 4 — Scenarios

Three named futures. Each changes four inputs at once. In Excel these are Scenario Manager entries.
The sheet reproduces the Scenario Manager summary report as live formulas.

| Scenario | Price | Cost | Volume | Fixed | Profit |
|---|---|---|---|---|---|
| Pessimistic | 4,000 | 2,900 | 900 | 1,600,000 | -610,000 |
| Base | 4,500 | 2,700 | 1,200 | 1,500,000 | 660,000 |
| Optimistic | 5,000 | 2,500 | 1,500 | 1,400,000 | 2,350,000 |

All values are PKR except volume, which is units a month.

The Pessimistic world squeezes from every side. Price falls, cost rises, volume falls, fixed costs
rise. Contribution per unit drops to PKR 1,100. Nine hundred units give PKR 990,000 of contribution
against PKR 1,600,000 fixed. The shop loses PKR 610,000.

The Optimistic world helps from every side. Contribution per unit rises to PKR 2,500. Fifteen
hundred units give PKR 3,750,000 against PKR 1,400,000 fixed. Profit is PKR 2,350,000.

The summary block computes best profit, worst profit, spread, and both deltas against Base. The
spread is PKR 2,960,000. Optimistic is PKR 1,690,000 above Base. Pessimistic is PKR 1,270,000 below
Base. A column chart shows the three profits.

Scenarios bundle a judgement about the world. Data tables vary one or two inputs mechanically. A
supplier raising costs while demand falls is one scenario, not two separate tables. The walkthrough
gives the Scenario Manager steps: add each scenario with changing cells `1_Model!$B$5:$B$8`, then
Summary with result cell `1_Model!$B$16`.

### Sheet 5 — Goal Seek

Goal Seek works backwards. Instead of asking what profit a price gives, it asks what price gives a
chosen profit. The target is PKR 1,000,000 monthly profit. The set cell is monthly profit,
`1_Model!B16`. The changing cell is unit price, `1_Model!B5`.

The answer is PKR 4,783.33. That is PKR 283.33 above the base price. The answer cell is a formula, not
a typed number: price equals cost plus target plus fixed costs, divided by volume. That is the algebra
Goal Seek solves by trial, written down so the answer stays true if any input changes. A check row
recomputes profit at that price: exactly PKR 1,000,000. The difference against target is 0.

A second example sets the target to zero. The break-even price is PKR 3,950. Profit at that price is
exactly 0. This cross-checks the break-even sheet, which computes the same price independently.

Goal Seek changes one input to hit one target. It cannot optimise. It cannot move two cells at once.
It has no memory: change an input afterwards and it must be re-run. The sheet and walkthrough state
these limits. For this linear model the answer is exact. With a curved model, Goal Seek finds a
solution, not necessarily the only one.

### Sheet 6 — Break-even

Break-even is where profit is zero. Contribution covers exactly the fixed costs.

Break-even units are fixed costs divided by contribution per unit: PKR 1,500,000 divided by PKR 1,800
is 833.33 units. Whole units round up to 834, because a third of an earbud cannot be sold. At 834
units, profit is PKR 1,200. At 833 units, the shop would still lose money.

Break-even revenue is PKR 3,750,000 at exact units, and PKR 3,753,000 at 834 whole units. Break-even
price is PKR 3,950, matching the Goal Seek sheet. Margin of safety is base volume minus break-even
units: 366.67 units. As a share of base volume, that is 30.56%. Sales can fall by almost a third
before losses start.

A cross-check cell reads the model profit, PKR 660,000, so the sheet ties back to sheet 1.

Break-even is the floor under every other technique. The one-variable table says profit turns positive
at PKR 4,000. Break-even says why: the exact line is PKR 3,950, and PKR 4,000 is the first table
price above it.

## 8. Outputs

All outputs are in `outputs/`. The workbook is built by `src/build_workbook.py`. The CSVs and summary
are written by `src/checks.py` after verification. I do not edit them by hand.

| Output file | Contents |
|---|---|
| `excel_whatif_scenario_analysis_SAMPLE.xlsx` | The deliverable. 7 sheets, 2 charts, all live formulas. |
| `01_one_variable_data_table.csv` | 11 prices with verified monthly profit |
| `02_two_variable_data_table.csv` | 6 prices by 5 volumes, verified profit grid |
| `03_scenario_summary.csv` | 3 scenarios with inputs and verified profit |
| `04_goalseek_breakeven.csv` | Goal Seek and break-even measures, 10 rows |
| `SUMMARY.md` | Headline numbers, check count, and what the checks cover |

The CSV values are the Python recomputation from `data/inputs.csv`, written after the workbook values
were compared against them. Rounded values in the Goal Seek CSV are stated to two decimals: price
PKR 4,783.33, break-even units 833.33, margin of safety 366.67 units and 30.56%.

`SUMMARY.md` states the check result from the run itself: 186 passed, 0 failed, 0 skipped. Its
headline numbers are computed from the inputs in the checker, not typed.

Rebuilding the workbook produces a file with the same sheets, formulas, and values. The binary file
itself is not byte-identical between builds, because spreadsheet files carry build timestamps. The
checks verify content, not bytes. I verified a clean rebuild: delete the workbook and CSVs, rebuild,
re-check, and the CSVs and summary come back identical.

## 9. Data-quality checks

Verification lives in `src/checks.py`. There are 186 checks. All 186 pass, with 0 failed and 0
skipped, in an environment with LibreOffice available. I ran the suite as-is and from a clean copy
with outputs deleted and rebuilt. Both runs pass 186 of 186.

The checks fall into groups:

- Structure: all 7 sheets present by name. The Cover carries the SAMPLE label.
- Formula checks, cell by cell: 8 model result cells, 11 one-variable profit cells, 6 one-variable
  summary cells, 30 two-variable grid cells, 5 two-variable summary cells, 3 scenario profit cells, 5
  scenario summary cells, 5 Goal Seek cells, 8 break-even cells, and 4 Cover headline cells. Every
  one must hold a live formula.
- The two-variable base cell formula must contain `INDEX`, `MATCH`, and the `IFERROR` fallback. This
  is a regression check. Without the fallback, an off-axis model price or volume breaks the cell.
- Input checks: the four model inputs hold the input-file values, as values, not formulas.
- Recalculation: the workbook is recalculated in LibreOffice, headless, with one retry on a bad
  conversion. Every cell of every sheet is scanned for error values. There are none.
- Model values: revenue, variable cost, contribution, contribution per unit, profit, profit margin,
  and contribution margin, each against the Python recomputation. Margins are checked to a tight
  tolerance.
- One-variable values: all 11 profits, plus maximum, minimum, `MINIFS` first profitable price,
  `MAXIFS` best profit at higher prices, and both `AGGREGATE` answers.
- Two-variable values: all 30 grid profits, plus maximum, minimum, base cell, profitable cell count
  of 22, and losing cell count of 8.
- Scenario values: all 3 profits, best, worst, spread, and both deltas against Base.
- Goal Seek values: price to within a paisa, profit at that price, difference against target of 0,
  break-even price example, and profit at break-even price of 0.
- Break-even values: exact and whole units, both revenues, price, margin of safety in units and
  percent, and the cross-check profit.
- Cover values: base profit, break-even units, Goal Seek price, and best scenario profit, read from
  the recalculated Cover.
- Suite hygiene: `.gitignore` covers `*.db` with no un-ignore exception. A floor check asserts at
  least 184 checks ran, so checks can never silently go missing. A final check locks the README
  check-count claim to the real suite total. The README says 186, and the suite runs 186.

Cross-checks that agree across sheets: the Goal Seek break-even price, PKR 3,950, equals the
break-even sheet price. The two-variable base cell, PKR 660,000, equals the model profit and the Base
scenario profit. The one-variable first profitable price, PKR 4,000, is the first table price above
the break-even price.

There is no file-inventory or file-count check in this suite. Adding this DOCUMENTATION.md does not
break any check. I ran the full suite with this file present, and all 186 checks still pass.

What the checks do not do: they do not open the workbook in Microsoft Excel. Values are recalculated
in LibreOffice 24.2, and formulas are inspected with openpyxl 3.1.2. Native Excel Data Table and
Scenario Manager objects are not shipped, so they are not checked. The walkthrough steps for building
them in Excel are documentation, verified by reading, not by running Excel. I state that plainly
rather than claiming an Excel run I did not do.

## 10. How to run / reproduce

You need Python 3 and openpyxl. LibreOffice is used for the value checks.

1. Clone the repo and enter it:
   `git clone https://github.com/mhkh-stock/mini17-excel-whatif-scenario-analysis`
   then `cd mini17-excel-whatif-scenario-analysis`.
2. Install the one dependency: `pip install -r requirements.txt`. It pins openpyxl at version 3.1.2
   or compatible.
3. Build the workbook: `python3 src/build_workbook.py`. It writes
   `outputs/excel_whatif_scenario_analysis_SAMPLE.xlsx` from `data/inputs.csv`.
4. Verify: `python3 src/checks.py`. It recomputes every number, checks formulas cell by cell,
   recalculates in LibreOffice, writes the verified CSVs and summary, and prints the check count.
5. Confirm the output says 186 passed, 0 failed, and the exit code is 0. Then open the workbook and
   change a blue input cell on `1_Model`. Every sheet recalculates.

To rebuild from nothing, delete everything in `outputs/` and repeat steps 3 and 4. I verified that
path from a clean copy. The CSVs and summary return identical, and all 186 checks pass.

## 11. Results

These are the findings, stated plainly. All of them come from the verified outputs. The data is SAMPLE
data, so the findings describe the fictional shop. The techniques are the real product.

### The base business is healthy, with a real cushion

At PKR 4,500 and 1,200 units, monthly profit is PKR 660,000. Profit margin is 12.22%. Contribution
margin is 40.00%. Break-even is 834 whole units. The shop sells 1,200. Sales can fall 30.56% before
losses start. That is a comfortable cushion for one product.

### Price is the strongest lever in the model

Each PKR 250 on the price adds PKR 300,000 of monthly profit at base volume, because every unit
carries the increase. Moving from PKR 4,500 to PKR 5,000 adds PKR 600,000, almost doubling profit to
PKR 1,260,000, if volume holds. The table cannot promise volume holds. It shows what is at stake if
it does.

The Goal Seek answer puts a target in price terms. PKR 1,000,000 profit needs a price of
PKR 4,783.33, which is PKR 283.33 above base. A manager can judge that increase against the market
far more easily than judging an abstract profit target.

### The loss region is small and clearly bordered

Eight of 30 price-volume cells lose money. All five cells at PKR 3,500 lose. Three more lose at low
volume: PKR 4,000 at 800 and 1,000 units, and PKR 4,500 at 800 units. Every cell at PKR 5,000 or
above makes money, at every volume in the grid.

The border teaches the joint lesson. A low price cannot be rescued by volume in this grid. A high
price survives low volume. And the base price survives everything except the lowest volume. One
variable at a time would hide all three facts.

### The scenario spread is the real decision

Profit ranges from PKR -610,000 to PKR 2,350,000. The spread, PKR 2,960,000, is about four and a half
times the base profit. The Pessimistic world loses money even though its price, PKR 4,000, is above
the base break-even price. Higher cost, lower volume, and higher fixed costs move the break-even
point itself. Single-input tables never show that. Scenarios do.

The decision is not only which price to charge. It is which world to plan for, and how much loss the
shop can carry if the bad world arrives.

### Break-even ties the pack together

Break-even price PKR 3,950 explains the one-variable table's first profitable price. Break-even
units 833.33 explain the two-variable border: at base price, 800 units is below break-even and loses
PKR 60,000, while 1,000 units is above it and makes PKR 300,000. Goal Seek with a zero target lands
on the same price. Three techniques, one consistent floor.

## 12. Limitations & honest notes

- SAMPLE / DEMO data only. Fictional shop, invented numbers, one product, monthly figures. Findings
  describe the fictional shop. Nothing here is a market claim.
- No demand curve. The one-variable table holds volume fixed. The two-variable table varies volume
  independently of price. Real demand falls as price rises. A demand curve is the natural next step,
  and it is not part of this pack. Read the high-price cells as what-if arithmetic, not forecasts.
- Native Excel Data Tables are documented, not shipped. Excel writes `{=TABLE(...)}` array formulas.
  LibreOffice cannot recalculate them. They come back as errors, verified when the pack was built. So
  the shipped grids are explicit live formulas computing exactly what a Data Table computes, and the
  walkthrough gives the native Excel steps. The numbers are identical either way. A reader who needs
  the native object must rebuild it in Excel from the walkthrough.
- Scenarios are a summary table, not Scenario Manager objects. The sheet reproduces what Scenario
  Manager's summary report produces, as live formulas. The walkthrough gives the steps to create the
  named scenarios in Excel. The shipped workbook does not contain stored Excel scenarios.
- Goal Seek is shown as its algebra, with a verification row. The workbook does not run Excel's Goal
  Seek iteration. The formula answer is exact for this linear model and stays true when inputs change,
  which the iterated answer would not. With a curved model, Goal Seek finds a solution, not
  necessarily the only one.
- `MINIFS`, `MAXIFS`, and `AGGREGATE` are written with the `_xlfn.` prefix. The file format requires
  it for post-2007 functions. Plain names show errors in LibreOffice. In Excel the functions display
  under their normal names.
- One reading sentence is wrong. The two-variable sheet note and the walkthrough say that at
  PKR 4,500 every volume makes money. The grid shows volume 800 at that price loses PKR 60,000.
  Every volume makes money from PKR 5,000 upward. The numbers and checks are correct. The sentence
  needs fixing in a review pass. I have stated the correct reading in section 7 of this document.
- Without LibreOffice, the checker's skip path is rough. The value checks are skipped and reported,
  as intended. But the suite-size floor and the README count check still expect the full 186, so the
  run reports failures instead of a clean skip. The summary writing also uses a value computed only
  in the recalculation branch. With LibreOffice installed, which is the verified path, none of this
  triggers. I note it for a review pass.
- The model is linear and single-product. No taxes, discounts, returns, payment fees, seasonality, or
  stock limits. Fixed costs do not step up with volume. Real pricing work would add those layers.
- The workbook binary is not byte-identical between builds. Spreadsheet files carry build timestamps.
  Content is verified by formula and value checks, not by file hash.
- The checks assert expected values from `data/inputs.csv`. If the inputs change on purpose, the
  workbook, CSVs, summary, and expected values all move together, because both builder and checker
  read the same file. The README headline numbers would then need updating by hand. The check-count
  claim is locked by a check. The headline numbers are not.

- Fixed 2026-12-26 (testing cycle): the PKR 4,500 reading sentence corrected in walkthrough and workbook builder (800-volume cell loses PKR 60,000; every volume profits from PKR 5,000 up), and the no-LibreOffice skip path now exits cleanly (99 passed, 2 skipped, SUMMARY left unchanged) instead of failing/crashing. Full run: 186 checks pass. The rebuilt workbook binary is held from the text push (push-files is UTF-8 only); the builder change is pushed so a rebuild carries the corrected note.
## 13. File structure

```text
mini17-excel-whatif-scenario-analysis/
├── README.md                 Project overview and headline numbers
├── DOCUMENTATION.md          This full documentation
├── LICENSE                   Proprietary licence
├── .gitignore                Keeps databases and caches out of the repo
├── requirements.txt          openpyxl pin
├── data/
│   ├── README.md             Data dictionary and why these numbers
│   └── inputs.csv            Single source of truth, 26 values
├── docs/
│   └── WALKTHROUGH.md        Technique guide with exact Excel steps
├── src/
│   ├── build_workbook.py     Builds the workbook from inputs.csv
│   └── checks.py             186 independent checks, writes CSVs
└── outputs/
    ├── excel_whatif_scenario_analysis_SAMPLE.xlsx
    ├── 01_one_variable_data_table.csv
    ├── 02_two_variable_data_table.csv
    ├── 03_scenario_summary.csv
    ├── 04_goalseek_breakeven.csv
    └── SUMMARY.md            Headline numbers and check count
```

Every file listed above exists in the project. The workbook and CSVs in `outputs/` are generated by
the two scripts and can be deleted and rebuilt at any time.

I am Muhammad Hashir. This pack is part of my Data Analyst portfolio. The shop is fictional. The model,
the four What-If techniques, and the 186 checks are the work I stand behind.
