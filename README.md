# Hexcel: a Catan map generator that lives in a spreadsheet

Press **F9**, get a fresh Catan board. That's the whole product.

No macros, no add-ins, no scripts to run. One `.xlsx` file made entirely of plain formulas: it shuffles the tiles, deals the number tokens, drops in the harbours, and refuses to hand you a board where a 6 sits next to an 8.

> **Origin story.** Back in 2021 we went full Catan nerd and built an Excel map creator by hand, plus a spreadsheet of our own dice rolls. This repo is the 2026 upgrade: rebuilt from scratch with Claude, with real shuffling rules, a board audit, shareable board codes and a proper statistical look at those old dice rolls.

![The generator sheet showing a shuffled board, controls, dice roller, audit and scoreboard](docs/map-generator.png)

## Quick start

1. Download [`Catan-Map-Generator.xlsx`](Catan-Map-Generator.xlsx).
2. Open it in Excel (or LibreOffice, or upload it to Google Sheets).
3. Press **F9** (Mac: `Fn+F9`, or `Cmd+=`) for a new board. In Google Sheets, edit any cell or set *File > Settings > Calculation* to *On change and every minute*.

That's it. Set up the board on the table, tick the audit panel green, play.

## What's on the sheet

| Area | What it does |
|---|---|
| **Board** | 19 land hexes, 18 number tokens (with pip dots, 6 and 8 in red) and 9 harbours around the coast |
| **Controls** | *Board code* to freeze and share a board, *No touching 6 & 8* (official rule), *No touching equal numbers* (stricter, optional) |
| **Dice roller** | Two real dice, rerolled on every F9. A 7 lights up red |
| **Board audit** | Counts every resource and token, and checks the red-neighbour rule. A green tick means the board is legal |
| **Scoreboard** | Settlements, cities, longest road, largest army, VP cards, and a running total of victory points per player, plus a hand tracker |

Yellow cells are yours to edit. Everything else is a formula.

## How it works

Excel has no loop and no "try again until it works", so the sheet does rejection sampling the brute-force way:

1. The **Engine** tab shuffles **300 complete boards at once**, one per row. A shuffle is just a column of `RAND()` keys turned into a permutation with `RANK()`.
2. Each row is tested against the rules by summing a product over all 42 pairs of touching hexes.
3. The board you see is the first row that passes.

With the official rule on, roughly 1 shuffle in 7 passes, so 300 rows nearly always contain dozens of valid boards. With the stricter "no touching equal numbers" rule it's about 1 in 35, and the status cell says `RE-ROLL` if all 300 fail (rare: press F9 again).

**Board codes.** Leave the code blank for a different board every F9. Type a number from 1 to 999,999 and the `RAND()` calls are swapped for a deterministic hash, so the same code always gives the same board. Share the number with friends and you're playing the same map.

Standard base-game contents are used: 4 Wood, 4 Sheep, 4 Grain, 3 Brick, 3 Ore, 1 Desert; tokens 2, 12 once and 3, 4, 5, 6, 8, 9, 10, 11 twice each; four 3:1 harbours and one 2:1 harbour per resource.

## Dice findings

This started as a small experiment: do the dice we actually play with behave? We rolled two dice **150 times**, logged them (see [`Dice Rolls`](Catan-Map-Generator.xlsx)) and ran a chi-square test (the [`Dice Analysis`](Catan-Map-Generator.xlsx) tab does it live, with a chart).

![Observed vs expected counts for 150 rolls](docs/dice-analysis.png)

| Test | χ² | df | p-value | Reading |
|---|---|---|---|---|
| Sums vs fair 2d6 | 8.60 | 10 | **0.57** | Nothing suspicious. Consistent with fair dice |
| Sums vs a flat 2 to 12 spread | 18.96 | 10 | **0.04** | Rejected: two dice do *not* behave like one 11-sided die |
| Die A faces vs uniform | 4.64 | 5 | 0.46 | Fine |
| Die B faces vs uniform | 4.48 | 5 | 0.48 | Fine |

Things worth knowing:

- **The 7 showed up 18 times against 25 expected.** That's the biggest gap in the table, but with 150 rolls it's well inside normal variation (it contributes 1.96 of the 8.60 total). Short streaks without a 7 feel unfair and aren't.
- **`RANDBETWEEN(1,12)` is not two dice.** The spreadsheet this project grew from had a roller that drew a single number from 1 to 12. Every value is then equally likely (1 in 12), including a 1 that two dice can never show, and a 7 comes up half as often as it should (1 in 12 instead of 1 in 6). It flattens the bell curve Catan's token layout is built around. The roller here uses `RANDBETWEEN(1,6)+RANDBETWEEN(1,6)`.
- **Sample size caveat.** 150 rolls can only detect fairly large bias. "No evidence of unfairness" is not "proven fair".

Each sum also gets a Z-score (how many standard deviations it sits from the fair-dice prediction); the largest is 1.61, well under the usual "unusual" line of 2.

Add your own rolls to the bottom of the `Dice Rolls` tab (columns A to D, up to row 501) and the analysis updates itself.

## Compatibility

Built for Excel with standard functions only, and confirmed working in Google Sheets and LibreOffice. In Google Sheets, recalculation happens on edit rather than on F9.

The file is generated by a script and carries no cached values, so previewers that don't calculate (GitHub's file viewer, some mail previews) show empty cells. Open it in a spreadsheet app.

## Tests

[`tests/verify_boards.py`](tests/verify_boards.py) recalculates the workbook in headless LibreOffice under several rule settings and checks every board with code that doesn't share any logic with the spreadsheet: tile counts, token counts, desert has no token, no touching reds, no touching equal numbers (when selected), harbour set, no formula errors, and that a fixed board code is reproducible while a different code gives a different board.

```bash
pip install openpyxl
python tests/verify_boards.py 3        # needs LibreOffice's `soffice` on PATH
```

## Rebuilding the workbook

```bash
pip install openpyxl
python build_workbook.py
```

The roll log lives in [`data/dice_rolls.json`](data/dice_rolls.json). See [CONTRIBUTING.md](CONTRIBUTING.md) for ideas (5-6 player board, Seafarers, a per-board fairness score).

## License

MIT, see [LICENSE](LICENSE). CATAN is a trademark of CATAN GmbH; this is an unofficial fan project and is not affiliated with or endorsed by them.
